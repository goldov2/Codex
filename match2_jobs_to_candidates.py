# -*- coding: utf-8 -*-
"""
match2_jobs_to_candidates.py — Registry-First (Jobs + Candidates) + Discipline-Gated Matching

What it does (per your spec):
1) Reads the latest jobs JSON from svt_jobs/ (fallback svt_out/) OR accepts a JSON path as CLI arg.
   - Appends NEW jobs (by job_number) into matches_registry_jobs.xlsx
   - Fills discipline_job + IsRelevantJob for NEW jobs via OpenAI (English output)

2) Reads candidates from OpenToWorkFilev2.xlsx
   - Appends NEW candidates (by candidate_filename) into matches_registry_candidates.xlsx
   - Fills discipline_candidate + IsRelevantCandidate for NEW candidates via OpenAI (English output)

3) Matches ONLY when discipline_job is compatible with discipline_candidate:
   - Compatible if: function|domain match, and if job has profession then candidate must match profession
   - Runs OpenAI matching ONLY on discipline-compatible candidates (full coverage)
   - Writes outputs to matches_out/

Extra:
- Before doing anything, checks if output/registry files are open/locked (Excel). If so, stops immediately.
- Registry sheet name can be anything; if "Registry" not found, reads first sheet.

Run:
  python -X utf8 match2_jobs_to_candidates.py
  python -X utf8 match2_jobs_to_candidates.py "C:\\Users\\Dov\\OneDrive\\10 SVT\\svt_out\\some.json"
"""

import os
import re
import json
import time
import msvcrt
import unicodedata
import argparse
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Tuple
from openai import APITimeoutError, APIConnectionError, RateLimitError, APIStatusError

SKIP_EXISTING_MATCHES = os.getenv("SKIP_EXISTING_MATCHES", "1").strip() in ("1", "true", "True", "YES", "yes")


import pandas as pd

# =========================================================
# Paths
# =========================================================
BASE_DIR = Path(__file__).parent.resolve()
OUT_DIR = BASE_DIR / "matches_out"
OUT_DIR.mkdir(exist_ok=True)

SVT_JOBS_DIR = BASE_DIR / "svt_jobs"         # preferred
FALLBACK_SVT_OUT = BASE_DIR / "svt_out"      # fallback

# Adjust if your OTW file is elsewhere
CANDIDATES_XLSX = BASE_DIR / "otw_out" / "OpenToWorkFilev2.xlsx"

REGISTRY_JOBS_XLSX = BASE_DIR / "matches_registry_jobs.xlsx"
REGISTRY_CANDS_XLSX = BASE_DIR / "matches_registry_candidates.xlsx"
LIVE_XLSX_PATH = OUT_DIR / "live_matches.xlsx"

# Output files
OUT_MATCHES = OUT_DIR / "matches.xlsx"
OUT_DIAG = OUT_DIR / "diagnostics.xlsx"
OUT_ALL = OUT_DIR / "matches_and_diagnostics.xlsx"

# =========================================================
# OpenAI settings
# =========================================================
MODEL_MATCH = os.getenv("OPENAI_MATCH_MODEL", "gpt-4o-mini")
MODEL_DISCIPLINE = os.getenv("OPENAI_DISCIPLINE_MODEL", MODEL_MATCH)
OPENAI_CALL_SLEEP = float(os.getenv("OPENAI_CALL_SLEEP", "0.35"))
MAX_CANDS_PER_CALL = int(os.getenv("MAX_CANDIDATES_PER_CALL", "35"))
TOP_K_PER_JOB = int(os.getenv("TOP_K_PER_JOB", "15"))

# =========================================================
# Registry columns (your spec)
# =========================================================
REGISTRY_JOBS_COLS = [
    "job_number",
    "job_title",
    "job_link",
    "job_share_link",
    "job_description",
    "job_scope",
    "job_skills",
    "Job_Location",
    "discipline_job",
    "IsRelevantJob",
]

REGISTRY_CANDS_COLS = [
    "candidate_filename",
    "candidate_full_name",
    "candidate_profile_link",
    "Candidate_Location",
    "candidate_skills",
    "candidate_experience",
    "discipline_candidate",
    "IsRelevantCandidate",
]

REGISTRY_SHEET_NAME = "Registry"

# =========================================================
# Helpers
# =========================================================
def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")

def sstr(x: Any) -> str:
    if x is None:
        return ""
    try:
        if isinstance(x, float) and pd.isna(x):
            return ""
    except Exception:
        pass
    return str(x)

def _clean_link_for_key(url: str) -> str:
    u = sstr(url).strip()
    if not u:
        return ""
    u = u.replace("\\", "/")
    u = re.split(r"[?#]", u, maxsplit=1)[0].strip()
    return u.rstrip("/")


#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$

def first_name(name: str) -> str:
    n = (name or "").strip()
    if not n:
        return ""
    return re.split(r"\s+", n)[0].strip()

#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*
def pair_key(job_number: str, candidate_filename: str, candidate_profile_link: str) -> str:
    jn = sstr(job_number).strip()
    cf = normalize_filename(sstr(candidate_filename)).strip()
    cl = _clean_link_for_key(sstr(candidate_profile_link).strip())
    return f"{jn}||{cl or cf}"

def build_outreach_message_eng(candidate_name: str, job_title: str, job_number: str, share_or_regular_link: str) -> str:
    name = first_name(candidate_name)
    title = (job_title or "").strip() or "the position"
    jnum = (job_number or "").strip()
    link = (share_or_regular_link or "").strip()

    greeting = f"Hi {name}" if name else "Hi"
    msg = (
        f"{greeting}\n"
        "My name is Dov and I am a candidate agent at\n"
        "SVT.jobs.\n"
        "Since your status is\n"
        "OpenToWork,\n"
        "I can suggest you a position for\n"
        f"{title}.\n"
    )
    if jnum:
        msg += f"{jnum}\n"
    msg += (
        "If the position is relevant for you, I will be happy to send you more details\n"
        "free of charge\n"
        "Best regards,\n"
        "Dov\n"
    )
    return msg + (link if link else "")

def build_outreach_message_heb(candidate_name: str, job_title: str, job_number: str, share_or_regular_link: str) -> str:
    name = first_name(candidate_name)
    title = (job_title or "").strip() or "המשרה"
    jnum = (job_number or "").strip()
    link = (share_or_regular_link or "").strip()

    greeting = f"שלום {name}" if name else "שלום"
    msg = (
        f"{greeting}\n"
        "שמי דב ואני סוכן מועמדים ב\n"
        "SVT.jobs.\n"
        "מאחר והסטטוס שלך הוא \n"
        "OpenToWork,\n"
        "אני יכול להציע לך משרה של\n"
        f"{title}.\n"
    )
    if jnum:
        msg += f"{jnum}\n"
    msg += (
        "אם המשרה רלוונטית עבורך, אשמח לשלוח לך פרטים נוספים\n"
        "ללא כל התחייבות או תשלום מצידך.\n"
        "בברכה,\n"
        "דב\n"
    )
    return msg + (link if link else "")

def _ensure_list_to_text(v):
    if isinstance(v, list):
        return ", ".join([sstr(x) for x in v])
    return sstr(v)

def _excel_hyperlink(url: str, text: str = "click") -> str:
    u = (url or "").strip()
    if not u:
        return ""
    # escape quotes for Excel formula
    u = u.replace('"', '""')
    t = (text or "click").replace('"', '""')
    return f'=HYPERLINK("{u}","{t}")'


#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*#*

def _fail_fast_if_files_open(paths: List[Path]) -> None:
    """
    Windows: if Excel has the file open, opening for r+b often fails (PermissionError).
    We also attempt a non-blocking lock on 1 byte for extra certainty.
    """
    for p in paths:
        if not p.exists():
            continue
        try:
            with open(p, "r+b") as f:
                try:
                    msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
                    msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)
                except OSError:
                    raise PermissionError(str(p))
        except PermissionError:
            raise SystemExit(
                f"\nעצירה: הקובץ פתוח/נעול ולכן אי אפשר להמשיך:\n{p}\n"
                f"סגור את הקובץ באקסל (וגם Preview/Explorer אם פתוח) ונסה שוב.\n"
            )

def _ensure_xlsx(path: Path, cols: List[str], sheet: str = REGISTRY_SHEET_NAME) -> None:
    if path.exists():
        return
    df = pd.DataFrame(columns=cols)
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet)

def _load_registry(path: Path, cols: List[str], key_col: str, sheet: str = REGISTRY_SHEET_NAME) -> pd.DataFrame:
    """
    Loads registry xlsx. If the requested sheet isn't found, reads first sheet.
    Ensures all expected columns exist.
    """
    _ensure_xlsx(path, cols, sheet)

    try:
        df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl").fillna("")
    except ValueError:
        df = pd.read_excel(path, sheet_name=0, engine="openpyxl").fillna("")

    for c in cols:
        if c not in df.columns:
            df[c] = ""
    if key_col not in df.columns:
        df[key_col] = ""

    df[key_col] = df[key_col].astype(str).str.strip()
    return df

def _save_registry(path: Path, df: pd.DataFrame, sheet: str = REGISTRY_SHEET_NAME) -> None:
    """
    Always writes with a consistent sheet name "Registry" to avoid future errors.
    """
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet)

def find_latest_json() -> Path:
    dirs = [SVT_JOBS_DIR, FALLBACK_SVT_OUT]
    jsons: List[Path] = []
    for d in dirs:
        if d.exists() and d.is_dir():
            jsons.extend(list(d.glob("*.json")))
    if not jsons:
        raise FileNotFoundError("No .json found in svt_jobs/ or svt_out/")
    return max(jsons, key=lambda p: p.stat().st_mtime)

def _get_val(d: Dict[str, Any], keys: List[str]) -> str:
    for k in keys:
        if k in d and sstr(d.get(k)).strip():
            return sstr(d.get(k)).strip()
    return ""

def load_jobs_from_json(p: Path) -> List[Dict[str, Any]]:
    raw = json.loads(p.read_text(encoding="utf-8"))
    if isinstance(raw, dict):
        raw = [raw]
    out: List[Dict[str, Any]] = []
    for r in raw:
        job_number = _get_val(r, ["job_number", "Job_Number", "job_id", "Job_ID", "jobNumber"])
        title = _get_val(r, ["job_title", "Job_Title", "title", "Title"])
        link = _get_val(r, ["job_link", "Job_Link", "link", "Link"])
        share = _get_val(r, ["job_share_link", "share_link", "shareLink", "Share_Link"])
        desc = _get_val(r, ["job_description", "description", "Description", "Job_Description"])
        scope = _get_val(r, ["job_scope", "scope", "Scope"])
        skills = _get_val(r, ["job_skills", "skills", "Skills"])
        loc = _get_val(r, ["Job_Location", "job_location", "location", "Location"])
        out.append({
            "job_number": job_number,
            "job_title": title,
            "job_link": link,
            "job_share_link": share,
            "job_description": desc,
            "job_scope": scope,
            "job_skills": skills,
            "Job_Location": loc,
        })
    return out

def load_candidates_from_otw(path: Path) -> List[Dict[str, Any]]:
    if not path.exists():
        raise FileNotFoundError(f"Candidates file not found: {path}")
    df = pd.read_excel(path, engine="openpyxl").fillna("")
    colmap = {c.lower().strip(): c for c in df.columns}

    #def pick(*names: str) -> str:
    #    for n in names:
    #        if n.lower().strip() in colmap:
    #            return colmap[n.lower().strip()]
    #    return ""
    def pick(*needles: str) -> str:
        needles_l = [n.lower().strip() for n in needles]
        # exact match first
        for n in needles_l:
            if n in colmap:
                return colmap[n]
        # contains match fallback
        for c in df.columns:
            cl = c.lower().strip()
            for n in needles_l:
                if n in cl:
                    return c
        return ""




    #c_filename = pick("candidate_filename", "filename", "file", "candidate file", "candidate_filename_en")
    c_filename = pick("PDFFile", "pdf file", "pdffile", "candidate_filename", "filename", "file", "candidate file", "candidate_filename_en")
    c_name = pick("candidate_full_name", "fullname", "full name", "name", "FullName")
    c_profile = pick("candidate_profile_link", "profile", "Profile", "linkedin", "LinkedIn")
    c_loc = pick("Candidate_Location", "candidate_location", "location", "Location")
    c_skills = pick("candidate_skills", "skills", "Skills")
    c_exp = pick("candidate_experience", "experience", "Experience", "summary", "cv", "CV")

    out: List[Dict[str, Any]] = []
    for _, r in df.iterrows():
        #fn = sstr(r.get(c_filename, "")).strip() if c_filename else ""
        fn = normalize_filename(sstr(r.get(c_filename, ""))).strip() if c_filename else ""
        nm = sstr(r.get(c_name, "")).strip() if c_name else ""
        pl = sstr(r.get(c_profile, "")).strip() if c_profile else ""
        loc = sstr(r.get(c_loc, "")).strip() if c_loc else ""
        sk = sstr(r.get(c_skills, "")).strip() if c_skills else ""
        ex = sstr(r.get(c_exp, "")).strip() if c_exp else ""
        if not fn and not nm and not pl:
            continue
        out.append({
            "candidate_filename": fn,
            "candidate_full_name": nm,
            "candidate_profile_link": pl,
            "Candidate_Location": loc,
            "candidate_skills": sk,
            "candidate_experience": ex,
        })
    return out

def _call_with_retries(fn, max_retries: int = 6, base_sleep: float = 2.0):
    """
    fn: lambda returning the result (OpenAI call)
    Retries on common transient OpenAI/http errors.
    """
    last_ex = None
    for attempt in range(1, max_retries + 1):
        try:
            return fn()
        except (APITimeoutError, APIConnectionError, RateLimitError, APIStatusError) as ex:
            last_ex = ex
            sleep_s = base_sleep * attempt
            log(f"[openai] transient error (attempt {attempt}/{max_retries}): {type(ex).__name__} -> sleep {sleep_s:.1f}s")
            time.sleep(sleep_s)
    raise last_ex

import unicodedata

def normalize_filename(name: str) -> str:
    """
    Keeps Hebrew (and any Unicode) intact.
    Removes only control characters and fixes broken encodings.
    """
    if not name:
        return ""

    # ensure str
    name = str(name)

    # normalize unicode (important for Hebrew)
    name = unicodedata.normalize("NFC", name)

    # remove control characters that Excel / FS hate
    name = "".join(ch for ch in name if unicodedata.category(ch)[0] != "C")

    return name.strip()

def _append_registry_row(csv_path: Path, row: dict) -> None:
    df = pd.DataFrame([row])
    if csv_path.exists():
        df.to_csv(csv_path, mode="a", header=False, index=False, encoding="utf-8-sig")
    else:
        df.to_csv(csv_path, mode="w", header=True, index=False, encoding="utf-8-sig")


# =========================================================
# Discipline parsing/compatibility
# =========================================================
def _norm_token(s: str) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"\s+", " ", s)
    return s

def _parse_discipline(s: str) -> List[str]:
    s = (s or "").strip()
    if not s:
        return []
    parts = [p.strip() for p in s.split("|")]
    parts = [_norm_token(p) for p in parts if p and p.strip()]
    return parts

def _is_bad_discipline(s: str) -> bool:
    parts = _parse_discipline(s)
    if len(parts) < 2:
        return True
    bad = {"other", "unknown", "general", "unspecified", "n/a", "na", "none", "unclear"}
    return any(p in bad for p in parts)

def _disc_compatible(job_disc: str, cand_disc: str) -> bool:
    j = _parse_discipline(job_disc)
    c = _parse_discipline(cand_disc)
    if len(j) < 2 or len(c) < 2:
        return False
    if j[0] != c[0] or j[1] != c[1]:
        return False
    if len(j) >= 3:
        if len(c) < 3:
            return False
        return j[2] == c[2]
    return True

# =========================================================
# OpenAI calls
# =========================================================
def init_openai_client():
    from openai import OpenAI
    api_key = os.getenv("OPENAI_API_KEY", "").strip()
    if not api_key:
        kf = BASE_DIR / "OPENAI_API_KEY"
        if kf.exists():
            api_key = kf.read_text(encoding="utf-8").strip()
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY missing (env var or OPENAI_API_KEY file).")
    return OpenAI(api_key=api_key)

def _json_from_model(text: str) -> Dict[str, Any]:
    m = re.search(r"\{.*\}", text, flags=re.S)
    if not m:
        raise ValueError("Model did not return JSON object.")
    return json.loads(m.group(0))

def classify_job_discipline(client, job: Dict[str, Any]) -> Tuple[str, bool]:
    prompt = f"""
Return ONLY valid JSON with keys:
- discipline_job: "function | domain" OR "function | domain | profession"
- IsRelevantJob: true/false

Rules:
- discipline_job MUST have at least function|domain.
- NEVER use Other/Unknown/General/Unspecified.
- If job mentions a required profession/degree (chemical engineer, mechanical engineer, civil engineer, biologist, etc.) include it as part 3.
- If irrelevant/empty, set IsRelevantJob=false but still provide best discipline_job.

JOB:
Title: {job.get("job_title","")}
Description: {job.get("job_description","")}
Scope: {job.get("job_scope","")}
Skills: {job.get("job_skills","")}
Location: {job.get("Job_Location","")}
"""
    #resp = client.chat.completions.create(
    #    model=MODEL_DISCIPLINE,
    #    messages=[{"role": "user", "content": prompt}],
    #    temperature=0.0,
    #)
    
    resp = client.chat.completions.create(
    model=MODEL_DISCIPLINE,
    messages=[{"role": "user", "content": prompt}],
    temperature=0.0,
    timeout=120,   # שניות (תוכל גם 180)
    )

    data = _json_from_model(resp.choices[0].message.content)
    dj = sstr(data.get("discipline_job", "")).strip()
    ir = bool(data.get("IsRelevantJob", True))
    return dj, ir

def classify_candidate_discipline(client, cand: Dict[str, Any]) -> Tuple[str, bool]:
    prompt = f"""
Return ONLY valid JSON with keys:
- discipline_candidate: "function | domain" OR "function | domain | profession"
- IsRelevantCandidate: true/false

Rules:
- discipline_candidate MUST have at least function|domain.
- NEVER use Other/Unknown/General/Unspecified.
- Include profession (part 3) only if clearly supported by experience/education.
- If empty/garbage, set IsRelevantCandidate=false but still provide best discipline_candidate.

CANDIDATE:
Full name: {cand.get("candidate_full_name","")}
Profile link: {cand.get("candidate_profile_link","")}
Experience: {cand.get("candidate_experience","")}
Skills: {cand.get("candidate_skills","")}
Location: {cand.get("Candidate_Location","")}
"""
    resp = client.chat.completions.create(
        model=MODEL_DISCIPLINE,
        messages=[{"role": "user", "content": prompt}],
        temperature=0.0,
    )
    data = _json_from_model(resp.choices[0].message.content)
    dc = sstr(data.get("discipline_candidate", "")).strip()
    ir = bool(data.get("IsRelevantCandidate", True))
    return dc, ir

def match_job_to_candidates(client, job: Dict[str, Any], candidates: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    cand_lines = []
    for i, c in enumerate(candidates, start=1):
        cand_lines.append(
            f"{i}. Name: {c.get('candidate_full_name','')}\n"
            f"   Profile: {c.get('candidate_profile_link','')}\n"
            f"   Skills: {c.get('candidate_skills','')}\n"
            f"   Experience: {c.get('candidate_experience','')}\n"
        )
    prompt = f"""
Return ONLY valid JSON with key "matches" as a list of objects:
- candidate_index (int, 1-based from the provided list)
- score (0-100 int)
- reasons (short)
- missing_skills (short)
- decision ("YES" or "NO")

JOB:
Title: {job.get("job_title","")}
Description: {job.get("job_description","")}
Scope: {job.get("job_scope","")}
Skills: {job.get("job_skills","")}
Location: {job.get("Job_Location","")}

CANDIDATES:
{chr(10).join(cand_lines)}

Rules:
- Be strict. Prefer true fit.
- If missing core requirements -> decision "NO".
- Return up to {min(TOP_K_PER_JOB, len(candidates))} best matches.
"""
    resp = client.chat.completions.create(
        model=MODEL_MATCH,
        messages=[{"role": "user", "content": prompt}],
        temperature=0.0,
    )
    data = _json_from_model(resp.choices[0].message.content)
    out = []
    for m in data.get("matches", []) or []:
        try:
            idx = int(m.get("candidate_index"))
        except Exception:
            continue
        if not (1 <= idx <= len(candidates)):
            continue
        c = candidates[idx - 1]
        out.append({
            "candidate_full_name": c.get("candidate_full_name", ""),
            "candidate_profile_link": c.get("candidate_profile_link", ""),
            "score": int(m.get("score", 0)),
            "reasons": sstr(m.get("reasons", "")),
            "missing_skills": sstr(m.get("missing_skills", "")),
            "decision": sstr(m.get("decision", "")),
        })
    return out

def save_live_matches_xlsx(path: Path, matches_rows: List[Dict[str, Any]], diag_rows: List[Dict[str, Any]]) -> None:
    """Write a 'live' XLSX snapshot you can copy while the script runs."""
    try:
        mdf = pd.DataFrame(matches_rows)
        ddf = pd.DataFrame(diag_rows)

        tmp = path.with_suffix(".tmp.xlsx")
        with pd.ExcelWriter(tmp, engine="openpyxl") as w:
            mdf.to_excel(w, index=False, sheet_name="Matches")
            ddf.to_excel(w, index=False, sheet_name="Diagnostics")

        # atomic-ish replace
        tmp.replace(path)

    except PermissionError:
        # live file is open/locked (or copy operation). skip silently
        log(f"[live] Skipped (file locked): {path.name}")
    except Exception as e:
        log(f"[live] Failed writing {path.name}: {e}")



# =========================================================
# Main
# =========================================================
def main():
    matches_rows: List[Dict[str, Any]] = []
    diag_rows: List[Dict[str, Any]] = []
    try:
        parser = argparse.ArgumentParser()
        parser.add_argument("jobs_json", nargs="?", default="")
        args = parser.parse_args()

        # fail fast if Excel files are open
        _fail_fast_if_files_open([
            REGISTRY_JOBS_XLSX,
            REGISTRY_CANDS_XLSX,
            OUT_MATCHES,
            OUT_DIAG,
            OUT_ALL,
        ])

        client = init_openai_client()

        # Load registries (sheet name tolerant)
        jobs_reg = _load_registry(REGISTRY_JOBS_XLSX, REGISTRY_JOBS_COLS, key_col="job_number")
        cands_reg = _load_registry(REGISTRY_CANDS_XLSX, REGISTRY_CANDS_COLS, key_col="candidate_filename")
        #candidates_registry_rows = list(cands_reg)
        #candidates_registry_rows = cands_reg
        # Convert candidates registry to list of dict records (so match_job_to_candidates gets dicts)
        if hasattr(cands_reg, "to_dict"):
            candidates_registry_rows = cands_reg.to_dict("records")
        elif isinstance(cands_reg, dict):
            candidates_registry_rows = list(cands_reg.values())
        else:
            candidates_registry_rows = list(cands_reg)


        # Jobs JSON source
        if args.jobs_json.strip():
            jobs_json_path = Path(args.jobs_json.strip().strip('"'))
            if not jobs_json_path.exists():
                raise FileNotFoundError(f"JSON not found: {jobs_json_path}")
        else:
            jobs_json_path = find_latest_json()

        log(f'Using jobs JSON: "{jobs_json_path}"')
        jobs = load_jobs_from_json(jobs_json_path)

        # 1) Append new jobs by job_number + classify
        existing_job_numbers = set(jobs_reg["job_number"].astype(str).str.strip().tolist())
        new_jobs = [j for j in jobs if sstr(j.get("job_number")).strip() and sstr(j.get("job_number")).strip() not in existing_job_numbers]

        if new_jobs:
            log(f"New jobs to add to registry: {len(new_jobs)}")
            rows = []
            for j in new_jobs:
                dj, ir = classify_job_discipline(client, j)
                time.sleep(OPENAI_CALL_SLEEP)
                rows.append({
                    "job_number": sstr(j.get("job_number","")).strip(),
                    "job_title": sstr(j.get("job_title","")).strip(),
                    "job_link": sstr(j.get("job_link","")).strip(),
                    "job_share_link": sstr(j.get("job_share_link","")).strip(),
                    "job_description": sstr(j.get("job_description","")).strip(),
                    "job_scope": sstr(j.get("job_scope","")).strip(),
                    "job_skills": sstr(j.get("job_skills","")).strip(),
                    "Job_Location": sstr(j.get("Job_Location","")).strip(),
                    "discipline_job": dj,
                    "IsRelevantJob": bool(ir),
                })
            jobs_reg = pd.concat([jobs_reg, pd.DataFrame(rows)], ignore_index=True)
            _save_registry(REGISTRY_JOBS_XLSX, jobs_reg)
            log("Jobs registry updated.")
        else:
            log("No new jobs to add.")

        # 2) Append new candidates by candidate_filename + classify
        cands = load_candidates_from_otw(CANDIDATES_XLSX)
        if not cands:
            raise SystemExit(
                f"\nעצירה: לא נטענו מועמדים מ-{CANDIDATES_XLSX}\n"
                f"בדוק:\n"
                f"1) שהקובץ קיים בנתיב הזה\n"
                f"2) שיש בו שורות נתונים\n"
                f"3) ששמות העמודות תואמים (candidate_filename / candidate_full_name / candidate_profile_link וכו')\n"
            )


        ############################################################
        # --- Backfill EXISTING candidates with missing/invalid discipline_candidate ---
        need_fill_mask = (
            cands_reg["discipline_candidate"].astype(str).str.strip().eq("")
            | cands_reg["discipline_candidate"].astype(str).apply(lambda x: _is_bad_discipline(str(x)))
        )

        need_fill_df = cands_reg[need_fill_mask].copy()

        if len(need_fill_df) > 0:
            log(f"Backfill candidates discipline: {len(need_fill_df)} existing rows")
            for idx, row in need_fill_df.iterrows():
                cand_obj = {
                    "candidate_full_name": sstr(row.get("candidate_full_name", "")).strip(),
                    "candidate_profile_link": sstr(row.get("candidate_profile_link", "")).strip(),
                    "Candidate_Location": sstr(row.get("Candidate_Location", "")).strip(),
                    "candidate_skills": sstr(row.get("candidate_skills", "")).strip(),
                    "candidate_experience": sstr(row.get("candidate_experience", "")).strip(),
                }
                try:
                    dc, ir = classify_candidate_discipline(client, cand_obj)
                except Exception as ex:
                    log(f"[warn] candidate discipline classify failed (idx={idx}): {ex}")
                    dc, ir = "", True

                cands_reg.at[idx, "discipline_candidate"] = dc
                cands_reg.at[idx, "IsRelevantCandidate"] = bool(ir)
                time.sleep(OPENAI_CALL_SLEEP)

            _save_registry(REGISTRY_CANDS_XLSX, cands_reg)
            log("Candidates registry backfill updated.")
        else:
            log("No candidate backfill needed.")




        ############################################################
        existing_cand_files = set(cands_reg["candidate_filename"].astype(str).str.strip().tolist())
        
        
        new_cands = [c for c in cands if sstr(c.get("candidate_filename")).strip() and sstr(c.get("candidate_filename")).strip() not in existing_cand_files]

        if new_cands:
            log(f"New candidates to add to registry: {len(new_cands)}")
            rows = []
            saved = 0

            for i, c in enumerate(new_cands, start=1):
                try:
                    dc, ir = _call_with_retries(lambda: classify_candidate_discipline(client, c))
                except Exception as ex:
                    # Don't crash the whole run. Keep moving.
                    log(f"[warn] classify_candidate_discipline failed for '{sstr(c.get('candidate_filename',''))}': {ex}")
                    dc, ir = "", True

                time.sleep(OPENAI_CALL_SLEEP)

                rows.append({
                    #$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#
                    "candidate_filename": normalize_filename(sstr(c.get("candidate_filename", ""))).strip(),
                    #$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#$#
                    "candidate_full_name": sstr(c.get("candidate_full_name", "")).strip(),
                    "candidate_profile_link": sstr(c.get("candidate_profile_link", "")).strip(),
                    "Candidate_Location": sstr(c.get("Candidate_Location", "")).strip(),
                    "candidate_skills": sstr(c.get("candidate_skills", "")).strip(),
                    "candidate_experience": sstr(c.get("candidate_experience", "")).strip(),
                    "discipline_candidate": dc,
                    "IsRelevantCandidate": bool(ir),
                })

                # Save progress every 25 candidates (so timeouts won't wipe progress)
                if (i % 25) == 0:
                    cands_reg = pd.concat([cands_reg, pd.DataFrame(rows)], ignore_index=True)
                    _save_registry(REGISTRY_CANDS_XLSX, cands_reg)
                    saved += len(rows)
                    log(f"[registry] candidates saved progress: +{len(rows)} (total saved this run: {saved})")
                    rows = []

            # save remainder
            if rows:
                cands_reg = pd.concat([cands_reg, pd.DataFrame(rows)], ignore_index=True)
                _save_registry(REGISTRY_CANDS_XLSX, cands_reg)
                saved += len(rows)
                log(f"[registry] candidates saved final: +{len(rows)} (total saved this run: {saved})")

                log("Candidates registry updated.")
        else:
            log("No new candidates to add.")


        # Reload registries (written to sheet "Registry")
        jobs_reg = _load_registry(REGISTRY_JOBS_XLSX, REGISTRY_JOBS_COLS, key_col="job_number")
        cands_reg = _load_registry(REGISTRY_CANDS_XLSX, REGISTRY_CANDS_COLS, key_col="candidate_filename")

        # Build lookups
        job_row_by_number: Dict[str, Dict[str, Any]] = {}
        for _, r in jobs_reg.fillna("").iterrows():
            jn = sstr(r.get("job_number","")).strip()
            if jn:
                job_row_by_number[jn] = r.to_dict()

        cand_rows: List[Dict[str, Any]] = [r.to_dict() for _, r in cands_reg.fillna("").iterrows()]

        # 3) Match by discipline gating
        matches_rows: List[Dict[str, Any]] = []
        diag_rows: List[Dict[str, Any]] = []
        #%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%##
        #%    # --- Load existing match pairs to skip (job_number + candidate_filename) ---
        #%csv_path = BASE_DIR / "matches_registry.csv"
        #%existing_pairs = set()

        #%if SKIP_EXISTING_MATCHES and csv_path.exists():
        #%    try:
        #%        prev = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig").fillna("")
        #%        for _, r in prev.iterrows():
        #%            jn0 = sstr(r.get("job_number", "")).strip()
        #%            cf0 = sstr(r.get("candidate_filename", "")).strip()
        #%            if jn0 and cf0:
        #%                existing_pairs.add((jn0, cf0))
        #%        log(f"[skip] Loaded existing pairs from matches_registry.csv: {len(existing_pairs)}")
        #%    except Exception as ex:
        #%        log(f"[skip][warn] Failed reading matches_registry.csv: {ex}")
        #%else:
        #%    log(f"[skip] SKIP_EXISTING_MATCHES={SKIP_EXISTING_MATCHES} (no skip load)")

        #%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%#%##
        
        #&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#
        csv_path = BASE_DIR / "matches_registry.csv"

        processed_pairs = set()
        registry_rows = []

        # Load already processed pairs from registry (so we don't re-process them)
        if SKIP_EXISTING_MATCHES and csv_path.exists():
            try:
                prev = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig").fillna("")
                for _, r in prev.iterrows():
                    k = pair_key(
                        r.get("job_number", ""),
                        r.get("candidate_filename", ""),
                        r.get("candidate_profile_link", "")
                    )
                    if k.strip():
                        processed_pairs.add(k)
                log(f"[skip] Loaded processed pairs from matches_registry.csv: {len(processed_pairs)}")
            except Exception as ex:
                log(f"[skip][warn] Failed reading matches_registry.csv: {ex}")
        else:
            log(f"[skip] SKIP_EXISTING_MATCHES={SKIP_EXISTING_MATCHES} (no skip load)")

        #&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#&#
        
        for j in jobs:
            jn = sstr(j.get("job_number","")).strip()
            reg = job_row_by_number.get(jn, {})

            dj = sstr(reg.get("discipline_job","")).strip()
            if not dj or _is_bad_discipline(dj):
                diag_rows.append({
                    "job_number": jn,
                    "job_title": sstr(j.get("job_title","")),
                    "note": "Skipped: discipline_job missing/invalid in jobs registry",
                })
                continue
            if reg.get("IsRelevantJob") is False:
                diag_rows.append({
                    "job_number": jn,
                    "job_title": sstr(j.get("job_title","")),
                    "note": "Skipped: IsRelevantJob=false",
                })
                continue

            compat: List[Dict[str, Any]] = []
            for cr in cand_rows:
                dc = sstr(cr.get("discipline_candidate","")).strip()
                if not dc or _is_bad_discipline(dc):
                    continue
                if cr.get("IsRelevantCandidate") is False:
                    continue
                if _disc_compatible(dj, dc):
                    compat.append(cr)

            #if not compat:
            #    diag_rows.append({
            #        "job_number": jn,
            #        "job_title": sstr(reg.get("job_title","")) or sstr(j.get("job_title","")),
            #        "note": f"No candidates with compatible discipline for '{dj}'",
            #    })
            #    continue

            #if not compat:
            #    # Fallback: do NOT block the job. Continue with all candidates.
            #    # (so we still create Job↔Candidate pairs and registry-first will work)
            #    compat = candidates_registry_rows[:]  # or whatever list holds all candidates

            if not compat:
                diag_rows.append({
                    "job_number": jn,
                    "job_title": sstr(reg.get("job_title","")) or sstr(j.get("job_title","")),
                    "note": f"Skipped: no candidates with compatible discipline for '{dj}'",
                })
            # Live snapshot (optional)
            save_live_matches_xlsx(LIVE_XLSX_PATH, matches_rows, diag_rows)
            continue

                


            job_payload = {
                "job_title": sstr(reg.get("job_title","")) or sstr(j.get("job_title","")),
                "job_description": sstr(reg.get("job_description","")) or sstr(j.get("job_description","")),
                "job_scope": sstr(reg.get("job_scope","")) or sstr(j.get("job_scope","")),
                "job_skills": sstr(reg.get("job_skills","")) or sstr(j.get("job_skills","")),
                "Job_Location": sstr(reg.get("Job_Location","")) or sstr(j.get("Job_Location","")),
            }

            #log(f"[match] Job {jn} discipline='{dj}' compatible_candidates={len(compat)}")

            #best: Dict[str, Dict[str, Any]] = {}
            #for i in range(0, len(compat), MAX_CANDS_PER_CALL):
            #    chunk = compat[i:i + MAX_CANDS_PER_CALL]
            #    res = match_job_to_candidates(client, job_payload, chunk)
            #    time.sleep(OPENAI_CALL_SLEEP)

            #    for m in res:
            #        ckey = _clean_link_for_key(sstr(m.get("candidate_profile_link","")).strip()) or sstr(m.get("candidate_full_name","")).strip()
            #        if not ckey:
            #            continue
            #        prev = best.get(ckey)
            #        if (prev is None) or (int(m.get("score", 0)) > int(prev.get("score", 0))):
            #            best[ckey] = m

            #best_list = sorted(best.values(), key=lambda x: int(x.get("score", 0)), reverse=True)[:TOP_K_PER_JOB]


            # 1) Registry-skip BEFORE Chat: remove pairs already processed
            
            #----------------------------------------------------------------------------------            
            compat_filtered: List[Dict[str, Any]] = []
            for cr in compat:
                candidate_filename = sstr(cr.get("candidate_filename", "")).strip()
                candidate_profile_link = sstr(cr.get("candidate_profile_link", "")).strip()
                k = pair_key(jn, candidate_filename, candidate_profile_link)

                if SKIP_EXISTING_MATCHES and k in processed_pairs:
                    continue

                compat_filtered.append(cr)

            log(f"[match] Job {jn} discipline='{dj}' compatible_candidates={len(compat_filtered)}")

            # 2) If after filtering nothing left => DO NOT call Chat
            if not compat_filtered:
                diag_rows.append({
                    "job_number": jn,
                    "job_title": sstr(reg.get("job_title","")) or sstr(j.get("job_title","")),
                    "note": "Skipped: all compatible candidates already processed (registry)",
                })
                # optional live snapshot
                save_live_matches_xlsx(LIVE_XLSX_PATH, matches_rows, diag_rows)
                continue

            best: Dict[str, Dict[str, Any]] = {}
            for i in range(0, len(compat_filtered), MAX_CANDS_PER_CALL):
                chunk = compat_filtered[i:i + MAX_CANDS_PER_CALL]
                res = match_job_to_candidates(client, job_payload, chunk)
                time.sleep(OPENAI_CALL_SLEEP)

                for m in res:
                    ckey = _clean_link_for_key(sstr(m.get("candidate_profile_link","")).strip()) or sstr(m.get("candidate_full_name","")).strip()
                    if not ckey:
                        continue
                    prev = best.get(ckey)
                    if (prev is None) or (int(m.get("score", 0)) > int(prev.get("score", 0))):
                        best[ckey] = m

                #----------------------------------------------------------------------------------


            # index candidate registry by key for enrichment
            cand_by_key: Dict[str, Dict[str, Any]] = {}
            for cr in compat:
            
                candidate_filename = sstr(cr.get("candidate_filename", "")).strip()
                candidate_profile_link = sstr(cr.get("candidate_profile_link", "")).strip()

                #redundancy=========================================================
                k = pair_key(jn, candidate_filename, candidate_profile_link)

                if SKIP_EXISTING_MATCHES and k in processed_pairs:
                    continue
                #End_redundancy=========================================================
                
                processed_pairs.add(k)

                row = {
                    "match_date": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "job_number": jn,
                    "candidate_filename": normalize_filename(candidate_filename).strip(),
                    "candidate_profile_link": candidate_profile_link,
                    "stage": "STARTED"
                }
                registry_rows.append(row)
                _append_registry_row(csv_path, row)

            
            
                cn = sstr(cr.get("candidate_full_name","")).strip()
                cpl = _clean_link_for_key(sstr(cr.get("candidate_profile_link","")).strip())
                key = cpl or cn
                if key:
                    cand_by_key[key] = cr
            
            log(f"JOB {jn} compat={len(compat)} dj='{dj}'")


            for m in best_list:
                ckey = _clean_link_for_key(sstr(m.get("candidate_profile_link","")).strip()) or sstr(m.get("candidate_full_name","")).strip()
                cr = cand_by_key.get(ckey, {})
                dc = sstr(cr.get("discipline_candidate","")).strip()

                ##############################################################
                #job_number = jn
                #candidate_filename = sstr(cr.get("candidate_filename", "")).strip()

                #if SKIP_EXISTING_MATCHES and (job_number and candidate_filename):
                #    if (job_number, candidate_filename) in existing_pairs:
                #        continue

                ##############################################################
                
                #)#)#)#)#)#)#)#)##)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)##)#)#)#)##)#
                job_number = jn
                candidate_filename = sstr(cr.get("candidate_filename", "")).strip()
                candidate_profile_link = sstr(m.get("candidate_profile_link", "")).strip()

                k = pair_key(job_number, candidate_filename, candidate_profile_link)

                # If already processed in previous runs, skip
                if SKIP_EXISTING_MATCHES and k in processed_pairs:
                    continue

                # Registry-first: mark as processed immediately (even if later NO/error/continue)
                processed_pairs.add(k)

                          
                row = {
                    "match_date": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "job_number": job_number,
                    "candidate_filename": normalize_filename(candidate_filename).strip(),
                    "candidate_profile_link": candidate_profile_link,
                    "stage": "STARTED"
                }
                registry_rows.append(row)
                _append_registry_row(csv_path, row)

                
                
                
               
                
                job_title_for_msg = sstr(reg.get("job_title","")) or sstr(j.get("job_title",""))
                job_link_raw      = sstr(reg.get("job_link","")) or sstr(j.get("job_link",""))
                job_share_raw     = sstr(reg.get("job_share_link","")) or sstr(j.get("job_share_link",""))
                share_or_regular  = (job_share_raw or job_link_raw).strip()

                candidate_name_for_msg = sstr(m.get("candidate_full_name","")).strip()
                candidate_link_raw     = sstr(m.get("candidate_profile_link","")).strip()
        


                    


                matches_rows.append({
                    #"Job Link (click)": _excel_hyperlink(share_or_regular, "click"),
                    "Job Link (click)": _excel_hyperlink(job_link_raw, "click"),
                    "Candidate Link (click)": _excel_hyperlink(candidate_link_raw, "click"),
                    "Outreach Message (ENG)": build_outreach_message_eng(candidate_name_for_msg, job_title_for_msg, jn, share_or_regular),
                    "Outreach Message (HEB)": build_outreach_message_heb(candidate_name_for_msg, job_title_for_msg, jn, share_or_regular),

                    # job
                    "job_number": jn,
                    "job_title": job_title_for_msg,
                    "job_link": job_link_raw,
                    "job_share_link": job_share_raw,
                    "job_description": sstr(reg.get("job_description","")) or sstr(j.get("job_description","")),
                    "job_scope": sstr(reg.get("job_scope","")) or sstr(j.get("job_scope","")),
                    "job_skills": sstr(reg.get("job_skills","")) or sstr(j.get("job_skills","")),
                    "Job_Location": sstr(reg.get("Job_Location","")) or sstr(j.get("Job_Location","")),
                    "discipline_job": dj,

                    # candidate
                    "candidate_filename": normalize_filename(sstr(cr.get("candidate_filename", ""))).strip(),
                    "candidate_full_name": sstr(m.get("candidate_full_name","")),
                    "candidate_profile_link": sstr(m.get("candidate_profile_link","")),
                    "Candidate_Location": sstr(cr.get("Candidate_Location","")),
                    "candidate_skills": sstr(cr.get("candidate_skills","")),
                    "candidate_experience": sstr(cr.get("candidate_experience","")),
                    "discipline_candidate": dc,

                    # match
                    "score": int(m.get("score", 0)),
                    "reasons": sstr(m.get("reasons","")),
                    "missing_skills": sstr(m.get("missing_skills","")),
                    "decision": sstr(m.get("decision","")),   
                })
            
            # Live snapshot after finishing this job
            save_live_matches_xlsx(LIVE_XLSX_PATH, matches_rows, diag_rows)
                    
             

        matches_df = pd.DataFrame(matches_rows)
        diag_df = pd.DataFrame(diag_rows)
        
        

        
        
        # Force column order: the 4 new columns first
        pref = ["Job Link (click)", "Candidate Link (click)", "Outreach Message (ENG)", "Outreach Message (HEB)"]
        for c in pref:
            if c not in matches_df.columns:
                matches_df[c] = ""

        rest = [c for c in matches_df.columns if c not in pref]
        matches_df = matches_df[pref + rest]


        ##########################################################################

        #if not matches_df.empty:
        #    matches_csv = matches_df[["job_number", "candidate_filename"]].copy()
        #    matches_csv.insert(0, "match_date", pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S"))

        #    # append if exists, else create
        #    if csv_path.exists():
        #        prev = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig")
        #        matches_csv = pd.concat([prev, matches_csv], ignore_index=True)

        #    matches_csv.to_csv(csv_path, index=False, encoding="utf-8-sig")
        #    log(f"Minimal matches_registry.csv updated: +{len(matches_df)} rows")
        #else:
        #    log("No matches created – matches_registry.csv not updated.")


        ###########################################################################

        #)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)##)#)#)##)##)#)##)#)##)#)##)#)##)##)#
        #if registry_rows:
        #    reg_df = pd.DataFrame(registry_rows)

        #    if csv_path.exists():
        #        prev = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig").fillna("")
        #        reg_df = pd.concat([prev, reg_df], ignore_index=True)

        #    reg_df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        #    log(f"matches_registry.csv updated (registry-first): +{len(registry_rows)} rows")
        #else:
        #    log("No new pairs started – matches_registry.csv not updated.")

        #)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)#)##)#)#)##)##)#)##)#)##)#)##)#)##)##)#

        # Write outputs (consistent sheet names)
        #with pd.ExcelWriter(OUT_MATCHES, engine="openpyxl") as w:
        #    matches_df.to_excel(w, index=False, sheet_name="Matches")
        #with pd.ExcelWriter(OUT_DIAG, engine="openpyxl") as w:
        #    diag_df.to_excel(w, index=False, sheet_name="Diagnostics")
        #with pd.ExcelWriter(OUT_ALL, engine="openpyxl") as w:
        #    matches_df.to_excel(w, index=False, sheet_name="Matches")
        #    diag_df.to_excel(w, index=False, sheet_name="Diagnostics")

        #log(f"Done. Matches: {len(matches_df)} rows -> {OUT_MATCHES}")
        #log(f"Diagnostics: {len(diag_df)} rows -> {OUT_DIAG}")
        #log(f"Combined: {OUT_ALL}")

        ts = int(time.time())
        out_one = OUT_DIR / f"matches_{ts}.xlsx"

        with pd.ExcelWriter(out_one, engine="openpyxl") as w:
            matches_df.to_excel(w, index=False, sheet_name="Matches")
            diag_df.to_excel(w, index=False, sheet_name="Diagnostics")

        log(f"Combined output written: {out_one}")
    except KeyboardInterrupt:
        log("[STOP] Interrupted by user (Ctrl+C)")
    finally:
        # שמירה אחרונה לפני יציאה
        save_live_matches_xlsx(LIVE_XLSX_PATH, matches_rows, diag_rows)
        log("[STOP] Final live snapshot saved")

if __name__ == "__main__":
    main()
