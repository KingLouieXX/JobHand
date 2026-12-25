#!/usr/bin/env python3
"""
SKYNUT v14_Gemini (Python + LibreOffice Calc + FREE gemini.google.com)

No API key, no paid usage: Gemini steps (scoring, resume tailoring) are copy/paste with a chat on your
free gemini.google.com account. The app writes the prompt, opens gemini.google.com, and reads Gemini's reply back.

Commands:
  python Skynut_v14_Gemini.py init            create JobTracker.ods + config files
  python Skynut_v14_Gemini.py check-master    verify the master .docx (page count, editable paragraphs)
  python Skynut_v14_Gemini.py search          find new postings, stage them on 'To Score', notify you
  python Skynut_v14_Gemini.py run             sync decisions typed in Calc + search + notify (for cron/Task Scheduler)
  python Skynut_v14_Gemini.py dedupe         remove duplicate postings (same Job ID, or same company + title + location)
  python Skynut_v14_Gemini.py cleanup         check links and remove postings that have been taken down
  python Skynut_v14_Gemini.py digest          email the Awaiting-approval list with Approve / Skip links
  python Skynut_v14_Gemini.py daemon          link server + daily search + pop-up (leave running)
  python Skynut_v14_Gemini.py ui              desktop window: score, approve, tailor, fill forms, log submissions
  python Skynut_v14_Gemini.py apply <Key>     open the apply page in a browser and pre-fill the form (never submits)

Tracker: JobTracker.ods with tabs To Score, Pending Approval, Approved, Submitted, Not a Fit, Facts.
You can also decide inside Calc: set Status to "approve" or "skip" on Pending rows, and to
"submitted" or "not a fit" on Approved rows, then run `python Skynut_v14_Gemini.py run`.
"""
import argparse
import base64
import contextlib
import hashlib
import hmac
import html
import json
import os
import re
import secrets
import shutil
import smtplib
import subprocess
import sys
import tempfile
import threading
import time
import tomllib
from datetime import datetime
from email.message import EmailMessage
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse

import pandas as pd
import requests
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from pypdf import PdfReader

BASE = Path(__file__).resolve().parent

# ----------------------------------------------------------------- config
def _load_env():
    p = BASE / ".env"
    if p.exists():
        for line in p.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


_load_env()
CFG = tomllib.loads((BASE / "config.toml").read_text(encoding="utf-8")) if (BASE / "config.toml").exists() else {}


def cfg(section, key, default=None):
    return CFG.get(section, {}).get(key, default)


def env(k, default=""):
    return os.environ.get(k, default)


MASTER = BASE / cfg("paths", "master_resume", "Zepeda_Luis-Resume_6-0as.docx")
TRACKER = BASE / cfg("paths", "tracker", "JobTracker.ods")
OUT_DIR = BASE / cfg("paths", "output_dir", "output")
PORT = int(cfg("server", "port", 8765))
BASE_URL = cfg("server", "base_url", f"http://localhost:{PORT}").rstrip("/")

VERSION = "v14_Gemini"
DEFAULT_SKIN = "Winamp Classic"
ANY_SALARY = "Any salary"
SALARY_STEPS = [80, 100, 120, 140, 160, 180, 200]
ALL_LOCATIONS = "All locations"
TO_SCORE, PENDING, APPROVED, SUBMITTED, NOTFIT, REMOVED, FACTS = "To Score", "Pending Approval", "Approved", "Submitted", "Not a Fit", "Removed", "Facts"
JOB_TABS = [TO_SCORE, PENDING, APPROVED, SUBMITTED, NOTFIT, REMOVED]
HEADERS = ["Key", "Found", "Source", "Company", "Job ID", "Title", "Location", "Job Type", "Remote", "Salary", "Salary Min", "Salary Max", "URL", "Score",
           "Rationale", "Gaps", "Status", "Emailed", "Questions", "Answers", "Resume Used", "Resume Path",
           "Cover Note", "Changes", "Submitted At", "Checked", "Removed From", "Description"]

# ----------------------------------------------------------------- small helpers
def now():
    return datetime.now().astimezone().strftime("%Y-%m-%d %H:%M:%S %Z")


def norm(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").lower()).strip()


def esc(s):
    return html.escape("" if s is None else str(s))


def safe(s):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", str(s))[:50].strip("_")


def strip_html(s):
    t = str(s or "")
    for _ in range(2):
        t = html.unescape(t)
    t = re.sub(r"</(p|div|li|h\d)>|<br\s*/?>", "\n", t, flags=re.I)
    t = re.sub(r"<[^>]+>", " ", t)
    t = re.sub(r"[ \t]+", " ", t)
    return re.sub(r"\n\s*\n+", "\n", t).strip()


def csv_list(v):
    if isinstance(v, list):
        return [str(x).strip() for x in v if str(x).strip()]
    return [x.strip() for x in str(v or "").split(",") if x.strip()]


def log(msg):
    print(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {msg}", flush=True)


# ----------------------------------------------------------------- tracker (.ods)
class TrackerBusy(Exception):
    pass


def _lo_lock_path():
    return TRACKER.parent / f".~lock.{TRACKER.name}#"


@contextlib.contextmanager
def _file_lock(timeout=60):
    lock = TRACKER.parent / f".{TRACKER.name}.jhlock"
    start = time.time()
    while True:
        try:
            fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.close(fd)
            break
        except FileExistsError:
            if time.time() - lock.stat().st_mtime > 600:  # stale lock
                lock.unlink(missing_ok=True)
                continue
            if time.time() - start > timeout:
                raise TrackerBusy("Tracker is locked by another job-hunter process.")
            time.sleep(0.3)
    try:
        yield
    finally:
        lock.unlink(missing_ok=True)


def _load():
    if not TRACKER.exists():
        raise SystemExit(f"{TRACKER.name} not found. Run: python jobhunter.py init")
    raw = pd.read_excel(TRACKER, sheet_name=None, engine="odf", dtype=str, keep_default_na=False)
    sheets = {}
    for tab in JOB_TABS:
        df = raw.get(tab, pd.DataFrame(columns=HEADERS))
        for h in HEADERS:
            if h not in df.columns:
                df[h] = ""
        sheets[tab] = df[HEADERS].astype(str)
    f = raw.get(FACTS, pd.DataFrame(columns=["Fact"]))
    sheets[FACTS] = f if "Fact" in f.columns else pd.DataFrame(columns=["Fact"])
    return sheets


def _save(sheets):
    tmp = TRACKER.with_name(TRACKER.stem + ".tmp.ods")
    with pd.ExcelWriter(tmp, engine="odf") as w:
        for tab in JOB_TABS + [FACTS]:
            sheets[tab].to_excel(w, sheet_name=tab, index=False)
    os.replace(tmp, TRACKER)


def check_calc_closed():
    if _lo_lock_path().exists():
        raise TrackerBusy(f"{TRACKER.name} is open in LibreOffice Calc. Save and close it, then retry.")


def read_sheets():
    with _file_lock():
        return _load()


@contextlib.contextmanager
def tracker():
    """Locked read-modify-write of the whole workbook."""
    with _file_lock():
        check_calc_closed()
        sheets = _load()
        yield sheets
        _save(sheets)


def add_row(sheets, tab, row):
    sheets[tab] = pd.concat([sheets[tab], pd.DataFrame([{h: str(row.get(h, "")) for h in HEADERS}])], ignore_index=True)


def move(sheets, key, src, dst, **updates):
    df = sheets[src]
    idx = df.index[df["Key"] == key]
    if len(idx) == 0:
        return None
    row = df.loc[idx[0]].to_dict()
    row.update({k: str(v) for k, v in updates.items()})
    add_row(sheets, dst, row)
    sheets[src] = df.drop(idx[0]).reset_index(drop=True)
    return row


def update_job(tab, key, **updates):
    with tracker() as s:
        df = s[tab]
        idx = df.index[df["Key"] == key]
        for i in idx:
            for k, v in updates.items():
                df.at[i, k] = str(v)


_CO_SUFFIX = re.compile(r"\b(inc|llc|ltd|corp|corporation|co|company|plc|lp|llp|incorporated)\b")


def norm_company(c):
    return re.sub(r"\s+", " ", _CO_SUFFIX.sub(" ", norm(c))).strip()


def ck_of(company, title, location):
    return f"ck|{norm_company(company)}|{norm(title)}|{norm(location)}"


def id_of(source, job_id):
    return f"id|{source}|{job_id}" if str(job_id).strip() else None


def seen_set(sheets):
    seen = set()
    for tab in JOB_TABS:
        for r in sheets[tab].to_dict("records"):
            seen.add(r["Key"])
            if r["URL"]:
                seen.add(r["URL"])
            seen.add(ck_of(r["Company"], r["Title"], r["Location"]))
            if id_of(r["Source"], r["Job ID"]):
                seen.add(id_of(r["Source"], r["Job ID"]))
    return seen


DEDUPE_RANK = {SUBMITTED: 0, APPROVED: 1, NOTFIT: 2, PENDING: 3, TO_SCORE: 4}


def dedupe_tracker():
    """Remove duplicate postings (same source + Job ID, or same company + title + location) from the active tabs.
    The most advanced copy is kept (Submitted > Approved > Not a fit > Pending > To score, so a job you already dismissed doesn't resurface); removed copies go to
    'Taken down' with the reason. Submitted and Not a fit rows are never moved."""
    check_calc_closed()
    removed = 0
    with tracker() as s:
        rows = [(tab, i, r) for tab in DEDUPE_RANK for i, r in zip(s[tab].index, s[tab].to_dict("records"))]
        gone = set()
        drops = {}
        for keyfn in (lambda r: id_of(r["Source"], r["Job ID"]), lambda r: ck_of(r["Company"], r["Title"], r["Location"])):
            groups = {}
            for tab, i, r in rows:
                if (tab, i) in gone:
                    continue
                k = keyfn(r)
                if k:
                    groups.setdefault(k, []).append((tab, i, r))
            for g in groups.values():
                if len(g) < 2:
                    continue
                g.sort(key=lambda x: (DEDUPE_RANK[x[0]], 0 if x[2]["Resume Path"] else 1, x[2]["Found"]))
                kt, _, kr = g[0]
                for tab, i, r in g[1:]:
                    if tab not in (TO_SCORE, PENDING, APPROVED):
                        continue
                    row = dict(r)
                    row.update({"Status": f"Removed: duplicate of {kr['Title']} @ {kr['Company']} (Job ID {kr['Job ID']}, in {kt})",
                                "Removed From": tab})
                    add_row(s, REMOVED, row)
                    drops.setdefault(tab, set()).add(i)
                    gone.add((tab, i))
                    removed += 1
        for tab, idxs in drops.items():
            s[tab] = s[tab].drop(index=list(idxs)).reset_index(drop=True)
    msg = f"Removed {removed} duplicate posting(s)." if removed else "No duplicate postings found."
    log(msg)
    return msg


def init_tracker():
    if TRACKER.exists():
        print(f"{TRACKER.name} already exists; leaving it alone.")
        return
    sheets = {t: pd.DataFrame(columns=HEADERS) for t in JOB_TABS}
    sheets[FACTS] = pd.DataFrame({"Fact": ["(Add true statements not in your resume, one per row. Gemini may use these when tailoring.)"]})
    _save(sheets)
    print(f"Created {TRACKER.name}")


def sync_decisions():
    """Decisions typed into the Status column in Calc."""
    with tracker() as s:
        for r in s[PENDING].to_dict("records"):
            st = r["Status"].strip().lower()
            if st in ("approve", "approved"):
                move(s, r["Key"], PENDING, APPROVED, Status="Queued")
            elif st in ("skip", "not a fit"):
                move(s, r["Key"], PENDING, NOTFIT, Status="Skipped by me")
        for r in s[APPROVED].to_dict("records"):
            st = r["Status"].strip().lower()
            if st == "submitted":
                move(s, r["Key"], APPROVED, SUBMITTED, Status="Submitted", **{"Submitted At": now()})
            elif st == "not a fit":
                move(s, r["Key"], APPROVED, NOTFIT, Status="Not a fit (after review)")


# ----------------------------------------------------------------- sources
def get_json(url, **kw):
    r = requests.get(url, timeout=30, **kw)
    r.raise_for_status()
    return r.json()



def _clean_val(v):
    """Convert pandas NaN/None to empty string."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s = str(v).strip()
    return "" if s.lower() == "nan" else s


def fetch_jobspy():
    """Scrape job boards using python-jobspy (Indeed, LinkedIn, ZipRecruiter, Glassdoor, Google)."""
    if not cfg("search", "jobspy_enabled", True):
        return []
    try:
        from jobspy import scrape_jobs
    except ImportError:
        log("JobSpy not installed (pip install -U python-jobspy); skipping JobSpy source.")
        return []

    sites = csv_list(cfg("search", "jobspy_sites", ["indeed", "linkedin", "zip_recruiter", "glassdoor"]))
    if not sites:
        return []
    location = cfg("search", "location", "")
    hours_old = int(cfg("search", "days_old", 7)) * 24
    results_wanted = int(cfg("search", "jobspy_results_per_query", 25))
    country = cfg("search", "jobspy_country", "USA")
    proxies = csv_list(cfg("search", "jobspy_proxies", [])) or None
    linkedin_desc = bool(cfg("search", "jobspy_linkedin_fetch_description", False))

    out = []
    for q in csv_list(cfg("search", "queries", [])):
        try:
            log(f"JobSpy searching '{q}' in '{location}' across {sites}...")
            df = scrape_jobs(
                site_name=sites,
                search_term=q,
                location=location,
                results_wanted=results_wanted,
                hours_old=hours_old,
                country_indeed=country,
                linkedin_fetch_description=linkedin_desc,
                proxies=proxies,
            )
            if df is None or df.empty:
                continue
            for _, row in df.iterrows():
                site = _clean_val(row.get("site")) or "jobspy"
                url = _clean_val(row.get("job_url")) or _clean_val(row.get("job_url_direct"))
                if not url:
                    continue
                jid = _clean_val(row.get("id")) or hashlib.md5(url.encode("utf-8")).hexdigest()[:12]
                lo = row.get("min_amount")
                hi = row.get("max_amount")
                interval = _clean_val(row.get("interval")).lower()
                currency = _clean_val(row.get("currency")) or "USD"
                unit = "hour" if "hour" in interval else "year"
                sal = None
                if pd.notna(lo) or pd.notna(hi):
                    sal = make_salary(
                        lo if pd.notna(lo) else None,
                        hi if pd.notna(hi) else None,
                        unit=unit,
                        currency=currency,
                    )
                loc = _clean_val(row.get("location"))
                is_rem = row.get("is_remote")
                if is_rem is True and "remote" not in loc.lower():
                    loc = f"{loc} (Remote)".strip()
                out.append(dict(
                    source=f"jobspy_{site}",
                    job_id=jid,
                    title=_clean_val(row.get("title")),
                    company=_clean_val(row.get("company")) or "Unknown",
                    location=loc,
                    url=url,
                    description=strip_html(_clean_val(row.get("description"))),
                    type_raw=_clean_val(row.get("job_type")),
                    salary=sal,
                ))
        except Exception as e:
            log(f"JobSpy '{q}': {e}")
    return out


def fetch_adzuna():
    aid, akey = env("ADZUNA_APP_ID"), env("ADZUNA_APP_KEY")
    if not (aid and akey):
        return []
    out = []
    for q in csv_list(cfg("search", "queries", [])):
        try:
            data = get_json("https://api.adzuna.com/v1/api/jobs/us/search/1", params={
                "app_id": aid, "app_key": akey, "results_per_page": 50,
                "max_days_old": cfg("search", "days_old", 7), "what": q,
                "where": cfg("search", "location", ""), "content-type": "application/json"})
            for r in data.get("results", []):
                out.append(dict(source="adzuna", job_id=str(r["id"]), title=r.get("title", ""),
                                company=(r.get("company") or {}).get("display_name", "Unknown"),
                                location=(r.get("location") or {}).get("display_name", ""),
                                url=r.get("redirect_url", ""), description=strip_html(r.get("description")),
                                type_raw=f"{r.get('contract_type') or ''} {r.get('contract_time') or ''}",
                                salary=None if str(r.get("salary_is_predicted")) == "1" else make_salary(r.get("salary_min"), r.get("salary_max"))))
        except Exception as e:
            log(f"Adzuna '{q}': {e}")
    return out


def fetch_usajobs():
    key, mail = env("USAJOBS_API_KEY"), env("USAJOBS_EMAIL")
    if not (key and mail):
        return []
    out = []
    for q in csv_list(cfg("search", "queries", [])):
        try:
            data = get_json("https://data.usajobs.gov/api/search",
                            headers={"User-Agent": mail, "Authorization-Key": key},
                            params={"Keyword": q, "LocationName": cfg("search", "location", ""),
                                    "DatePosted": cfg("search", "days_old", 7), "ResultsPerPage": 50})
            for it in data.get("SearchResult", {}).get("SearchResultItems", []):
                d = it.get("MatchedObjectDescriptor", {})
                det = d.get("UserArea", {}).get("Details", {})
                url = (d.get("ApplyURI") or [d.get("PositionURI", "")])[0]
                out.append(dict(source="usajobs", job_id=str(it.get("MatchedObjectId")), title=d.get("PositionTitle", ""),
                                company=d.get("OrganizationName", "US Government"),
                                location=d.get("PositionLocationDisplay", ""), url=url,
                                description=strip_html(det.get("JobSummary", "") + "\n" + d.get("QualificationSummary", "")),
                                type_raw=" ".join(x.get("Name", "") for x in (d.get("PositionSchedule") or []) + (d.get("PositionOfferingType") or [])),
                                salary=make_salary((rem := (d.get("PositionRemuneration") or [{}])[0]).get("MinimumRange"), rem.get("MaximumRange"),
                                                   "hour" if "hour" in str(rem.get("RateIntervalCode", "")).lower() else "year")))
        except Exception as e:
            log(f"USAJobs '{q}': {e}")
    return out


def fetch_greenhouse():
    out = []
    for b in csv_list(cfg("search", "greenhouse_boards", [])):
        try:
            data = get_json(f"https://boards-api.greenhouse.io/v1/boards/{quote(b)}/jobs", params={"content": "true", "pay_transparency": "true"})
            for j in data.get("jobs", []):
                out.append(dict(source="greenhouse", job_id=str(j["id"]), title=j.get("title", ""), company=b,
                                location=(j.get("location") or {}).get("name", ""), url=j.get("absolute_url", ""),
                                description=strip_html(j.get("content")),
                                salary=(make_salary((pr.get("min_cents") or 0) / 100, (pr.get("max_cents") or 0) / 100, "year", pr.get("currency_type", "USD"))
                                        if (pr := (j.get("pay_input_ranges") or [None])[0]) else None)))
        except Exception as e:
            log(f"Greenhouse {b}: {e}")
    return out


def fetch_lever():
    out = []
    for b in csv_list(cfg("search", "lever_boards", [])):
        try:
            for j in get_json(f"https://api.lever.co/v0/postings/{quote(b)}", params={"mode": "json"}):
                lists = "\n".join(f"{l.get('text', '')}\n{strip_html(l.get('content'))}" for l in j.get("lists", []))
                out.append(dict(source="lever", job_id=str(j["id"]), title=j.get("text", ""), company=b,
                                location=(j.get("categories") or {}).get("location", ""), url=j.get("hostedUrl", ""),
                                description=(j.get("descriptionPlain") or "") + "\n" + lists,
                                type_raw=(j.get("categories") or {}).get("commitment", ""),
                                salary=make_salary((sr := j.get("salaryRange") or {}).get("min"), sr.get("max"),
                                                   "hour" if "hour" in str(sr.get("interval", "")).lower() else "year", sr.get("currency", "USD"))))
        except Exception as e:
            log(f"Lever {b}: {e}")
    return out


def fetch_rss():
    import xml.etree.ElementTree as ET
    out = []
    for u in csv_list(cfg("search", "rss_feeds", [])):
        try:
            root = ET.fromstring(requests.get(u, timeout=30).content)
            host = urlparse(u).netloc
            for it in root.iter("item"):
                link = (it.findtext("link") or "").strip()
                out.append(dict(source="rss", job_id=(it.findtext("guid") or link), title=it.findtext("title") or "",
                                company=host, location="", url=link, description=strip_html(it.findtext("description"))))
        except Exception as e:
            log(f"RSS {u}: {e}")
    return out


# ----------------------------------------------------------------- salary helpers
_NUM = r"(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)\s?([kK]\b)?"
_SAL_RE = re.compile(r"\$\s?" + _NUM + r"(?:\s*(?:-|\u2013|\u2014|to)\s*\$?\s?" + _NUM + r")?\s*"
                     r"(/\s*(?:hr|hour|yr|year)\b|per\s+(?:hour|hr|year|yr|annum)\b|an\s+hour\b|a\s+year\b|annually\b|hourly\b)?", re.I)
_SAL_CTX = re.compile(r"salary|compensation|\bpay\b|\bbase\b|annual|per year|/\s*yr|/\s*year|wage|hourly|per hour|/\s*hr|range|\bote\b|\brate\b", re.I)


def make_salary(lo, hi=None, unit="year", currency="USD"):
    """(display, annual_min, annual_max) from a posted salary, or None. Hourly pay is annualised at 2,080 hours."""
    try:
        lo, hi = float(lo or 0), float(hi or 0)
    except (TypeError, ValueError):
        return None
    if not lo and not hi:
        return None
    lo, hi = sorted((lo or hi, hi or lo))
    hourly = str(unit).lower().startswith("hour")
    mult = 2080 if hourly else 1
    if not (10 <= lo <= 1000 if hourly else 1000 <= lo <= 2_000_000):
        return None
    usd = str(currency or "USD").upper() == "USD"
    sym = "$" if usd else str(currency).upper() + " "

    def f(v):
        t = f"{sym}{v:,.2f}" if hourly else f"{sym}{v:,.0f}"
        return t[:-3] if t.endswith(".00") else t
    per = "/hr" if hourly else "/yr"
    disp = f"{f(lo)} \u2013 {f(hi)}{per}" if hi != lo else f"{f(lo)}{per}"
    return (disp, int(lo * mult), int(hi * mult)) if usd else (disp, 0, 0)


def parse_salary(text):
    """First posted pay range/amount in a job description, or None (best effort; needs pay wording nearby)."""
    t = str(text or "")
    for m in _SAL_RE.finditer(t):
        window = t[max(0, m.start() - 150): m.end() + 150]
        if not _SAL_CTX.search(window):
            continue
        if re.match(r"\s?(million|billion|mm\b|bn\b)", t[m.end():m.end() + 12], re.I):
            continue
        a, ak, b, bk, unit = m.groups()
        val = lambda n, k: float(n.replace(",", "")) * (1000 if k else 1)
        if b and bk and not ak and float(a.replace(",", "")) < 1000:
            ak = bk  # "$100 - $120k"
        lo, hi = val(a, ak), (val(b, bk) if b else None)
        u = (unit or "").lower()
        hourly = "hour" in u or "hr" in u or u == "hourly"
        if not u and lo < 500 and re.search(r"hour|hourly|/\s*hr", window, re.I):
            hourly = True
        got = make_salary(lo, hi, "hour" if hourly else "year")
        if got:
            return got
    return None


# ----------------------------------------------------------------- job type + city helpers
_S_PT = re.compile(r"part[\s-]*time", re.I)
_S_FT = re.compile(r"full[\s-]*time", re.I)
_S_CT = re.compile(r"contract|temp(orary)?\b|freelance|c2h|1099", re.I)  # structured fields: plain "contract" is reliable
_T_CT = re.compile(r"\(contract\)|[-\u2013|,/]\s*contract\b|contract[\s-]*to[\s-]*hire|\bcontractor\b|\bc2h\b|\b1099\b|"
                   r"\bcontract (role|position)\b|\btemp(orary)?\b|\bfreelance\b", re.I)  # titles: avoid "Contract Manager"


def job_type(structured="", title="", desc=""):
    """Best-effort 'Full time' / 'Part time' / 'Contract' (joined with '/'). Blank when the posting doesn't say."""
    found = []

    def add(t):
        if t not in found:
            found.append(t)

    def scan(text, ct_re):
        if _S_FT.search(text):
            add("Full time")
        if _S_PT.search(text):
            add("Part time")
        if ct_re.search(text):
            add("Contract")
    scan(str(structured).replace("_", " "), _S_CT)
    scan(str(title), _T_CT)
    if not found:
        d = str(desc)
        for m in re.finditer(r"(?:job|employment|position|work) type\s*[:\-]\s*([^\n.]{0,60})", d, re.I):
            scan(m.group(1), _S_CT)
        if re.search(r"\b(contract|contract-to-hire|temporary) (position|role|opportunity|assignment)\b|\b\d+[- ]month contract\b", d, re.I):
            add("Contract")
        if re.search(r"\bpart[\s-]*time (position|role|employee)\b", d, re.I):
            add("Part time")
        if re.search(r"\bfull[\s-]*time (position|role|employee|employment)\b", d, re.I):
            add("Full time")
    return "/".join(found)


def is_remote(location="", title="", desc=""):
    """True for postings that are remote (not hybrid). Best effort: location/title first, then explicit wording in the description."""
    head = f"{location} {title}"
    if re.search(r"\bhybrid\b", head, re.I):
        return False
    if re.search(r"\bremote\b|work from home|\bwfh\b|telecommut", head, re.I):
        return True
    d = str(desc)
    if re.search(r"\bhybrid\b", d[:4000], re.I):
        return False
    return bool(re.search(r"(fully|100%|completely|entirely)\s+remote|remote[\s-]*(position|role|opportunity|eligible|first)|"
                          r"work(?:ing)? (?:remotely|from home)|this (?:job|position|role) is remote|location:\s*remote", d, re.I))


def cities_of(location):
    """City names found in a location string ('Dallas, TX' -> Dallas; 'Remote' -> Remote)."""
    out = []
    for part in re.split(r"\s*(?:;|\||/|\bor\b)\s*", str(location or "")):
        part = part.strip()
        if not part:
            continue
        if re.search(r"remote|anywhere|work from home", part, re.I):
            out.append("Remote")
            continue
        city = part.split(",")[0].strip()
        out.append(city.title() if city.isupper() or city.islower() else city)
    return out or ["(Not specified)"]


def title_ok(title):
    t = title.lower()
    exc = [k.lower() for k in csv_list(cfg("search", "exclude_keywords", []))]
    inc = [k.lower() for k in csv_list(cfg("search", "title_keywords", []))]
    if any(k in t for k in exc):
        return False
    return not inc or any(k in t for k in inc)


# ----------------------------------------------------------------- Gemini (free gemini.google.com, copy/paste)
# No API key and no paid usage. For each step the app writes a prompt, you paste it into a chat on
# your FREE gemini.google.com account, then paste Gemini's reply back into the app.
CLAUDE_URL = "https://gemini.google.com/new"


def extract_json(text):
    """Pull the first JSON object/array out of a pasted chat reply (ignores prose and code fences)."""
    t = re.sub(r"```(?:json)?", "", str(text))
    dec = json.JSONDecoder()
    for m in re.finditer(r"[\[{]", t):
        try:
            obj, _ = dec.raw_decode(t[m.start():])
            return obj
        except ValueError:
            continue
    raise ValueError("No JSON found. Paste Gemini's complete reply, including the [ ] or { } part.")


# ----------------------------------------------------------------- docx helpers
def iter_paras(parent_elm, parent):
    for child in parent_elm.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            tbl = Table(child, parent)
            for row in tbl.rows:
                seen = set()
                for cell in row.cells:
                    if cell._tc in seen:
                        continue
                    seen.add(cell._tc)
                    yield from iter_paras(cell._tc, cell)


def all_paras(doc):
    return list(iter_paras(doc.element.body, doc))


def _run_sig(r):
    f = r.font
    try:
        color = f.color.rgb if f.color is not None and f.color.type is not None else None
    except Exception:
        color = None
    return (r.bold, r.italic, r.underline, f.size, f.name, str(color))


def is_editable(p):
    t = p.text
    if len(t.strip()) < 40:
        return False
    if p._p.findall(qn("w:hyperlink")):
        return False
    runs = [r for r in p.runs if r.text]
    if not runs or len({_run_sig(r) for r in runs}) > 1:
        return False
    if re.search(r"\d{2}/\d{4}", t):  # date / service lines
        return False
    if "@" in t or re.search(r"\d{3}[.\- ]\d{3}[.\- ]\d{4}", t):  # contact line
        return False
    if "certified" in t.lower() or "certification" in t.lower():  # credentials stay exactly as-is
        return False
    return True


def set_text(p, new):
    runs = list(p.runs)
    first = next(r for r in runs if r.text)
    first.text = new
    for r in runs:
        if r is not first:
            r.text = ""


def master_text():
    return "\n".join(p.text for p in all_paras(Document(str(MASTER))) if p.text.strip())


def soffice():
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
            if Path(cand).exists():
                return cand
        raise SystemExit("LibreOffice (soffice) not found on PATH.")
    return exe


def to_pdf(docx_path):
    profile = (Path(tempfile.gettempdir()) / "lo_jobhunter_profile").as_uri()
    subprocess.run([soffice(), f"-env:UserInstallation={profile}", "--headless", "--convert-to", "pdf",
                    "--outdir", str(docx_path.parent), str(docx_path)], check=True, capture_output=True, timeout=240)
    return docx_path.with_suffix(".pdf")


def page_count(docx_path):
    return len(PdfReader(str(to_pdf(docx_path))).pages)


def check_master():
    paras = all_paras(Document(str(MASTER)))
    ed = sum(1 for p in paras if is_editable(p))
    print(f"{MASTER.name}: {len(paras)} paragraphs, {ed} editable by Gemini.")
    tmp = Path(tempfile.mkdtemp()) / MASTER.name
    shutil.copy(MASTER, tmp)
    n = page_count(tmp)
    print(f"Pages in LibreOffice rendering: {n}" + ("  <-- OVER 2 PAGES" if n > 2 else "  OK"))


# ----------------------------------------------------------------- search + stage + score
def search_and_stage():
    """Find new postings and park them on the 'To Score' tab. No Gemini needed for this step."""
    check_calc_closed()
    seen = seen_set(read_sheets())
    jobs = (
        fetch_jobspy()
        + fetch_adzuna()
        + fetch_usajobs()
        + fetch_greenhouse()
        + fetch_lever()
        + fetch_rss()
    )
    fresh = []
    for j in jobs:
        if not j["url"] or not title_ok(j["title"]):
            continue
        j["key"] = f"{j['source']}|{norm(j['company'])}|{j['job_id']}"
        ck = ck_of(j["company"], j["title"], j["location"])
        jid = id_of(j["source"], j["job_id"])
        if j["key"] in seen or j["url"] in seen or ck in seen or (jid and jid in seen):
            continue
        seen.update({j["key"], j["url"], ck} | ({jid} if jid else set()))
        fresh.append(j)
    fresh = fresh[:int(cfg("search", "stage_limit", 100))]
    with tracker() as s:
        for j in fresh:
            add_row(s, TO_SCORE, {"Key": j["key"], "Found": now(), "Source": j["source"], "Company": j["company"],
                                  "Job ID": j["job_id"], "Title": j["title"], "Location": j["location"], "URL": j["url"],
                                  "Job Type": job_type(j.get("type_raw", ""), j["title"], j["description"]),
                                  "Remote": "Yes" if is_remote(j["location"], j["title"], j["description"]) else "",
                                  "Salary": (sal := j.get("salary") or parse_salary(j["description"]) or ("", "", ""))[0],
                                  "Salary Min": sal[1] or "", "Salary Max": sal[2] or "",
                                  "Status": "To score", "Emailed": "FALSE", "Description": j["description"][:20000]})
    log(f"New postings staged for scoring: {len(fresh)}")
    return len(fresh)


def build_score_prompt(resume, jobs):
    head = ("You are a rigorous recruiter matching a candidate's resume to job postings.\n"
            "Reply with ONLY a JSON array (no commentary, no markdown fences), one object per job, in this form:\n"
            '[{"id":1,"score":85,"rationale":"max 2 sentences","gaps":"max 2 short phrases, or empty"}]\n'
            "Score 0-100 on seniority/title fit, required skills and experience, domain, and location/remote fit. "
            "90+ = near-perfect, 70-89 = strong, 50-69 = partial, below 50 = poor. Do not inflate.\n\n")
    body = "RESUME:\n" + resume + "\n\nJOBS:\n"
    per_job = max(500, min(1800, 70000 // max(1, len(jobs))))  # 50 jobs -> 1,400 characters each
    for i, j in enumerate(jobs, 1):
        body += (f"\n### JOB {i}\nTitle: {j['Title']}\nCompany: {j['Company']}\nLocation: {j['Location']}\n"
                 f"{j['Description'][:per_job]}\n")
    return head + body


def apply_scores(jobs, reply):
    """Route scored jobs to Awaiting approval or Not a Fit. Returns (counts, number_unscored)."""
    data = extract_json(reply)
    if isinstance(data, dict):
        data = data.get("jobs") or data.get("results") or [data]
    by_id = {}
    for d in data:
        try:
            by_id[int(d["id"])] = d
        except (KeyError, TypeError, ValueError):
            continue
    if not by_id:
        raise ValueError("The reply has no objects with an \"id\". Ask Gemini to resend it in the JSON format requested.")
    min_score = int(cfg("search", "min_score", 70))
    counts = {"pending": 0, "notfit": 0, "detail": []}
    with tracker() as s:
        for i, j in enumerate(jobs, 1):
            d = by_id.get(i)
            if not d:
                continue
            score = int(float(d.get("score", 0)))
            upd = {"Score": score, "Rationale": d.get("rationale", ""), "Gaps": d.get("gaps", "")}
            if score >= min_score:
                move(s, j["Key"], TO_SCORE, PENDING, Status="Pending", Emailed="FALSE", **upd)
                counts["pending"] += 1
                counts["detail"].append((score, j["Title"], j["Company"], "Awaiting approval"))
            else:
                move(s, j["Key"], TO_SCORE, NOTFIT, Status="Auto: below threshold", **upd)
                counts["notfit"] += 1
                counts["detail"].append((score, j["Title"], j["Company"], "Not a fit (below threshold)"))
    return counts, len(jobs) - counts["pending"] - counts["notfit"]


# ----------------------------------------------------------------- taken-down postings
CLOSED_URL = re.compile(r"[?&]error=true|/(expired|job-?expired|closed|not-?found)(/|$|\?)", re.I)
CLOSED_TEXT = re.compile(
    r"no longer (available|accepting|open|active|posted|exists?)|"
    r"(position|job|posting|role|requisition|vacancy|opening) (has been |is |was )?(filled|removed|taken down)|"
    r"(announcement|job|position|posting|role|vacancy|opening|requisition) (has |is |was )?(now )?(closed|expired)|"
    r"(job|position|page|posting) (was |is )?not found|(couldn.?t|could not|can.?t) find (that|this|the) (job|position|posting)|"
    r"(applications?|applying) (are|is) (now )?closed|not accepting (any more )?applications|this job is unavailable", re.I)


def check_posting(job):
    """'closed' only on definite signals (404/410, a closed-page redirect, or explicit wording); 'open'; else 'unknown'."""
    src, company, jid, url = job["Source"], job["Company"], job["Job ID"], job["URL"]
    hdr = {"User-Agent": "Mozilla/5.0 (Skynut link check)"}
    try:
        api = None
        if src == "greenhouse":
            api = f"https://boards-api.greenhouse.io/v1/boards/{quote(company)}/jobs/{quote(jid)}"
        elif src == "lever":
            api = f"https://api.lever.co/v0/postings/{quote(company)}/{quote(jid)}"
        if api:
            code = requests.get(api, timeout=15, headers=hdr).status_code
            return "closed" if code == 404 else ("open" if code == 200 else "unknown")
        r = requests.get(url, timeout=20, headers=hdr, allow_redirects=True)
        if r.status_code in (404, 410):
            return "closed"
        if r.status_code != 200:
            return "unknown"
        if CLOSED_URL.search(r.url):
            return "closed"
        title = re.search(r"<title[^>]*>(.*?)</title>", r.text[:100000], re.I | re.S)
        body = strip_html(r.text[:300000])
        if CLOSED_TEXT.search(title.group(1) if title else "") or CLOSED_TEXT.search(body[:6000]):
            return "closed"
        return "open"
    except requests.RequestException:
        return "unknown"


def _checked_recently(r, hours):
    try:
        return (datetime.now() - datetime.strptime(r["Checked"], "%Y-%m-%d %H:%M")).total_seconds() < hours * 3600
    except (ValueError, TypeError):
        return False


def purge_stale(force=False):
    """Check links of jobs you haven't submitted yet; move taken-down ones to the 'Removed' tab. Returns a summary."""
    check_calc_closed()
    hours = float(cfg("cleanup", "recheck_hours", 20))
    limit = int(cfg("cleanup", "max_checks_per_run", 60))
    sheets = read_sheets()
    due = [(tab, r) for tab in (TO_SCORE, PENDING, APPROVED) for r in sheets[tab].to_dict("records")
           if force or not _checked_recently(r, hours)][:limit]
    results = []
    for tab, r in due:
        results.append((tab, r["Key"], check_posting(r)))
        time.sleep(0.4)
    auto = bool(cfg("cleanup", "auto_remove", True))
    removed = unknown = 0
    stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
    if results:
        with tracker() as s:
            for tab, key, state in results:
                if state == "closed" and auto:
                    move(s, key, tab, REMOVED, Status="Removed: posting taken down (auto-checked)", **{"Removed From": tab})
                    removed += 1
                    continue
                unknown += state == "unknown"
                d = s[tab]
                d.loc[d["Key"] == key, "Checked"] = stamp
    msg = f"Checked {len(results)} link(s): {removed} taken down and removed, {unknown} couldn't be checked."
    log(msg)
    return msg


def remove_rows(tab, rows, why):
    with tracker() as s:
        for r in rows:
            move(s, r["Key"], tab, REMOVED, Status=why, **{"Removed From": tab})


def restore_rows(rows):
    with tracker() as s:
        for r in rows:
            back = r["Removed From"] if r["Removed From"] in (TO_SCORE, PENDING, APPROVED) else TO_SCORE
            st = {TO_SCORE: "To score", PENDING: "Pending",
                  APPROVED: "Ready to submit" if r["Resume Path"] else "Queued"}[back]
            move(s, r["Key"], REMOVED, back, Status=st, Checked="", **{"Removed From": ""})


# ----------------------------------------------------------------- email + links
def _secret():
    s = env("LINK_SECRET")
    if not s:
        raise SystemExit("LINK_SECRET missing in .env (run: python jobhunter.py init)")
    return s.encode()


def sign(action, key):
    mac = hmac.new(_secret(), f"{action}|{key}".encode(), hashlib.sha256).digest()
    return base64.urlsafe_b64encode(mac).decode()[:24]


def link(action, key):
    return f"{BASE_URL}/?a={action}&k={quote(key, safe='')}&s={sign(action, key)}"


def btn(href, label, color):
    return (f'<a href="{esc(href)}" style="display:inline-block;padding:8px 14px;margin:4px 6px 0 0;'
            f'background:{color};color:#fff;text-decoration:none;border-radius:4px;font-size:13px">{label}</a>')


def send_mail(subject, html_body, attachments=()):
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = env("SMTP_USER")
    msg["To"] = env("NOTIFY_EMAIL") or env("SMTP_USER")
    msg.set_content("Open this message in an HTML-capable email client.")
    msg.add_alternative(html_body, subtype="html")
    for path in attachments:
        path = Path(path)
        maintype, subtype = ("application", "octet-stream")
        if path.suffix == ".pdf":
            subtype = "pdf"
        elif path.suffix == ".docx":
            subtype = "vnd.openxmlformats-officedocument.wordprocessingml.document"
        msg.add_attachment(path.read_bytes(), maintype=maintype, subtype=subtype, filename=path.name)
    host, port = env("SMTP_HOST", "smtp.gmail.com"), int(env("SMTP_PORT", "465"))
    with smtplib.SMTP_SSL(host, port) as smtp:
        smtp.login(env("SMTP_USER"), env("SMTP_PASSWORD"))
        smtp.send_message(msg)


def send_digest():
    sheets = read_sheets()
    df = sheets[PENDING]
    rows = [r for r in df.to_dict("records") if r["Emailed"].upper() != "TRUE"]
    if not rows:
        log("No new pending jobs to email.")
        return
    rows.sort(key=lambda r: -int(float(r["Score"] or 0)))
    cards = []
    for r in rows:
        cards.append(
            '<div style="border:1px solid #ddd;border-radius:6px;padding:12px;margin:12px 0">'
            f'<div style="font-size:15px"><b>{esc(r["Title"])}</b> — {esc(r["Company"])}</div>'
            f'<div style="color:#666;font-size:12px">{esc(r["Location"])} · {esc(r["Source"])} · Job ID {esc(r["Job ID"])}</div>'
            f'<div style="margin:6px 0"><b>Match score: {esc(r["Score"])}</b></div>'
            f'<div style="font-size:13px">{esc(r["Rationale"])}</div>'
            + (f'<div style="font-size:12px;color:#a00">Gaps: {esc(r["Gaps"])}</div>' if r["Gaps"] else "")
            + "<div style='margin-top:8px'>"
            + btn(link("approve", r["Key"]), "Approve &amp; tailor", "#1a7f37")
            + btn(link("skip", r["Key"]), "Skip", "#6e7781")
            + btn(r["URL"], "View posting", "#0969da") + "</div></div>")
    n = len(rows)
    send_mail(f"{n} new job match{'es' if n > 1 else ''} to review",
              '<div style="font-family:Arial,sans-serif;max-width:680px">' + "".join(cards) + "</div>")
    with tracker() as s:
        keys = {r["Key"] for r in rows}
        d = s[PENDING]
        d.loc[d["Key"].isin(keys), "Emailed"] = "TRUE"
    log(f"Digest sent with {n} job(s).")


# ----------------------------------------------------------------- tailoring
def get_facts(sheets):
    facts = [f.strip() for f in sheets[FACTS]["Fact"].tolist() if f.strip() and not f.startswith("(Add true")]
    return "\n".join(f"- {f}" for f in facts) or "(none)"


def build_tailor_prompt(job, paras, facts, allow_questions, shrink):
    listing = "\n".join(f"[{i}|{'edit' if is_editable(p) else 'locked'}] {p.text}"
                        for i, p in enumerate(paras) if p.text.strip())
    system = (
        "You tailor a resume to a job posting by rewriting ONLY paragraphs marked edit. "
        'Reply with ONLY one JSON object (no commentary, no markdown fences): {"questions":[],"edits":[{"p":12,"text":"..."}],"cover_note":"...","changes":"1-3 sentence summary"}.\n'
        "RULES:\n"
        "1. Be truthful. Use only facts in the resume, the APPROVED FACTS list, and the candidate ANSWERS. Never invent employers, titles, dates, metrics, tools, certifications or degrees.\n"
        "2. Reword to mirror the posting's language and priorities (headline, summary, most relevant bullets, expertise line). Keep every existing metric that stays relevant.\n"
        "3. Each edit must be NO LONGER than the original paragraph's character count"
        + (f" and at least {shrink * 10}% shorter, because the previous attempt overflowed two pages; trim the weakest content first" if shrink else " while completely filling out two full pages without spilling onto page 3")
        + ". The resume must stay on two pages.\n"
        "4. Never touch locked paragraphs. Keep bullets as single paragraphs with no line breaks.\n"
        "5. " + ("If an important requirement of the posting may be something the candidate has done but the resume does not show, "
                  'put up to 3 short questions in "questions" and leave "edits" empty. Otherwise leave "questions" empty.'
                  if allow_questions else "Do not ask questions; return edits.") + "\n"
        "6. cover_note: 120-170 words, specific to the role, no invented facts, first person, no placeholders other than [Hiring Manager] if no name is known.")
    user = (f"RESUME PARAGRAPHS:\n{listing}\n\nAPPROVED FACTS:\n{facts}\n\nCANDIDATE ANSWERS:\n{job.get('Answers') or '(none)'}"
            f"\n\nJOB:\nTitle: {job['Title']}\nCompany: {job['Company']}\nLocation: {job['Location']}\n\n{job['Description'][:9000]}")
    return system + "\n\n" + user


def resume_stem(job):
    return f"Luis Zepeda - Resume - {safe(job['Company'])} - {safe(job['Title'])}"


def next_resume_version(job):
    """1 for the first resume for this company + role; 2, 3, ... for every later one (same role, or a re-tailor)."""
    pat = re.compile(re.escape(resume_stem(job)) + r"_v(\d+)\.docx$", re.I)
    found = [int(m.group(1)) for f in OUT_DIR.rglob("*.docx") if (m := pat.match(f.name))]
    sheets = read_sheets()
    for tab in JOB_TABS:  # also honour what the tracker has recorded (files may have been moved)
        for r in sheets[tab].to_dict("records"):
            m = pat.match(r["Resume Used"] or "")
            if m and norm(r["Company"]) == norm(job["Company"]):
                found.append(int(m.group(1)))
    return max(found, default=0) + 1


def build_resume(job, edits, ratio, folder, version=1):
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / f"{resume_stem(job)}_v{version}.docx"
    if dest.resolve() == MASTER.resolve():
        raise RuntimeError("Refusing to overwrite the base resume.")
    shutil.copy(MASTER, dest)
    doc = Document(str(dest))
    paras = all_paras(doc)
    applied = 0
    for ed in edits or []:
        try:
            p = paras[int(ed["p"])]
        except (KeyError, ValueError, IndexError, TypeError):
            continue
        new = ed.get("text")
        if not isinstance(new, str) or re.search(r"[\r\n]", new) or not is_editable(p):
            continue
        if len(new) > len(p.text) * ratio + 1:
            continue
        set_text(p, new)
        applied += 1
    doc.save(str(dest))
    return dest, applied


def _sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def tailor_prompt_for(job, attempt):
    facts = get_facts(read_sheets())
    paras = all_paras(Document(str(MASTER)))
    has_answers = bool(job.get("Answers", "").strip())
    return build_tailor_prompt(job, paras, facts, attempt == 0 and not has_answers, attempt)



def build_cover_letter_docx(job, cover_text, folder, version=1):
    """Create a styled .docx cover letter matching the master resume's typography."""
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / f"Luis Zepeda - Cover Letter - {safe(job['Company'])} - {safe(job['Title'])}_v{version}.docx"
    doc = Document(str(MASTER)) if MASTER.exists() else Document()
    base_font = "Calibri"
    base_size = None
    for p in doc.paragraphs:
        if p.text.strip():
            for r in p.runs:
                if r.font.name:
                    base_font = r.font.name
                if r.font.size:
                    base_size = r.font.size
                break
            if base_size:
                break
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)
    prof = profile()
    p_name = doc.add_paragraph()
    r_name = p_name.add_run(prof.get("full_name") or "LUIS ZEPEDA")
    r_name.bold = True
    r_name.font.name = base_font
    if base_size:
        r_name.font.size = base_size
    contact_bits = [x for x in (prof.get("location"), prof.get("phone"), prof.get("email"), prof.get("linkedin")) if x]
    if contact_bits:
        p_c = doc.add_paragraph()
        r_c = p_c.add_run("  |  ".join(contact_bits))
        r_c.font.name = base_font
    p_date = doc.add_paragraph()
    r_d = p_date.add_run(datetime.now().strftime("%B %d, %Y"))
    r_d.font.name = base_font
    p_sub = doc.add_paragraph()
    r_s = p_sub.add_run(f"Re: {job.get('Title', '')} — {job.get('Company', '')}")
    r_s.bold = True
    r_s.font.name = base_font
    for para_txt in [x.strip() for x in re.split(r"\n\s*\n+", str(cover_text or "")) if x.strip()]:
        p = doc.add_paragraph()
        r = p.add_run(para_txt)
        r.font.name = base_font
        if base_size:
            r.font.size = base_size
    doc.save(str(dest))
    return dest


def tailor_step(job, reply, attempt):
    """Apply Gemini's pasted reply. Returns ('questions', text) | ('overflow', pages) | ('done', path)."""
    base_hash = _sha(MASTER)
    res = extract_json(reply)
    if not isinstance(res, dict):
        raise ValueError("Expected one JSON object ({ ... }) in the reply.")
    has_answers = bool(job.get("Answers", "").strip())
    if res.get("questions") and attempt == 0 and not has_answers:
        qs = "\n".join(f"{i + 1}. {q}" for i, q in enumerate(res["questions"]))
        update_job(APPROVED, job["Key"], Status="Needs Input", Questions=qs)
        return "questions", qs
    if "edits" not in res:
        raise ValueError('The reply has no "edits" list. Ask Gemini to resend the JSON object.')
    folder = OUT_DIR / safe(f"{job['Company']}_{job['Job ID']}")
    dest, applied = build_resume(job, res["edits"], 1.0 - attempt * 0.1, folder, next_resume_version(job))
    pages = page_count(dest)
    if _sha(MASTER) != base_hash:
        raise RuntimeError("Base resume changed during tailoring; check your files.")
    if pages > 2 and attempt < 2:
        for f in (dest, dest.with_suffix(".pdf")):
            f.unlink(missing_ok=True)
        return "overflow", pages
    cover = res.get("cover_note", "")
    (folder / "Cover note.txt").write_text(cover, encoding="utf-8")
    build_cover_letter_docx(job, cover, folder, max(1, next_resume_version(job) - 1))
    warn = f"WARNING: still {pages} pages; trim manually. " if pages > 2 else ""
    changes = f"{warn}{res.get('changes', '')} ({applied} paragraphs edited, {pages} page(s))"
    update_job(APPROVED, job["Key"], Status="Ready to submit",
               **{"Resume Used": dest.name, "Resume Path": str(dest), "Cover Note": cover, "Changes": changes})
    return "done", dest


# ----------------------------------------------------------------- web server (email links)
def page(msg):
    return ('<html><body style="font-family:Arial,sans-serif;max-width:560px;margin:40px auto;font-size:16px">'
            f"{msg}</body></html>")


def handle(q, post=False):
    a, k, s = q.get("a", ""), q.get("k", ""), q.get("s", "")
    if not (a and k and hmac.compare_digest(s, sign(a, k))):
        return page("Invalid link.")
    try:
        if a == "answer" and not post:
            r = next((x for x in read_sheets()[APPROVED].to_dict("records") if x["Key"] == k), None)
            if not r:
                return page("Not found.")
            return page(f"<h3>{esc(r['Title'])} — {esc(r['Company'])}</h3>"
                        f'<pre style="white-space:pre-wrap;font-family:inherit">{esc(r["Questions"])}</pre>'
                        f'<form method="post" action="/"><input type="hidden" name="a" value="answer">'
                        f'<input type="hidden" name="k" value="{esc(k)}"><input type="hidden" name="s" value="{esc(s)}">'
                        '<textarea name="answers" rows="8" style="width:100%"></textarea><br>'
                        '<button type="submit" style="margin-top:8px;padding:8px 16px">Send answers</button></form>')
        with tracker() as sh:
            if a == "approve":
                j = move(sh, k, PENDING, APPROVED, Status="Queued")
                return page(f"&#10004; Approved: <b>{esc(j['Title'])}</b> at {esc(j['Company'])}.<br>Tailoring starts within a few minutes." if j else "Already handled.")
            if a == "skip":
                return page("Skipped and filed under Not a Fit." if move(sh, k, PENDING, NOTFIT, Status="Skipped by me") else "Already handled.")
            if a == "notfit":
                return page("Moved to Not a Fit." if move(sh, k, APPROVED, NOTFIT, Status="Not a fit (after review)") else "Already handled.")
            if a == "submitted":
                j = move(sh, k, APPROVED, SUBMITTED, Status="Submitted", **{"Submitted At": now()})
                return page(f"&#10004; Logged: <b>{esc(j['Title'])}</b> at {esc(j['Company'])}<br>Job ID {esc(j['Job ID'])}<br>{esc(j['Submitted At'])}" if j else "Already logged or not found.")
            if a == "answer" and post:
                d = sh[APPROVED]
                idx = d.index[d["Key"] == k]
                if len(idx) == 0:
                    return page("Not found.")
                d.at[idx[0], "Answers"] = q.get("answers") or "(no additional info)"
                d.at[idx[0], "Status"] = "Queued"
                return page("&#10004; Thanks. Tailoring will resume within a few minutes.")
    except TrackerBusy as e:
        return page(f"{esc(e)}<br>Then click the link again.")
    return page("Unknown action.")


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _reply(self, body):
        data = body.encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        q = {k: v[0] for k, v in parse_qs(urlparse(self.path).query).items()}
        self._reply(handle(q))

    def do_POST(self):
        n = int(self.headers.get("Content-Length", 0))
        q = {k: v[0] for k, v in parse_qs(self.rfile.read(n).decode("utf-8")).items()}
        self._reply(handle(q, post=True))


def serve():
    srv = ThreadingHTTPServer(("0.0.0.0", PORT), Handler)
    log(f"Link server listening on port {PORT} (links use {BASE_URL})")
    srv.serve_forever()


def daemon():
    threading.Thread(target=serve, daemon=True).start()
    hour = int(cfg("schedule", "daily_hour", 7))
    last_day, last_sync = None, 0.0
    log("Daemon running. Ctrl+C to stop.")
    while True:
        n = datetime.now()
        try:
            if n.hour >= hour and last_day != n.date():
                last_day = n.date()
                sync_decisions()
                purge_stale()
                search_and_stage()
                dedupe_tracker()
                notify_staged()
            if time.time() - last_sync >= 300:
                last_sync = time.time()
                sync_decisions()
        except TrackerBusy as e:
            log(str(e))
        except Exception as e:
            log(f"Error: {e}")
        time.sleep(30)


# ----------------------------------------------------------------- notifications
def popup_ui():
    flag = BASE / ".ui_running"
    if flag.exists() and time.time() - flag.stat().st_mtime < 12 * 3600:
        return  # a window is already open
    subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "ui"], cwd=str(BASE))


def notify_staged():
    """Tell you new postings are waiting to be scored (email and/or desktop pop-up, see [cleanup]
auto_remove = true        # move postings whose link shows they were taken down to the 'Taken down' tab
recheck_hours = 20        # don't re-check the same posting more often than this
max_checks_per_run = 60

[notify])."""
    rows = [r for r in read_sheets()[TO_SCORE].to_dict("records") if r["Emailed"].upper() != "TRUE"]
    if not rows:
        return 0
    if cfg("notify", "email", True) and env("SMTP_USER"):
        try:
            items = "".join(f"<li>{esc(r['Title'])} — {esc(r['Company'])} ({esc(r['Location'])})</li>" for r in rows[:40])
            send_mail(f"{len(rows)} new job posting(s) ready to score",
                      '<div style="font-family:Arial,sans-serif;max-width:680px">'
                      f"<p>{len(rows)} new postings are waiting. Open Skynut, go to <b>To score</b>, click "
                      "<b>Score with Gemini (free)</b> and paste the prompt into gemini.google.com. About 2 minutes.</p>"
                      f"<ul>{items}</ul></div>")
        except Exception as e:
            log(f"Email failed: {e}")
    if cfg("notify", "popup", True):
        popup_ui()
    with tracker() as s:
        s[TO_SCORE]["Emailed"] = "TRUE"
    return len(rows)


def open_path(path):
    path = str(path)
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


# ----------------------------------------------------------------- skins + mascot (Sarah Gonner)
SKINS = {
    "Winamp Classic": dict(bg="#2b2b2f", fg="#8dff8d", field="#0b0b0b", field_fg="#00ff66", button="#45454c", accent="#0a7a2f",
                           accent_fg="#eaffea", border="#7a7a85", hilite="#ffd24a", high="#0e3d1c", low_bg="#141414",
                           low_fg="#5d7a5d", family="Consolas"),
    "Amber Terminal": dict(bg="#120a00", fg="#ffb000", field="#050300", field_fg="#ffb000", button="#2a1800", accent="#7a4a00",
                           accent_fg="#fff0c0", border="#8a5a00", hilite="#ffe08a", high="#3a2400", low_bg="#0b0600",
                           low_fg="#7a5a1a", family="Consolas"),
    "Skynet Red": dict(bg="#141414", fg="#e8e8e8", field="#0a0a0a", field_fg="#f2f2f2", button="#2a2a2a", accent="#c1121f",
                       accent_fg="#ffffff", border="#5a5a5a", hilite="#ff4d4d", high="#3a1214", low_bg="#101010",
                       low_fg="#7a7a7a", family="Consolas"),
    "Cyber Purple": dict(bg="#1b1030", fg="#e6d8ff", field="#0f0820", field_fg="#f0e6ff", button="#33205a", accent="#c026d3",
                         accent_fg="#ffffff", border="#6d4aa8", hilite="#22d3ee", high="#2a1650", low_bg="#120a24",
                         low_fg="#8a78b0", family="Segoe UI"),
    "Windows 95": dict(bg="#c0c0c0", fg="#000000", field="#ffffff", field_fg="#000000", button="#c0c0c0", accent="#000080",
                       accent_fg="#ffffff", border="#808080", hilite="#800000", high="#d6f5d6", low_bg="#e4e4e4",
                       low_fg="#707070", family="Arial", light="#ffffff", dark="#808080"),
    "Ice Blue": dict(bg="#cfe6f7", fg="#0a2540", field="#f4faff", field_fg="#0a2540", button="#b4d4ee", accent="#1f6fb2",
                     accent_fg="#ffffff", border="#6e9cc4", hilite="#b25e00", high="#d7f2dc", low_bg="#e2eef8",
                     low_fg="#6b88a6", family=None),
    "Classic Light": dict(bg="#d9d9d9", fg="#111111", field="#ffffff", field_fg="#111111", button="#e8e8e8", accent="#4a6984",
                          accent_fg="#ffffff", border="#9a9a9a", hilite="#7a4b00", high="#dff5e1", low_bg="#efefef",
                          low_fg="#777777", family=None),
}


def draw_robot(c, sk, size=44, scan=0):
    """Sarah Gonner, the Skynut mascot, drawn on a Canvas in the current skin's colours. scan shifts the pupils."""
    c.delete("all")
    u = size / 56.0
    line, face, body, eye = sk["border"], sk["button"], sk["accent"], sk["hilite"]

    def r(x1, y1, x2, y2, **kw):
        c.create_rectangle(x1 * u, y1 * u, x2 * u, y2 * u, **kw)
    c.create_line(28 * u, 4 * u, 28 * u, 11 * u, fill=line, width=2)
    c.create_oval(24 * u, 0, 32 * u, 7 * u, fill=eye, outline=line)
    r(8, 11, 48, 43, fill=face, outline=line, width=2)
    r(3, 21, 8, 33, fill=body, outline=line)
    r(48, 21, 53, 33, fill=body, outline=line)
    for cx in (19, 37):
        c.create_oval((cx - 6) * u, 20 * u, (cx + 6) * u, 31 * u, fill=sk["field"], outline=line)
        c.create_oval((cx - 3 + scan) * u, 22 * u, (cx + 3 + scan) * u, 29 * u, fill=eye, outline="")
    for x in range(16, 41, 5):
        c.create_line(x * u, 36 * u, x * u, 40 * u, fill=line)
    r(21, 43, 35, 48, fill=body, outline=line)
    r(10, 48, 46, 56, fill=body, outline=line)


# ----------------------------------------------------------------- UI prefs + next-step tips
UI_PREFS = BASE / "ui_prefs.json"
SEARCH_STEPS = ["Open the 'To score' tab (done for you).",
                "Click 'Score with Gemini (free)'. The prompt is copied automatically.",
                "Paste it into gemini.google.com, then paste Gemini's reply into the 'Score postings with Gemini (free)' window and click Apply reply."]
SCORE_STEPS = ["Paste the prompt (Ctrl+V / Cmd+V) into a NEW chat on gemini.google.com and send it.",
               "When Gemini answers, copy the whole reply.",
               "Paste it into the box in the 'Score postings with Gemini (free)' window, then click Apply reply."]
TAILOR_STEPS = ["Paste the prompt (Ctrl+V / Cmd+V) into a NEW chat on gemini.google.com and send it.",
                "When Gemini answers, copy the whole reply.",
                "Paste it into the box in the 'Tailor resume' window, then click Apply reply. Your master resume is never changed; a new versioned copy is made."]
RETRY_STEPS = ["Paste it into the SAME Gemini chat and send it.",
               "Copy Gemini's new reply and paste it into the 'Tailor resume' window, then click Apply reply."]
APPROVE_STEPS = ["Open the 'Approved' tab (done for you) and select a job.",
                 "Click 'Tailor with Gemini (free)' and paste the prompt into gemini.google.com.",
                 "Paste Gemini's reply back to build the tailored resume."]
TAILOR_DONE_STEPS = ["Click 'Auto-fill form in browser' (or 'Open apply page + folder').",
                     "Review everything and click Submit yourself.",
                     "Click 'I submitted this'. The browser helper logs it for you if it sees the confirmation page."]


def load_prefs():
    try:
        return json.loads(UI_PREFS.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_prefs(p):
    try:
        UI_PREFS.write_text(json.dumps(p), encoding="utf-8")
    except OSError:
        pass


def parse_numbered_answers(text, n):
    """{1: '...', 2: '...'} from answers typed like '1. yes  2. no, but ...'. Empty dict when nothing is numbered."""
    parts = re.split(r"(?m)^\s*(\d+)\s*[.):\-]\s*", text)
    out = {}
    for i in range(1, len(parts) - 1, 2):
        k, body = int(parts[i]), parts[i + 1].strip()
        if 1 <= k <= n and body:
            out[k] = body
    return out


def fmt_elapsed(sec):
    m, s = divmod(int(sec), 60)
    return f"{m:02d}:{s:02d}"


# ----------------------------------------------------------------- desktop UI (tkinter)
def ui():
    import queue
    import tkinter as tk
    import webbrowser
    import random
    import tkinter.font as tkfont
    from tkinter import messagebox, ttk

    flag = BASE / ".ui_running"
    flag.write_text(str(os.getpid()))
    root = tk.Tk()
    root.title(f"Skynut {VERSION}  |  with Sarah Gonner  |  resume: {MASTER.name}")
    root.geometry("1400x760")
    root.lift()
    root.attributes("-topmost", True)
    root.after(1500, lambda: root.attributes("-topmost", False))
    status = tk.StringVar(value=f"Ready. Master resume: {MASTER.name}")
    msgs = queue.Queue()
    if not MASTER.exists():
        root.after(600, lambda: messagebox.showwarning(
            "Master resume not found", f"{MASTER.name} isn't in {BASE}.\nPut it there, or change master_resume in config.toml."))
    panes = []
    prefs = load_prefs()
    show_tips = tk.BooleanVar(value=not (prefs.get("hide_all") or prefs.get("hide_next_steps")))
    hidden = set(prefs.get("hidden_steps", []))
    cur = {"skin": SKINS.get(prefs.get("skin"), SKINS[DEFAULT_SKIN])}
    busy = {"n": 0}  # how many background jobs are running (drives the mascot + visualizer)
    orig_family = tkfont.nametofont("TkDefaultFont").actual("family")

    def save_tip_pref():
        """Toolbar checkbox. Switching step popups back on also clears every 'Don't show this step again'."""
        if show_tips.get():
            hidden.clear()
        prefs.pop("hide_next_steps", None)
        prefs["hide_all"] = not show_tips.get()
        prefs["hidden_steps"] = sorted(hidden)
        save_prefs(prefs)

    def suppressed(key):
        return bool(key) and ((not show_tips.get()) or key in hidden)

    def add_steps(frame, steps, key=None):
        """Numbered next steps (when given) and the 'Don't show this step again' checkbox for this popup."""
        if steps:
            ttk.Separator(frame).pack(fill="x", pady=10)
            ttk.Label(frame, text="Next steps", font=("TkDefaultFont", 10, "bold")).pack(anchor="w")
            for i, st in enumerate(steps, 1):
                ttk.Label(frame, text=f"{i}. {st}", wraplength=440, justify="left").pack(anchor="w", pady=1)
        if key:
            dont = tk.BooleanVar(value=False)
            frame.dont_var = dont  # keep alive

            def toggled():
                (hidden.add if dont.get() else hidden.discard)(key)
                prefs["hidden_steps"] = sorted(hidden)
                save_prefs(prefs)
            ttk.Checkbutton(frame, text="Don't show this step again", variable=dont, command=toggled).pack(anchor="w", pady=(10, 0))

    def place(win, parent, min_w=440):
        win.update_idletasks()
        w, h = max(win.winfo_reqwidth(), min_w), win.winfo_reqheight()
        parent.update_idletasks()
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - w) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - h) // 3)
        win.geometry(f"{w}x{h}+{x}+{y}")
        win.lift()
        win.attributes("-topmost", True)
        win.after(400, lambda: win.attributes("-topmost", False))

    def toast(parent, headline, detail=None, steps=None, key=None, title="Skynut"):
        if suppressed(key):
            return None  # you ticked "Don't show this step again" (or turned step popups off)
        win = tk.Toplevel(parent)
        win.title(title)
        win.transient(parent)
        frame = ttk.Frame(win, padding=14)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=headline, font=("TkDefaultFont", 12, "bold"), wraplength=440, justify="left").pack(anchor="w")
        if detail:
            ttk.Label(frame, text=detail, wraplength=440, justify="left").pack(anchor="w", pady=(6, 0))
        add_steps(frame, steps, key)
        ttk.Button(frame, text="OK", command=win.destroy).pack(anchor="e", pady=(10, 0))
        place(win, parent)
        return win

    def busy_popup(title, text):
        """Small window with a count-up timer; returns finish(message, steps) to call when the work is done."""
        win = tk.Toplevel(root)
        win.title(title)
        win.transient(root)
        frame = ttk.Frame(win, padding=16)
        frame.pack(fill="both", expand=True)
        head, timer = tk.StringVar(value=text), tk.StringVar(value="Elapsed: 00:00")
        win.keep_vars = (head, timer)  # keep Tk variables alive after finish() returns, or the labels go blank
        hdr = ttk.Frame(frame)
        hdr.pack(fill="x")
        rb = tk.Canvas(hdr, width=44, height=44, highlightthickness=0, bg=cur["skin"]["bg"])
        rb.pack(side="left", padx=(0, 10))
        draw_robot(rb, cur["skin"], 44)
        ttk.Label(hdr, textvariable=head, font=("TkDefaultFont", 12, "bold"), wraplength=380, justify="left").pack(side="left", anchor="w")
        ttk.Label(frame, textvariable=timer, font=("TkDefaultFont", 11)).pack(anchor="w", pady=(8, 4))
        bar = ttk.Progressbar(frame, mode="indeterminate", length=400)
        bar.pack(pady=8)
        bar.start(12)
        extra = ttk.Frame(frame)
        extra.pack(fill="x")
        start, state = time.time(), {"done": False}
        busy["n"] += 1

        def tick():
            if state["done"] or not win.winfo_exists():
                return
            timer.set(f"Elapsed: {fmt_elapsed(time.time() - start)}")
            draw_robot(rb, cur["skin"], 44, scan=(-2, 0, 2, 0)[int(time.time() * 4) % 4])  # Sarah scans while working
            win.after(250, tick)
        tick()
        place(win, root)

        def finish(message, steps=None, key=None):
            state["done"] = True
            busy["n"] = max(0, busy["n"] - 1)
            if not win.winfo_exists():
                return
            if suppressed(key):
                win.destroy()  # no prompt: the result is still shown in the status bar
                return
            bar.stop()
            bar.pack_forget()
            timer.set(f"Finished in {fmt_elapsed(time.time() - start)}")
            draw_robot(rb, cur["skin"], 44)
            head.set(message)
            add_steps(extra, steps, key)
            ttk.Button(extra, text="OK", command=win.destroy).pack(anchor="e", pady=(10, 0))
            place(win, root)
        return finish

    def guard(fn):
        def inner(*a):
            try:
                return fn(*a)
            except TrackerBusy as e:
                messagebox.showwarning("Tracker busy", str(e))
            except Exception as e:
                messagebox.showerror("Error", str(e))
        return inner

    def run_bg(fn, done, on_done=None):
        def target():
            try:
                res = fn()
                msgs.put((res if isinstance(res, str) and res else done, on_done))
            except TrackerBusy as e:
                msgs.put((str(e), on_done))
            except Exception as e:
                msgs.put((f"Error: {e}", on_done))
        status.set("Working...")
        threading.Thread(target=target, daemon=True).start()

    def refresh_all():
        try:
            sheets = read_sheets()
        except Exception as e:
            status.set(f"Could not read tracker: {e}")
            return
        all_rows = [r for t in (TO_SCORE, PENDING, APPROVED, SUBMITTED, NOTFIT) for r in sheets[t].to_dict("records")]
        update_cities(all_rows)
        for p in panes:
            recs = sheets[p.tab].to_dict("records")
            p.fill([r for r in recs if passes_filters(r)], total=len(recs))

    def detail_text(r):
        score = f"MATCH SCORE: {r['Score']} / 100" if r["Score"] else "Not scored yet"
        remote = "   |   Remote" if (r["Remote"] == "Yes" or is_remote(r["Location"], r["Title"])) else ""
        parts = [score, f"{r['Title']} — {r['Company']}",
                 f"{r['Location']}{remote}   |   {r['Job Type'] or 'type not stated'}   |   {r['Source']}   |   Job ID {r['Job ID']}", ""]
        if r["Salary"]:
            parts.append(f"Salary (as posted): {r['Salary']}")
        if r["Status"]:
            parts.append(f"Status: {r['Status']}")
        if r["Rationale"]:
            parts.append(f"Why it matched: {r['Rationale']}")
        if r["Gaps"]:
            parts.append(f"Gaps: {r['Gaps']}")
        if r["Questions"] and r["Status"] == "Needs Input":
            parts += ["", "Questions for you:", r["Questions"]]
        if r["Resume Used"]:
            parts += ["", f"Resume used: {r['Resume Used']}", f"Location: {r['Resume Path']}"]
        if r["Changes"]:
            parts.append(f"Changes: {r['Changes']}")
        if r["Cover Note"]:
            parts += ["", "Cover note:", r["Cover Note"]]
        if r["Submitted At"]:
            parts.append(f"Submitted: {r['Submitted At']}")
        parts += ["", r["URL"], "", "JOB DESCRIPTION", "-" * 40, r["Description"]]
        return "\n".join(parts)

    class Pane:
        def __init__(self, nb, tab, title, cols, buttons):
            self.tab, self.cols, self.rows = tab, cols, {}
            f = ttk.Frame(nb)
            nb.add(f, text=title)
            self.title, self.frame = title, f
            paned = ttk.PanedWindow(f, orient="horizontal")
            paned.pack(fill="both", expand=True, padx=6, pady=6)
            left, right = ttk.Frame(paned), ttk.Frame(paned)
            paned.add(left, weight=5)
            paned.add(right, weight=3)
            self.sort = None  # (field, reverse) when you click a column heading
            self.tree = ttk.Treeview(left, columns=[f"c{i}" for i in range(len(cols))], show="headings", selectmode="extended")
            for i, (fld, head, w) in enumerate(cols):
                self.tree.heading(f"c{i}", text=head, command=lambda fld=fld: self.sort_by(fld))
                self.tree.column(f"c{i}", width=w, anchor="w", stretch=False)
            sb = ttk.Scrollbar(left, command=self.tree.yview)
            hsb = ttk.Scrollbar(left, orient="horizontal", command=self.tree.xview)
            self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
            left.rowconfigure(0, weight=1)
            left.columnconfigure(0, weight=1)
            self.tree.grid(row=0, column=0, sticky="nsew")
            sb.grid(row=0, column=1, sticky="ns")
            hsb.grid(row=1, column=0, sticky="ew")
            bar = ttk.Frame(right)
            bar.pack(side="bottom", fill="x", pady=4)
            for n, (label, fn) in enumerate(buttons):  # wrap into rows of 3 so no button is clipped
                ttk.Button(bar, text=label, command=lambda fn=fn: guard(fn)(self.selected())).grid(
                    row=n // 3, column=n % 3, padx=3, pady=2, sticky="w")
            self.text = tk.Text(right, wrap="word", state="disabled", width=45, font=("TkDefaultFont", 10))
            tsb = ttk.Scrollbar(right, command=self.text.yview)
            self.text.configure(yscrollcommand=tsb.set)
            self.text.pack(side="left", fill="both", expand=True)
            tsb.pack(side="right", fill="y")
            self.tree.bind("<<TreeviewSelect>>", lambda e: self.show())

        def selected(self):
            return [self.rows[i] for i in self.tree.selection() if i in self.rows]

        def show(self):
            sel = self.selected()
            self.text.configure(state="normal")
            self.text.delete("1.0", "end")
            if sel:
                self.text.insert("1.0", detail_text(sel[0]))
            self.text.configure(state="disabled")

        def sort_by(self, fld):
            rev = bool(self.sort and self.sort[0] == fld and not self.sort[1])
            self.sort = (fld, rev) if not (self.sort and self.sort == (fld, True)) else None  # 1st click asc, 2nd desc, 3rd off
            refresh_all()

        def fill(self, records, total=None):
            keep = {r["Key"] for r in self.selected()}

            def num(r, f):
                try:
                    return float((r["Salary Max"] or r["Salary Min"] or 0) if f == "Salary" else r[f] or 0)
                except ValueError:
                    return 0.0
            if self.sort:
                f, rev = self.sort
                if f in ("Score", "Salary"):
                    records = sorted(records, key=lambda r: num(r, f), reverse=rev)
                else:
                    records = sorted(records, key=lambda r: str(r[f]).lower(), reverse=rev)
            elif self.tab == PENDING:
                records = sorted(records, key=lambda r: -int(float(r["Score"] or 0)))
            sk = cur["skin"]
            self.tree.tag_configure("high", background=sk["high"])
            self.tree.tag_configure("low", background=sk["low_bg"], foreground=sk["low_fg"])
            min_score = int(cfg("search", "min_score", 70))
            self.tree.delete(*self.tree.get_children())
            self.rows = {}
            for i, r in enumerate(records):
                iid = str(i)
                self.rows[iid] = r
                tag = ()
                if r["Score"]:
                    sc = int(float(r["Score"]))
                    tag = ("high",) if sc >= 85 else (("low",) if sc < min_score else ())
                self.tree.insert("", "end", iid=iid, values=[r[c] for c, _, _ in self.cols], tags=tag)
                if r["Key"] in keep:
                    self.tree.selection_add(iid)
            if not self.tree.selection() and self.rows:
                self.tree.selection_set("0")
                self.tree.focus("0")
            self.show()
            shown = f"{len(records)} of {total}" if total is not None and total != len(records) else str(len(records))
            nb.tab(self.frame, text=f"{self.title} ({shown})")

    pane_by_tab = {}

    # ---- filters: job type checkboxes + city drop-down
    ft_var, pt_var, ct_var, rm_var = tk.BooleanVar(), tk.BooleanVar(), tk.BooleanVar(), tk.BooleanVar()
    loc_var = tk.StringVar(value=ALL_LOCATIONS)
    sal_var = tk.StringVar(value=ANY_SALARY)
    city_labels = {ALL_LOCATIONS: None}

    def passes_filters(r):
        wanted = {n for n, v in (("Full time", ft_var), ("Part time", pt_var), ("Contract", ct_var)) if v.get()}
        if wanted and not (wanted & set(filter(None, r["Job Type"].split("/")))):
            return False
        if rm_var.get() and not (r["Remote"] == "Yes" or is_remote(r["Location"], r["Title"])):
            return False
        sal = sal_var.get()
        if sal != ANY_SALARY:
            top = float(r["Salary Max"] or r["Salary Min"] or 0) if re.match(r"^[\d.]+$", str(r["Salary Max"] or r["Salary Min"] or "0")) else 0
            if top <= 0:
                return False
            m = re.match(r"\$(\d+),000\+", sal)
            if m and top < int(m.group(1)) * 1000:  # a posted range qualifies when its top end reaches the minimum
                return False
        city = city_labels.get(loc_var.get())
        return city is None or city in cities_of(r["Location"])

    def update_cities(rows):
        counts = {}
        for r in rows:
            for c in set(cities_of(r["Location"])):
                counts[c] = counts.get(c, 0) + 1
        labels = {ALL_LOCATIONS: None}
        for c in sorted(counts, key=lambda x: (x.startswith("("), x.lower())):
            labels[f"{c} ({counts[c]})"] = c
        city_labels.clear()
        city_labels.update(labels)
        loc_box["values"] = list(labels)
        if loc_var.get() not in labels:  # keep the chosen city even if the count in its label changed
            chosen = next((k for k, v in labels.items() if v and loc_var.get().startswith(v + " (")), ALL_LOCATIONS)
            loc_var.set(chosen)

    def refilter(*_):
        refresh_all()
        notes = []
        try:
            recs = [r for t in (TO_SCORE, PENDING, APPROVED) for r in read_sheets()[t].to_dict("records")]
            if any(v.get() for v in (ft_var, pt_var, ct_var)):
                n = sum(1 for r in recs if not r["Job Type"])
                if n:
                    notes.append(f"{n} don't state a job type")
            if sal_var.get() != ANY_SALARY:
                n = sum(1 for r in recs if not (r["Salary Max"] or r["Salary Min"]))
                if n:
                    notes.append(f"{n} don't post a salary")
        except Exception:
            pass
        if notes:
            status.set("Filters on: " + " and ".join(notes) + ", so those are hidden.")

    def clear_filters():
        for v in (ft_var, pt_var, ct_var, rm_var):
            v.set(False)
        loc_var.set(ALL_LOCATIONS)
        sal_var.set(ANY_SALARY)
        refilter()

    # ---- the free-Gemini copy/paste window
    def claude_dialog(title, intro, prompt, on_reply, kind="Prompt", steps=None):
        win = tk.Toplevel(root)
        win.title(title)
        win.geometry("800x580")
        state = {"prompt": prompt, "kind": kind}
        msg = tk.StringVar()
        ttk.Label(win, text=intro, wraplength=760, justify="left").pack(anchor="w", padx=10, pady=8)
        row = ttk.Frame(win)
        row.pack(fill="x", padx=10)

        def copy_prompt(announce=True, with_steps=False, steps_list=None):
            root.clipboard_clear()
            root.clipboard_append(state["prompt"])
            root.update()
            msg.set("Prompt copied. Paste it into gemini.google.com (Ctrl+V / Cmd+V) and send.")
            if announce:
                toast(win, f"\u2714 {state['kind']} copied. Ready to paste!",
                      "It's on your clipboard. Paste it into gemini.google.com with Ctrl+V (Cmd+V on a Mac) and send it.",
                      (steps_list or steps) if with_steps else None, key=f"copied:{state['kind']}")
        ttk.Button(row, text="Copy prompt again", command=copy_prompt).pack(side="left")
        ttk.Button(row, text="Open gemini.google.com", command=lambda: webbrowser.open(CLAUDE_URL)).pack(side="left", padx=6)
        ttk.Label(win, text="Paste Gemini's complete reply here, then click Apply reply:").pack(anchor="w", padx=10, pady=(10, 2))
        txt = tk.Text(win, wrap="word", height=14)
        txt.pack(fill="both", expand=True, padx=10)
        ttk.Label(win, textvariable=msg, wraplength=760).pack(anchor="w", padx=10, pady=4)

        def apply_reply():
            reply = txt.get("1.0", "end").strip()
            if not reply:
                msg.set("Paste Gemini's reply first.")
                return
            try:
                out = on_reply(reply)
            except TrackerBusy as e:
                messagebox.showwarning("Tracker busy", str(e), parent=win)
                return
            except Exception as e:
                msg.set(f"Problem: {e}")
                return
            if out.get("next_prompt"):
                state["prompt"] = out["next_prompt"]
                state["kind"] = "Shorter-version prompt"
                txt.delete("1.0", "end")
                copy_prompt(True, True, RETRY_STEPS)
                msg.set(out["message"])
                return
            win.destroy()
            status.set(out["message"])
            refresh_all()
            if out.get("after"):
                out["after"]()
        ttk.Button(win, text="Apply reply", command=apply_reply).pack(pady=8)
        copy_prompt(False)  # copy now, before the browser opens
        webbrowser.open(CLAUDE_URL)
        win.after(900, lambda: copy_prompt(True, True) if win.winfo_exists() else None)  # popup after the browser has opened

    # ---- actions
    def do_score(rows):
        pool = rows if len(rows) > 1 else list(pane_by_tab[TO_SCORE].rows.values())  # respects the filters  # select several to choose; otherwise the next batch
        batch = pool[:int(cfg("search", "score_limit", 50))]
        if not batch:
            messagebox.showinfo("Nothing to score", "No postings are waiting on the To score tab.")
            return
        prompt = build_score_prompt(master_text(), batch)

        def on_reply(reply):
            counts, missing = apply_scores(batch, reply)
            note = f" {missing} not in the reply; they stay on To score." if missing else ""
            return {"message": f"Scored {len(batch) - missing}: {counts['pending']} to Awaiting approval, {counts['notfit']} to Not a fit.{note}",
                    "after": lambda: show_scores(counts["detail"])}
        claude_dialog("Score postings with Gemini (free)",
                      f"Scoring {len(batch)} posting(s) against your resume. The prompt is on your clipboard and gemini.google.com is opening: "
                      "paste the prompt into a new chat on your free account, send it, then copy Gemini's whole reply and paste it below.",
                      prompt, on_reply, kind="Score prompt", steps=SCORE_STEPS)

    def do_skip_unscored(rows):
        if rows and messagebox.askyesno("Skip", f"Move {len(rows)} posting(s) to Not a Fit without scoring?"):
            with tracker() as s:
                for r in rows:
                    move(s, r["Key"], TO_SCORE, NOTFIT, Status="Skipped before scoring")
            refresh_all()

    def show_scores(detail):
        win = tk.Toplevel(root)
        win.title("Scores")
        win.geometry("700x360")
        ttk.Label(win, text="Scores from Gemini (highest first):").pack(anchor="w", padx=10, pady=(10, 4))
        tv = ttk.Treeview(win, columns=("s", "t", "c", "d"), show="headings", height=10)
        for col, head, w in (("s", "Score", 55), ("t", "Title", 260), ("c", "Company", 130), ("d", "Moved to", 200)):
            tv.heading(col, text=head)
            tv.column(col, width=w, anchor="w")
        for score, title, company, dest in sorted(detail, key=lambda x: -x[0]):
            tv.insert("", "end", values=(score, title, company, dest))
        tv.pack(fill="both", expand=True, padx=10)
        if show_tips.get():
            ttk.Label(win, text="Next: review the jobs on 'Awaiting approval', then click Approve for the ones you want to apply to.",
                      wraplength=660).pack(anchor="w", padx=10, pady=(6, 0))
        bar = ttk.Frame(win)
        bar.pack(pady=8)

        def review():
            win.destroy()
            nb.select(pane_by_tab[PENDING].frame)
        ttk.Button(bar, text="Review & approve", command=review).pack(side="left", padx=4)
        ttk.Button(bar, text="Close", command=win.destroy).pack(side="left", padx=4)

    def approve_selected():
        pane = panes[nb.index(nb.select())]
        if pane.tab == TO_SCORE:
            messagebox.showinfo("Score first", "These postings haven't been scored yet. Click 'Score with Gemini (free)' first; "
                                "jobs that pass land on 'Awaiting approval'.")
        elif pane.tab != PENDING:
            nb.select(pane_by_tab[PENDING].frame)
            status.set("Pick the jobs you want on the 'Awaiting approval' tab, then click Approve.")
        elif not pane.selected():
            messagebox.showinfo("Approve", "Select one or more jobs first.")
        else:
            do_approve(pane.selected())

    def do_approve(rows):
        if not rows:
            return
        with tracker() as s:
            for r in rows:
                move(s, r["Key"], PENDING, APPROVED, Status="Queued")
        refresh_all()
        nb.select(pane_by_tab[APPROVED].frame)
        status.set(f"Approved {len(rows)}. Select a job and click 'Tailor with Gemini (free)'.")
        toast(root, f"\u2714 Approved {len(rows)} job(s)", "They're now on the Approved tab.", APPROVE_STEPS, key="approved")

    def do_skip(rows):
        if rows and messagebox.askyesno("Skip", f"Move {len(rows)} job(s) to Not a Fit?"):
            with tracker() as s:
                for r in rows:
                    move(s, r["Key"], PENDING, NOTFIT, Status="Skipped by me")
            refresh_all()

    def do_open_posting(rows):
        if rows:
            webbrowser.open(rows[0]["URL"])

    def do_tailor(rows):
        if not rows:
            return
        job = rows[0]
        if job["Status"] == "Needs Input":
            messagebox.showinfo("Answer first", "Gemini asked you questions. Click 'Answer questions' first.")
            return
        attempt = {"n": 0}

        def on_reply(reply):
            kind, info = tailor_step(job, reply, attempt["n"])
            if kind == "questions":
                row = next((r for r in read_sheets()[APPROVED].to_dict("records") if r["Key"] == job["Key"]), job)
                return {"message": "Gemini has questions for you. Answer them to continue tailoring.",
                        "after": lambda: questions_dialog(row)}
            if kind == "overflow":
                attempt["n"] += 1
                return {"next_prompt": tailor_prompt_for(job, attempt["n"]),
                        "message": f"That version ran {info} pages. A shorter-version prompt is on your clipboard: paste it into the SAME Gemini chat, send, and paste the new reply here."}
            return {"message": f"Resume ready: {Path(info).name}. Next: 'Auto-fill form in browser' or 'Open apply page + resume folder'.",
                    "after": lambda: toast(root, "\u2714 Tailored resume ready", f"Saved as {Path(info).name}", TAILOR_DONE_STEPS, key="tailor_done")}
        claude_dialog(f"Tailor resume: {job['Title']} @ {job['Company']}",
                      "The prompt (your resume text, the job, and the rules) is on your clipboard and gemini.google.com is opening. Paste it into a "
                      "new chat on your free account and send it. Copy Gemini's whole reply and paste it below. Your base resume is never changed.",
                      tailor_prompt_for(job, 0), on_reply, kind="Tailoring prompt", steps=TAILOR_STEPS)

    def do_auto_apply(rows):
        if not rows:
            return
        r = rows[0]
        if r["Resume Path"] and Path(r["Resume Path"]).exists():
            open_path(Path(r["Resume Path"]).parent)
        else:
            webbrowser.open(r["URL"])
        with open(BASE / "apply.log", "a", encoding="utf-8") as lf:
            subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "apply", r["Key"]],
                             cwd=str(BASE), stdout=lf, stderr=subprocess.STDOUT)
        status.set("Auto Apply: folder opened and browser helper launching. Review before submitting.")

    def do_autofill(rows):
        if not rows:
            return
        r = rows[0]
        if not (r["Resume Path"] and Path(r["Resume Path"]).exists()):
            messagebox.showinfo("Not ready", "The tailored resume isn't ready yet (status must be 'Ready to submit').")
            return
        with open(BASE / "apply.log", "a", encoding="utf-8") as lf:
            subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "apply", r["Key"]],
                             cwd=str(BASE), stdout=lf, stderr=subprocess.STDOUT)
        status.set("Browser opening. Review the filled form and click Submit yourself; a confirmation page logs it automatically.")

    def do_open_apply(rows):
        if not rows:
            return
        r = rows[0]
        webbrowser.open(r["URL"])
        if r["Resume Path"] and Path(r["Resume Path"]).exists():
            open_path(Path(r["Resume Path"]).parent)
        status.set("Apply page opened. Upload the tailored resume from the folder, then click 'I submitted this'.")

    def do_copy_cover(rows):
        if rows and rows[0]["Cover Note"]:
            root.clipboard_clear()
            root.clipboard_append(rows[0]["Cover Note"])
            status.set("Cover note copied to clipboard.")

    def do_submitted(rows):
        if not rows:
            return
        with tracker() as s:
            for r in rows:
                move(s, r["Key"], APPROVED, SUBMITTED, Status="Submitted", **{"Submitted At": now()})
        refresh_all()
        status.set(f"Logged {len(rows)} submission(s) with date and time.")

    def do_notfit(rows):
        if rows:
            with tracker() as s:
                for r in rows:
                    move(s, r["Key"], APPROVED, NOTFIT, Status="Not a fit (after review)")
            refresh_all()

    def questions_dialog(job):
        """Gemini's questions, numbered and easy to read, with a numbered answer box. Saving continues the tailoring."""
        qs = re.findall(r"^\s*\d+\.\s*(.+)$", job["Questions"], re.M) or [q.strip() for q in job["Questions"].splitlines() if q.strip()]
        win = tk.Toplevel(root)
        win.title(f"Gemini's questions: {job['Title']} @ {job['Company']}")
        win.geometry("760x680")
        win.transient(root)
        n = len(qs)
        ttk.Label(win, text=f"Gemini has {n} question{'s' if n != 1 else ''} before it tailors your resume",
                  font=("TkDefaultFont", 13, "bold")).pack(anchor="w", padx=14, pady=(14, 2))
        ttk.Label(win, text="Answer each one by its number below. Short answers are fine; write 'no' if it doesn't apply to you. "
                  "Only true answers: Gemini will use them in your resume.", wraplength=720, justify="left").pack(anchor="w", padx=14)
        qbox = tk.Text(win, wrap="word", height=min(16, 4 * n + 2), font=("TkDefaultFont", 11), bg=cur["skin"]["field"], fg=cur["skin"]["field_fg"], relief="flat", padx=10, pady=8)
        qbox.tag_configure("num", font=("TkDefaultFont", 11, "bold"), foreground=cur["skin"]["hilite"])
        for i, q in enumerate(qs, 1):
            qbox.insert("end", f"Question {i}\n", "num")
            qbox.insert("end", q + "\n\n")
        qbox.configure(state="disabled")
        qbox.pack(fill="x", padx=14, pady=10)
        ttk.Label(win, text="Your answers (keep the numbers):", font=("TkDefaultFont", 10, "bold")).pack(anchor="w", padx=14)
        abox = tk.Text(win, wrap="word", height=10, font=("TkDefaultFont", 11), padx=8, pady=6)
        abox.insert("1.0", "\n\n".join(f"{i}. " for i in range(1, n + 1)))
        abox.pack(fill="both", expand=True, padx=14, pady=(2, 8))

        def save():
            raw = abox.get("1.0", "end").strip()
            ans = parse_numbered_answers(raw, n)
            text = "\n".join(f"Q{i}: {qs[i - 1]}\nA{i}: {ans.get(i, '(no answer)')}" for i in range(1, n + 1)) if ans else raw
            update_job(APPROVED, job["Key"], Answers=text or "(no additional info)", Status="Queued")
            win.destroy()
            refresh_all()
            row = next((r for r in read_sheets()[APPROVED].to_dict("records") if r["Key"] == job["Key"]), None)
            if row:
                do_tailor([row])  # straight on to the next prompt, now including your answers
        ttk.Button(win, text="Save answers & continue tailoring", command=guard(save)).pack(pady=(0, 12))
        place(win, root, 760)

    def do_answer(rows):
        if not rows or rows[0]["Status"] != "Needs Input":
            messagebox.showinfo("Answer questions", "Select a job whose status is 'Needs Input'.")
            return
        questions_dialog(rows[0])

    def do_open_resume(rows):
        if rows and rows[0]["Resume Path"] and Path(rows[0]["Resume Path"]).exists():
            open_path(rows[0]["Resume Path"])

    def make_remove(tab):
        def do(rows):
            if not rows:
                return
            if not messagebox.askyesno("Remove", f"Remove {len(rows)} posting(s) whose link says the job is no longer available?\n"
                                       "They move to the 'Taken down' tab and won't come back in future searches."):
                return
            remove_rows(tab, rows, "Removed: posting no longer available (manual)")
            refresh_all()
            status.set(f"Removed {len(rows)} taken-down posting(s).")
        return do

    def do_restore(rows):
        if rows:
            restore_rows(rows)
            refresh_all()
            status.set(f"Restored {len(rows)} posting(s).")

    def remove_dupes():
        run_bg(dedupe_tracker, "Duplicate check finished.")

    checking = {"on": False}

    def check_links():
        if checking["on"]:
            messagebox.showinfo("Checking", "A link check is already running.")
            return
        checking["on"] = True
        finish = busy_popup("Checking for taken-down jobs", "Checking for taken-down jobs...")

        def done(text):
            checking["on"] = False
            finish(text)
        run_bg(lambda: purge_stale(force=True), "Link check finished.", done)

    searching = {"on": False}

    def search_now():
        if searching["on"]:
            messagebox.showinfo("Searching", "A search is already running.")
            return
        searching["on"] = True
        finish = busy_popup("Searching for new jobs", "Searching for new jobs...")
        result = {}

        def job():
            sync_decisions()
            result["n"] = search_and_stage()
            n = result["n"]
            dupes = dedupe_tracker()
            extra = f" {dupes}" if dupes.startswith("Removed") else ""
            return (f"Search finished: {n} new posting(s) staged on the 'To score' tab.{extra}" if n
                    else f"Search finished: no new postings found.{extra}")

        def done(text):
            searching["on"] = False
            n = result.get("n")
            finish(text, SEARCH_STEPS if n else None, "search_done")
            if n:
                nb.select(pane_by_tab[TO_SCORE].frame)
        run_bg(job, "Search finished.", done)

    # ---- skins
    def walk(w):
        yield w
        for c in w.winfo_children():
            yield from walk(c)

    def apply_skin(name):
        sk = SKINS.get(name) or SKINS[DEFAULT_SKIN]
        cur["skin"] = sk
        st = ttk.Style(root)
        st.theme_use("clam")
        for fname in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            tkfont.nametofont(fname).configure(family=sk["family"] or orig_family)
        root.configure(bg=sk["bg"])
        light, dark = sk.get("light", sk["border"]), sk.get("dark", sk["border"])
        st.configure(".", background=sk["bg"], foreground=sk["fg"], fieldbackground=sk["field"], bordercolor=sk["border"],
                     lightcolor=light, darkcolor=dark, troughcolor=sk["field"], selectbackground=sk["accent"],
                     selectforeground=sk["accent_fg"], insertcolor=sk["fg"], focuscolor=sk["accent"])
        st.configure("TButton", background=sk["button"], foreground=sk["fg"], padding=(8, 3))
        st.map("TButton", background=[("pressed", sk["accent"]), ("active", sk["accent"])],
               foreground=[("pressed", sk["accent_fg"]), ("active", sk["accent_fg"])])
        st.configure("TNotebook", background=sk["bg"], bordercolor=sk["border"])
        st.configure("TNotebook.Tab", background=sk["button"], foreground=sk["fg"], padding=(9, 3))
        st.map("TNotebook.Tab", background=[("selected", sk["accent"])], foreground=[("selected", sk["accent_fg"])])
        st.configure("Treeview", background=sk["field"], fieldbackground=sk["field"], foreground=sk["field_fg"], rowheight=22)
        st.map("Treeview", background=[("selected", sk["accent"])], foreground=[("selected", sk["accent_fg"])])
        st.configure("Treeview.Heading", background=sk["button"], foreground=sk["fg"], relief="raised")
        st.map("Treeview.Heading", background=[("active", sk["accent"])], foreground=[("active", sk["accent_fg"])])
        st.configure("TCombobox", fieldbackground=sk["field"], background=sk["button"], foreground=sk["field_fg"],
                     arrowcolor=sk["fg"], selectbackground=sk["field"], selectforeground=sk["field_fg"])
        st.map("TCombobox", fieldbackground=[("readonly", sk["field"])], foreground=[("readonly", sk["field_fg"])],
               selectbackground=[("readonly", sk["field"])], selectforeground=[("readonly", sk["field_fg"])])
        st.configure("TCheckbutton", background=sk["bg"], foreground=sk["fg"], indicatorcolor=sk["field"])
        st.map("TCheckbutton", background=[("active", sk["bg"])], indicatorcolor=[("selected", sk["accent"]), ("!selected", sk["field"])])
        st.configure("TScrollbar", background=sk["button"], troughcolor=sk["field"], arrowcolor=sk["fg"], bordercolor=sk["border"])
        st.map("TScrollbar", background=[("active", sk["accent"])])
        st.configure("Horizontal.TProgressbar", background=sk["accent"], troughcolor=sk["field"], bordercolor=sk["border"])
        st.configure("TSeparator", background=sk["border"])
        for pat, val in (("*Text.background", sk["field"]), ("*Text.foreground", sk["field_fg"]), ("*Text.insertBackground", sk["fg"]),
                         ("*Text.selectBackground", sk["accent"]), ("*Text.selectForeground", sk["accent_fg"]),
                         ("*Toplevel.background", sk["bg"]), ("*Canvas.background", sk["bg"]),
                         ("*TCombobox*Listbox.background", sk["field"]), ("*TCombobox*Listbox.foreground", sk["field_fg"]),
                         ("*TCombobox*Listbox.selectBackground", sk["accent"]), ("*TCombobox*Listbox.selectForeground", sk["accent_fg"])):
            root.option_add(pat, val)
        for w in walk(root):  # recolour what is already on screen
            cls = w.winfo_class()
            try:
                if cls == "Text":
                    w.configure(bg=sk["field"], fg=sk["field_fg"], insertbackground=sk["fg"],
                                selectbackground=sk["accent"], selectforeground=sk["accent_fg"])
                elif cls in ("Toplevel", "Canvas"):
                    w.configure(bg=sk["bg"])
                elif cls == "TCombobox":
                    pd = w.tk.eval(f"ttk::combobox::PopdownWindow {w}")
                    w.tk.eval(f"{pd}.f.l configure -background {sk['field']} -foreground {sk['field_fg']} "
                              f"-selectbackground {sk['accent']} -selectforeground {sk['accent_fg']}")
            except tk.TclError:
                pass
        if panes:
            refresh_all()

    def animate():
        """Sarah Gonner scans and the visualizer bounces while Skynut is busy; both idle quietly otherwise."""
        sk, working = cur["skin"], busy["n"] > 0
        draw_robot(mascot, sk, 44, scan=random.choice((-2, 0, 2)) if working else 0)
        viz.delete("all")
        for i in range(12):
            h = random.randint(4, 28) if working else 2 + (i % 3)
            x = 4 + i * 8
            viz.create_rectangle(x, 30 - h, x + 5, 30, fill=sk["fg"] if h < 22 else sk["hilite"], outline="")
        root.after(140, animate)

    # ---- layout
    apply_skin(prefs.get("skin"))
    top = ttk.Frame(root)
    top.pack(fill="x", padx=8, pady=(8, 0))
    mascot = tk.Canvas(top, width=44, height=44, highlightthickness=0)
    mascot.pack(side="left")
    brand = ttk.Frame(top)
    brand.pack(side="left", padx=(6, 8))
    ttk.Label(brand, text="SKYNUT", font=("TkDefaultFont", 13, "bold")).pack(anchor="w")
    ttk.Label(brand, text="with Sarah Gonner", font=("TkDefaultFont", 8)).pack(anchor="w")
    viz = tk.Canvas(top, width=104, height=32, highlightthickness=0)
    viz.pack(side="left", padx=(0, 12))
    ttk.Button(top, text="Search for new jobs now", command=guard(search_now)).pack(side="left")
    ttk.Button(top, text="Refresh", command=guard(refresh_all)).pack(side="left", padx=6)
    ttk.Button(top, text="Check for taken-down jobs", command=guard(check_links)).pack(side="left")
    ttk.Button(top, text="Remove duplicates", command=guard(remove_dupes)).pack(side="left", padx=(6, 0))
    ttk.Checkbutton(top, text="Show step popups", variable=show_tips, command=save_tip_pref).pack(side="left", padx=12)
    ttk.Button(top, text="\u2714 Approve selected", command=guard(approve_selected)).pack(side="right")
    skin_var = tk.StringVar(value=next((k for k, v in SKINS.items() if v is cur["skin"]), DEFAULT_SKIN))

    def pick_skin(*_):
        prefs["skin"] = skin_var.get()
        save_prefs(prefs)
        apply_skin(skin_var.get())
    filt = ttk.Frame(root)
    filt.pack(fill="x", padx=8, pady=(6, 0))
    skin_box = ttk.Combobox(filt, textvariable=skin_var, state="readonly", width=16, values=list(SKINS))
    skin_box.pack(side="right")
    skin_box.bind("<<ComboboxSelected>>", pick_skin)
    ttk.Label(filt, text="Skin:").pack(side="right", padx=(10, 4))
    ttk.Label(filt, text="Job type:").pack(side="left")
    for label, var in (("Full time", ft_var), ("Part time", pt_var), ("Contract", ct_var)):
        ttk.Checkbutton(filt, text=label, variable=var, command=refilter).pack(side="left", padx=3)
    ttk.Separator(filt, orient="vertical").pack(side="left", fill="y", padx=8)
    ttk.Checkbutton(filt, text="Remote", variable=rm_var, command=refilter).pack(side="left", padx=3)
    ttk.Separator(filt, orient="vertical").pack(side="left", fill="y", padx=8)
    ttk.Label(filt, text="Location:").pack(side="left")
    loc_box = ttk.Combobox(filt, textvariable=loc_var, state="readonly", width=26, values=[ALL_LOCATIONS])
    loc_box.pack(side="left", padx=3)
    loc_box.bind("<<ComboboxSelected>>", refilter)
    ttk.Separator(filt, orient="vertical").pack(side="left", fill="y", padx=8)
    ttk.Label(filt, text="Salary:").pack(side="left")
    sal_box = ttk.Combobox(filt, textvariable=sal_var, state="readonly", width=14,
                           values=[ANY_SALARY, "Salary posted"] + [f"${n},000+" for n in SALARY_STEPS])
    sal_box.pack(side="left", padx=3)
    sal_box.bind("<<ComboboxSelected>>", refilter)
    ttk.Button(filt, text="Clear filters", command=clear_filters).pack(side="left", padx=6)
    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=8, pady=8)
    base_cols = [("Score", "Score", 50), ("Source", "Source", 110), ("Title", "Title", 230), ("Company", "Company", 110), ("Location", "Location", 100), ("Job Type", "Type", 75),
                 ("Salary", "Salary", 200)]
    defs = [
        (TO_SCORE, "To score", [("Source", "Source", 110), ("Title", "Title", 230), ("Company", "Company", 110), ("Location", "Location", 100), ("Job Type", "Type", 75), ("Salary", "Salary", 200)],
         [("Open posting", do_open_posting), ("Remove (taken down)", make_remove(TO_SCORE)),
          ("Skip", do_skip_unscored), ("Score with Gemini (free)", do_score)]),
        (PENDING, "Awaiting approval", base_cols,
         [("Open posting", do_open_posting), ("Remove (taken down)", make_remove(PENDING)),
          ("Skip", do_skip), ("\u2714 Approve", do_approve)]),
        (APPROVED, "Approved", base_cols[:4] + [("Salary", "Salary", 200), ("Status", "Status", 110)],
         [("Tailor with Gemini (free)", do_tailor), ("Answer questions", do_answer),
          ("Auto-fill form in browser", do_autofill), ("Open apply page + folder", do_open_apply),
          ("Copy cover note", do_copy_cover), ("I submitted this", do_submitted),
          ("Not a fit", do_notfit), ("Remove (taken down)", make_remove(APPROVED))]),
        (SUBMITTED, "Submitted", [("Submitted At", "Submitted", 140), ("Company", "Company", 110),
                                  ("Job ID", "Job ID", 80), ("Title", "Title", 160), ("Score", "Score", 50)],
         [("Open resume used", do_open_resume), ("Open posting", do_open_posting)]),
        (NOTFIT, "Not a fit", base_cols[:4] + [("Status", "Reason", 140)], [("Open posting", do_open_posting)]),
        (REMOVED, "Taken down", base_cols[:4] + [("Status", "Reason", 140)],
         [("Open posting", do_open_posting), ("Restore (still open)", do_restore)]),
    ]
    for tab, title, cols, buttons in defs:
        p = Pane(nb, tab, title, cols, buttons)
        panes.append(p)
        pane_by_tab[tab] = p
    ttk.Label(root, textvariable=status, relief="sunken", anchor="w").pack(fill="x", side="bottom")

    def poll():
        try:
            while True:
                text, cb = msgs.get_nowait()
                status.set(text)
                refresh_all()
                if cb:
                    cb(text)
        except queue.Empty:
            pass
        root.after(700, poll)

    def auto_refresh():
        refresh_all()
        root.after(30000, auto_refresh)

    def on_close():
        flag.unlink(missing_ok=True)
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)
    refresh_all()
    for p in panes:  # open on the first tab that has work waiting
        if p.rows and p.tab in (TO_SCORE, PENDING, APPROVED):
            nb.select(p.frame)
            break
    poll()
    animate()
    root.after(30000, auto_refresh)
    root.mainloop()


# ----------------------------------------------------------------- browser helper (Greenhouse / Lever)
# Fills the standard fields, uploads the tailored resume, then STOPS. It never clicks Submit:
# you review the form, answer the custom questions, and submit yourself.
CONFIRM_URL = re.compile(r"/(thanks|confirmation|thank[-_]?you|submitted)(/|\?|$)", re.I)
CONFIRM_TEXT = re.compile(r"thank you for (applying|your application)|application (has been )?(submitted|received)|we(?:'|\u2019)ve received your application", re.I)
FORM_PROBE = 'input#first_name, input[name="first_name"], input[name="name"], input#email, input[name="email"], input[type=email]'


def profile():
    """Contact details: [profile] in config.toml, falling back to what is written on the resume."""
    p = dict(CFG.get("profile", {}))
    if not all(p.get(k) for k in ("full_name", "email", "phone")):
        txt = master_text()
        lines = txt.splitlines()
        em = re.search(r"[\w.+-]+@[\w-]+\.[\w.]+", txt)
        ph = re.search(r"\(?\d{3}\)?[.\-\s]\d{3}[.\-\s]\d{4}", txt)
        li = re.search(r"linkedin\.com/in/[\w-]+", txt)
        lo = re.search(r"([A-Z][A-Za-z .]+,\s*[A-Z]{2})\s*\d{5}", txt)
        fb = {"full_name": lines[0].strip().title() if lines else "", "email": em.group(0) if em else "",
              "phone": ph.group(0) if ph else "", "linkedin": ("https://www." + li.group(0)) if li else "",
              "location": lo.group(1).strip() if lo else ""}
        for k, v in fb.items():
            if not p.get(k):
                p[k] = v
    p.setdefault("current_company", "")
    parts = p["full_name"].split()
    p["first_name"] = parts[0] if parts else ""
    p["last_name"] = " ".join(parts[1:])
    return p


def apply_url(job):
    u = job["URL"]
    if "lever.co" in u and not re.search(r"/apply/?$", u):
        u = u.split("?")[0].rstrip("/") + "/apply"
    return u


def _form_scope(page):
    """The page itself, or an embedded Greenhouse iframe that holds the form."""
    try:
        if page.locator(FORM_PROBE).count():
            return page
        for fr in page.frames:
            if fr != page.main_frame and fr.locator(FORM_PROBE).count():
                return fr
    except Exception:
        pass
    return None


def _try_fill(scope, value, css, labels):
    if not value:
        return False
    cands = [scope.locator(c).first for c in css] + [scope.get_by_label(re.compile(l, re.I)).first for l in labels]
    for loc in cands:
        try:
            if loc.count() and loc.is_visible():
                loc.click(timeout=2000)
                loc.fill(value, timeout=3000)
                loc.dispatch_event("input")
                loc.dispatch_event("change")
                return True
        except Exception:
            continue
    return False


def _upload_resume(scope, path):
    inputs = scope.locator("input[type=file]")
    n = inputs.count()
    for i in range(n):
        el = inputs.nth(i)
        meta = " ".join(filter(None, [el.get_attribute("id"), el.get_attribute("name"),
                                      el.get_attribute("aria-label"), el.get_attribute("data-field")])).lower()
        if re.search(r"resume|cv", meta) and "cover" not in meta:
            el.set_input_files(str(path))
            return True
    if n:
        inputs.first.set_input_files(str(path))
        return True
    return False


MISSING_JS = r"""() => {
  const out = [];
  document.querySelectorAll('input,textarea,select').forEach(el => {
    const req = el.required || el.getAttribute('aria-required') === 'true';
    if (!req || el.type === 'hidden' || el.type === 'file' || !el.offsetParent) return;
    const group = (el.type === 'checkbox' || el.type === 'radio') && el.name
      ? document.querySelector('[name="' + el.name + '"]:checked') : null;
    const empty = (el.type === 'checkbox' || el.type === 'radio') ? !group && !el.checked : !el.value;
    if (!empty) return;
    let l = '';
    if (el.id) { const lab = document.querySelector('label[for="' + el.id + '"]'); if (lab) l = lab.innerText; }
    if (!l && el.closest('label')) l = el.closest('label').innerText;
    if (!l) l = el.getAttribute('aria-label') || el.name || el.id || 'required field';
    out.push(l.replace(/\s+/g, ' ').trim().slice(0, 70));
  });
  return [...new Set(out)];
}"""

BANNER_JS = r"""(t) => {
  const old = document.getElementById('jh-banner'); if (old) old.remove();
  const d = document.createElement('div'); d.id = 'jh-banner';
  d.style.cssText = 'position:fixed;right:12px;bottom:12px;z-index:2147483647;max-width:340px;background:#fffbe6;' +
    'border:2px solid #d4a72c;border-radius:8px;padding:10px 12px;font:13px/1.4 Arial,sans-serif;color:#222;box-shadow:0 2px 10px rgba(0,0,0,.3)';
  const pre = document.createElement('div'); pre.style.whiteSpace = 'pre-wrap'; pre.textContent = t; d.appendChild(pre);
  const x = document.createElement('button'); x.textContent = 'Hide'; x.style.cssText = 'margin-top:6px';
  x.onclick = () => d.remove(); d.appendChild(x); document.body.appendChild(d);
}"""


def fill_form(page, job, prof, resume_path):
    """Fill what we know. Returns (filled_list, needs_you_list). Never submits."""
    scope = _form_scope(page)
    if scope is None:
        return [], ["Could not find an application form on this page"]
    filled = []

    def mark(ok, name):
        if ok:
            filled.append(name)
    mark(_try_fill(scope, prof["first_name"], ['#first_name', 'input[name="first_name"]'], [r"^\s*first name"]), "first name")
    mark(_try_fill(scope, prof["last_name"], ['#last_name', 'input[name="last_name"]'], [r"^\s*last name"]), "last name")
    mark(_try_fill(scope, prof["full_name"], ['input[name="name"]'], [r"^\s*full name"]), "full name")
    mark(_try_fill(scope, prof["email"], ['#email', 'input[name="email"]', 'input[type=email]'], [r"^\s*email"]), "email")
    mark(_try_fill(scope, prof["phone"], ['#phone', 'input[name="phone"]', 'input[type=tel]'], [r"^\s*phone"]), "phone")
    mark(_try_fill(scope, prof["linkedin"], ['input[name="urls[LinkedIn]"]'], [r"linkedin"]), "LinkedIn")
    mark(_try_fill(scope, prof["current_company"], ['input[name="org"]'], [r"current company|current employer"]), "current company")
    mark(_try_fill(scope, prof["location"], ['input[name="location"]'], [r"^\s*current location"]), "location")
    mark(_try_fill(scope, job.get("Cover Note", ""), ['textarea[name="comments"]', "textarea#cover_letter_text"],
                   [r"cover letter", r"additional information"]), "cover note")
    try:
        mark(_upload_resume(scope, resume_path), f"resume ({Path(resume_path).name})")
    except Exception as e:
        log(f"Resume upload failed: {e}")
    needs = []
    try:
        needs = scope.evaluate(MISSING_JS)
    except Exception:
        pass
    if "resume" not in " ".join(filled):
        needs.insert(0, "Resume upload (attach it manually)")
    if "cover note" not in filled and job.get("Cover Note"):
        needs.append("Cover letter (optional; text is in the output folder)")
    return filled, needs


def banner(page, filled, needs):
    text = ("SKYNUT filled: " + (", ".join(filled) or "nothing") +
            "\n\nStill needs you:\n- " + "\n- ".join(needs or ["(nothing flagged, but check every field)"]) +
            "\n\nReview everything, answer work-authorization / demographic questions yourself, and click Submit. "
            "I never submit for you.")
    try:
        page.evaluate(BANNER_JS, text)
    except Exception:
        pass


def looks_confirmed(page, check_text):
    if CONFIRM_URL.search(page.url):
        return True
    if check_text:
        try:
            return bool(CONFIRM_TEXT.search(page.inner_text("body", timeout=1500)[:6000]))
        except Exception:
            return False
    return False


def apply_helper(key):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        sys.exit("Browser helper needs Playwright:  pip install playwright   then   playwright install chromium")
    job = next((r for r in read_sheets()[APPROVED].to_dict("records") if r["Key"] == key), None)
    if not job:
        sys.exit("Job not found on the Approved tab.")
    resume = Path(job["Resume Path"]) if job["Resume Path"] else None
    if not resume or not resume.exists():
        sys.exit("No tailored resume yet. Wait for 'Ready to submit' (or click Retry), then try again.")
    if cfg("apply", "resume_format", "docx") == "pdf" and resume.with_suffix(".pdf").exists():
        resume = resume.with_suffix(".pdf")
    prof = profile()
    url = apply_url(job)
    log(f"Opening {url}")
    with sync_playwright() as p:
        opts = dict(user_data_dir=str(BASE / ".browser_profile"), headless=False, no_viewport=True)
        if cfg("apply", "browser_channel", ""):
            opts["channel"] = cfg("apply", "browser_channel")
        chrome_exe = shutil.which("google-chrome") or shutil.which("chrome") or (
            r"C:\Program Files\Google\Chrome\Application\chrome.exe"
            if Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe").exists() else None
        )
        if chrome_exe and cfg("apply", "reuse_chrome_tab", True):
            try:
                subprocess.Popen([chrome_exe, url])
            except Exception:
                pass
        ctx = p.chromium.launch_persistent_context(**opts)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(3000)
        if _form_scope(page) is None:  # some boards need an "Apply" click first
            for role in ("button", "link"):
                loc = page.get_by_role(role, name=re.compile(r"^\s*apply( now| for this (job|position))?\s*$", re.I)).first
                try:
                    if loc.count():
                        loc.click()
                        page.wait_for_timeout(3000)
                        break
                except Exception:
                    pass
        filled, needs = fill_form(page, job, prof, resume)
        banner(page, filled, needs)
        log(f"Filled: {filled}; needs you: {needs}")
        confirmed, last_txt = False, 0.0
        while True:
            pages = [pg for pg in ctx.pages if not pg.is_closed()]
            if not pages:
                break
            try:
                check = time.time() - last_txt > 3
                if check:
                    last_txt = time.time()
                confirmed = any(looks_confirmed(pg, check) for pg in pages)
                if confirmed:
                    break
                pages[0].wait_for_timeout(1000)
            except Exception:
                break
        if confirmed:
            try:
                with tracker() as s:
                    move(s, key, APPROVED, SUBMITTED, Status="Submitted (confirmation page detected)", **{"Submitted At": now()})
                log("Confirmation page detected; logged as submitted.")
            except TrackerBusy as e:
                log(f"{e} Click 'I submitted this' later to log it.")
            time.sleep(4)
        try:
            ctx.close()
        except Exception:
            pass


# ----------------------------------------------------------------- init + CLI
EXAMPLE_CONFIG = '''[paths]
master_resume = "Zepeda_Luis-Resume_6-0as.docx"
tracker = "JobTracker.ods"
output_dir = "output"

[search]
queries = ["agile transformation", "program manager", "technical program manager", "agile coach", "portfolio manager", "director program delivery"]
location = "Dallas, TX"
title_keywords = ["program", "portfolio", "agile", "transformation", "delivery", "scrum", "strategy", "vice president", "director", "manager", "lead", "coach"]
exclude_keywords = ["intern", "junior", "entry level", "sales", "nurse"]
min_score = 70
stage_limit = 100        # new postings staged per search
score_limit = 50         # postings scored per Gemini chat (lower it if gemini.google.com says the message is too long)
days_old = 7
# JobSpy settings (requires: pip install -U python-jobspy)
jobspy_enabled = true
jobspy_sites = ["indeed", "linkedin", "zip_recruiter", "glassdoor"]
jobspy_results_per_query = 25
jobspy_country = "USA"
jobspy_linkedin_fetch_description = false   # set true for full LinkedIn descriptions
jobspy_proxies = []                          # e.g. ["user:pass@host:port"]

greenhouse_boards = []   # e.g. ["stripe", "airbnb"]
lever_boards = []        # e.g. ["palantir"]
rss_feeds = []

[server]
port = 8765
base_url = "http://localhost:8765"   # use your LAN IP / Tailscale name to click links from your phone

[schedule]
daily_hour = 7

[notify]
email = true    # daily "new postings are waiting to be scored" email (needs SMTP settings in .env)
popup = true    # open the desktop window when new postings are found

[profile]   # used by the browser helper; blank values are read from your resume
full_name = ""
email = ""
phone = ""
linkedin = ""
location = ""
current_company = ""

[apply]
resume_format = "docx"     # or "pdf"
browser_channel = ""       # "chrome" to use your installed Chrome instead of Playwright's Chromium
'''

EXAMPLE_ENV = '''ADZUNA_APP_ID=
ADZUNA_APP_KEY=
USAJOBS_API_KEY=
USAJOBS_EMAIL=
SMTP_HOST=smtp.gmail.com
SMTP_PORT=465
SMTP_USER=you@gmail.com
SMTP_PASSWORD=
NOTIFY_EMAIL=
LINK_SECRET=%s
'''


def init():
    if not (BASE / "config.toml").exists():
        (BASE / "config.toml").write_text(EXAMPLE_CONFIG, encoding="utf-8")
        print("Created config.toml")
    if not (BASE / ".env").exists():
        (BASE / ".env").write_text(EXAMPLE_ENV % secrets.token_urlsafe(32), encoding="utf-8")
        print("Created .env (fill in your keys)")
    init_tracker()
    print(f"Put your master resume next to this script as: {MASTER.name}")


def main():
    ap = argparse.ArgumentParser(description="Skynut")
    ap.add_argument("cmd", choices=["init", "check-master", "search", "run", "cleanup", "dedupe", "digest", "daemon", "ui", "apply"])
    ap.add_argument("key", nargs="?", help="job Key (for the apply command)")
    a = ap.parse_args()
    if a.cmd in ("check-master", "apply") and not MASTER.exists():
        sys.exit(f"Master resume not found: {MASTER}\nPut it next to the script, or set master_resume in config.toml.")
    try:
        if a.cmd == "init":
            init()
        elif a.cmd == "check-master":
            check_master()
        elif a.cmd == "search":
            sync_decisions()
            purge_stale()
            search_and_stage()
            dedupe_tracker()
            notify_staged()
        elif a.cmd == "run":
            sync_decisions()
            purge_stale()
            search_and_stage()
            dedupe_tracker()
            notify_staged()
        elif a.cmd == "dedupe":
            dedupe_tracker()
        elif a.cmd == "cleanup":
            purge_stale(force=True)
        elif a.cmd == "digest":
            send_digest()
        elif a.cmd == "ui":
            ui()
        elif a.cmd == "apply":
            if not a.key:
                sys.exit("Usage: python jobhunter.py apply <job Key>")
            apply_helper(a.key)
        elif a.cmd == "daemon":
            daemon()
    except TrackerBusy as e:
        sys.exit(str(e))


if __name__ == "__main__":
    main()
