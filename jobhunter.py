#!/usr/bin/env python3
"""
JOB HUNTER (Python + LibreOffice Calc)

Commands:
  python jobhunter.py init            create JobTracker.ods + config files
  python jobhunter.py check-master    verify the master .docx (page count, editable paragraphs)
  python jobhunter.py search          search sources, score vs. resume, email digest
  python jobhunter.py process         tailor approved jobs (resume .docx + cover note) and email you
  python jobhunter.py run             sync decisions + search + process (one-shot, for cron/Task Scheduler)
  python jobhunter.py daemon          web server for email links + built-in scheduler (leave running)
  python jobhunter.py apply <Key>     open the apply page in a browser and pre-fill the form (never submits)
  python jobhunter.py ui              desktop window: review matches, approve, open apply page, log submissions

Tracker: JobTracker.ods with tabs Pending Approval, Approved, Submitted, Not a Fit, Facts.
You can also decide inside Calc: set Status to "approve" or "skip" on Pending rows, and to
"submitted" or "not a fit" on Approved rows, then run `python jobhunter.py run`.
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


MASTER = BASE / cfg("paths", "master_resume", "Zepeda_Luis-Resume_5-8as.docx")
TRACKER = BASE / cfg("paths", "tracker", "JobTracker.ods")
OUT_DIR = BASE / cfg("paths", "output_dir", "output")
PORT = int(cfg("server", "port", 8765))
BASE_URL = cfg("server", "base_url", f"http://localhost:{PORT}").rstrip("/")

PENDING, APPROVED, SUBMITTED, NOTFIT, FACTS = "Pending Approval", "Approved", "Submitted", "Not a Fit", "Facts"
JOB_TABS = [PENDING, APPROVED, SUBMITTED, NOTFIT]
HEADERS = ["Key", "Found", "Source", "Company", "Job ID", "Title", "Location", "URL", "Score",
           "Rationale", "Gaps", "Status", "Emailed", "Questions", "Answers", "Resume Used", "Resume Path",
           "Cover Note", "Changes", "Submitted At", "Description"]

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


def seen_set(sheets):
    seen = set()
    for tab in JOB_TABS:
        for r in sheets[tab].to_dict("records"):
            seen.add(r["Key"])
            if r["URL"]:
                seen.add(r["URL"])
            seen.add(f"ck|{norm(r['Company'])}|{norm(r['Title'])}|{norm(r['Location'])}")
    return seen


def init_tracker():
    if TRACKER.exists():
        print(f"{TRACKER.name} already exists; leaving it alone.")
        return
    sheets = {t: pd.DataFrame(columns=HEADERS) for t in JOB_TABS}
    sheets[FACTS] = pd.DataFrame({"Fact": ["(Add true statements not in your resume, one per row. Claude may use these when tailoring.)"]})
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
                                url=r.get("redirect_url", ""), description=strip_html(r.get("description"))))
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
                                description=strip_html(det.get("JobSummary", "") + "\n" + d.get("QualificationSummary", ""))))
        except Exception as e:
            log(f"USAJobs '{q}': {e}")
    return out


def fetch_greenhouse():
    out = []
    for b in csv_list(cfg("search", "greenhouse_boards", [])):
        try:
            data = get_json(f"https://boards-api.greenhouse.io/v1/boards/{quote(b)}/jobs", params={"content": "true"})
            for j in data.get("jobs", []):
                out.append(dict(source="greenhouse", job_id=str(j["id"]), title=j.get("title", ""), company=b,
                                location=(j.get("location") or {}).get("name", ""), url=j.get("absolute_url", ""),
                                description=strip_html(j.get("content"))))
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
                                description=(j.get("descriptionPlain") or "") + "\n" + lists))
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


def title_ok(title):
    t = title.lower()
    exc = [k.lower() for k in csv_list(cfg("search", "exclude_keywords", []))]
    inc = [k.lower() for k in csv_list(cfg("search", "title_keywords", []))]
    if any(k in t for k in exc):
        return False
    return not inc or any(k in t for k in inc)


# ----------------------------------------------------------------- Claude
def claude(system, user, max_tokens=1500):
    payload = {"model": cfg("claude", "model", "claude-sonnet-5-5"), "max_tokens": max_tokens,
               "system": system, "messages": [{"role": "user", "content": user}]}
    headers = {"x-api-key": env("ANTHROPIC_API_KEY"), "anthropic-version": "2023-06-01", "content-type": "application/json"}
    for attempt in range(3):
        r = requests.post("https://api.anthropic.com/v1/messages", headers=headers, json=payload, timeout=180)
        if r.status_code == 200:
            return "".join(b["text"] for b in r.json()["content"] if b["type"] == "text")
        if r.status_code in (429, 500, 502, 503, 529):
            time.sleep(2.5 * (attempt + 1))
            continue
        raise RuntimeError(f"Claude API {r.status_code}: {r.text[:300]}")
    raise RuntimeError("Claude API retries exhausted")


def claude_json(system, user, max_tokens=1500):
    txt = claude(system, user, max_tokens)
    s, e = txt.find("{"), txt.rfind("}")
    if s < 0 or e < 0:
        raise RuntimeError("No JSON in Claude response")
    return json.loads(txt[s:e + 1])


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
    print(f"{MASTER.name}: {len(paras)} paragraphs, {ed} editable by Claude.")
    tmp = Path(tempfile.mkdtemp()) / MASTER.name
    shutil.copy(MASTER, tmp)
    n = page_count(tmp)
    print(f"Pages in LibreOffice rendering: {n}" + ("  <-- OVER 2 PAGES" if n > 2 else "  OK"))


# ----------------------------------------------------------------- search + score
def score_job(resume, j):
    system = ("You are a rigorous recruiter matching a candidate resume to a job posting. "
              'Respond with JSON only: {"score":0-100,"rationale":"max 2 sentences","gaps":"max 2 short phrases or empty"}. '
              "Score on seniority/title fit, required skills and experience, domain, and location/remote fit. "
              "90+ = near-perfect, 70-89 = strong, 50-69 = partial, below 50 = poor. Do not inflate.")
    user = (f"RESUME:\n{resume}\n\nJOB:\nTitle: {j['title']}\nCompany: {j['company']}\n"
            f"Location: {j['location']}\n\n{j['description'][:7000]}")
    return claude_json(system, user, 400)


def search_and_score():
    check_calc_closed()
    resume = master_text()
    seen = seen_set(read_sheets())
    jobs = fetch_adzuna() + fetch_usajobs() + fetch_greenhouse() + fetch_lever() + fetch_rss()
    fresh = []
    for j in jobs:
        if not j["url"] or not title_ok(j["title"]):
            continue
        j["key"] = f"{j['source']}|{norm(j['company'])}|{j['job_id']}"
        ck = f"ck|{norm(j['company'])}|{norm(j['title'])}|{norm(j['location'])}"
        if j["key"] in seen or j["url"] in seen or ck in seen:
            continue
        seen.update({j["key"], j["url"], ck})
        fresh.append(j)

    max_n = int(cfg("search", "max_score_per_run", 20))
    min_score = int(cfg("search", "min_score", 70))
    rows = []
    for j in fresh[:max_n]:
        try:
            r = score_job(resume, j)
            score = int(float(r.get("score", 0)))
            row = {"Key": j["key"], "Found": now(), "Source": j["source"], "Company": j["company"],
                   "Job ID": j["job_id"], "Title": j["title"], "Location": j["location"], "URL": j["url"],
                   "Score": score, "Rationale": r.get("rationale", ""), "Gaps": r.get("gaps", ""),
                   "Description": j["description"][:20000]}
            if score >= min_score:
                row.update(Status="Pending", Emailed="FALSE")
                rows.append((PENDING, row))
            else:
                row.update(Status="Auto: below threshold")
                rows.append((NOTFIT, row))
        except Exception as e:
            log(f"Score failed for {j['title']}: {e}")
    with tracker() as s:
        for tab, row in rows:
            add_row(s, tab, row)
    log(f"New postings: {len(fresh)}; scored: {len(rows)}; "
        f"pending: {sum(1 for t, _ in rows if t == PENDING)}")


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


def ask_tailor(job, paras, facts, allow_questions, shrink):
    listing = "\n".join(f"[{i}|{'edit' if is_editable(p) else 'locked'}] {p.text}"
                        for i, p in enumerate(paras) if p.text.strip())
    system = (
        "You tailor a resume to a job posting by rewriting ONLY paragraphs marked edit. "
        'Respond with JSON only: {"questions":[],"edits":[{"p":12,"text":"..."}],"cover_note":"...","changes":"1-3 sentence summary"}.\n'
        "RULES:\n"
        "1. Be truthful. Use only facts in the resume, the APPROVED FACTS list, and the candidate ANSWERS. Never invent employers, titles, dates, metrics, tools, certifications or degrees.\n"
        "2. Reword to mirror the posting's language and priorities (headline, summary, most relevant bullets, expertise line). Keep every existing metric that stays relevant.\n"
        "3. Each edit must be NO LONGER than the original paragraph's character count"
        + (f" and at least {shrink * 10}% shorter, because the previous attempt overflowed two pages; trim the weakest content first" if shrink else "")
        + ". The resume must stay on two pages.\n"
        "4. Never touch locked paragraphs. Keep bullets as single paragraphs with no line breaks.\n"
        "5. " + ("If an important requirement of the posting may be something the candidate has done but the resume does not show, "
                  'put up to 3 short questions in "questions" and leave "edits" empty. Otherwise leave "questions" empty.'
                  if allow_questions else "Do not ask questions; return edits.") + "\n"
        "6. cover_note: 120-170 words, specific to the role, no invented facts, first person, no placeholders other than [Hiring Manager] if no name is known.")
    user = (f"RESUME PARAGRAPHS:\n{listing}\n\nAPPROVED FACTS:\n{facts}\n\nCANDIDATE ANSWERS:\n{job.get('Answers') or '(none)'}"
            f"\n\nJOB:\nTitle: {job['Title']}\nCompany: {job['Company']}\nLocation: {job['Location']}\n\n{job['Description'][:12000]}")
    return claude_json(system, user, 4000)


def build_resume(job, edits, ratio, folder, tag=""):
    folder.mkdir(parents=True, exist_ok=True)
    dest = folder / f"Luis Zepeda - Resume - {safe(job['Company'])} - {safe(job['Job ID'])}{tag}.docx"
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


def tailor_one(job):
    base_hash = _sha(MASTER)
    _tailor_one(job)
    if _sha(MASTER) != base_hash:
        raise RuntimeError("Base resume changed during tailoring; check your files.")


def _tailor_one(job):
    sheets = read_sheets()
    facts = get_facts(sheets)
    paras = all_paras(Document(str(MASTER)))
    has_answers = bool(job.get("Answers", "").strip())
    folder = OUT_DIR / safe(f"{job['Company']}_{job['Job ID']}")
    attempt = 0
    while True:
        res = ask_tailor(job, paras, facts, attempt == 0 and not has_answers, attempt)
        if res.get("questions") and attempt == 0 and not has_answers:
            qs = "\n".join(f"{i + 1}. {q}" for i, q in enumerate(res["questions"]))
            update_job(APPROVED, job["Key"], Status="Needs Input", Questions=qs)
            send_mail(f"Input needed: {job['Title']} @ {job['Company']}",
                      '<div style="font-family:Arial,sans-serif;max-width:640px">'
                      f"<p>Before I tailor your resume for <b>{esc(job['Title'])}</b> at {esc(job['Company'])}, please answer:</p>"
                      f'<pre style="white-space:pre-wrap;font-family:inherit">{esc(qs)}</pre>'
                      + btn(link("answer", job["Key"]), "Answer questions", "#0969da")
                      + btn(link("notfit", job["Key"]), "Not a fit", "#6e7781") + "</div>")
            log(f"Questions sent for {job['Title']}")
            return
        dest, applied = build_resume(job, res.get("edits"), 1.0 - attempt * 0.1, folder)
        pages = page_count(dest)
        if pages <= 2 or attempt >= 2:
            break
        for f in (dest, dest.with_suffix(".pdf")):
            f.unlink(missing_ok=True)
        attempt += 1

    pdf = dest.with_suffix(".pdf")
    cover = res.get("cover_note", "")
    (folder / "Cover note.txt").write_text(cover, encoding="utf-8")
    warn = f"WARNING: still {pages} pages; trim manually. " if pages > 2 else ""
    changes = f"{warn}{res.get('changes', '')} ({applied} paragraphs edited, {pages} page(s))"
    update_job(APPROVED, job["Key"], Status="Ready to submit", **{"Resume Used": dest.name, "Resume Path": str(dest), "Cover Note": cover, "Changes": changes})
    send_mail(f"Ready to submit: {job['Title']} @ {job['Company']}",
              '<div style="font-family:Arial,sans-serif;max-width:680px">'
              f"<p><b>{esc(job['Title'])}</b> — {esc(job['Company'])} (Job ID {esc(job['Job ID'])}, match {esc(job['Score'])})</p>"
              f'<p style="font-size:13px"><b>What changed:</b> {esc(changes)}</p>'
              f'<p style="font-size:13px"><b>Cover note:</b><br>{esc(cover).replace(chr(10), "<br>")}</p>'
              f'<p>1. Review the attached resume (saved at {esc(dest)}).<br>'
              f'2. Apply here: <a href="{esc(job["URL"])}">{esc(job["URL"])}</a><br>'
              "3. After you submit, click below so it is logged with the date and time.</p>"
              + btn(link("submitted", job["Key"]), "I submitted this", "#1a7f37")
              + btn(link("notfit", job["Key"]), "Not a fit", "#6e7781") + "</div>",
              attachments=[dest, pdf])
    log(f"Ready: {job['Title']} @ {job['Company']}")


def claim(key):
    with tracker() as s:
        d = s[APPROVED]
        idx = d.index[(d["Key"] == key) & (d["Status"] == "Queued")]
        if len(idx) == 0:
            return False
        d.at[idx[0], "Status"] = "Tailoring"
        return True


def process_approved():
    check_calc_closed()
    sync_decisions()
    s = read_sheets()
    queued = [r for r in s[APPROVED].to_dict("records") if r["Status"] == "Queued"][:3]
    for job in queued:
        if not claim(job["Key"]):
            continue
        try:
            tailor_one(job)
        except TrackerBusy:
            raise
        except Exception as e:
            log(f"Tailor failed for {job['Title']}: {e}")
            update_job(APPROVED, job["Key"], Status=f"Error: {str(e)[:120]}")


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
    last_day, last_proc = None, 0.0
    log("Daemon running. Ctrl+C to stop.")
    while True:
        n = datetime.now()
        try:
            if n.hour >= hour and last_day != n.date():
                last_day = n.date()
                sync_decisions()
                search_and_score()
                notify_new()
            if time.time() - last_proc >= 300:
                last_proc = time.time()
                process_approved()
        except TrackerBusy as e:
            log(str(e))
        except Exception as e:
            log(f"Error: {e}")
        time.sleep(30)


# ----------------------------------------------------------------- notifications
def pending_unsent():
    return [r for r in read_sheets()[PENDING].to_dict("records") if r["Emailed"].upper() != "TRUE"]


def mark_emailed():
    with tracker() as s:
        s[PENDING]["Emailed"] = "TRUE"


def popup_ui():
    flag = BASE / ".ui_running"
    if flag.exists() and time.time() - flag.stat().st_mtime < 12 * 3600:
        return  # a window is already open
    subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "ui"], cwd=str(BASE))


def notify_new():
    """Email digest and/or desktop pop-up for jobs awaiting approval (see [notify] in config.toml)."""
    if not pending_unsent():
        return
    if cfg("notify", "email", True):
        send_digest()
    if cfg("notify", "popup", True):
        popup_ui()
    mark_emailed()


def open_path(path):
    path = str(path)
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


# ----------------------------------------------------------------- desktop UI (tkinter)
def ui():
    import queue
    import tkinter as tk
    import webbrowser
    from tkinter import messagebox, ttk

    flag = BASE / ".ui_running"
    flag.write_text(str(os.getpid()))
    root = tk.Tk()
    root.title("Job Hunter")
    root.geometry("1180x740")
    root.lift()
    root.attributes("-topmost", True)
    root.after(1500, lambda: root.attributes("-topmost", False))
    status = tk.StringVar(value="Ready")
    msgs = queue.Queue()
    panes = []

    def guard(fn):
        def inner(*a):
            try:
                return fn(*a)
            except TrackerBusy as e:
                messagebox.showwarning("Tracker busy", str(e))
            except Exception as e:
                messagebox.showerror("Error", str(e))
        return inner

    def run_bg(fn, done):
        def target():
            try:
                fn()
                msgs.put(done)
            except TrackerBusy as e:
                msgs.put(str(e))
            except Exception as e:
                msgs.put(f"Error: {e}")
        status.set("Working...")
        threading.Thread(target=target, daemon=True).start()

    def refresh_all():
        try:
            sheets = read_sheets()
        except Exception as e:
            status.set(f"Could not read tracker: {e}")
            return
        for p in panes:
            p.fill(sheets[p.tab].to_dict("records"))

    def detail_text(r):
        parts = [f"{r['Title']} — {r['Company']}",
                 f"{r['Location']}   |   {r['Source']}   |   Job ID {r['Job ID']}   |   Match score {r['Score']}", ""]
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
            paned.add(left, weight=3)
            paned.add(right, weight=4)
            self.tree = ttk.Treeview(left, columns=[f"c{i}" for i in range(len(cols))], show="headings", selectmode="extended")
            for i, (_, head, w) in enumerate(cols):
                self.tree.heading(f"c{i}", text=head)
                self.tree.column(f"c{i}", width=w, anchor="w")
            sb = ttk.Scrollbar(left, command=self.tree.yview)
            self.tree.configure(yscrollcommand=sb.set)
            self.tree.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")
            bar = ttk.Frame(right)
            bar.pack(side="bottom", fill="x", pady=4)
            for label, fn in buttons:
                ttk.Button(bar, text=label, command=lambda fn=fn: guard(fn)(self.selected())).pack(side="left", padx=3)
            self.text = tk.Text(right, wrap="word", state="disabled", font=("TkDefaultFont", 10))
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

        def fill(self, records):
            keep = {r["Key"] for r in self.selected()}
            if self.tab == PENDING:
                records = sorted(records, key=lambda r: -int(float(r["Score"] or 0)))
            self.tree.delete(*self.tree.get_children())
            self.rows = {}
            for i, r in enumerate(records):
                iid = str(i)
                self.rows[iid] = r
                self.tree.insert("", "end", iid=iid, values=[r[c] for c, _, _ in self.cols])
                if r["Key"] in keep:
                    self.tree.selection_add(iid)
            if not self.tree.selection() and self.rows:
                self.tree.selection_set("0")
                self.tree.focus("0")
            self.show()
            nb.tab(self.frame, text=f"{self.title} ({len(records)})")

    # ---- actions
    def do_approve(rows):
        if not rows:
            return
        with tracker() as s:
            for r in rows:
                move(s, r["Key"], PENDING, APPROVED, Status="Queued")
        refresh_all()
        run_bg(process_approved, f"Approved {len(rows)}. Resume tailoring finished; check the Approved tab.")

    def do_skip(rows):
        if rows and messagebox.askyesno("Skip", f"Move {len(rows)} job(s) to Not a Fit?"):
            with tracker() as s:
                for r in rows:
                    move(s, r["Key"], PENDING, NOTFIT, Status="Skipped by me")
            refresh_all()

    def do_open_posting(rows):
        if rows:
            webbrowser.open(rows[0]["URL"])

    def do_open_apply(rows):
        if not rows:
            return
        r = rows[0]
        webbrowser.open(r["URL"])
        if r["Resume Path"] and Path(r["Resume Path"]).exists():
            open_path(Path(r["Resume Path"]).parent)
        status.set("Apply page opened. Upload the tailored resume from the folder, then click 'I submitted this'.")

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

    def do_retry(rows):
        for r in rows:
            if r["Status"].startswith("Error") or r["Status"] == "Tailoring":
                update_job(APPROVED, r["Key"], Status="Queued")
        refresh_all()
        run_bg(process_approved, "Retry finished.")

    def do_answer(rows):
        if not rows or rows[0]["Status"] != "Needs Input":
            messagebox.showinfo("Answer questions", "Select a job whose status is 'Needs Input'.")
            return
        r = rows[0]
        win = tk.Toplevel(root)
        win.title("Questions")
        win.geometry("620x440")
        ttk.Label(win, text=r["Questions"], wraplength=580, justify="left").pack(anchor="w", padx=10, pady=8)
        txt = tk.Text(win, height=10, wrap="word")
        txt.pack(fill="both", expand=True, padx=10)

        def send():
            update_job(APPROVED, r["Key"], Answers=txt.get("1.0", "end").strip() or "(no additional info)", Status="Queued")
            win.destroy()
            refresh_all()
            run_bg(process_approved, "Tailoring finished with your answers.")
        ttk.Button(win, text="Send answers", command=guard(send)).pack(pady=8)

    def do_open_resume(rows):
        if rows and rows[0]["Resume Path"] and Path(rows[0]["Resume Path"]).exists():
            open_path(rows[0]["Resume Path"])

    def search_now():
        run_bg(lambda: (sync_decisions(), search_and_score()), "Search finished.")

    # ---- layout
    top = ttk.Frame(root)
    top.pack(fill="x", padx=8, pady=(8, 0))
    ttk.Button(top, text="Search for new jobs now", command=guard(search_now)).pack(side="left")
    ttk.Button(top, text="Refresh", command=guard(refresh_all)).pack(side="left", padx=6)
    nb = ttk.Notebook(root)
    nb.pack(fill="both", expand=True, padx=8, pady=8)
    base_cols = [("Score", "Score", 50), ("Title", "Title", 230), ("Company", "Company", 130), ("Location", "Location", 110)]
    panes.append(Pane(nb, PENDING, "Awaiting approval", base_cols,
                      [("Approve & tailor resume", do_approve), ("Skip", do_skip), ("Open posting", do_open_posting)]))
    panes.append(Pane(nb, APPROVED, "Approved", base_cols[1:] + [("Status", "Status", 120)],
                      [("Auto-fill form in browser", do_autofill), ("Open apply page + resume folder", do_open_apply),
                       ("Copy cover note", do_copy_cover),
                       ("Answer questions", do_answer), ("I submitted this", do_submitted),
                       ("Not a fit", do_notfit), ("Retry", do_retry)]))
    panes.append(Pane(nb, SUBMITTED, "Submitted", [("Submitted At", "Submitted", 150), ("Company", "Company", 120),
                                                   ("Job ID", "Job ID", 90), ("Title", "Title", 190)],
                      [("Open resume used", do_open_resume), ("Open posting", do_open_posting)]))
    panes.append(Pane(nb, NOTFIT, "Not a fit", base_cols[1:] + [("Status", "Reason", 150)],
                      [("Open posting", do_open_posting)]))
    ttk.Label(root, textvariable=status, relief="sunken", anchor="w").pack(fill="x", side="bottom")

    def poll():
        try:
            while True:
                status.set(msgs.get_nowait())
                refresh_all()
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
    poll()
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
            if loc.count() and loc.is_visible() and loc.is_editable():
                loc.fill(value)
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
    text = ("JOB HUNTER filled: " + (", ".join(filled) or "nothing") +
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
master_resume = "Zepeda_Luis-Resume_5-8as.docx"
tracker = "JobTracker.ods"
output_dir = "output"

[search]
queries = ["agile transformation", "program manager", "technical program manager", "agile coach", "portfolio manager", "director program delivery"]
location = "Dallas, TX"
title_keywords = ["program", "portfolio", "agile", "transformation", "delivery", "scrum", "strategy", "vice president", "director", "manager", "lead", "coach"]
exclude_keywords = ["intern", "junior", "entry level", "sales", "nurse"]
min_score = 70
max_score_per_run = 20
days_old = 7
greenhouse_boards = []   # e.g. ["stripe", "airbnb"]
lever_boards = []        # e.g. ["palantir"]
rss_feeds = []

[server]
port = 8765
base_url = "http://localhost:8765"   # use your LAN IP / Tailscale name to click links from your phone

[schedule]
daily_hour = 7

[notify]
email = true    # daily digest email with Approve / Skip links
popup = true    # open the desktop window when new matches are found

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

[claude]
model = "claude-sonnet-5-5"
'''

EXAMPLE_ENV = '''ANTHROPIC_API_KEY=
ADZUNA_APP_ID=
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
    ap = argparse.ArgumentParser(description="Job Hunter")
    ap.add_argument("cmd", choices=["init", "check-master", "search", "process", "run", "daemon", "ui", "apply"])
    ap.add_argument("key", nargs="?", help="job Key (for the apply command)")
    a = ap.parse_args()
    try:
        if a.cmd == "init":
            init()
        elif a.cmd == "check-master":
            check_master()
        elif a.cmd == "search":
            sync_decisions()
            search_and_score()
            notify_new()
        elif a.cmd == "process":
            process_approved()
        elif a.cmd == "run":
            sync_decisions()
            search_and_score()
            notify_new()
            process_approved()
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
