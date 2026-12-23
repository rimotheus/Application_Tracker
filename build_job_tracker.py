"""
One-time job tracker builder (v2).

Reads Chrome history from Google Takeout (JSON files in DATA_DIR), finds job
pages, and adds them to an Excel tracker on your Desktop.

Detection tiers
  Confirmed    - page title / URL says you applied (Greenhouse, Lever, Workday,
                 Indeed "postApply", JobStreet, generic "thank you for applying"...)
  Viewed only  - a job-detail page you opened (LinkedIn, Indeed, MyCareersFuture,
                 ...). Needed because LinkedIn Easy Apply and most in-site
                 applications leave NO trace in browser history. These rows get
                 Status "To Verify" so you can keep or delete them.

Missing Company / Job Position are filled by best-effort web scraping of the
public job page (can be switched off with --no-scrape).

If the Excel file already exists it is EDITED in place (your rows and edits are
kept; only new jobs are appended). A one-time .bak.xlsx backup is made first.

Requires: pip install openpyxl      (scraping uses only the standard library)

Usage:  python build_job_tracker.py [--no-scrape] [--no-viewed]
                                    [--data FOLDER] [--excel FILE.xlsx]
"""

import argparse
import datetime as dt
import html as htmllib
import json
import re
import shutil
import sys
import time
import urllib.request
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ----------------------------- CONFIG ---------------------------------------
DATA_DIR = Path(r"C:\Users\Pre-Installed User\Documents\Script\Job_tracker\data")
EXCEL_NAME = "job_applications.xlsx"      # saved/edited on your Desktop
SHEET_NAME = "Applications"

INCLUDE_VIEWED_JOBS = True    # add "viewed only" job pages as "To Verify"
ENABLE_SCRAPING = True        # look up missing company / position online
MAX_SCRAPES = 150             # safety cap per run
SCRAPE_DELAY_SEC = 1.0        # be polite to the sites
LINK_WINDOW_SEC = 60 * 60     # a confirmation page is linked to the job page
                              # you viewed on the same site within this window

SOURCE_NAMES = {
    "linkedin.com": "LinkedIn",
    "indeed.com": "Indeed",
    "mycareersfuture.gov.sg": "MyCareersFuture",
    "jobstreet.com": "JobStreet",
    "greenhouse.io": "Greenhouse",
    "lever.co": "Lever",
    "myworkdayjobs.com": "Workday",
    "workday.com": "Workday",
}

# Title says you applied (word-based, so "Applied Materials" does NOT match)
CONFIRM_TITLE_RE = re.compile(
    r"thank(s| you) for applying"
    r"|application (has been )?(submitted|sent|received|complete[d]?)"
    r"|you(?:'ve| have)? applied"
    r"|your application"
    r"|applied (to|for)",
    re.I,
)
# URL looks like a post-apply / confirmation page
CONFIRM_URL_PARTS = [
    "postapply", "post-apply", "/confirmation", "application-submitted",
    "applicationsubmitted", "/thank-you", "/thankyou", "apply/success",
    "/applied", "applysuccess",
]
# URL looks like a single job posting (list/search pages are ignored)
DETAIL_RES = [re.compile(p) for p in (
    r"linkedin\.com/jobs/view/",
    r"linkedin\.com/.*currentjobid=\d+",
    r"indeed\.com/.*(viewjob|[?&]v?jk=)",
    r"mycareersfuture\.gov\.sg/job/",
    r"jobstreet\.com/(?:.*/)?job/\d+|jobstreet\.com/.*jobid=\d+",
    r"greenhouse\.io/[^/]+/jobs/\d+",
    r"lever\.co/[^/]+/[0-9a-f-]{36}",
    r"myworkdayjobs\.com/.*/job/",
)]

STATUSES = ["Applied", "To Verify", "Interview", "Offer", "Rejected",
            "Withdrawn", "No Response"]
HEADERS = ["Date Applied", "Company", "Job Position", "Status", "Job Link",
           "Source", "Detection", "Page Title", "Notes"]
WIDTHS = {"Date Applied": 14, "Company": 24, "Job Position": 34, "Status": 14,
          "Job Link": 50, "Source": 16, "Detection": 14, "Page Title": 40,
          "Notes": 30}
FONT = "Arial"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")
# -----------------------------------------------------------------------------


# ------------------------------ helpers --------------------------------------
def to_seconds(ts):
    """Takeout = Unix microseconds; also copes with Chrome/WebKit epoch (1601)."""
    if not ts:
        return 0
    s = ts / 1_000_000
    if s > 20_000_000_000:
        s -= 11_644_473_600
    return s


def to_date(seconds):
    try:
        return dt.datetime.fromtimestamp(seconds).date() if seconds > 0 else None
    except (OverflowError, OSError, ValueError):
        return None


def match_site(url_l):
    return next((d for d in SOURCE_NAMES if d in url_l), None)


def normalise_url(url):
    p = urlparse(url.strip())
    return f"{p.scheme}://{p.netloc.lower()}{p.path.rstrip('/')}"


LI_ID = re.compile(r"(?:/jobs/view/(?:[^/?#]*-)?|currentJobId=)(\d{6,})", re.I)
INDEED_JK = re.compile(r"[?&]v?jk=([0-9a-f]+)", re.I)


def job_key(url):
    """Return (dedupe key, clean link). Same job -> same key despite tracking params."""
    u, low = url.strip(), url.lower()
    if "linkedin.com" in low:
        m = LI_ID.search(u)
        if m:
            return f"linkedin:{m.group(1)}", f"https://www.linkedin.com/jobs/view/{m.group(1)}/"
    if "indeed.com" in low:
        m = INDEED_JK.search(u)
        if m:
            host = urlparse(u).netloc
            return f"indeed:{m.group(1).lower()}", f"https://{host}/viewjob?jk={m.group(1)}"
    if "mycareersfuture.gov.sg/job/" in low:
        m = re.search(r"([0-9a-f]{32})", low)
        if m:
            return f"mcf:{m.group(1)}", normalise_url(u)
    if "jobstreet.com" in low:
        m = re.search(r"/job/(\d+)", low) or re.search(r"jobid=(\d+)", low)
        if m:
            return f"jobstreet:{m.group(1)}", f"https://{urlparse(u).netloc}/job/{m.group(1)}"
    n = normalise_url(u)
    return n, n


SITE_SUFFIX = re.compile(
    r"\s*[|\-–—]\s*(linkedin|indeed(\.com)?( singapore)?|mycareersfuture( singapore)?|jobstreet.*|greenhouse|lever|workday)\s*$",
    re.I)
CONFIRM_STRIP = re.compile(
    r"thank(s| you) for applying( to| for| at)?"
    r"|application (has been )?(submitted|sent|received|complete[d]?)"
    r"|you(?:'ve| have)? applied( to| for)?"
    r"|your application( to| for)?|applied (to|for)|job application for",
    re.I)
# site names / boilerplate that are NOT a company or job title
GENERIC_RE = re.compile(
    r"^(mycareersfuture( singapore)?|jobstreet( singapore)?|linkedin|indeed( singapore)?|"
    r"find jobs? in singapore.*|jobs?( in singapore)?|home|dashboard|sign ?in|log ?in|"
    r"application (sent|submitted)|apply|job search)$", re.I)


def is_generic(s):
    s = (s or "").strip(" -|:")
    return (not s) or bool(GENERIC_RE.match(s))


def is_junk(v):
    """A non-empty cell value that is clearly site boilerplate, not real data."""
    v = str(v or "").strip()
    return bool(v) and (is_generic(v) or "|" in v
                        or re.search(r"\bjobs?\s+(in\s+)?singapore\b", v, re.I) is not None)


def strip_category(role, url=""):
    """MyCareersFuture titles look like 'Role <Category> Jobs Singapore'."""
    m = re.search(r"mycareersfuture\.gov\.sg/job/([^/]+)/", (url or "").lower())
    if m:
        words = [w for w in re.split(r"[-_]", m.group(1)) if w]
        if words:
            sep = r"(?:\s+(?:and|&)\s+|\s*,\s*|\s+)"
            pat = r"\s+" + sep.join(map(re.escape, words)) + r"\s+Jobs?\s+(?:in\s+)?Singapore\s*$"
            new = re.sub(pat, "", role, flags=re.I).strip()
            if new != role:
                return new
    return re.sub(r"\s+Jobs?\s+(?:in\s+)?Singapore\s*$", "", role, flags=re.I).strip()


def parse_title(title, url=""):
    """Best-effort (company, role) from a page title."""
    t = re.sub(r"^\(\d+\)\s*", "", title or "")
    t = SITE_SUFFIX.sub("", t)
    t = CONFIRM_STRIP.sub("", t).strip(" -|:–—!.")
    if is_generic(t) or len(t) > 150:
        return "", ""
    company, role = "", ""
    m = re.match(r"^(.+?)\s+hiring\s+(.+?)(?:\s+in\s+.+)?$", t, re.I)   # LinkedIn
    if m:
        company, role = m.group(1).strip(), m.group(2).strip()
    else:
        m = re.match(r"^(.+?)\s+at\s+(.+)$", t, re.I)                   # Role at Company
        if m:
            company, role = m.group(2).strip(), m.group(1).strip()
        else:
            bits = [b.strip() for b in re.split(r"\s[-|–—]\s", t) if b.strip()]
            if len(bits) >= 2:                                           # Role - Company - Location
                company, role = bits[1], bits[0]
            elif bits:
                role = bits[0]
    role = strip_category(role, url)
    return ("" if is_generic(company) else company), ("" if is_generic(role) else role)


def company_from_url(url):
    p = urlparse(url)
    parts = [s for s in p.path.split("/") if s]
    host = p.netloc.lower()
    if ("greenhouse.io" in host or "lever.co" in host) and parts:
        return parts[0].replace("-", " ").title()
    if "myworkdayjobs.com" in host:
        return host.split(".")[0].replace("-", " ").title()
    return ""


def _mcf_slug(link):
    seg = urlparse(link).path.rstrip("/").split("/")[-1]
    return re.sub(r"-?[0-9a-f]{32}$", "", seg.lower())


def fill_from_url(j, last_resort=False):
    """Fill gaps from the URL. MCF slug = '<role>-<company>-<id>', so once the
    role is known, whatever follows it in the slug is the company."""
    link = j["Job Link"]
    if "mycareersfuture.gov.sg" in link:
        slug = _mcf_slug(link)
        rs = re.sub(r"[^a-z0-9]+", "-", j["Job Position"].lower()).strip("-")
        if not j["Company"] and rs and slug.startswith(rs + "-"):
            j["Company"] = slug[len(rs) + 1:].replace("-", " ").title()
        if last_resort and not j["Job Position"] and slug:
            j["Job Position"] = slug.replace("-", " ").title()
    elif not j["Company"]:
        j["Company"] = company_from_url(link)


# --------------------------- history parsing ---------------------------------
def load_history(data_dir):
    files = sorted(data_dir.glob("*.json"))
    if not files:
        sys.exit(f"No .json files found in {data_dir}. Put your Takeout export there.")
    items = []
    for f in files:
        try:
            with open(f, "r", encoding="utf-8") as fh:
                data = json.load(fh)
        except (json.JSONDecodeError, UnicodeDecodeError):
            print(f"  skipped (not valid JSON): {f.name}")
            continue
        found = data.get("Browser History") if isinstance(data, dict) else data
        if isinstance(found, list):
            n = [e for e in found if isinstance(e, dict) and e.get("url")]
            if n:
                print(f"  {f.name}: {len(n)} history entries")
                items.extend(n)
    return items


def extract_jobs(items):
    items = sorted(items, key=lambda e: e.get("time_usec", 0) or 0)
    jobs, last_detail = {}, {}
    for e in items:
        url, title = e["url"], (e.get("title") or "").strip()
        low = url.lower()
        site = match_site(low)
        if not site:
            continue
        confirmed = bool(CONFIRM_TITLE_RE.search(title)) or any(p in low for p in CONFIRM_URL_PARTS)
        detail = any(r.search(low) for r in DETAIL_RES)
        if not (confirmed or detail):
            continue
        if not confirmed and not INCLUDE_VIEWED_JOBS:
            continue

        source = SOURCE_NAMES[site]
        t = to_seconds(e.get("time_usec", 0))
        key, link = job_key(url)
        if confirmed and not detail:
            ld = last_detail.get(source)          # e.g. Indeed postApply / generic thank-you page
            if ld and 0 <= t - ld[0] <= LINK_WINDOW_SEC:
                key = ld[1]
                link = jobs[key]["Job Link"]

        rec = jobs.get(key)
        if rec is None:
            rec = {"Date": None, "Company": "", "Job Position": "", "Job Link": link,
                   "Source": source, "Page Title": title, "confirmed": False}
            jobs[key] = rec
        company, role = parse_title(title, url)
        rec["Company"] = rec["Company"] or company
        rec["Job Position"] = rec["Job Position"] or role
        if not rec["Page Title"]:
            rec["Page Title"] = title
        if confirmed and not rec["confirmed"]:
            rec["confirmed"], rec["Date"] = True, to_date(t)
        elif rec["Date"] is None:
            rec["Date"] = to_date(t)
        if detail:
            last_detail[source] = (t, key)

    out = []
    for key, r in jobs.items():
        r["key"] = key
        fill_from_url(r)
        r["Status"] = "Applied" if r["confirmed"] else "To Verify"
        r["Detection"] = "Confirmed" if r["confirmed"] else "Viewed only"
        r["Notes"] = "" if r["confirmed"] else "Opened only - keep if you applied (Easy Apply leaves no history), else delete"
        out.append(r)
    out.sort(key=lambda r: r["Date"] or dt.date.min)
    return out


# ------------------------------- scraping ------------------------------------
def fetch(url, timeout=12):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Language": "en"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        raw = r.read(700_000)
        charset = r.headers.get_content_charset() or "utf-8"
    return raw.decode(charset, errors="replace")


def _clean(s):
    return re.sub(r"\s+", " ", htmllib.unescape(s or "")).strip()


def _jsonld_job(page):
    for block in re.findall(r"<script[^>]+ld\+json[^>]*>(.*?)</script>", page, re.S | re.I):
        try:
            data = json.loads(block)
        except json.JSONDecodeError:
            continue
        stack = [data]
        while stack:
            d = stack.pop()
            if isinstance(d, list):
                stack.extend(d)
            elif isinstance(d, dict):
                if "@graph" in d:
                    stack.append(d["@graph"])
                if str(d.get("@type", "")).lower() == "jobposting":
                    org = d.get("hiringOrganization")
                    name = org.get("name") if isinstance(org, dict) else org
                    return _clean(name), _clean(d.get("title"))
    return "", ""


def scrape_job(job):
    """Return (company, role) - best effort, '' when unavailable."""
    link, key = job["Job Link"], job["key"]
    company = role = ""
    try:
        if key.startswith("linkedin:"):          # public "guest" job endpoint
            page = fetch(f"https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/{key.split(':')[1]}")
            r_ = re.search(r'top-card-layout__title[^>]*>\s*([^<]+)', page)
            c_ = re.search(r'topcard__org-name-link[^>]*>\s*([^<]+)', page) or \
                 re.search(r'topcard__flavor"?[^>]*>\s*([^<]+)', page)
            company, role = (_clean(c_.group(1)) if c_ else ""), (_clean(r_.group(1)) if r_ else "")
        elif key.startswith("mcf:"):             # site is JavaScript-only -> use its JSON API
            d = json.loads(fetch(f"https://api.mycareersfuture.gov.sg/v2/jobs/{key.split(':')[1]}"))
            comp = d.get("postedCompany") or d.get("hiringCompany") or {}
            company, role = _clean(comp.get("name", "")), _clean(d.get("title"))
        else:
            page = fetch(link)
            company, role = _jsonld_job(page)
            if not (company or role):
                og = re.search(r'property=["\']og:title["\'][^>]*content=["\']([^"\']+)', page, re.I) or \
                     re.search(r"<title[^>]*>(.*?)</title>", page, re.S | re.I)
                if og:
                    company, role = parse_title(_clean(og.group(1)), link)
    except Exception as exc:                      # blocked, login wall, expired job, offline...
        print(f"    scrape failed ({type(exc).__name__}): {link[:70]}")
    return ("" if is_generic(company) else company), ("" if is_generic(role) else role)


def enrich(jobs):
    todo = [j for j in jobs if not j["Company"] or not j["Job Position"]][:MAX_SCRAPES]
    if not todo:
        return
    print(f"Scraping {len(todo)} pages for missing company / position...")
    for i, j in enumerate(todo, 1):
        company, role = scrape_job(j)
        j["Company"] = j["Company"] or company
        j["Job Position"] = j["Job Position"] or role
        fill_from_url(j)
        print(f"  [{i}/{len(todo)}] {j['Source']}: {j['Company'] or '?'} / {j['Job Position'] or '?'}")
        time.sleep(SCRAPE_DELAY_SEC)


# -------------------------------- Excel --------------------------------------
def find_excel_path():
    home = Path.home()
    folders = [home / "Desktop", home / "OneDrive" / "Desktop"] + list(home.glob("OneDrive*/Desktop"))
    for d in folders:
        if (d / EXCEL_NAME).exists():
            return d / EXCEL_NAME
    for d in folders:
        if d.exists():
            return d / EXCEL_NAME
    return home / "Desktop" / EXCEL_NAME


def open_or_create(path):
    if path.exists():
        backup = path.with_suffix(".bak.xlsx")
        if not backup.exists():
            shutil.copy2(path, backup)
            print(f"Backup saved: {backup}")
        wb = load_workbook(path)
        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
    else:
        path.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
    return wb, ws


def ensure_headers(ws):
    header_fill = PatternFill("solid", start_color="1F4E78")
    cols = {str(c.value).strip(): c.column for c in ws[1] if c.value}
    for h in HEADERS:                                   # add any missing header at the end
        if h not in cols:
            cols[h] = max(cols.values(), default=0) + 1
            c = ws.cell(row=1, column=cols[h], value=h)
            c.font = Font(name=FONT, bold=True, color="FFFFFF")
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
            ws.column_dimensions[get_column_letter(cols[h])].width = WIDTHS[h]
    return cols


def read_existing(ws, cols):
    """key -> row for rows already in the sheet; plus keys whose Company /
    Job Position are blank or junk and should be repaired."""
    rows, bad = {}, set()
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=cols["Job Link"]).value
        if not v:
            continue
        k = job_key(str(v))[0]
        rows[k] = r
        for h in ("Company", "Job Position"):
            cell = ws.cell(row=r, column=cols[h]).value
            if not cell or is_junk(cell):
                bad.add(k)
    return rows, bad


def write_rows(ws, cols, jobs, existing_rows):
    verify_fill = PatternFill("solid", start_color="FFF2CC")
    added = fixed = 0
    for j in jobs:
        k = j["key"]
        if k in existing_rows:                          # repair blank / junk cells only
            r = existing_rows[k]
            for h in ("Company", "Job Position"):
                c = ws.cell(row=r, column=cols[h])
                if j[h] and (not c.value or is_junk(c.value)):
                    c.value, c.font = j[h], Font(name=FONT)
                    fixed += 1
            lc = ws.cell(row=r, column=cols["Job Link"])
            if lc.value and job_key(str(lc.value))[1] != str(lc.value):   # tidy tracking junk in link
                lc.value, lc.hyperlink = j["Job Link"], j["Job Link"]
            continue
        row = ws.max_row + 1
        for h in HEADERS:
            src = "Date" if h == "Date Applied" else h
            c = ws.cell(row=row, column=cols[h], value=j[src])
            c.font = Font(name=FONT)
            if not j["confirmed"]:
                c.fill = verify_fill
        ws.cell(row=row, column=cols["Date Applied"]).number_format = "yyyy-mm-dd"
        link = ws.cell(row=row, column=cols["Job Link"])
        link.hyperlink = j["Job Link"]
        link.font = Font(name=FONT, color="0563C1", underline="single")
        existing_rows[k] = row
        added += 1

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    if not ws.data_validations.dataValidation:          # never clobber your own validations
        dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True)
        ws.add_data_validation(dv)
        s = get_column_letter(cols["Status"])
        dv.add(f"{s}2:{s}1000")
    return added, fixed


# --------------------------------- main --------------------------------------
def main():
    global INCLUDE_VIEWED_JOBS, ENABLE_SCRAPING
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", type=Path, default=DATA_DIR)
    ap.add_argument("--excel", type=Path, default=None)
    ap.add_argument("--no-scrape", action="store_true")
    ap.add_argument("--no-viewed", action="store_true")
    a = ap.parse_args()
    if a.no_scrape:
        ENABLE_SCRAPING = False
    if a.no_viewed:
        INCLUDE_VIEWED_JOBS = False

    print(f"Reading JSON from {a.data}")
    jobs = extract_jobs(load_history(a.data))
    n_conf = sum(j["confirmed"] for j in jobs)
    print(f"Found {len(jobs)} jobs ({n_conf} confirmed applied, {len(jobs) - n_conf} viewed only).")

    excel_path = a.excel or find_excel_path()
    try:
        wb, ws = open_or_create(excel_path)
    except PermissionError:
        sys.exit(f"Cannot open {excel_path}. Close it in Excel and run again.")

    cols = ensure_headers(ws)
    existing_rows, bad_keys = read_existing(ws, cols)
    # scrape only jobs that will be added, or existing rows with blank / junk names
    targets = [j for j in jobs if j["key"] not in existing_rows or j["key"] in bad_keys]
    if ENABLE_SCRAPING:
        enrich(targets)
    for j in targets:
        fill_from_url(j, last_resort=True)

    added, fixed = write_rows(ws, cols, jobs, existing_rows)
    try:
        wb.save(excel_path)
    except PermissionError:
        sys.exit(f"Cannot save {excel_path}. Close it in Excel and run again.")
    print(f"Done. Added {added} new rows, repaired {fixed} blank/junk cells. Saved to {excel_path}")


if __name__ == "__main__":
    main()