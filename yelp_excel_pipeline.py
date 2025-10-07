import os, re, csv, json, time, random
import requests
from bs4 import BeautifulSoup
from urllib.parse import urlparse, quote_plus, parse_qs, unquote
from datetime import datetime
from openpyxl import Workbook, load_workbook

# ===========================
# Config
# ===========================
OUTPUT_LEADS = "scraped_contacts.csv"   # only rows with at least 1 email
OUTPUT_ALL   = "all_results.csv"        # all businesses (even without emails)
QUERIES_XLSX = "query_list.xlsx"
QUERIES_SHEET = "Queries"
YELP_HISTORY_FILE = "yelp_history.json"
MAX_YELP_RESULTS_PER_QUERY = 50
REQUEST_TIMEOUT = 15
SLEEP_BETWEEN_WEB_REQUESTS = (5.0, 10.0)  # polite random delay (seconds)

AGGREGATOR_BLOCKLIST = {
    "yelp.com","facebook.com","instagram.com","linkedin.com","twitter.com","tiktok.com",
    "google.com","bing.com","mapquest.com","apple.com","bbb.org","healthgrades.com",
    "yellowpages.com","3bestrated.com","threebestrated.com","carecredit.com","webmd.com"
}

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14_3) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.3 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; rv:122.0) Gecko/20100101 Firefox/122.0",
    "Mozilla/5.0 (iPhone; CPU iPhone OS 17_3 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.3 Mobile/15E148 Safari/604.1",
    "Mozilla/5.0 (Linux; Android 14; Pixel 7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Mobile Safari/537.36",
]
def headers():
    return {"User-Agent": random.choice(USER_AGENTS)}

ROLE_EMAILS = ("info@", "contact@", "support@", "hello@", "office@", "sales@")
JUNK_EMAIL_SUBSTR = ("example", "test@", "sentry", "wixpress", "email@address.com", "user@domain.com")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
OBFUSCATED = [
    re.compile(r"([A-Za-z0-9._%+\-]+)\s?\[at\]\s?([A-Za-z0-9.\-]+\.[A-Za-z]{2,})", re.I),
    re.compile(r"([A-Za-z0-9._%+\-]+)\(at\)([A-Za-z0-9.\-]+\.[A-Za-z]{2,})", re.I),
]

FIELDNAMES = [
    "company_name","phone","website","email1","email2","email3",
    "source","confidence","scraped_at","query_type","query_location"
]

# ===========================
# Yelp API
# ===========================
def get_yelp_api_key():
    key = os.getenv("YELP_API_KEY")
    if key:
        return key.strip()
    if os.path.exists("config.json"):
        try:
            with open("config.json", "r", encoding="utf-8") as f:
                cfg = json.load(f)
            if "YELP_API_KEY" in cfg and cfg["YELP_API_KEY"].strip():
                return cfg["YELP_API_KEY"].strip()
        except Exception as e:
            print("⚠️ Error reading config.json:", e)
    raise RuntimeError("YELP_API_KEY not found. Set it in env or config.json")

def yelp_search(term: str, location: str, limit: int = MAX_YELP_RESULTS_PER_QUERY):
    api_key = get_yelp_api_key()
    url = "https://api.yelp.com/v3/businesses/search"
    params = {"term": term, "location": location, "limit": limit}
    resp = requests.get(url, headers={"Authorization": f"Bearer {api_key}"}, params=params, timeout=REQUEST_TIMEOUT)
    if resp.status_code != 200:
        print(f"Yelp API error ({resp.status_code}) for '{term} | {location}': {resp.text[:180]}")
        return []
    data = resp.json()
    return data.get("businesses", [])

# ===========================
# History (Yelp business IDs)
# ===========================
def load_yelp_history():
    if os.path.exists(YELP_HISTORY_FILE):
        try:
            return set(json.load(open(YELP_HISTORY_FILE, "r", encoding="utf-8")))
        except Exception:
            return set()
    return set()

def save_yelp_history(history_set):
    json.dump(sorted(list(history_set)), open(YELP_HISTORY_FILE, "w", encoding="utf-8"))

# ===========================
# Excel queries
# ===========================
def ensure_queries_file():
    if os.path.exists(QUERIES_XLSX):
        return
    wb = Workbook()
    ws = wb.active
    ws.title = QUERIES_SHEET
    ws.append(["query_type", "query_location", "done", "run_date"])
    ws.append(["orthodontist", "Huntington Beach, CA", "FALSE", ""])
    ws.append(["IT asset disposal", "Los Angeles, CA", "FALSE", ""])
    ws.append(["electronics recycling", "Salt Lake City, UT", "FALSE", ""])
    wb.save(QUERIES_XLSX)
    print(f"Created starter {QUERIES_XLSX}.")

def get_next_unrun_query():
    ensure_queries_file()
    wb = load_workbook(QUERIES_XLSX)
    if QUERIES_SHEET not in wb.sheetnames:
        raise RuntimeError(f"Sheet '{QUERIES_SHEET}' not found in {QUERIES_XLSX}")
    ws = wb[QUERIES_SHEET]

    headers = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column+1)}
    required = ["query_type","query_location","done","run_date"]
    for r in required:
        if r not in headers:
            raise RuntimeError(f"Missing '{r}' column in {QUERIES_XLSX}/{QUERIES_SHEET}")

    for row in range(2, ws.max_row+1):
        done_val = (ws.cell(row=row, column=headers["done"]).value or "").strip().upper()
        if done_val not in ("TRUE","YES","Y"):
            qt = (ws.cell(row=row, column=headers["query_type"]).value or "").strip()
            ql = (ws.cell(row=row, column=headers["query_location"]).value or "").strip()
            wb.close()
            return qt, ql, row
    wb.close()
    return None, None, None

def mark_query_done(row_idx):
    wb = load_workbook(QUERIES_XLSX)
    ws = wb[QUERIES_SHEET]
    headers = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column+1)}
    ws.cell(row=row_idx, column=headers["done"]).value = "TRUE"
    ws.cell(row=row_idx, column=headers["run_date"]).value = datetime.now().strftime("%Y-%m-%d")
    wb.save(QUERIES_XLSX)
    wb.close()

# ===========================
# Website discovery via DuckDuckGo
# ===========================
def ddg_find_official_website(name: str, location: str):
    q = f"{name} {location}".strip()
    url = f"https://duckduckgo.com/html/?q={quote_plus(q)}"
    try:
        r = requests.get(url, headers=headers(), timeout=REQUEST_TIMEOUT)
        r.raise_for_status()
    except Exception as e:
        print("DuckDuckGo search failed:", e)
        return ""
    soup = BeautifulSoup(r.text, "html.parser")
    candidates = []
    for a in soup.select("a.result__a"):
        href = a.get("href")
        if not href:
            continue
        if "uddg=" in href:
            try:
                qs = parse_qs(urlparse(href).query)
                if "uddg" in qs:
                    candidates.append(unquote(qs["uddg"][0]))
            except Exception:
                continue
        elif href.startswith("http"):
            candidates.append(href)
    for cand in candidates:
        try:
            dom = urlparse(cand).netloc.lower().replace("www.", "")
            if dom and not any(b in dom for b in AGGREGATOR_BLOCKLIST):
                return cand
        except Exception:
            continue
    return ""

# ===========================
# Phone & email extraction
# ===========================
def normalize_phone(p: str):
    digits = re.sub(r"[^\d+]", "", p)
    if digits.startswith("+1") and len(digits) == 12:
        return digits
    if digits.startswith("1") and len(digits) == 11:
        return "+" + digits
    if len(digits) == 10:
        return "+1" + digits
    return None

def extract_phones(text: str):
    phones = set()
    for pat in (r"\(\d{3}\)\s?\d{3}[-.\s]?\d{4}",
                r"\d{3}[-.\s]?\d{3}[-.\s]?\d{4}",
                r"\+1[-.\s]?\d{3}[-.\s]?\d{3}[-.\s]?\d{4}"):
        for m in re.findall(pat, text):
            norm = normalize_phone(m)
            if norm:
                phones.add(norm)
    return sorted(phones)

def classify_emails(emails, site_domain):
    ranked = []
    for e in emails:
        ed = e.split("@")[-1].lower()
        is_same = site_domain in ed
        is_role = any(e.lower().startswith(r) for r in ROLE_EMAILS)
        score = (2 if is_same else 0) + (1 if is_role else 0)
        ranked.append((score, e))
    ranked.sort(reverse=True)
    return [e for _, e in ranked]

def scrape_site_for_emails(website_url: str):
    if not website_url:
        return [], []
    if not website_url.startswith("http"):
        website_url = "http://" + website_url

    site_domain = urlparse(website_url).netloc.lower().replace("www.", "")
    paths = [
        "/", "/contact", "/contact-us", "/about", "/about-us",
        "/team", "/staff", "/people", "/leadership",
        "/doctors", "/dentists", "/attorneys", "/lawyers",
        "/appointments", "/book", "/schedule"
    ]
    emails, phones = set(), set()

    for path in paths:
        url = website_url.rstrip("/") + path
        try:
            resp = requests.get(url, headers=headers(), timeout=REQUEST_TIMEOUT)
            if resp.status_code != 200:
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            text = soup.get_text(" ", strip=True)

            for a in soup.select("a[href^='mailto:']"):
                em = a.get("href", "").replace("mailto:", "").strip()
                if em and not any(b in em.lower() for b in JUNK_EMAIL_SUBSTR):
                    emails.add(em)
            for m in EMAIL_RE.findall(text):
                if not any(b in m.lower() for b in JUNK_EMAIL_SUBSTR):
                    emails.add(m)
            for rgx in OBFUSCATED:
                for user, dom in rgx.findall(text):
                    em = f"{user}@{dom}"
                    if not any(b in em.lower() for b in JUNK_EMAIL_SUBSTR):
                        emails.add(em)
            for p in extract_phones(text):
                phones.add(p)

            time.sleep(random.uniform(*SLEEP_BETWEEN_WEB_REQUESTS))
        except Exception:
            continue

    ranked = classify_emails(list(emails), site_domain)
    return ranked[:3], sorted(phones)

# ===========================
# CSV save (append + dedupe)
# ===========================
def save_rows(rows, outfn):
    existing = []
    if os.path.exists(outfn):
        with open(outfn, "r", encoding="utf-8", newline="") as f:
            existing = list(csv.DictReader(f))
    all_rows = existing + rows
    seen = set()
    deduped = []
    for r in all_rows:
        key = (r.get("website",""), r.get("email1",""))
        if key not in seen:
            deduped.append(r); seen.add(key)
    with open(outfn, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDNAMES)
        w.writeheader()
        w.writerows(deduped)
    print(f"✅ CSV updated → {outfn} (total rows: {len(deduped)})")

# ===========================
# Main
# ===========================
def main():
    qtype, qloc, row_idx = get_next_unrun_query()
    if not qtype:
        print("🎉 No pending queries.")
        return

    print(f"🔎 Running query → '{qtype}' in '{qloc}'")
    businesses = yelp_search(qtype, qloc, limit=MAX_YELP_RESULTS_PER_QUERY)
    print(f"   Yelp returned {len(businesses)} businesses")

    yelp_hist = load_yelp_history()
    run_rows_all, run_rows_leads = [], []

    for i, b in enumerate(businesses, 1):
        bid = b.get("id") or ""
        name = (b.get("name") or "").strip()
        loc = b.get("location", {}) or {}
        city = (loc.get("city") or "").strip()
        state = (loc.get("state") or "").strip()
        city_state = f"{city}, {state}".strip(", ")

        if bid and bid in yelp_hist:
            print(f"   [{i}/{len(businesses)}] {name} — already processed. Skipping.")
            continue

        website_url = ddg_find_official_website(name, city_state or qloc)
        print(f"   [{i}/{len(businesses)}] {name} → site: {website_url or 'N/A'}")

        emails, phones = [], []
        if website_url:
            emails, phones = scrape_site_for_emails(website_url)

        row = {
            "company_name": name,
            "phone": "; ".join(phones) if phones else (b.get("display_phone") or b.get("phone") or ""),
            "website": website_url or "",
            "email1": emails[0] if len(emails) > 0 else "",
            "email2": emails[1] if len(emails) > 1 else "",
            "email3": emails[2] if len(emails) > 2 else "",
            "source": "YelpAPI+DDG+SiteScrape",
            "confidence": "high" if emails or phones else "medium",
            "scraped_at": datetime.utcnow().isoformat(timespec="seconds"),
            "query_type": qtype,
            "query_location": qloc,
        }
        run_rows_all.append(row)
        if row["email1"]:
            run_rows_leads.append(row)
        if bid:
            yelp_hist.add(bid)
        time.sleep(random.uniform(*SLEEP_BETWEEN_WEB_REQUESTS))

    if run_rows_all:
        save_rows(run_rows_all, OUTPUT_ALL)
    if run_rows_leads:
        save_rows(run_rows_leads, OUTPUT_LEADS)

    mark_query_done(row_idx)
    save_yelp_history(yelp_hist)

    print(f"\nSummary: {len(run_rows_leads)} leads with emails (out of {len(run_rows_all)} businesses processed)")

if __name__ == "__main__":
    main()
