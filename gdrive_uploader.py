import gspread
import csv
from oauth2client.service_account import ServiceAccountCredentials
from urllib.parse import urlparse

CSV_FILE = "scraped_contacts.csv"
SPREADSHEET_NAME = "California Outreach"   # change if your sheet is named differently
WORKSHEET_NAME = "Test"

ROLE_PREFIXES = ("info@", "contact@", "support@", "hello@", "office@", "sales@")

def auth_gsheet():
    scope = ["https://spreadsheets.google.com/feeds",
             "https://www.googleapis.com/auth/drive"]
    creds = ServiceAccountCredentials.from_json_keyfile_name("service_account.json", scope)
    return gspread.authorize(creds)

def load_csv_rows():
    with open(CSV_FILE, "r", encoding="utf-8") as f:
        return list(csv.DictReader(f))

def best_email(row):
    emails = [row.get("email1",""), row.get("email2",""), row.get("email3","")]
    emails = [e.strip() for e in emails if e.strip()]
    if not emails:
        return ""
    website = row.get("website","").strip()
    site_domain = ""
    if website:
        try:
            site_domain = urlparse(website if website.startswith("http") else "http://"+website).netloc.lower().replace("www.","")
        except:
            pass
    def score(e):
        dom = e.split("@")[-1].lower()
        same = site_domain and site_domain in dom
        role = any(e.lower().startswith(r) for r in ROLE_PREFIXES)
        return (2 if same else 0) + (1 if role else 0)
    emails.sort(key=score, reverse=True)
    return emails[0]

def ensure_ws(sh, title):
    try:
        ws = sh.worksheet(title)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=1000, cols=2)
        ws.append_row(["Business Name", "Email"])
    return ws

def main():
    rows = load_csv_rows()
    gc = auth_gsheet()
    sh = gc.open(SPREADSHEET_NAME)
    ws = ensure_ws(sh, WORKSHEET_NAME)

    existing = {(row[0], row[1].lower()) for row in ws.get_all_values()[1:]}  # skip header
    added = 0
    for r in rows:
        name = r.get("company_name","").strip()
        email = best_email(r).lower()
        if not name or not email: continue
        if (name,email) in existing: continue
        ws.append_row([name,email])
        existing.add((name,email))
        added += 1
    print(f"✅ Added {added} new rows to '{WORKSHEET_NAME}' tab.")

if __name__ == "__main__":
    main()
