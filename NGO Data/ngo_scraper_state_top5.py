"""
NGO Data Scraper (interactive - state based)
==========================================
Scrapes ngosindia.org for a user-selected state and extracts data for the first 5 profiles.
Saves results to an Excel file.

Requirements:
  pip install requests beautifulsoup4 pandas openpyxl lxml
"""
import time
import re
from urllib.parse import urljoin, urlparse
import urllib.robotparser as robotparser

import requests
from bs4 import BeautifulSoup
import pandas as pd

BASE = "https://ngosindia.org"
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; NGOsIndia-Interactive/1.0)"}

def can_fetch(url):
    parsed = urlparse(url)
    robots_url = urljoin(f"{parsed.scheme}://{parsed.netloc}", "/robots.txt")
    rp = robotparser.RobotFileParser()
    try:
        rp.set_url(robots_url)
        rp.read()
        return rp.can_fetch(HEADERS["User-Agent"], url)
    except Exception:
        # If robots.txt can't be read, be conservative and return False
        return False

def safe_get(url, session, timeout=15):
    if not can_fetch(url):
        print(f"[robots] skipping (disallowed): {url}")
        return None, None
    try:
        r = session.get(url, headers=HEADERS, timeout=timeout)
        r.raise_for_status()
        return r.url, r.text
    except Exception as e:
        print(f"[error] failed to fetch {url}: {e}")
        return None, None

def find_emails(text):
    return list(set(re.findall(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text)))

def find_phones(text):
    phones = re.findall(r"(?:\+?\d{1,3}[\s-]?)?(?:\(?\d{2,4}\)?[\s-]?)?\d{5,10}", text)
    return list(set([p.strip() for p in phones if len(re.sub('[^0-9]', '', p)) >= 6]))

def extract_from_profile(html, page_url):
    soup = BeautifulSoup(html, "lxml")
    text = " ".join(soup.stripped_strings)

    # Name
    name = ""
    h1 = soup.find("h1")
    if h1:
        name = h1.get_text(strip=True)
    elif soup.title:
        name = soup.title.get_text(strip=True)

    # Contact person (heuristic)
    contact_person = ""
    m = re.search(r"Contact Person[:\s-]+([^\n<]{2,200})", text, flags=re.I)
    if m:
        contact_person = m.group(1).strip()

    # Address
    address = ""
    m = re.search(r"Add\.?[:\s-]+([^\n]{5,250})", text, flags=re.I)
    if m:
        address = m.group(1).strip()
    else:
        addr_tag = soup.find("address")
        if addr_tag:
            address = addr_tag.get_text(separator=" ", strip=True)

    # Purpose / services
    purpose = ""
    m = re.search(r"Purpose[:\s-]+([^\n]{5,500})", text, flags=re.I)
    if m:
        purpose = m.group(1).strip()
    else:
        m2 = re.search(r"Aims/Objectives/Mission[:\s-]+([^\n]{5,500})", text, flags=re.I)
        if m2:
            purpose = m2.group(1).strip()

    emails = find_emails(text)
    phones = find_phones(text)

    # website
    website = ""
    a_site = soup.find("a", href=True, text=re.compile(r"Website", flags=re.I))
    if a_site:
        website = a_site["href"]
    else:
        m = re.search(r"Website[:\s-]+(https?://\S+)", text, flags=re.I)
        if m:
            website = m.group(1).strip()

    return {
        "ngo_name": name,
        "page_url": page_url,
        "address": address,
        "purpose_or_services": purpose,
        "contact_person": contact_person,
        "contact_numbers": ", ".join(phones),
        "emails": ", ".join(emails),
        "website": website,
    }

def state_name_to_slug(state_name: str) -> str:
    s = state_name.strip().lower()
    s = re.sub(r"[^a-z0-9\s-]", "", s)
    s = re.sub(r"\s+", "-", s)
    # ngosindia uses pattern like '/andhra-pradesh-ngos/'
    return s + "-ngos"

def collect_ngo_links_from_state(state_page_url: str, session, delay=1.0):
    _, html = safe_get(state_page_url, session)
    if not html:
        return []
    soup = BeautifulSoup(html, "lxml")
    links = set()
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if href.startswith("/"):
            href = urljoin(BASE, href)
        # heuristic: profile links under the state listing commonly include '-ngos' in path
        if href.startswith(BASE) and re.search(r"/[-a-z0-9]+-ngos/[-a-z0-9]*/?", href):
            links.add(href)
    return sorted(links)

def interactive_scrape_top5():
    session = requests.Session()
    state = input("Which state do you want data for? (e.g. Andhra Pradesh) : ")
    if not state.strip():
        print("No state entered. Exiting.")
        return
    slug = state_name_to_slug(state)
    state_page = urljoin(BASE + '/', slug + '/')
    print(f"Constructed state page: {state_page}")

    if not can_fetch(state_page):
        print("The site's robots.txt disallows scraping this URL or robots.txt couldn't be read. Exiting.")
        return

    ngo_links = collect_ngo_links_from_state(state_page, session)
    if not ngo_links:
        # try alternative: state listing might be at '/state-slug/' (no '-ngos')
        alt_page = urljoin(BASE + '/', state.strip().lower().replace(' ', '-') + '/')
        print(f"No links found. Trying alternative state page: {alt_page}")
        ngo_links = collect_ngo_links_from_state(alt_page, session)
        if not ngo_links:
            print("Couldn't find NGO profile links for that state. Check spelling or provide a state page URL instead.")
            return

    print(f"Found {len(ngo_links)} profile links; will extract first 5.")
    to_scrape = ngo_links[:5]

    rows = []
    for i, link in enumerate(to_scrape, 1):
        print(f"[{i}/{len(to_scrape)}] Fetching: {link}")
        final, html = safe_get(link, session)
        if not html:
            print(f"  -> skipped {link}")
            continue
        rec = extract_from_profile(html, final)
        rows.append(rec)
        time.sleep(1.0)

    if not rows:
        print("No profiles scraped.")
        return

    df = pd.DataFrame(rows)
    out_file = f"ngos_{slug}_top5.xlsx"
    df.to_excel(out_file, index=False)
    print(f"Saved {len(df)} records to {out_file}")
    print(df)

if __name__ == "__main__":
    print("NGO scraper (interactive). This will ask for a state name and scrape top 5 profiles.")
    interactive_scrape_top5()
