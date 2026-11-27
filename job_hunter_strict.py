import asyncio
from datetime import datetime
import os
from pathlib import Path
import re
from urllib.parse import quote_plus, urlparse
import pandas as pd
from playwright.async_api import async_playwright
import requests

# ==========================================
# 1. TELEGRAM CONFIGURATION (Pulled from GitHub Secrets)
# ==========================================
ENABLE_TELEGRAM = True
TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "")
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "")

# ==========================================
# 2. STRICT JOB SEARCH CONFIGURATION (KSA & GCC)
# ==========================================
EXCEL_FILE = Path("GCC_Pharma_CRO_Jobs.xlsx")

SEARCH_QUERIES = [
    "Clinical Research Coordinator",
    "Clinical Trial Coordinator",
    "Clinical Research Associate",
    "Clinical Trial Assistant",
    "Regulatory Affairs",
    "Medical Affairs",
    "Medical Science Liaison",
    "Pharmacovigilance",
    "Drug Safety",
    "Research and Development",
    "Clinical Scientist",
]

INCLUDE_PHRASES = [
    "clinical research",
    "clinical trial",
    "clinical trials",
    "clinical operations",
    "clinical study",
    "clinical data",
    "clinical scientist",
    "clinical pharmacist",
    "study coordinator",
    "site management",
    "regulatory affairs",
    "regulatory specialist",
    "regulatory associate",
    "regulatory officer",
    "medical affairs",
    "medical science liaison",
    "medical advisor",
    "medical information",
    "medical writer",
    "pharmacovigilance",
    "drug safety",
    "safety associate",
    "safety specialist",
    "research and development",
    "research & development",
    "r&d",
    "bioequivalence",
    "biomedical scientist",
]

# Additional hospital research/pharmacy titles accepted specifically on KFSHRC
KFSHRC_EXTRA_PHRASES = [
    "research coordinator",
    "research associate",
    "research assistant",
    "research specialist",
    "research scientist",
    "research fellow",
    "pharmacist",
]

INCLUDE_ACRONYMS = ["crc", "cra", "cta", "msl", "icra", "scra"]

CATEGORY_TITLE_BLACKLIST = {
    "clinical research",
    "quality & regulatory",
    "quality and regulatory",
    "research & development",
    "research and development",
    "sales & business development",
    "medical affairs",
    "regulatory affairs",
    "pharmacovigilance",
    "clinical trials",
    "view all jobs",
    "search jobs",
    "job opportunities",
    "careers",
    "apply now",
    "read more",
    "view details",
}

EXCLUDE_KEYWORDS = [
    "vice president",
    "vp ",
    "staff nurse",
    "registered nurse",
    "icu nurse",
    "nurse",
    "nursing",
    "midwife",
    "consultant physician",
    "consultant doctor",
    "physician",
    "surgeon",
    "dentist",
    "physiotherapist",
    "radiologist",
    "sonographer",
    "respiratory therapist",
    "lab technician",
    "laboratory technician",
    "phlebotomist",
    "sales representative",
    "medical representative",
    "account manager",
    "business development",
    "software",
    "developer",
    "data engineer",
    "network engineer",
    "it ",
    "accountant",
    "finance",
    "hr ",
    "human resources",
    "recruiter",
    "supply chain",
    "warehouse",
    "logistics",
    "driver",
    "cashier",
    "receptionist",
    "housekeeping",
    "security",
    "technician",
    "mechanic",
    "electrician",
]

NON_GCC_BLOCKLIST = [
    "france",
    "paris",
    "lyon",
    "united kingdom",
    "london",
    "germany",
    "berlin",
    "munich",
    "spain",
    "madrid",
    "barcelona",
    "italy",
    "milan",
    "rome",
    "united states",
    "usa",
    "canada",
    "india",
    "china",
    "japan",
    "singapore",
    "australia",
    "brazil",
    "poland",
    "netherlands",
    "switzerland",
    "belgium",
    "ireland",
]

BAD_URL_SEGMENTS = [
    "/about-us",
    "/about/",
    "/contact",
    "/privacy",
    "/terms",
    "/cookie",
    "/login",
    "/register",
    "/sign-in",
    "/search-results",
    "/search-jobs",
    "/category/",
    "/categories/",
    "/department/",
    "/departments/",
    "/location/",
    "/locations/",
    "/talent-community",
    "/saved-jobs",
    "/faq",
    "/blog",
    "/news",
]

DIRECT_PORTALS = [
    {
        "company": "KFSHRC (Riyadh)",
        "url": "https://www.kfshrc.edu.sa/en/careers/jobs-listing?filter=riyadh",
        "default_location": "Riyadh, Saudi Arabia",
        "is_kfshrc": True,
    },
    {
        "company": "KFSHRC (Jeddah)",
        "url": "https://www.kfshrc.edu.sa/en/careers/jobs-listing?filter=Jeddah",
        "default_location": "Jeddah, Saudi Arabia",
        "is_kfshrc": True,
    },
    {
        "company": "KFSHRC (Madinah)",
        "url": "https://www.kfshrc.edu.sa/en/careers/jobs-listing?filter=madinah",
        "default_location": "Madinah, Saudi Arabia",
        "is_kfshrc": True,
    },
    {
        "company": "Thermo Fisher / PPD (KSA)",
        "url": "https://jobs.thermofisher.com/global/en/search-results?keywords=clinical&location=Saudi%20Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Thermo Fisher / PPD (UAE)",
        "url": "https://jobs.thermofisher.com/global/en/search-results?keywords=clinical&location=United%20Arab%20Emirates",
        "default_location": "United Arab Emirates",
    },
    {
        "company": "GSK",
        "url": "https://jobs.gsk.com/en-gb/jobs?keywords=clinical%20OR%20medical%20OR%20regulatory&location=Saudi%20Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "AstraZeneca",
        "url": "https://careers.astrazeneca.com/search-jobs/Saudi%20Arabia/7684/2/102358/25/45/50/2",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "IQVIA (CRO)",
        "url": "https://jobs.iqvia.com/en/search-jobs/Saudi%20Arabia/24443/2/102358/25/45/50/2",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "ICON (CRO)",
        "url": "https://careers.iconplc.com/jobs?location=Saudi%20Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Parexel (CRO)",
        "url": "https://jobs.parexel.com/en/search-jobs/Saudi%20Arabia/877/2/102358/25/45/50/2",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Syneos Health (CRO)",
        "url": "https://www.syneoshealth.com/careers?location=Saudi+Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Roche",
        "url": "https://careers.roche.com/global/en/search-results?keywords=Saudi%20Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Sanofi",
        "url": "https://jobs.sanofi.com/en/search-jobs/Saudi%20Arabia/2649/2/102358/25/45/50/2",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Novartis",
        "url": "https://www.novartis.com/careers/career-search?search_api_fulltext=&country%5B0%5D=LOC_SA",
        "default_location": "Saudi Arabia",
    },
]


# ==========================================
# 3. STRICT URL, TITLE & LOCATION FILTERS
# ==========================================
def is_actual_job_url(href: str, portal_url: str, is_kfshrc: bool = False) -> bool:
    if not href:
        return False
    low = href.lower().split("#")[0].rstrip("/")
    portal_clean = portal_url.lower().split("#")[0].rstrip("/")

    if low == portal_clean or "page=" in low:
        return False

    if any(bad in low for bad in BAD_URL_SEGMENTS):
        return False

    parsed = urlparse(low)
    path = parsed.path.rstrip("/")
    query = parsed.query

    # Special handling for KFSHRC career portal URLs
    if is_kfshrc or "kfshrc.edu.sa" in low:
        if path.endswith("/careers") or path.endswith("/jobs-listing"):
            return False
        if "/careers/" in path:
            return True

    if re.search(
        r"/(clinical-research|quality-regulatory|research-and-development|sales|medical-affairs|regulatory-affairs)$",
        path,
    ):
        return False

    has_job_segment = bool(
        re.search(
            r"/(job|jobs|position|positions|requisition|opening|openings|vacancy|vacancies|job-detail|job-details|career-detail)/[^/]+",
            path,
        )
    )
    has_req_id = bool(re.search(r"(\d{3,}|jobid=|requisitionid=|gh_jid=|jk=|id=)", f"{path}?{query}"))

    return has_job_segment or has_req_id


def is_relevant_title(title: str, is_kfshrc: bool = False) -> bool:
    t = re.sub(r"\s+", " ", title).strip()
    low = t.lower()

    if len(low) < 6 or len(low) > 130:
        return False

    if low in CATEGORY_TITLE_BLACKLIST:
        return False

    if any(bad in low for bad in EXCLUDE_KEYWORDS):
        return False

    phrases = INCLUDE_PHRASES + (KFSHRC_EXTRA_PHRASES if is_kfshrc else [])
    phrase_match = any(phrase in low for phrase in phrases)
    acronym_match = any(re.search(rf"\b{acr}\b", low) for acr in INCLUDE_ACRONYMS)

    return phrase_match or acronym_match


def is_not_foreign_location(location_text: str, extra_context: str = "") -> bool:
    combined = f" {location_text} {extra_context} ".lower()
    for blocked in NON_GCC_BLOCKLIST:
        if re.search(rf"\b{re.escape(blocked)}\b", combined):
            return False
    return True


def send_telegram_alert(new_jobs: list[dict]):
    if not ENABLE_TELEGRAM:
        return
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("[WARN] TELEGRAM_BOT_TOKEN or TELEGRAM_CHAT_ID secret is missing. Skipping Telegram alert.")
        return

    api_url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    today = datetime.now().strftime("%Y-%m-%d")

    header = f"<b>KSA & GCC Pharma/CRO Job Alert ({today})</b>\nFound <b>{len(new_jobs)}</b> new matching roles:\n\n"
    chunks = []
    current_msg = header

    for idx, job in enumerate(new_jobs, start=1):
        safe_title = job["Job Title"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        safe_comp = job["Company"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        entry = (
            f"<b>{idx}. {safe_title}</b>\n"
            f"{safe_comp} | {job['Location']}\n"
            f"<a href=\"{job['Apply Link']}\">Apply Here</a>\n\n"
        )
        if len(current_msg) + len(entry) > 3800:
            chunks.append(current_msg)
            current_msg = entry
        else:
            current_msg += entry

    if current_msg.strip():
        chunks.append(current_msg)

    for chunk in chunks:
        resp = requests.post(
            api_url,
            json={
                "chat_id": TELEGRAM_CHAT_ID,
                "text": chunk.strip(),
                "parse_mode": "HTML",
                "disable_web_page_preview": True,
            },
            timeout=15,
        )
        if resp.status_code == 200:
            print("[TELEGRAM] Sent job alert batch successfully.")
        else:
            print(f"[TELEGRAM ERROR] {resp.status_code}: {resp.text}")


def load_existing_jobs() -> pd.DataFrame:
    if EXCEL_FILE.exists():
        return pd.read_excel(EXCEL_FILE)
    return pd.DataFrame(
        columns=[
            "Date Found",
            "Status",
            "Source",
            "Company",
            "Job Title",
            "Location",
            "Apply Link",
        ]
    )


def save_and_notify(new_records: list[dict]):
    df_existing = load_existing_jobs()
    existing_keys = set(
        zip(
            df_existing["Job Title"].astype(str).str.lower(),
            df_existing["Apply Link"].astype(str),
        )
    )

    unique_new = []
    for rec in new_records:
        key = (rec["Job Title"].lower(), rec["Apply Link"])
        if key not in existing_keys:
            existing_keys.add(key)
            unique_new.append(rec)

    if not unique_new:
        print("\n[INFO] Scan complete. No brand-new GCC postings found today.")
        return

    df_new = pd.DataFrame(unique_new)
    df_combined = pd.concat([df_new, df_existing], ignore_index=True)

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df_combined.to_excel(writer, index=False, sheet_name="GCC Target Jobs")
        ws = writer.sheets["GCC Target Jobs"]
        widths = {
            "A": 14,
            "B": 12,
            "C": 18,
            "D": 24,
            "E": 45,
            "F": 24,
            "G": 55,
        }
        for col, width in widths.items():
            ws.column_dimensions[col].width = width

    print(f"\n[SUCCESS] Added {len(unique_new)} NEW KSA/GCC jobs to {EXCEL_FILE.resolve()}")
    send_telegram_alert(unique_new)


# ==========================================
# 4. SCRAPER ENGINES
# ==========================================
async def scrape_linkedin(page) -> list[dict]:
    results = []
    print("[1/4] Scanning LinkedIn Jobs (Saudi Arabia & UAE)...")
    for loc_query in ["Saudi Arabia", "United Arab Emirates"]:
        for query in SEARCH_QUERIES:
            url = f"https://www.linkedin.com/jobs/search/?keywords={quote_plus(query)}&location={quote_plus(loc_query)}&f_TPR=r604800"
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=25000)
                await page.wait_for_timeout(2500)
                cards = await page.query_selector_all("div.base-card")
                for card in cards[:15]:
                    title_el = await card.query_selector("h3.base-search-card__title")
                    comp_el = await card.query_selector("h4.base-search-card__subtitle")
                    loc_el = await card.query_selector("span.job-search-card__location")
                    link_el = await card.query_selector("a.base-card__full-link")

                    if title_el and link_el:
                        title = (await title_el.inner_text()).strip()
                        company = (
                            (await comp_el.inner_text()).strip()
                            if comp_el
                            else "LinkedIn Listing"
                        )
                        loc = (
                            (await loc_el.inner_text()).strip()
                            if loc_el
                            else loc_query
                        )
                        link = (await link_el.get_attribute("href") or "").split("?")[0]

                        if (
                            is_relevant_title(title)
                            and is_not_foreign_location(loc, title)
                            and link
                        ):
                            results.append({
                                "Date Found": datetime.now().strftime("%Y-%m-%d"),
                                "Status": "New",
                                "Source": "LinkedIn",
                                "Company": company,
                                "Job Title": title,
                                "Location": loc,
                                "Apply Link": link,
                            })
            except Exception as e:
                print(f"   -> LinkedIn '{query}' ({loc_query}) skipped ({e})")
    return results


async def scrape_indeed_ksa(page) -> list[dict]:
    results = []
    print("[2/4] Scanning Indeed Saudi Arabia (sa.indeed.com)...")
    for query in SEARCH_QUERIES[:6]:
        url = f"https://sa.indeed.com/jobs?q={quote_plus(query)}&l=Saudi+Arabia&fromage=7"
        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=25000)
            await page.wait_for_timeout(3500)
            links = await page.query_selector_all("a[data-jk]")
            for a in links[:15]:
                title = (await a.inner_text()).strip()
                href = await a.get_attribute("href") or ""
                full_link = (
                    f"https://sa.indeed.com{href}"
                    if href.startswith("/")
                    else href
                )
                if (
                    is_relevant_title(title)
                    and is_not_foreign_location(title)
                    and full_link
                ):
                    results.append({
                        "Date Found": datetime.now().strftime("%Y-%m-%d"),
                        "Status": "New",
                        "Source": "Indeed KSA",
                        "Company": "See Posting",
                        "Job Title": title,
                        "Location": "Saudi Arabia",
                        "Apply Link": full_link,
                    })
        except Exception as e:
            print(f"   -> Indeed query '{query}' skipped ({e})")
    return results


async def scrape_bayt_gcc(page) -> list[dict]:
    results = []
    print("[3/4] Scanning Bayt.com (Saudi Arabia & UAE)...")
    bayt_queries = [
        "clinical-research",
        "regulatory-affairs",
        "medical-affairs",
        "pharmacovigilance",
        "research-and-development",
    ]
    for country_slug, country_label in [
        ("saudi-arabia", "Saudi Arabia"),
        ("uae", "United Arab Emirates"),
    ]:
        for query in bayt_queries:
            url = f"https://www.bayt.com/en/{country_slug}/jobs/{query}-jobs/"
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=25000)
                await page.wait_for_timeout(2500)
                items = await page.query_selector_all("li[data-js-job]")
                for item in items[:15]:
                    a = await item.query_selector("h2 a")
                    comp_el = await item.query_selector("b.jb-company")
                    loc_el = await item.query_selector("div.jb-loc")
                    if a:
                        title = (await a.inner_text()).strip()
                        href = await a.get_attribute("href") or ""
                        full_link = (
                            f"https://www.bayt.com{href}"
                            if href.startswith("/")
                            else href
                        )
                        company = (
                            (await comp_el.inner_text()).strip()
                            if comp_el
                            else "Bayt Employer"
                        )
                        loc = (
                            (await loc_el.inner_text()).strip()
                            if loc_el
                            else country_label
                        )
                        if (
                            is_relevant_title(title)
                            and is_not_foreign_location(loc, title)
                            and full_link
                        ):
                            results.append({
                                "Date Found": datetime.now().strftime("%Y-%m-%d"),
                                "Status": "New",
                                "Source": "Bayt.com",
                                "Company": company,
                                "Job Title": title,
                                "Location": loc,
                                "Apply Link": full_link,
                            })
            except Exception as e:
                print(f"   -> Bayt '{query}' ({country_label}) skipped ({e})")
    return results


async def scrape_direct_portals(page) -> list[dict]:
    results = []
    print(
        "[4/4] Scanning KFSHRC (Riyadh, Jeddah, Madinah) & Direct Pharma/CRO Portals..."
    )
    for portal in DIRECT_PORTALS:
        is_kfshrc = portal.get("is_kfshrc", False)
        try:
            await page.goto(
                portal["url"],
                wait_until="networkidle" if is_kfshrc else "domcontentloaded",
                timeout=45000,
            )
            await page.wait_for_timeout(6000 if is_kfshrc else 4500)
            if is_kfshrc:
                await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                await page.wait_for_timeout(2000)

            anchors = await page.query_selector_all("a[href]")
            for a in anchors:
                title = re.sub(r"\s+", " ", (await a.inner_text())).strip()
                href = await a.get_attribute("href") or ""
                if not href or href.startswith("#") or "javascript:" in href:
                    continue
                if href.startswith("/"):
                    base = "/".join(portal["url"].split("/")[:3])
                    href = f"{base}{href}"

                if not is_actual_job_url(href, portal["url"], is_kfshrc=is_kfshrc):
                    continue

                card_text = await a.evaluate(
                    """el => {
                        const card = el.closest('li, tr, article, div[class*="job"], div[class*="card"]');
                        const raw = card ? card.innerText : (el.parentElement ? el.parentElement.innerText : '');
                        return raw.slice(0, 300);
                    }"""
                )
                card_text_clean = re.sub(r"\s+", " ", card_text or "").strip()

                # If anchor text is generic (e.g., "Apply" or "Details"), extract title from card_text
                if title.lower() in {"apply", "apply now", "details", "view", "more"} and card_text_clean:
                    first_line = card_text.splitlines()[0].strip() if card_text else ""
                    if first_line:
                        title = first_line

                if is_relevant_title(title, is_kfshrc=is_kfshrc) and is_not_foreign_location(
                    card_text_clean, f"{title} {href}"
                ):
                    detected_loc = portal["default_location"]
                    for term in [
                        "Riyadh",
                        "Jeddah",
                        "Dammam",
                        "Khobar",
                        "Madinah",
                        "Medina",
                        "Saudi Arabia",
                        "Dubai",
                        "Abu Dhabi",
                        "United Arab Emirates",
                        "Qatar",
                        "Doha",
                        "Kuwait",
                        "Bahrain",
                        "Oman",
                    ]:
                        if term.lower() in card_text_clean.lower():
                            detected_loc = term
                            break

                    results.append({
                        "Date Found": datetime.now().strftime("%Y-%m-%d"),
                        "Status": "New",
                        "Source": "Direct Career Site",
                        "Company": portal["company"],
                        "Job Title": title,
                        "Location": detected_loc,
                        "Apply Link": href,
                    })
        except Exception as e:
            print(f"   -> {portal['company']} skipped ({e})")
    return results


# ==========================================
# 5. MAIN RUNNER
# ==========================================
async def main():
    print("=== Starting Cloud KSA & GCC Pharma/CRO/KFSHRC Job Hunter ===")
    all_found = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1366, "height": 768},
        )
        page = await context.new_page()

        all_found.extend(await scrape_linkedin(page))
        all_found.extend(await scrape_indeed_ksa(page))
        all_found.extend(await scrape_bayt_gcc(page))
        all_found.extend(await scrape_direct_portals(page))

        await browser.close()

    save_and_notify(all_found)


if __name__ == "__main__":
    asyncio.run(main())
