import asyncio
from datetime import datetime
import json
import os
from pathlib import Path
import re
import time
from urllib.parse import quote_plus, urlparse, urlsplit, urlunsplit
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
# 2. SAUDI-ONLY JOB SEARCH CONFIGURATION
# ==========================================
EXCEL_FILE = Path("KSA_Pharma_CRO_Jobs.xlsx")
SEEN_JOBS_FILE = Path("seen_jobs.json")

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

# Additional hospital/research-center titles accepted on Saudi research institutions
RESEARCH_INSTITUTION_EXTRA_PHRASES = [
    "research coordinator",
    "research associate",
    "research assistant",
    "research specialist",
    "research scientist",
    "research fellow",
    "pharmacist",
]

INCLUDE_ACRONYMS = ["crc", "cra", "cta", "msl", "icra", "scra"]

APPLY_BUTTON_LABELS = {
    "apply",
    "apply now",
    "apply here",
    "apply online",
    "apply for this job",
    "apply for job",
    "view details",
    "job details",
    "view job",
}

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
    "apply",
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

# Strict Saudi-only enforcement: block UAE/GCC neighbors and all non-Saudi countries
NON_KSA_BLOCKLIST = [
    "united arab emirates",
    "uae",
    "dubai",
    "abu dhabi",
    "sharjah",
    "ajman",
    "qatar",
    "doha",
    "kuwait",
    "bahrain",
    "manama",
    "oman",
    "muscat",
    "egypt",
    "cairo",
    "giza",
    "jordan",
    "amman",
    "lebanon",
    "beirut",
    "tunisia",
    "tunis",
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

KSA_LOCATION_TERMS = [
    "saudi arabia",
    "saudi",
    "ksa",
    "riyadh",
    "jeddah",
    "dammam",
    "khobar",
    "al khobar",
    "dhahran",
    "jubail",
    "madinah",
    "medina",
    "makkah",
    "mecca",
    "taif",
    "tabuk",
    "abha",
    "khamis mushait",
    "qassim",
    "buraidah",
    "hail",
    "jazan",
    "jizan",
    "najran",
    "yanbu",
    "neom",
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

GENERIC_COMPANY_NAMES = {
    "",
    "see posting",
    "linkedin listing",
    "bayt employer",
    "unknown",
    "n/a",
}

# ==========================================
# DIRECT PORTALS: SAUDI RESEARCH CENTERS, GLOBAL & LOCAL CROs, PHARMA
# ==========================================
DIRECT_PORTALS = [
    # --- Saudi Medical Research Centers & Academic Hospitals ---
    {
        "company": "KFSHRC (Riyadh)",
        "url": "https://www.kfshrc.edu.sa/en/careers/jobs-listing?filter=riyadh",
        "default_location": "Riyadh, Saudi Arabia",
        "is_research_inst": True,
    },
    {
        "company": "KFSHRC (Jeddah)",
        "url": "https://www.kfshrc.edu.sa/en/careers/jobs-listing?filter=Jeddah",
        "default_location": "Jeddah, Saudi Arabia",
        "is_research_inst": True,
    },
    {
        "company": "KFSHRC (Madinah)",
        "url": "https://www.kfshrc.edu.sa/en/careers/jobs-listing?filter=madinah",
        "default_location": "Madinah, Saudi Arabia",
        "is_research_inst": True,
    },
    {
        "company": "KAIMRC / MNGHA (Saudi Arabia)",
        "url": "https://careers.mngha.med.sa/en/saudi-arabia/jobs/",
        "default_location": "Riyadh, Saudi Arabia",
        "is_research_inst": True,
    },
    # --- Global CROs Operating in Saudi Arabia ---
    {
        "company": "IQVIA (CRO)",
        "url": "https://jobs.iqvia.com/en/search-jobs/Saudi%20Arabia/24443/2/102358/25/45/50/2",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Thermo Fisher / PPD (CRO)",
        "url": "https://jobs.thermofisher.com/global/en/search-results?keywords=clinical&location=Saudi%20Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "ICON plc (CRO)",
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
        "company": "Fortrea (CRO)",
        "url": "https://careers.fortrea.com/us/en/search-results?keywords=Saudi%20Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "Medpace (CRO)",
        "url": "https://careers.medpace.com/jobs?location=Saudi%20Arabia",
        "default_location": "Saudi Arabia",
    },
    {
        "company": "PSI CRO",
        "url": "https://psi-cro.com/careers-filter/",
        "default_location": "Saudi Arabia",
        "require_explicit_ksa": True,
    },
    # --- Saudi & Regional CROs ---
    {
        "company": "ArabMed CRO (Riyadh)",
        "url": "https://arabmedcro.com/",
        "default_location": "Riyadh, Saudi Arabia",
        "is_research_inst": True,
    },
    {
        "company": "Takhassusi Bio-Medical CRO (TBM-CRO)",
        "url": "https://www.kfshi.com.sa/en-sa/CRO",
        "default_location": "Riyadh, Saudi Arabia",
        "is_research_inst": True,
    },
    {
        "company": "Sala CRO (Riyadh)",
        "url": "https://sala-cro.sa/",
        "default_location": "Riyadh, Saudi Arabia",
        "is_research_inst": True,
    },
    {
        "company": "Evidance CRO (Saudi Arabia)",
        "url": "https://evidance.org.sa/",
        "default_location": "Saudi Arabia",
        "is_research_inst": True,
    },
    # --- Major Biopharma in Saudi Arabia ---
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
# 3. DEDUPLICATION, NORMALIZATION & FILTERS
# ==========================================
def clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def escape_html(text: str) -> str:
    return (
        str(text or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def normalize_url(url: str) -> str:
    if not url:
        return ""
    raw = url.strip()
    parts = urlsplit(raw)
    scheme = (parts.scheme or "https").lower()
    netloc = parts.netloc.lower()
    path = re.sub(r"/+$", "", parts.path)

    # Preserve essential job ID query keys (such as Indeed's jk= or jobId=) while dropping tracking noise
    keep_params = []
    if parts.query:
        for pair in parts.query.split("&"):
            key = pair.split("=")[0].lower()
            if key in {"jk", "jobid", "requisitionid", "gh_jid", "id"}:
                keep_params.append(pair)
    clean_query = "&".join(sorted(keep_params))
    return urlunsplit((scheme, netloc, path, clean_query, ""))


def make_job_keys(title: str, company: str, link: str) -> set[str]:
    """Generate multiple canonical keys so the same job is caught even if URL or company text shifts."""
    norm_title = re.sub(r"[^a-z0-9]+", " ", clean_text(title).lower()).strip()
    norm_comp = re.sub(r"[^a-z0-9]+", " ", clean_text(company).lower()).strip()
    norm_link = normalize_url(link)

    keys = set()
    if norm_link:
        keys.add(f"url::{norm_link}::{norm_title}")
    if norm_comp and clean_text(company).lower() not in GENERIC_COMPANY_NAMES:
        keys.add(f"comp::{norm_comp}::{norm_title}")
    if not keys and norm_title:
        keys.add(f"title::{norm_title}")
    return keys


def is_actual_job_url(href: str, portal_url: str, is_research_inst: bool = False) -> bool:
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

    if "kfshrc.edu.sa" in low:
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
            r"/(job|jobs|position|positions|requisition|opening|openings|vacancy|vacancies|job-detail|job-details|career-detail|careers)/[^/]+",
            path,
        )
    )
    has_req_id = bool(re.search(r"(\d{3,}|jobid=|requisitionid=|gh_jid=|jk=|id=)", f"{path}?{query}"))

    return has_job_segment or has_req_id


def is_relevant_title(title: str, is_research_inst: bool = False) -> bool:
    t = clean_text(title)
    low = t.lower()

    if len(low) < 6 or len(low) > 130:
        return False

    if low in CATEGORY_TITLE_BLACKLIST:
        return False

    if any(bad in low for bad in EXCLUDE_KEYWORDS):
        return False

    phrases = INCLUDE_PHRASES + (RESEARCH_INSTITUTION_EXTRA_PHRASES if is_research_inst else [])
    phrase_match = any(phrase in low for phrase in phrases)
    acronym_match = any(re.search(rf"\b{acr}\b", low) for acr in INCLUDE_ACRONYMS)

    return phrase_match or acronym_match


def is_saudi_only_location(
    location_text: str, extra_context: str = "", require_explicit_ksa: bool = False
) -> bool:
    """Reject any non-Saudi country/city; optionally require an explicit Saudi city/country keyword."""
    combined = f" {location_text} {extra_context} ".lower()
    for blocked in NON_KSA_BLOCKLIST:
        if re.search(rf"\b{re.escape(blocked)}\b", combined):
            return False

    if require_explicit_ksa:
        return any(re.search(rf"\b{re.escape(ksa)}\b", combined) for ksa in KSA_LOCATION_TERMS)

    return True


def detect_ksa_city(text: str, default_loc: str) -> str:
    for term in [
        "Riyadh",
        "Jeddah",
        "Dammam",
        "Al Khobar",
        "Khobar",
        "Dhahran",
        "Jubail",
        "Madinah",
        "Medina",
        "Makkah",
        "Mecca",
        "Taif",
        "Tabuk",
        "Abha",
        "Qassim",
        "Buraidah",
        "Hail",
        "Jazan",
        "Najran",
        "Yanbu",
        "NEOM",
        "Saudi Arabia",
    ]:
        if re.search(rf"\b{re.escape(term.lower())}\b", text.lower()):
            return term
    return default_loc


def classify_track(title: str) -> str:
    """Group jobs into clean functional categories for Telegram formatting."""
    low = title.lower()
    if any(k in low for k in ["pharmacovigilance", "drug safety", "safety"]):
        return "Pharmacovigilance & Drug Safety"
    if any(k in low for k in ["regulatory"]):
        return "Regulatory Affairs"
    if any(k in low for k in ["medical affairs", "medical science liaison", "msl", "medical advisor", "medical information", "medical writer"]):
        return "Medical Affairs"
    if any(k in low for k in ["clinical", "study coordinator", "site management", "crc", "cra", "cta", "bioequivalence"]):
        return "Clinical Research & Operations"
    return "R&D / Research & Pharmacy"


# ==========================================
# 4. TELEGRAM FORMATTING & PERSISTENT STORAGE
# ==========================================
def send_telegram_alert(new_jobs: list[dict]):
    if not ENABLE_TELEGRAM:
        return
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("[WARN] TELEGRAM_BOT_TOKEN or TELEGRAM_CHAT_ID secret is missing. Skipping Telegram alert.")
        return

    api_url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    today = datetime.now().strftime("%Y-%m-%d")

    # Group jobs by functional track, prioritizing Direct Career Sites inside each group
    grouped: dict[str, list[dict]] = {}
    for job in new_jobs:
        track = classify_track(job.get("Job Title", ""))
        grouped.setdefault(track, []).append(job)

    track_order = [
        "Clinical Research & Operations",
        "Pharmacovigilance & Drug Safety",
        "Regulatory Affairs",
        "Medical Affairs",
        "R&D / Research & Pharmacy",
    ]

    header = (
        f"🇸🇦 <b>KSA Pharma &amp; CRO Job Digest</b>\n"
        f"📅 <code>{today}</code>  •  <b>{len(new_jobs)}</b> new role(s)\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
    )

    chunks = []
    current_msg = header
    counter = 1

    for track in track_order:
        jobs_in_track = grouped.get(track, [])
        if not jobs_in_track:
            continue

        jobs_in_track.sort(
            key=lambda j: (0 if "Direct" in str(j.get("Source", "")) else 1, str(j.get("Company", "")))
        )

        section_header = f"📌 <b>{escape_html(track.upper())}</b> ({len(jobs_in_track)})\n\n"
        if len(current_msg) + len(section_header) > 3700:
            chunks.append(current_msg.rstrip())
            current_msg = section_header
        else:
            current_msg += section_header

        for job in jobs_in_track:
            safe_title = escape_html(job.get("Job Title", ""))
            safe_comp = escape_html(job.get("Company", ""))
            safe_loc = escape_html(job.get("Location", "Saudi Arabia"))
            safe_src = escape_html(job.get("Source", ""))
            raw_link = str(job.get("Apply Link", "")).strip()

            is_direct = "Direct" in safe_src
            badge = "⭐ Direct Portal" if is_direct else safe_src

            link_part = (
                f'🔗 <a href="{escape_html(raw_link)}">View &amp; Apply</a>'
                if raw_link.startswith(("http://", "https://"))
                else "🔗 Check career page"
            )

            entry = (
                f"<b>{counter}. {safe_title}</b>\n"
                f"🏢 {safe_comp}  •  📍 {safe_loc}\n"
                f"🏷 <i>{badge}</i>  |  {link_part}\n\n"
            )
            counter += 1

            if len(current_msg) + len(entry) > 3800:
                chunks.append(current_msg.rstrip())
                current_msg = f"📌 <b>{escape_html(track.upper())} (cont.)</b>\n\n{entry}"
            else:
                current_msg += entry

    if current_msg.strip():
        chunks.append(current_msg.rstrip())

    for i, chunk in enumerate(chunks):
        resp = requests.post(
            api_url,
            json={
                "chat_id": TELEGRAM_CHAT_ID,
                "text": chunk,
                "parse_mode": "HTML",
                "disable_web_page_preview": True,
            },
            timeout=15,
        )
        if resp.status_code == 200:
            print(f"[TELEGRAM] Sent job alert batch {i + 1}/{len(chunks)} successfully.")
        else:
            print(f"[TELEGRAM ERROR] {resp.status_code}: {resp.text}")
        if i < len(chunks) - 1:
            time.sleep(0.25)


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


def load_seen_keys(df_existing: pd.DataFrame) -> set[str]:
    seen = set()

    # Load from JSON history file if present
    if SEEN_JOBS_FILE.exists():
        try:
            data = json.loads(SEEN_JOBS_FILE.read_text(encoding="utf-8"))
            if isinstance(data, list):
                seen.update(str(k) for k in data)
        except Exception as e:
            print(f"[WARN] Could not read {SEEN_JOBS_FILE}: {e}")

    # Also build keys from existing Excel rows so old history is respected
    for _, row in df_existing.iterrows():
        seen.update(
            make_job_keys(
                str(row.get("Job Title", "")),
                str(row.get("Company", "")),
                str(row.get("Apply Link", "")),
            )
        )
    return seen


def save_seen_keys(seen: set[str]):
    SEEN_JOBS_FILE.write_text(
        json.dumps(sorted(seen), indent=2, ensure_ascii=False),
        encoding="utf-8",
    )


def save_and_notify(new_records: list[dict]):
    df_existing = load_existing_jobs()
    existing_keys = load_seen_keys(df_existing)

    # Prefer Direct Career Site entries first if the same role appears on both a direct site and a job board
    ordered_records = sorted(
        new_records,
        key=lambda r: 0 if "Direct" in str(r.get("Source", "")) else 1,
    )

    unique_new = []
    for rec in ordered_records:
        rec["Job Title"] = clean_text(rec.get("Job Title", ""))
        rec["Company"] = clean_text(rec.get("Company", ""))
        rec["Location"] = clean_text(rec.get("Location", ""))
        rec["Apply Link"] = str(rec.get("Apply Link", "")).strip()

        keys = make_job_keys(rec["Job Title"], rec["Company"], rec["Apply Link"])
        if keys & existing_keys:
            continue

        existing_keys.update(keys)
        unique_new.append(rec)

    # Always persist seen keys so deduplication state stays up to date
    save_seen_keys(existing_keys)

    if not unique_new:
        print("\n[INFO] Scan complete. No brand-new Saudi Arabia postings found today.")
        return

    df_new = pd.DataFrame(unique_new)
    df_combined = pd.concat([df_new, df_existing], ignore_index=True)

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df_combined.to_excel(writer, index=False, sheet_name="KSA Target Jobs")
        ws = writer.sheets["KSA Target Jobs"]
        widths = {
            "A": 14,
            "B": 12,
            "C": 18,
            "D": 26,
            "E": 45,
            "F": 24,
            "G": 55,
        }
        for col, width in widths.items():
            ws.column_dimensions[col].width = width

    print(f"\n[SUCCESS] Added {len(unique_new)} NEW Saudi Arabia jobs to {EXCEL_FILE.resolve()}")
    send_telegram_alert(unique_new)


# ==========================================
# 5. SAUDI-ONLY SCRAPER ENGINES
# ==========================================
async def scrape_linkedin_ksa(context) -> list[dict]:
    results = []
    print("[1/5] Scanning LinkedIn Jobs (Saudi Arabia Only)...")
    page = await context.new_page()
    try:
        for query in SEARCH_QUERIES:
            url = f"https://www.linkedin.com/jobs/search/?keywords={quote_plus(query)}&location=Saudi%20Arabia&f_TPR=r604800"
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
                        title = clean_text(await title_el.inner_text())
                        company = (
                            clean_text(await comp_el.inner_text())
                            if comp_el
                            else "LinkedIn Listing"
                        )
                        loc = (
                            clean_text(await loc_el.inner_text())
                            if loc_el
                            else "Saudi Arabia"
                        )
                        link = (await link_el.get_attribute("href") or "").split("?")[0]

                        if (
                            is_relevant_title(title)
                            and is_saudi_only_location(loc, title, require_explicit_ksa=True)
                            and link
                        ):
                            results.append({
                                "Date Found": datetime.now().strftime("%Y-%m-%d"),
                                "Status": "New",
                                "Source": "LinkedIn KSA",
                                "Company": company,
                                "Job Title": title,
                                "Location": loc,
                                "Apply Link": link,
                            })
            except Exception as e:
                print(f"   -> LinkedIn '{query}' skipped ({e})")
    finally:
        await page.close()
    return results


async def scrape_indeed_ksa(context) -> list[dict]:
    results = []
    print("[2/5] Scanning Indeed Saudi Arabia (sa.indeed.com)...")
    page = await context.new_page()
    try:
        for query in SEARCH_QUERIES[:6]:
            url = f"https://sa.indeed.com/jobs?q={quote_plus(query)}&l=Saudi+Arabia&fromage=7"
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=25000)
                await page.wait_for_timeout(3500)
                links = await page.query_selector_all("a[data-jk]")
                for a in links[:15]:
                    title = clean_text(await a.inner_text())
                    href = await a.get_attribute("href") or ""
                    full_link = (
                        f"https://sa.indeed.com{href}"
                        if href.startswith("/")
                        else href
                    )
                    if (
                        is_relevant_title(title)
                        and is_saudi_only_location("Saudi Arabia", title)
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
    finally:
        await page.close()
    return results


async def scrape_bayt_ksa(context) -> list[dict]:
    results = []
    print("[3/5] Scanning Bayt.com (Saudi Arabia Only)...")
    bayt_queries = [
        "clinical-research",
        "regulatory-affairs",
        "medical-affairs",
        "pharmacovigilance",
        "research-and-development",
    ]
    page = await context.new_page()
    try:
        for query in bayt_queries:
            url = f"https://www.bayt.com/en/saudi-arabia/jobs/{query}-jobs/"
            try:
                await page.goto(url, wait_until="domcontentloaded", timeout=25000)
                await page.wait_for_timeout(2500)
                items = await page.query_selector_all("li[data-js-job]")
                for item in items[:15]:
                    a = await item.query_selector("h2 a")
                    comp_el = await item.query_selector("b.jb-company")
                    loc_el = await item.query_selector("div.jb-loc")
                    if a:
                        title = clean_text(await a.inner_text())
                        href = await a.get_attribute("href") or ""
                        full_link = (
                            f"https://www.bayt.com{href}"
                            if href.startswith("/")
                            else href
                        )
                        company = (
                            clean_text(await comp_el.inner_text())
                            if comp_el
                            else "Bayt Employer"
                        )
                        loc = (
                            clean_text(await loc_el.inner_text())
                            if loc_el
                            else "Saudi Arabia"
                        )
                        if (
                            is_relevant_title(title)
                            and is_saudi_only_location(loc, title, require_explicit_ksa=True)
                            and full_link
                        ):
                            results.append({
                                "Date Found": datetime.now().strftime("%Y-%m-%d"),
                                "Status": "New",
                                "Source": "Bayt KSA",
                                "Company": company,
                                "Job Title": title,
                                "Location": loc,
                                "Apply Link": full_link,
                            })
            except Exception as e:
                print(f"   -> Bayt '{query}' skipped ({e})")
    finally:
        await page.close()
    return results


async def scrape_saudi_job_boards(context) -> list[dict]:
    """Scan Saudi-focused job portals: Naukrigulf KSA, GulfTalent KSA, and Jadarat (Unified National Employment)."""
    results = []
    print("[4/5] Scanning Saudi Career Portals (Naukrigulf KSA, GulfTalent KSA, Jadarat)...")

    board_urls = [
        # Naukrigulf Saudi Arabia
        ("Naukrigulf KSA", "https://www.naukrigulf.com/clinical-research-jobs-in-saudi-arabia"),
        ("Naukrigulf KSA", "https://www.naukrigulf.com/regulatory-affairs-jobs-in-saudi-arabia"),
        ("Naukrigulf KSA", "https://www.naukrigulf.com/medical-affairs-jobs-in-saudi-arabia"),
        ("Naukrigulf KSA", "https://www.naukrigulf.com/pharmacovigilance-jobs-in-saudi-arabia"),
        # GulfTalent Saudi Arabia
        ("GulfTalent KSA", "https://www.gulftalent.com/saudi-arabia/jobs/title/clinical-research"),
        ("GulfTalent KSA", "https://www.gulftalent.com/saudi-arabia/jobs/title/regulatory-affairs"),
        ("GulfTalent KSA", "https://www.gulftalent.com/saudi-arabia/jobs/title/medical-affairs"),
        # Jadarat (Saudi Unified National Employment Platform)
        ("Jadarat KSA", "https://jadarat.sa/JobSearch?keyword=clinical"),
        ("Jadarat KSA", "https://jadarat.sa/JobSearch?keyword=%D8%A3%D8%A8%D8%AD%D8%A7%D8%AB"),
    ]

    for board_name, board_url in board_urls:
        base_domain = "/".join(board_url.split("/")[:3])
        page = await context.new_page()
        try:
            await page.goto(board_url, wait_until="domcontentloaded", timeout=35000)
            await page.wait_for_timeout(3500)
            anchors = await page.query_selector_all("a[href]")
            for a in anchors:
                title = clean_text(await a.inner_text())
                href = await a.get_attribute("href") or ""
                if not href or href.startswith("#") or "javascript:" in href:
                    continue
                if href.startswith("/"):
                    href = f"{base_domain}{href}"

                if not is_actual_job_url(href, board_url):
                    continue

                card_text = await a.evaluate(
                    """el => {
                        const card = el.closest('li, tr, article, div[class*="job"], div[class*="card"], div[class*="tuple"]');
                        const raw = card ? card.innerText : (el.parentElement ? el.parentElement.innerText : '');
                        return raw.slice(0, 300);
                    }"""
                )
                card_text_clean = clean_text(card_text or "")

                if is_relevant_title(title) and is_saudi_only_location(
                    card_text_clean, f"{title} {href}", require_explicit_ksa=True
                ):
                    detected_loc = detect_ksa_city(card_text_clean, "Saudi Arabia")
                    results.append({
                        "Date Found": datetime.now().strftime("%Y-%m-%d"),
                        "Status": "New",
                        "Source": board_name,
                        "Company": "See Posting",
                        "Job Title": title,
                        "Location": detected_loc,
                        "Apply Link": href,
                    })
        except Exception as e:
            print(f"   -> {board_name} ({board_url}) skipped ({e})")
        finally:
            await page.close()
    return results


async def scrape_direct_portals(context) -> list[dict]:
    results = []
    print(
        "[5/5] Scanning Saudi Research Centers, CROs & Biopharma Portals (Apply Buttons + Job Links)..."
    )
    for portal in DIRECT_PORTALS:
        is_research_inst = portal.get("is_research_inst", False)
        require_explicit_ksa = portal.get("require_explicit_ksa", False)
        base_domain = "/".join(portal["url"].split("/")[:3])
        page = await context.new_page()
        try:
            await page.goto(
                portal["url"],
                wait_until="domcontentloaded",
                timeout=45000,
            )
            await page.wait_for_timeout(5500 if is_research_inst else 4000)
            await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            await page.wait_for_timeout(2000)

            # PASS 1: Whole-page scan for "Apply" / "Apply Now" buttons
            apply_cards = await page.evaluate(
                """(applyLabels) => {
                    const found = [];
                    const elements = document.querySelectorAll('a, button, [role="button"]');
                    for (const el of elements) {
                        const txt = (el.innerText || el.getAttribute('aria-label') || '').replace(/\\s+/g, ' ').trim().toLowerCase();
                        if (!applyLabels.includes(txt)) continue;

                        const card = el.closest('li, tr, article, [class*="job"], [class*="card"], [class*="vacancy"], [class*="position"], [class*="item"]')
                                     || el.parentElement?.parentElement
                                     || el.parentElement;
                        if (!card) continue;

                        const cardText = (card.innerText || '').trim();
                        const heading = card.querySelector('h1, h2, h3, h4, h5, strong, [class*="title"]');
                        const headingText = heading ? heading.innerText.replace(/\\s+/g, ' ').trim() : '';

                        let href = el.getAttribute('href') || '';
                        if (!href) {
                            const altLink = card.querySelector('a[href]:not([href^="#"]):not([href^="javascript:"])');
                            if (altLink) href = altLink.getAttribute('href') || '';
                        }

                        found.push({
                            headingText,
                            cardText: cardText.slice(0, 400),
                            href
                        });
                    }
                    return found;
                }""",
                list(APPLY_BUTTON_LABELS),
            )

            for item in apply_cards:
                card_text = item.get("cardText") or ""
                lines = [
                    clean_text(ln)
                    for ln in card_text.splitlines()
                    if ln.strip()
                ]
                clean_lines = [
                    ln for ln in lines if ln.lower() not in APPLY_BUTTON_LABELS and len(ln) >= 6
                ]

                candidate_title = item.get("headingText") or (clean_lines[0] if clean_lines else "")
                if candidate_title.lower() in APPLY_BUTTON_LABELS and len(clean_lines) > 1:
                    candidate_title = clean_lines[1]

                href = (item.get("href") or "").strip()
                if href.startswith("/"):
                    href = f"{base_domain}{href}"
                elif not href or href.startswith("#") or "javascript:" in href:
                    href = portal["url"]

                card_text_clean = clean_text(card_text)

                if is_relevant_title(candidate_title, is_research_inst=is_research_inst) and is_saudi_only_location(
                    card_text_clean, f"{candidate_title} {href}", require_explicit_ksa=require_explicit_ksa
                ):
                    detected_loc = detect_ksa_city(card_text_clean, portal["default_location"])
                    results.append({
                        "Date Found": datetime.now().strftime("%Y-%m-%d"),
                        "Status": "New",
                        "Source": "Direct Career Site",
                        "Company": portal["company"],
                        "Job Title": candidate_title,
                        "Location": detected_loc,
                        "Apply Link": href,
                    })

            # PASS 2: Standard clickable job-title anchors
            anchors = await page.query_selector_all("a[href]")
            for a in anchors:
                title = clean_text(await a.inner_text())
                if title.lower() in APPLY_BUTTON_LABELS:
                    continue

                href = await a.get_attribute("href") or ""
                if not href or href.startswith("#") or "javascript:" in href:
                    continue
                if href.startswith("/"):
                    href = f"{base_domain}{href}"

                if not is_actual_job_url(href, portal["url"], is_research_inst=is_research_inst):
                    continue

                card_text = await a.evaluate(
                    """el => {
                        const card = el.closest('li, tr, article, div[class*="job"], div[class*="card"]');
                        const raw = card ? card.innerText : (el.parentElement ? el.parentElement.innerText : '');
                        return raw.slice(0, 300);
                    }"""
                )
                card_text_clean = clean_text(card_text or "")

                if is_relevant_title(title, is_research_inst=is_research_inst) and is_saudi_only_location(
                    card_text_clean, f"{title} {href}", require_explicit_ksa=require_explicit_ksa
                ):
                    detected_loc = detect_ksa_city(card_text_clean, portal["default_location"])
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
        finally:
            await page.close()
    return results


# ==========================================
# 6. MAIN RUNNER
# ==========================================
async def main():
    print("=== Starting Saudi-Only Pharma, CRO & Research Center Job Hunter ===")
    all_found = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--disable-http2"],
        )
        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1366, "height": 768},
        )

        all_found.extend(await scrape_linkedin_ksa(context))
        all_found.extend(await scrape_indeed_ksa(context))
        all_found.extend(await scrape_bayt_ksa(context))
        all_found.extend(await scrape_saudi_job_boards(context))
        all_found.extend(await scrape_direct_portals(context))

        await browser.close()

    save_and_notify(all_found)


if __name__ == "__main__":
    asyncio.run(main())
