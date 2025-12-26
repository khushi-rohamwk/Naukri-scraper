import time
import math
import pandas as pd
from urllib.parse import urljoin, urlparse
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import WebDriverException, TimeoutException
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import os
import re



# ---------- CONFIG ----------
BASE_URL = "https://www.naukri.com"
HEADLESS = False         # set False while debugging so you can see the browser
MAX_JOBS_PER_COMPANY = 200
RETRY_ATTEMPTS = 3
RETRY_BACKOFF = 2.0     # seconds multiplier
OUTPUT_FILE = "naukri_jobs_Shro Systems.xlsx"

# ---------- Helper / Setup ----------

def new_driver(headless=HEADLESS):
    opts = webdriver.ChromeOptions()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--window-size=1400,900")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--lang=en-US")
    opts.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                      "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
    service = Service(ChromeDriverManager().install())
    drv = webdriver.Chrome(service=service, options=opts)
    drv.set_page_load_timeout(45)
    return drv

def is_valid_href(href: str) -> bool:
    if not href:
        return False
    href = href.strip()
    if href.lower().startswith("javascript:") or href.lower().startswith("mailto:"):
        return False
    return True

def ensure_absolute(href: str) -> str:
    if not href:
        return None
    href = href.split("?")[0]
    parsed = urlparse(href)
    if parsed.scheme:
        return href
    return urljoin(BASE_URL, href)

def safe_get(driver, url, attempts=RETRY_ATTEMPTS):
    for i in range(attempts):
        try:
            driver.get(url)
            return True
        except WebDriverException as e:
            wait = RETRY_BACKOFF ** i
            print(f"WebDriverException on get(url) attempt {i+1}/{attempts}: {e}. backing off {wait}s")
            time.sleep(wait)
            continue
    return False

def sanitize_sheet_name(name):
    # Removes invalid characters and truncate if too long
    name = re.sub(r'[:\\/*?[\]]', "_", name)
    return name[:31]

# ---------- Parsers for transformations ----------

def parse_salary(salary):
    """
    Convert salary text into min and max monthly salary (in INR).
    E.g. "5-10 LPA" -> (41666, 83333)
    """
    if not salary:
        return "", ""
    salary = salary.replace("LPA", "").replace("PA", "").replace(",", "").strip()
    nums = re.findall(r"\d+(?:\.\d+)?", salary)
    if len(nums) >= 2:
        return str(int(float(nums[0]) * 100000 / 12)), str(int(float(nums[1]) * 100000 / 12))
    elif len(nums) == 1:
        return str(int(float(nums[0]) * 100000 / 12)), ""
    return "", ""


def parse_experience(exp):
    if not exp:
        return "", ""
    exp = exp.replace("years", "").replace("Year", "").strip()
    nums = re.findall(r"\d+", exp)
    if len(nums) >= 2:
        return nums[0], nums[1]
    elif len(nums) == 1:
        return nums[0], ""
    return "", ""

def parse_employment_type(emp):
    et1 = ""
    if emp:
        emp_lower = emp.lower()
        if "full" in emp_lower:
            et1 = "Full Time"
       
    return et1

# Collecting job links 
def get_company_job_pages(driver, company_url):
    """
    Returns ALL page URLs inside a company's 'Jobs' tab.
    Each page contains 20 job cards.
    """
    print(f"Fetching jobs for company: {company_url}")

    ok = safe_get(driver, company_url)
    if not ok:
        print("Failed to load company page.")
        return []

    time.sleep(2)

    pages = set()
    pages.add(company_url)   # page 1 

    while True:
        try:
            # waits for pagination to appear
            WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "div.paginationWrapper div.pages a"))
            )

            page_links = driver.find_elements(By.CSS_SELECTOR, "div.paginationWrapper div.pages a")

            new_urls = []
            for a in page_links:
                href = a.get_attribute("href")
                if href and href not in pages:
                    pages.add(href)
                    new_urls.append(href)

            # if no new pages found → break
            if not new_urls:
                break

            # visits the next new page to collect more pagination links
            # (this is like BFS pagination discovery)
            next_page = new_urls[0]
            print(f"  Found additional page: {next_page}")
            safe_get(driver, next_page)
            time.sleep(1)

        except Exception:
            break

    pages = list(pages)
    pages.sort()
    print(f" Total company job pages found: {len(pages)}")
    return pages

def collect_company_job_links(driver, company_url):
   
    #  Build jobs tab URL 
    if "?" in company_url:
        jobs_url = company_url + "&tab=jobs"
    else:
        jobs_url = company_url + "?tab=jobs"

    #  Collect all pages inside the Jobs tab 
    pages = get_company_job_pages(driver, jobs_url)   

    all_links = []
    seen = set()

    for pidx, page_url in enumerate(pages, start=1):
        print(f"  Page {pidx}: Scanning jobs → {page_url}")

        ok = safe_get(driver, page_url)
        if not ok:
            print(f"    [WARN] Failed loading page {page_url}")
            continue

        time.sleep(1)
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(1)

        selectors = "a.title.fw500.ellipsis, a.title, a.styles_jlc__job-title__F3dYO, article.jobTuple a.title, a.jobTitle"

        try:
            WebDriverWait(driver, 8).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, selectors))
            )
        except TimeoutException:
            print("    No job cards detected on this page.")
            continue

        job_els = driver.find_elements(By.CSS_SELECTOR, selectors)

        print(f"    Found {len(job_els)} job cards.")

        for el in job_els:
            href = el.get_attribute("href")
            if not is_valid_href(href):
                continue
            href = ensure_absolute(href)
            if href and href not in seen:
                seen.add(href)
                all_links.append(href)

            # Safety limit
            if len(all_links) >= MAX_JOBS_PER_COMPANY:
                break

        if len(all_links) >= MAX_JOBS_PER_COMPANY:
            break

    print(f"\nTotal job links collected: {len(all_links)}\n")
    return all_links


# Extract job details 

def extract_job_details(driver, job_url):
    ok = safe_get(driver, job_url)
    if not ok:
        print(f"  [WARN] failed to load job page {job_url}")
        return None

    time.sleep(0.8)

    def q(css):
        try:
            el = driver.find_element(By.CSS_SELECTOR, css)
            return el.text.strip()
        except Exception:
            return None

    def q_html(css):
        try:
            el = driver.find_element(By.CSS_SELECTOR, css)
            return el.get_attribute("outerHTML")
        except Exception:
            return None

    company_name = q("div.styles_jd-header-comp-name__MvqAI a") or q("div.styles_jd-header-comp-name__MvqAI")
    job_role = q("h1.styles_jd-header-title__rZwM1") or q("div.styles_jhc__jd-top-head__MFoZl h1, header h1")
    experience_raw = q("div.styles_jhc__exp__k_giM span") or q("div.styles_jhc__exp__k_giM")
    salary_raw = q("div.styles_jhc__salary__jdfEC span") or q("div.styles_jhc__salary__jdfEC")
    location = q("span.styles_jhc__location__W_pVs a") or q("div.styles_jhc__loc___Du2H span")
    job_description = q_html("div.styles_JDC__dang-inner-html__h0K4t") or q_html("div.dang-inner-html, section.jd-desc, div.job-desc")
    

    # Extract No. of Openings
    openings = None
    try:
        stats = driver.find_elements(By.CSS_SELECTOR, "span.styles_jhc__stat__PgY67")
        for stat in stats:
            label = stat.find_element(By.TAG_NAME, "label").text.strip()
            if "Openings:" in label:
                val_el = stat.find_element(By.TAG_NAME, "span")
                openings = val_el.text.strip()
                break
    except Exception:
        openings = None
        
    posting_date = None
    try:
        stats = driver.find_elements(By.CSS_SELECTOR, "span.styles_jhc__stat__PgY67")
        for stat in stats:
            label = stat.find_element(By.TAG_NAME, "label").text.strip()
            if "Posted" in label:
                 val_el = stat.find_element(By.TAG_NAME, "span")
                 posting_date = val_el.text.strip()
                 break
    except Exception:
        posting_date = None              

    skills = []
    try:
        skill_els = driver.find_elements(By.CSS_SELECTOR, "div.styles_key-skill__GIPn_ a span, div.styles_key-skill__GIPn_ a")
        for se in skill_els:
            t = se.text.strip()
            if t:
                skills.append(t)
    except Exception:
        pass
    key_skills = ", ".join(dict.fromkeys(skills)) if skills else None

    label_items = driver.find_elements(By.CSS_SELECTOR, "div[class*='styles_details__']") or []
    details_map = {}
    for item in label_items:
        try:
            label = item.find_element(By.TAG_NAME, "label").text.strip().lower()
            val_el = None
            try:
                val_el = item.find_element(By.CSS_SELECTOR, "span a")
            except Exception:
                try:
                    val_el = item.find_element(By.CSS_SELECTOR, "span")
                except Exception:
                    val_el = None
            val = val_el.text.strip() if val_el else None
            if label:
                details_map[label] = val
        except Exception:
            continue

    def get_label(*possibles):
        for p in possibles:
            p0 = p.strip().lower()
            if p0 in details_map and details_map[p0]:
                return details_map[p0]
        for k,v in details_map.items():
            for p in possibles:
                if p.strip().lower() in k and v:
                    return v
        return None

    role_val = get_label("role", "role category", "role category:")
    industry_val = get_label("industry type", "industry")
    department_val = get_label("department", "department:")
    employment_raw = get_label("employment type", "employment type:")
    role_category_val = get_label("role category", "role category:")
    education_val = get_label("ug", "education", "ug:")

    #  Apply transformations 
    min_salary, max_salary = parse_salary(salary_raw)
    min_exp, max_exp = parse_experience(experience_raw)
    et1 = parse_employment_type(employment_raw)

    return {
        "Company": company_name,
        "Job Role": job_role,
        "Job URL": job_url,
        "Location": location,
        "Min Experience": min_exp,
        "Max Experience": max_exp,
        "Min Salary": min_salary,
        "Max Salary": max_salary,
        "No. of Openings": openings,
        "Posting Date": posting_date,
        "Key Skills": key_skills,
        "Job Description (Raw HTML)": job_description,
        "Role": role_val,
        "Industry": industry_val,
        "Department": department_val,
        "Employment Type": et1,
        "Role Category": role_category_val,
        "Qualification": education_val
    }

#  Main 

def main():
    company_name = input("Enter company name: ").strip()
    company_url = input("Enter company URL: ").strip()

    driver = new_driver()
    all_rows = []

    try:
        print(f"\nFetching jobs for company: {company_name} ({company_url})")
        job_links = collect_company_job_links(driver, company_url)
        if not job_links:
            print("No jobs found for this company.")
            return

        for jidx, jlink in enumerate(job_links, start=1):
            print(f"Fetching job {jidx}/{len(job_links)}: {jlink}")
            row = extract_job_details(driver, jlink)
            if row:
                all_rows.append(row)
            time.sleep(0.7)

    finally:
        driver.quit()
        print("Driver quit.")

    if all_rows:
        df = pd.DataFrame(all_rows)
        sheet_name = sanitize_sheet_name(company_name)

        if os.path.exists(OUTPUT_FILE):
            with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                df.to_excel(writer, index=False, sheet_name=sheet_name)
        else:
            with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name=sheet_name)

        print(f"\n✅ Saved {len(all_rows)} jobs into sheet '{sheet_name}' in {OUTPUT_FILE}")
    else:
        print("No job details extracted.")

if __name__ == "__main__":
    main()                                                                                                                                