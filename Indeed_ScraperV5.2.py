#!/usr/bin/env python3
"""
Indeed scraper - Python 3.13 native - Anti-block edition (no proxies)

Save as: indeed_scraper_py313_antiblock.py

Dependencies:
    pip install selenium webdriver-manager pandas beautifulsoup4 openpyxl

Notes:
 - Run in headful mode (Headless = n). Headless often triggers Cloudflare.
 - Optionally point to your Chrome user profile for best results.
 - Use responsibly and respect Indeed's terms of service.
"""

import os
import re
import csv
import json
import time
import random
import logging
from datetime import datetime, timedelta
from urllib.parse import quote_plus

import pandas as pd
from bs4 import BeautifulSoup

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# --------------------- Logging ---------------------
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler('indeed_scraper_antiblock.log'), logging.StreamHandler()]
)
logger = logging.getLogger(__name__)

# ----------------- Config loader (Excel) -------------
class DataConfigLoader:
    """Load or create simple Excel config files: skills, benefits, industries."""
    def __init__(self, config_dir='scraper_config'):
        self.config_dir = config_dir
        os.makedirs(self.config_dir, exist_ok=True)
        self.skills_data = {}
        self.benefits_data = []
        self.industries_data = {}
        self.default_benefits = []
        self._load_or_create()

    def _create_defaults(self):
        skills = [
            {'Industry': 'General', 'Category': 'Soft Skills', 'Skill': 'Communication', 'Aliases': 'communication,verbal'},
            {'Industry': 'Information Technology', 'Category': 'Programming', 'Skill': 'Python', 'Aliases': 'python,py'},
            {'Industry': 'Information Technology', 'Category': 'Web', 'Skill': 'React', 'Aliases': 'react,reactjs'},
        ]
        benefits = [
            {'Benefit': 'Health Insurance', 'Category': 'Insurance', 'Is_Default': 1},
            {'Benefit': 'Provident Fund', 'Category': 'Retirement', 'Is_Default': 1},
            {'Benefit': 'Paid Time Off', 'Category': 'Leave', 'Is_Default': 1},
        ]
        industries = [
            {'Industry': 'Information Technology', 'Functional_Area': 'Information Technology', 'Keywords': 'software,it,developer,programmer'},
            {'Industry': 'Healthcare', 'Functional_Area': 'Medical & Healthcare', 'Keywords': 'medical,health,nurse,doctor'},
        ]
        pd.DataFrame(skills).to_excel(os.path.join(self.config_dir, 'skills_database.xlsx'), index=False)
        pd.DataFrame(benefits).to_excel(os.path.join(self.config_dir, 'benefits_database.xlsx'), index=False)
        pd.DataFrame(industries).to_excel(os.path.join(self.config_dir, 'industries_database.xlsx'), index=False)
        logger.info("Created default config files in %s", self.config_dir)

    def _load_or_create(self):
        skills_f = os.path.join(self.config_dir, 'skills_database.xlsx')
        benefits_f = os.path.join(self.config_dir, 'benefits_database.xlsx')
        industries_f = os.path.join(self.config_dir, 'industries_database.xlsx')

        if not (os.path.exists(skills_f) and os.path.exists(benefits_f) and os.path.exists(industries_f)):
            self._create_defaults()

        skills_df = pd.read_excel(skills_f)
        benefits_df = pd.read_excel(benefits_f)
        industries_df = pd.read_excel(industries_f)

        # skills
        for industry in skills_df['Industry'].unique():
            rows = skills_df[skills_df['Industry'] == industry]
            self.skills_data[industry] = []
            for _, r in rows.iterrows():
                aliases = []
                if not pd.isna(r.get('Aliases')):
                    aliases = [a.strip().lower() for a in str(r['Aliases']).split(',') if a.strip()]
                entry = {'skill': r['Skill'], 'aliases': aliases, 'category': r.get('Category', '')}
                self.skills_data[industry].append(entry)

        # benefits
        self.benefits_data = [str(x).lower() for x in benefits_df['Benefit'].tolist()]
        if 'Is_Default' in benefits_df.columns:
            self.default_benefits = benefits_df[benefits_df['Is_Default'] == 1]['Benefit'].tolist()
        else:
            self.default_benefits = ['Health Insurance', 'Provident Fund', 'Paid Time Off']

        # industries
        for _, r in industries_df.iterrows():
            kws = [k.strip().lower() for k in str(r.get('Keywords', '')).split(',') if k.strip()]
            self.industries_data[r['Industry']] = {'functional_area': r.get('Functional_Area', r['Industry']), 'keywords': kws}

        logger.info("Config loaded: industries=%d skills=%d benefits=%d",
                    len(self.industries_data), sum(len(v) for v in self.skills_data.values()), len(self.benefits_data))

    def get_skills_for_industry(self, industry):
        return self.skills_data.get(industry, [])

    def get_all_skills(self):
        all_s = []
        for v in self.skills_data.values():
            all_s.extend(v)
        return all_s

    def get_benefits_list(self):
        return self.benefits_data

    def get_default_benefits(self):
        return self.default_benefits

    def get_industry_info(self, title, description):
        combined = (str(title) + ' ' + str(description)).lower()
        best = (None, 0, None)
        for industry, info in self.industries_data.items():
            score = sum(1 for kw in info['keywords'] if kw and kw in combined)
            if score > best[1]:
                best = (industry, score, info['functional_area'])
        if best[0]:
            return best[0], best[2]
        return 'Information Technology', 'Information Technology'

# ----------------- Anti-block Browser -----------------
class AntiBlockBrowser:
    """
    Selenium Chrome wrapper that:
      - Allows using a real Chrome user profile
      - Uses ActionChains for real mouse movement
      - Human-like scrolling
      - Random UA
      - Removes navigator.webdriver
    """
    USER_AGENTS = [
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
        'Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36',
        'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/16.0 Safari/605.1.15'
    ]

    def __init__(self, headless=False, chrome_profile_dir=None):
        self.headless = headless
        self.chrome_profile_dir = chrome_profile_dir
        self.driver = None
        self._start()

    def _start(self):
        options = Options()
        if self.headless:
            options.add_argument('--headless=new')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-gpu')
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_argument('--start-maximized')

        # disable images to speed up (optional)
        prefs = {'profile.managed_default_content_settings.images': 2}
        options.add_experimental_option('prefs', prefs)

        ua = random.choice(self.USER_AGENTS)
        options.add_argument(f'--user-agent={ua}')

        # Use real chrome profile if provided
        if self.chrome_profile_dir:
            expanded = os.path.expanduser(self.chrome_profile_dir)
            options.add_argument(f'--user-data-dir={expanded}')
            # do not force a different profile directory unless you want to
            # options.add_argument('--profile-directory=Default')

        # remove automation switches
        options.add_experimental_option('excludeSwitches', ['enable-automation'])
        options.add_experimental_option('useAutomationExtension', False)

        logger.info("Starting Chrome (headless=%s) UA=%s profile=%s", self.headless, ua, self.chrome_profile_dir or 'None')

        service = Service(ChromeDriverManager().install())
        self.driver = webdriver.Chrome(service=service, options=options)
        self.driver.implicitly_wait(4)

        # Navigator webdriver patch
        try:
            self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
        except Exception:
            pass

        # set some navigator properties to mimic real browser
        try:
            self.driver.execute_script("""
                Object.defineProperty(navigator, 'languages', {get: () => ['en-US','en']});
                Object.defineProperty(navigator, 'plugins', {get: () => [1,2,3,4,5]});
            """)
        except Exception:
            pass

    def get(self, url):
        return self.driver.get(url)

    def human_sleep(self, a=1.0, b=3.0):
        t = random.uniform(a, b)
        time.sleep(t)
        return t

    def human_scroll(self):
        try:
            page_h = self.driver.execute_script('return document.body.scrollHeight')
            steps = random.randint(3, 6)
            for i in range(steps):
                y = int((i+1) * page_h / steps)
                self.driver.execute_script(f'window.scrollTo(0, {y});')
                time.sleep(random.uniform(0.3, 1.2))
        except Exception:
            pass

    def human_mouse_moves(self):
        try:
            actions = ActionChains(self.driver)
            body = self.driver.find_element(By.TAG_NAME, 'body')
            for _ in range(random.randint(2, 6)):
                x = random.randint(5, 300)
                y = random.randint(5, 300)
                actions.move_to_element_with_offset(body, x, y).pause(random.uniform(0.1, 0.8)).perform()
        except Exception:
            pass

    def close(self):
        try:
            if self.driver:
                self.driver.quit()
        except Exception:
            pass

# ----------------- Indeed Scraper -----------------
class IndeedScraper:
    TEMPLATE_HEADERS = [
        'Company Name', 'Job Title', 'Job Description', 'Benefits', 'Skills', 'Country', 'State', 'City',
        'Street Address', 'Postal Code', 'Is Freelance', 'Career Level', 'Salary From', 'Salary To',
        'Salary Currency', 'Salary Period', 'Hide Salary', 'Functional Area', 'Job Type', 'Job Shift',
        'Number of Positions', 'Expiry Date', 'Gender', 'Degree Level', 'Job Experience', 'Is Active',
        'Is Featured', 'Company Description', 'Industry', 'Company Country', 'Company State', 'Company City',
        'Phone', 'Email', 'Website', 'Total Employees', 'Established In'
    ]

    DEFAULT_SALARY_FROM = '25000'
    DEFAULT_SALARY_TO = '50000'
    DEFAULT_SALARY_CURRENCY = 'INR'
    DEFAULT_SALARY_PERIOD = 'Monthly'
    DEFAULT_EXPERIENCE = '1-3 Years'

    def __init__(self, headless=False, chrome_profile_dir=None, config_dir='scraper_config'):
        logger.info("Initializing IndeedScraper (anti-block mode)")
        self.browser = AntiBlockBrowser(headless=headless, chrome_profile_dir=chrome_profile_dir)
        self.base_url = 'https://in.indeed.com'
        self.config_loader = DataConfigLoader(config_dir=config_dir)
        self.jobs = []

    def _detect_captcha(self):
        page = self.browser.driver.page_source.lower()
        if 'captcha' in page or 'additional verification' in page or 'are you a human' in page:
            return True
        return False

    def load_page_safe(self, url, min_wait=5, max_wait=12):
        try:
            self.browser.get(url)
            # initial wait for JS
            self.browser.human_sleep(2, 4)
            # human interactions
            self.browser.human_scroll()
            self.browser.human_mouse_moves()
            self.browser.human_sleep(min_wait, max_wait)
            # check for captcha
            if self._detect_captcha():
                logger.error("CAPTCHA or additional verification detected")
                return False
            return True
        except WebDriverException as e:
            logger.exception("WebDriver exception during load_page_safe: %s", e)
            return False

    def search_jobs_multi_page(self, job_title, location="", max_results=100, restart_every_pages=2):
        logger.info("Searching for '%s' in '%s' (max %d)", job_title, location, max_results)
        all_jobs = []
        page_num = 0
        consecutive_failures = 0

        while len(all_jobs) < max_results:
            start = page_num * 10
            params = f"q={quote_plus(job_title)}&start={start}"
            if location:
                params += f"&l={quote_plus(location)}"
            url = f"{self.base_url}/jobs?{params}"
            logger.info("Loading page %d -> %s", page_num + 1, url)

            ok = self.load_page_safe(url, min_wait=8, max_wait=14)
            if not ok:
                consecutive_failures += 1
                if consecutive_failures >= 2:
                    logger.error("Multiple failures / CAPTCHA detected - stopping search")
                    break
                # try longer wait once
                time.sleep(random.uniform(10, 18))
                continue

            consecutive_failures = 0

            soup = BeautifulSoup(self.browser.driver.page_source, 'html.parser')
            # try multiple selectors
            cards = soup.find_all('div', class_='job_seen_beacon')
            if not cards:
                cards = soup.find_all('div', attrs={'data-jk': True})
            if not cards:
                cards = soup.find_all('td', class_='resultContent')
            if not cards:
                # mosaic fallback
                mosaic = soup.find_all('div', class_='mosaic-provider-jobcards')
                arr = []
                for m in mosaic:
                    arr.extend(m.find_all('div', recursive=False))
                cards = arr

            if not cards:
                logger.warning("No job cards found on page %d", page_num + 1)
                # Possibly blocked — stop
                if self._detect_captcha():
                    logger.error("CAPTCHA detected — stopping")
                    break
                time.sleep(random.uniform(8, 14))
                consecutive_failures += 1
                if consecutive_failures >= 2:
                    break
                continue

            page_jobs = []
            for c in cards:
                parsed = self._parse_job_card(c)
                if parsed:
                    page_jobs.append(parsed)

            if not page_jobs:
                logger.warning("0 jobs parsed on page %d", page_num + 1)
                consecutive_failures += 1
                if consecutive_failures >= 2:
                    break
                time.sleep(random.uniform(6, 12))
                continue

            all_jobs.extend(page_jobs)
            logger.info("Page %d: parsed %d jobs (total %d)", page_num + 1, len(page_jobs), len(all_jobs))

            # pagination: check if next available
            soup2 = BeautifulSoup(self.browser.driver.page_source, 'html.parser')
            next_btn = soup2.find('a', attrs={'aria-label': 'Next Page'}) or soup2.find('a', attrs={'data-testid': 'pagination-page-next'})
            if not next_btn:
                logger.info("No next page detected, stopping early")
                break

            page_num += 1

            # cooldown between pages (long)
            cooldown = random.uniform(20, 40)
            logger.info("Cooldown %.1f sec before next page", cooldown)
            time.sleep(cooldown)

            # restart browser periodically to reset fingerprint & cookies
            if restart_every_pages and page_num % restart_every_pages == 0:
                logger.info("Restarting browser to reduce detection risk")
                try:
                    self.browser.close()
                except Exception:
                    pass
                # small sleep
                time.sleep(random.uniform(6, 14))
                # restart using same profile (if any)
                self.browser = AntiBlockBrowser(headless=False, chrome_profile_dir=self.browser.chrome_profile_dir)
                # give it time to initialize
                time.sleep(random.uniform(4, 8))

        logger.info("Search complete: found %d jobs", len(all_jobs))
        return all_jobs[:max_results]

    def _parse_job_card(self, card):
        try:
            job_id = card.get('data-jk') or (card.find('a', href=True)['href'].split('jk=')[-1] if card.find('a', href=True) and 'jk=' in card.find('a', href=True)['href'] else None)
            if not job_id:
                return None
            title_elem = card.find('h2') or card.find('a', class_='jcs-JobTitle')
            title = title_elem.get_text(strip=True) if title_elem else 'Job Position'
            company_elem = card.find('span', class_='companyName') or card.find('span', class_='company')
            company = company_elem.get_text(strip=True) if company_elem else 'Unknown Company'
            location_elem = card.find('div', class_='companyLocation') or card.find('div', attrs={'data-testid': 'text-location'})
            location = location_elem.get_text(strip=True) if location_elem else ''
            snippet_elem = card.find('div', class_='job-snippet') or card.find('div', attrs={'data-testid':'job-snippet'})
            snippet = snippet_elem.get_text(separator=' ', strip=True) if snippet_elem else ''
            url = f"{self.base_url}/viewjob?jk={job_id}"
            return {'id': job_id, 'title': title, 'company': company, 'location': location, 'snippet': snippet, 'url': url}
        except Exception:
            return None

    def scrape_job_details(self, job_url, job_data):
        try:
            ok = self.load_page_safe(job_url, min_wait=3, max_wait=8)
            if not ok:
                return None
            soup = BeautifulSoup(self.browser.driver.page_source, 'html.parser')
            desc_elem = soup.find('div', id='jobDescriptionText') or soup.find('div', class_='jobsearch-jobDescriptionText')
            full_desc = desc_elem.get_text(separator=' ', strip=True) if desc_elem else job_data.get('snippet', '')
            industry, functional_area = self.config_loader.get_industry_info(job_data.get('title',''), full_desc)
            skills = self._extract_skills_from_config(full_desc, job_data.get('title',''), industry)
            benefits = self._extract_benefits_from_config(soup, full_desc)
            street_address = self._extract_street_address(full_desc, job_data.get('location',''))
            postal_code = self._extract_postal_code(job_data.get('location',''), full_desc)
            salary_from, salary_to, salary_currency, salary_period = self._parse_salary(job_data.get('salary','') if job_data.get('salary') else '')
            if not salary_from and not salary_to:
                salary_from, salary_to, salary_currency, salary_period = self.DEFAULT_SALARY_FROM, self.DEFAULT_SALARY_TO, self.DEFAULT_SALARY_CURRENCY, self.DEFAULT_SALARY_PERIOD
            career_level = self._determine_career_level(job_data.get('title',''), full_desc)
            experience = self._determine_experience(full_desc) or self.DEFAULT_EXPERIENCE
            is_freelance = 'Yes' if 'freelance' in full_desc.lower() or 'remote' in job_data.get('location','').lower() else 'No'

            template = {
                'Company Name': job_data.get('company',''),
                'Job Title': job_data.get('title',''),
                'Job Description': full_desc[:1000],
                'Benefits': benefits,
                'Skills': skills,
                'Country': 'India',
                'State': '',
                'City': job_data.get('location',''),
                'Street Address': street_address,
                'Postal Code': postal_code,
                'Is Freelance': is_freelance,
                'Career Level': career_level,
                'Salary From': salary_from,
                'Salary To': salary_to,
                'Salary Currency': salary_currency,
                'Salary Period': salary_period,
                'Hide Salary': '',
                'Functional Area': functional_area,
                'Job Type': 'Full Time',
                'Job Shift': 'Morning',
                'Number of Positions': '1',
                'Expiry Date': (datetime.now() + timedelta(days=30)).strftime('%Y-%m-%d'),
                'Gender': 'No Preference',
                'Degree Level': 'Bachelor',
                'Job Experience': experience,
                'Is Active': '1',
                'Is Featured': '',
                'Company Description': '',
                'Industry': industry,
                'Company Country': 'India',
                'Company State': '',
                'Company City': job_data.get('location',''),
                'Phone': '',
                'Email': '',
                'Website': '',
                'Total Employees': '',
                'Established In': ''
            }
            return template
        except Exception as e:
            logger.exception("Error scraping job details %s: %s", job_url, e)
            return None

    # Supporting extractors (lightweight)
    def _parse_salary(self, salary_str):
        if not salary_str:
            return '', '', 'INR', 'Monthly'
        s = salary_str.replace('₹', '').replace(',', '').strip()
        period = 'Monthly'
        if any(x in salary_str.lower() for x in ['year', 'annual', 'pa', 'lpa']):
            period = 'Yearly'
        nums = re.findall(r'\d+(?:\.\d+)?', s)
        if len(nums) >= 2:
            return nums[0], nums[1], 'INR', period
        if len(nums) == 1:
            return nums[0], nums[0], 'INR', period
        return '', '', 'INR', period

    def _extract_skills_from_config(self, description, title, industry='Information Technology'):
        combined = (str(title) + ' ' + str(description)).lower()
        found_skills = []
        general = self.config_loader.get_skills_for_industry('General')
        industry_sk = self.config_loader.get_skills_for_industry(industry)
        all_relevant = general + industry_sk if industry_sk else self.config_loader.get_all_skills()
        for e in all_relevant:
            name = str(e['skill']).lower()
            aliases = e.get('aliases', [])
            if re.search(r'\b' + re.escape(name) + r'\b', combined):
                if e['skill'] not in found_skills:
                    found_skills.append(e['skill'])
                    continue
            for a in aliases:
                if a and re.search(r'\b' + re.escape(a) + r'\b', combined):
                    if e['skill'] not in found_skills:
                        found_skills.append(e['skill'])
                        break
        return ','.join(found_skills[:20]) if found_skills else ''

    def _extract_benefits_from_config(self, soup, description):
        benefits_found = []
        bsec = soup.find('div', class_='jobsearch-BenefitsSection') or soup.find('div', id='benefits')
        if bsec:
            for li in bsec.find_all(['li', 'div', 'span']):
                t = li.get_text(strip=True)
                if t and 4 < len(t) < 120:
                    benefits_found.append(t)
        if description:
            d = description.lower()
            for b in self.config_loader.get_benefits_list():
                if b in d and b.title() not in benefits_found:
                    benefits_found.append(b.title())
        if not benefits_found:
            benefits_found = self.config_loader.get_default_benefits()
        seen = []
        for b in benefits_found:
            if b not in seen:
                seen.append(b)
        return ', '.join(seen[:8])

    def _extract_street_address(self, description, location_str):
        if not description and not location_str:
            return ''
        text = (description or '') + ' ' + (location_str or '')
        patterns = [r'(?:address|location)[:\s]*([^\n]{10,150})']
        for p in patterns:
            m = re.search(p, text, re.IGNORECASE)
            if m:
                return m.group(1).strip()
        return ''

    def _extract_postal_code(self, location_str, description):
        patterns = [r'\b\d{6}\b', r'\bpin\s*code\s*:?\s*(\d{6})']
        for txt in (location_str, description):
            if not txt: continue
            for p in patterns:
                m = re.search(p, txt, re.IGNORECASE)
                if m:
                    return m.group(1) if m.lastindex else m.group(0)
        return ''

    def _determine_career_level(self, title, description):
        t = (title or '').lower()
        if any(x in t for x in ['senior','lead','manager','director','principal']):
            return 'Senior Level'
        if any(x in t for x in ['junior','entry','fresher','trainee','intern']):
            return 'Entry Level'
        return 'Mid Level'

    def _determine_experience(self, description):
        if not description:
            return ''
        patterns = [r'(\d+)\s*[-to]+\s*(\d+)\s*years', r'(\d+)\+?\s*years']
        for p in patterns:
            m = re.search(p, description.lower())
            if m:
                if len(m.groups()) >= 2:
                    return f"{m.group(1)}-{m.group(2)} Years"
                return f"{m.group(1)}+ Years"
        return ''

    # Export helpers
    def export_to_csv(self, filename=None):
        if not self.jobs:
            logger.warning("No jobs to export")
            return False
        if not filename:
            filename = f"indeed_jobs_antiblock_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        try:
            with open(filename, 'w', newline='', encoding='utf-8') as f:
                writer = csv.DictWriter(f, fieldnames=self.TEMPLATE_HEADERS)
                writer.writeheader()
                writer.writerows(self.jobs)
            logger.info("Exported %d jobs to %s", len(self.jobs), filename)
            return True
        except Exception as e:
            logger.exception("CSV export failed: %s", e)
            return False

    def export_to_json(self, filename=None):
        if not self.jobs:
            logger.warning("No jobs to export")
            return False
        if not filename:
            filename = f"indeed_jobs_antiblock_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        try:
            with open(filename, 'w', encoding='utf-8') as f:
                json.dump(self.jobs, f, indent=2, ensure_ascii=False)
            logger.info("Exported %d jobs to %s", len(self.jobs), filename)
            return True
        except Exception as e:
            logger.exception("JSON export failed: %s", e)
            return False

    def close(self):
        try:
            self.browser.close()
        except Exception:
            pass

# ---------------------- CLI / Main ----------------------
BANNER = r"""
╔════════════════════════════════════════════════╗
║ Indeed Job Scraper - Anti-Block (Python 3.13)   ║
╚════════════════════════════════════════════════╝
"""

def main():
    print(BANNER)
    try:
        job_title = input("Enter job title (e.g., Software Engineer): ").strip()
        if not job_title:
            print("Job title required. Exiting.")
            return
        location = input("Enter location (optional): ").strip()
        num = input("Number of jobs to scrape (default 20): ").strip()
        try:
            num_jobs = int(num) if num else 20
        except ValueError:
            num_jobs = 20

        profile_use = input("Use your Chrome profile for stealth? (y/n) [recommended y]: ").strip().lower()
        chrome_profile_dir = None
        if profile_use == 'y' or profile_use == '':
            # Try to auto-detect common Windows Chrome path
            if os.name == 'nt':
                up = os.environ.get('USERPROFILE')
                if up:
                    chrome_profile_dir = os.path.join(up, 'AppData', 'Local', 'Google', 'Chrome', 'User Data')
            else:
                # macOS / Linux common paths (user may adjust)
                chrome_profile_dir = os.path.expanduser('~/.config/google-chrome')
            print("Using Chrome profile dir:", chrome_profile_dir)

        headless_inp = input("Headless? (y/n) [default n]: ").strip().lower()
        headless = headless_inp == 'y'

        print("\nStarting scraper — please do NOT interact with Chrome windows opened by the script.")
        print("If you enabled profile, make sure Chrome is not running with the same profile at the same time.\n")

        scraper = IndeedScraper(headless=headless, chrome_profile_dir=chrome_profile_dir)
        search_results = scraper.search_jobs_multi_page(job_title, location, max_results=num_jobs)

        if not search_results:
            print("\nNo search results. Check logs (indeed_scraper_antiblock.log).")
            scraper.close()
            return

        print(f"\nFound {len(search_results)} jobs. Fetching details (this will be slow to avoid detection)...\n")
        scraped = []
        for idx, job in enumerate(search_results, start=1):
            print(f"[{idx}/{len(search_results)}] {job.get('title')} - {job.get('company')}")
            details = scraper.scrape_job_details(job['url'], job)
            if details:
                scraped.append(details)
                print("  -> scraped")
            else:
                print("  -> failed")
            # polite delay between job details
            time.sleep(random.uniform(3, 7))

        scraper.jobs = scraped
        if scraped:
            scraper.export_to_csv()
            exj = input("Export detailed JSON as well? (y/n): ").strip().lower()
            if exj == 'y':
                scraper.export_to_json()
            print(f"\nDone. Scraped: {len(scraped)} jobs. Check files and logs.")
        else:
            print("\nNo job details scraped. See logs.")

    except KeyboardInterrupt:
        print("\nUser interrupted.")
    finally:
        try:
            scraper.close()
        except Exception:
            pass

if __name__ == "__main__":
    main()
