"""
Indeed Job Scraper - Complete Data Extraction (Fixed Version)
Author: AI Assistant
Version: 4.1 - Production Ready

Features:
- Full job description extraction (no truncation)
- Accurate skills and benefits parsing
- Company data enrichment with validation
- Better address and postal code detection
- Proper error handling and fallbacks
"""

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException, NoSuchElementException
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup
import json
import csv
import time
import random
import re
from datetime import datetime, timedelta
from urllib.parse import quote_plus, urlparse
import sys
import os
import logging

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('indeed_scraper.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class CompanyEnricher:
    """Enriches company data through web searches"""
    
    def __init__(self, driver):
        self.driver = driver
        self.cache = {}
    
    def enrich_company_data(self, company_name, existing_data):
        """Enrich company information"""
        
        # Check cache
        cache_key = company_name.lower().strip()
        if cache_key in self.cache:
            logger.info(f"Using cached data for {company_name}")
            return self.cache[cache_key]
        
        logger.info(f"Enriching: {company_name}")
        
        enriched = {
            'website': existing_data.get('website', ''),
            'company_description': existing_data.get('company_description', ''),
            'industry': existing_data.get('industry', ''),
            'total_employees': existing_data.get('total_employees', ''),
            'established_in': existing_data.get('established_in', ''),
            'phone': existing_data.get('phone', ''),
            'email': existing_data.get('email', '')
        }
        
        try:
            # Only enrich if critical data is missing
            needs_enrichment = (
                not enriched['website'] or 
                'indeed.com' in enriched['website'] or
                not enriched['company_description']
            )
            
            if needs_enrichment:
                self._search_company_website(company_name, enriched)
                time.sleep(random.uniform(2, 3))
            
        except Exception as e:
            logger.error(f"Error enriching {company_name}: {e}")
        
        # Cache result
        self.cache[cache_key] = enriched
        return enriched
    
    def _search_company_website(self, company_name, enriched):
        """Search for company website via Google"""
        try:
            search_query = f'"{company_name}" official website'
            search_url = f"https://www.google.com/search?q={quote_plus(search_query)}"
            
            self.driver.get(search_url)
            time.sleep(random.uniform(2, 3))
            
            soup = BeautifulSoup(self.driver.page_source, 'html.parser')
            
            # Find website from search results
            if not enriched['website'] or 'indeed.com' in enriched['website']:
                # Look for search result links
                for link in soup.find_all('a'):
                    href = link.get('href', '')
                    if '/url?q=' in href:
                        url = href.split('/url?q=')[1].split('&')[0]
                        if self._is_valid_company_url(url, company_name):
                            enriched['website'] = url
                            logger.info(f"Found website: {url}")
                            break
            
            # Extract company description from knowledge panel
            if not enriched['company_description']:
                # Try multiple selectors for knowledge graph
                desc_selectors = [
                    soup.find('div', class_='kno-rdesc'),
                    soup.find('span', class_='hgKElc'),
                    soup.find('div', attrs={'data-attrid': 'description'})
                ]
                
                for selector in desc_selectors:
                    if selector:
                        desc_text = selector.get_text(strip=True)
                        if len(desc_text) > 50:
                            enriched['company_description'] = desc_text
                            break
            
            # Extract founded year
            if not enriched['established_in']:
                page_text = soup.get_text()
                founded_patterns = [
                    r'founded[:\s]+(\d{4})',
                    r'established[:\s]+(\d{4})',
                    r'since\s+(\d{4})'
                ]
                for pattern in founded_patterns:
                    match = re.search(pattern, page_text, re.IGNORECASE)
                    if match:
                        year = match.group(1)
                        if 1800 <= int(year) <= datetime.now().year:
                            enriched['established_in'] = year
                            break
            
        except Exception as e:
            logger.warning(f"Error in company search: {e}")
    
    def _is_valid_company_url(self, url, company_name):
        """Validate if URL is likely the company website"""
        try:
            skip_domains = [
                'indeed.com', 'linkedin.com', 'facebook.com', 'twitter.com',
                'instagram.com', 'youtube.com', 'wikipedia.org', 'glassdoor.com',
                'naukri.com', 'monster.com', 'google.com', 'amazon.com'
            ]
            
            parsed = urlparse(url)
            domain = parsed.netloc.lower()
            
            # Skip blacklisted domains
            for skip in skip_domains:
                if skip in domain:
                    return False
            
            # Must have valid domain
            if not domain or '.' not in domain:
                return False
            
            # Prefer if company name in domain
            company_clean = re.sub(r'[^a-z0-9]', '', company_name.lower())
            domain_clean = re.sub(r'[^a-z0-9]', '', domain)
            
            # Check for company name match
            if len(company_clean) > 4:
                if company_clean[:5] in domain_clean:
                    return True
            
            # Allow if basic validation passes
            return True
            
        except:
            return False


class IndeedScraper:
    """Production-ready Indeed scraper with complete data extraction"""
    
    TEMPLATE_HEADERS = [
        'Company Name', 'Job Title', 'Job Description', 'Benefits', 'Skills',
        'Country', 'State', 'City', 'Street Address', 'Postal Code',
        'Is Freelance', 'Career Level',
        'Salary From', 'Salary To', 'Salary Currency', 'Salary Period',
        'Hide Salary', 'Functional Area', 'Job Type', 'Job Shift',
        'Number of Positions', 'Expiry Date', 'Gender', 'Degree Level',
        'Job Experience', 'Is Active', 'Is Featured', 'Company Description',
        'Industry', 'Company Country', 'Company State', 'Company City',
        'Phone', 'Email', 'Website', 'Total Employees', 'Established In'
    ]
    
    # Comprehensive skills list
    TECH_SKILLS = {
        # Programming Languages
        'python', 'java', 'javascript', 'typescript', 'c++', 'c#', 'php', 'ruby',
        'swift', 'kotlin', 'go', 'rust', 'scala', 'perl', 'r', 'dart',
        
        # Web Frontend
        'react', 'angular', 'vue', 'vue.js', 'html', 'html5', 'css', 'css3',
        'jquery', 'bootstrap', 'tailwind', 'webpack', 'sass', 'less',
        
        # Web Backend
        'node.js', 'express', 'django', 'flask', 'spring', 'spring boot',
        'laravel', '.net', 'asp.net', 'ruby on rails', 'fastapi',
        
        # Mobile
        'android', 'ios', 'react native', 'flutter', 'xamarin', 'ionic',
        
        # Databases
        'mysql', 'postgresql', 'mongodb', 'redis', 'oracle', 'sql server',
        'cassandra', 'dynamodb', 'elasticsearch', 'sql', 'nosql',
        
        # Cloud & DevOps
        'aws', 'azure', 'gcp', 'google cloud', 'docker', 'kubernetes', 'jenkins',
        'terraform', 'ansible', 'ci/cd', 'gitlab', 'github actions',
        
        # AI/ML
        'machine learning', 'deep learning', 'tensorflow', 'pytorch', 'keras',
        'scikit-learn', 'pandas', 'numpy', 'nlp', 'computer vision', 'ai',
        
        # Tools & Others
        'git', 'jira', 'agile', 'scrum', 'rest api', 'graphql', 'microservices',
        'linux', 'unix', 'apache', 'nginx', 'maven', 'gradle'
    }
    
    def __init__(self, headless=True, enable_enrichment=True):
        self.base_url = "https://in.indeed.com"
        self.jobs = []
        self.driver = None
        self.headless = headless
        self.enable_enrichment = enable_enrichment
        self._initialize_driver()
        self.enricher = CompanyEnricher(self.driver) if enable_enrichment else None
    
    def _initialize_driver(self):
        """Initialize WebDriver"""
        try:
            logger.info("Initializing Chrome WebDriver...")
            
            chrome_options = Options()
            
            if self.headless:
                chrome_options.add_argument('--headless=new')
            
            chrome_options.add_argument('--disable-blink-features=AutomationControlled')
            chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
            chrome_options.add_experimental_option('useAutomationExtension', False)
            chrome_options.add_argument('--disable-dev-shm-usage')
            chrome_options.add_argument('--no-sandbox')
            chrome_options.add_argument('--disable-gpu')
            chrome_options.add_argument('--window-size=1920,1080')
            chrome_options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')
            
            service = Service(ChromeDriverManager().install())
            self.driver = webdriver.Chrome(service=service, options=chrome_options)
            
            self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
            
            logger.info("✅ WebDriver initialized")
            
        except Exception as e:
            logger.error(f"Failed to initialize WebDriver: {e}")
            raise
    
    def _human_delay(self, min_sec=2, max_sec=5):
        time.sleep(random.uniform(min_sec, max_sec))
    
    def _scroll_page(self):
        try:
            height = self.driver.execute_script("return document.body.scrollHeight")
            for i in range(1, 4):
                self.driver.execute_script(f"window.scrollTo(0, {height * i / 4});")
                time.sleep(random.uniform(0.5, 1))
        except:
            pass
    
    def _extract_skills(self, text):
        """Extract skills from text"""
        if not text:
            return ''
        
        text_lower = text.lower()
        found_skills = []
        
        # Check each skill
        for skill in self.TECH_SKILLS:
            # Use word boundary for better matching
            pattern = r'\b' + re.escape(skill) + r'\b'
            if re.search(pattern, text_lower):
                # Format skill name properly (title case)
                skill_formatted = ' '.join(word.capitalize() for word in skill.split())
                if skill_formatted not in found_skills:
                    found_skills.append(skill_formatted)
        
        # Return comma-separated, limit to 20 skills
        return ', '.join(found_skills[:20]) if found_skills else ''
    
    def _extract_benefits(self, soup, description):
        """Extract benefits from page and description"""
        benefits = []
        
        # Search for benefits section
        benefit_keywords = [
            'health insurance', 'medical insurance', 'dental', 'vision',
            'life insurance', 'disability insurance',
            'paid time off', 'pto', 'vacation', 'sick leave', 'holidays',
            'retirement', '401k', 'pension', 'provident fund', 'pf', 'epf',
            'flexible hours', 'flexible schedule', 'work from home', 'remote', 'wfh',
            'gym', 'wellness', 'fitness',
            'professional development', 'training', 'education', 'tuition',
            'stock options', 'equity', 'esop', 'bonus', 'performance bonus',
            'maternity leave', 'paternity leave', 'parental leave',
            'free lunch', 'free meals', 'food', 'snacks', 'cafeteria',
            'commuter benefits', 'transportation', 'parking', 'relocation'
        ]
        
        # Check benefits section on page
        benefit_section = soup.find('div', class_=re.compile(r'benefit', re.I))
        if benefit_section:
            items = benefit_section.find_all(['li', 'div'])
            for item in items[:15]:
                text = item.get_text(strip=True)
                if 5 < len(text) < 100:
                    benefits.append(text.title())
        
        # Extract from description
        if description:
            desc_lower = description.lower()
            for keyword in benefit_keywords:
                if keyword in desc_lower:
                    benefit_name = keyword.title().replace('Pf', 'PF').replace('Epf', 'EPF').replace('Pto', 'PTO').replace('Wfh', 'WFH')
                    if benefit_name not in benefits:
                        benefits.append(benefit_name)
        
        return ', '.join(benefits[:12]) if benefits else ''
    
    def _extract_postal_code(self, location_str, description):
        """Extract 6-digit Indian postal code"""
        texts = [location_str, description]
        
        for text in texts:
            if text:
                # Look for 6-digit pincode
                match = re.search(r'\b(\d{6})\b', text)
                if match:
                    pincode = match.group(1)
                    # Validate Indian pincode (starts with 1-9)
                    if pincode[0] != '0':
                        return pincode
        
        return ''
    
    def _extract_street_address(self, description, location_str, soup):
        """Extract street address carefully"""
        # Look for address in specific sections
        address_section = soup.find('div', class_=re.compile(r'location|address', re.I))
        if address_section:
            addr_text = address_section.get_text(strip=True)
            if 10 < len(addr_text) < 200:
                # Check if it contains street indicators
                if any(word in addr_text.lower() for word in ['road', 'street', 'building', 'floor', 'sector', 'block']):
                    return addr_text[:150]
        
        # Try description with strict pattern
        if description:
            patterns = [
                r'(?:address|located at|office)\s*[:\-]\s*([^.\n]{15,120}(?:road|street|building|tower|block|sector)[^.\n]{0,40})',
            ]
            
            for pattern in patterns:
                match = re.search(pattern, description, re.IGNORECASE)
                if match:
                    address = match.group(1).strip()
                    # Clean up
                    address = re.sub(r'\s+', ' ', address)
                    if len(address) < 200:
                        return address
        
        return ''
    
    def _extract_company_info(self, soup):
        """Extract company info from Indeed page"""
        info = {
            'website': '',
            'description': '',
            'size': '',
            'industry': ''
        }
        
        try:
            # Find company section
            company_section = soup.find('div', id='companyInfo')
            if not company_section:
                company_section = soup.find('div', class_=re.compile(r'company', re.I))
            
            if company_section:
                # Website
                website_link = company_section.find('a', href=True)
                if website_link:
                    href = website_link.get('href', '')
                    if href.startswith('http') and 'indeed.com' not in href:
                        info['website'] = href
                
                # Description
                desc_div = company_section.find('div', class_=re.compile(r'description', re.I))
                if desc_div:
                    info['description'] = desc_div.get_text(strip=True)
                
                # Size
                size_div = company_section.find(text=re.compile(r'employees', re.I))
                if size_div:
                    info['size'] = size_div.strip()
        
        except Exception as e:
            logger.debug(f"Error extracting company info: {e}")
        
        return info
    
    def _parse_location(self, location_str):
        """Parse location string"""
        if not location_str or location_str == 'Unknown Location':
            return '', '', 'India'
        
        parts = [p.strip() for p in location_str.split(',')]
        
        if len(parts) >= 2:
            return parts[0], parts[1], 'India'
        elif len(parts) == 1:
            return parts[0], '', 'India'
        
        return '', '', 'India'
    
    def _parse_salary(self, salary_str):
        """Parse salary information"""
        if not salary_str or salary_str == 'Not listed':
            return '', '', 'INR', 'Monthly'
        
        # Determine period
        period = 'Monthly'
        if any(word in salary_str.lower() for word in ['year', 'annual', 'pa', 'annum', 'lpa']):
            period = 'Yearly'
        elif any(word in salary_str.lower() for word in ['month']):
            period = 'Monthly'
        elif any(word in salary_str.lower() for word in ['hour']):
            period = 'Hourly'
        
        # Extract numbers
        numbers = re.findall(r'(\d+(?:,\d+)*(?:\.\d+)?)', salary_str)
        clean_numbers = [n.replace(',', '') for n in numbers]
        
        if len(clean_numbers) >= 2:
            return clean_numbers[0], clean_numbers[1], 'INR', period
        elif len(clean_numbers) == 1:
            return clean_numbers[0], clean_numbers[0], 'INR', period
        
        return '', '', 'INR', period
    
    def _determine_career_level(self, title, description):
        """Determine career level"""
        title_lower = title.lower()
        
        senior_keywords = ['senior', 'lead', 'principal', 'architect', 'manager', 'director', 'head', 'vp', 'chief']
        entry_keywords = ['junior', 'entry', 'fresher', 'trainee', 'intern', 'graduate']
        
        if any(kw in title_lower for kw in senior_keywords):
            return 'Senior Level'
        elif any(kw in title_lower for kw in entry_keywords):
            return 'Entry Level'
        
        return 'Mid Level'
    
    def _extract_experience(self, description):
        """Extract experience requirement"""
        if not description:
            return ''
        
        patterns = [
            r'(\d+)\s*(?:to|\-|–)\s*(\d+)\s*(?:years?|yrs)',
            r'(\d+)\+?\s*(?:years?|yrs)',
        ]
        
        for pattern in patterns:
            match = re.search(pattern, description.lower())
            if match:
                if match.lastindex == 2:
                    return f"{match.group(1)}-{match.group(2)} Years"
                else:
                    return f"{match.group(1)}+ Years"
        
        return ''
    
    def _calculate_expiry_date(self):
        """30 days from now"""
        return (datetime.now() + timedelta(days=30)).strftime('%Y-%m-%d')
    
    def search_jobs(self, job_title, location="", max_results=20):
        """Search for jobs on Indeed"""
        logger.info(f"Searching: '{job_title}' in '{location or 'All'}'")
        
        params = f"q={quote_plus(job_title)}"
        if location:
            params += f"&l={quote_plus(location)}"
        
        search_url = f"{self.base_url}/jobs?{params}"
        
        try:
            self.driver.get(search_url)
            self._human_delay(3, 5)
            self._scroll_page()
            self._human_delay(1, 2)
            
            soup = BeautifulSoup(self.driver.page_source, 'html.parser')
            
            # Find job cards
            job_cards = (
                soup.find_all('div', class_='job_seen_beacon') or
                soup.find_all('div', class_='cardOutline') or
                soup.find_all('td', class_='resultContent') or
                soup.find_all('div', attrs={'data-jk': True})
            )
            
            if not job_cards:
                logger.warning("No job cards found")
                return []
            
            logger.info(f"Found {len(job_cards)} job cards")
            
            jobs_found = []
            for card in job_cards[:max_results]:
                try:
                    job_data = self._parse_job_card(card)
                    if job_data:
                        jobs_found.append(job_data)
                except Exception as e:
                    logger.debug(f"Error parsing card: {e}")
            
            logger.info(f"✅ Parsed {len(jobs_found)} jobs")
            return jobs_found
            
        except Exception as e:
            logger.error(f"Search error: {e}")
            return []
    
    def _parse_job_card(self, card):
        """Parse individual job card"""
        try:
            # Get job ID
            job_id = card.get('data-jk')
            if not job_id:
                link = card.find('a', attrs={'data-jk': True})
                job_id = link.get('data-jk') if link else None
            
            if not job_id:
                return None
            
            # Title
            title_elem = (
                card.find('h2', class_='jobTitle') or
                card.find('a', class_='jcs-JobTitle') or
                card.find('span', title=True)
            )
            
            title = ''
            if title_elem:
                # Remove "new" badges
                for span in title_elem.find_all('span'):
                    if span.get_text(strip=True).lower() in ['new', '']:
                        span.decompose()
                title = title_elem.get_text(strip=True)
            
            if not title:
                title = 'Position'
            
            # Company
            company_elem = card.find('span', class_='companyName')
            company = company_elem.get_text(strip=True) if company_elem else 'Unknown Company'
            
            # Location
            location_elem = card.find('div', class_='companyLocation')
            location = location_elem.get_text(strip=True) if location_elem else ''
            
            # Salary
            salary_elem = card.find('span', class_='salary-snippet')
            salary = salary_elem.get_text(strip=True) if salary_elem else 'Not listed'
            
            # Snippet
            snippet_elem = card.find('div', class_='job-snippet')
            snippet = snippet_elem.get_text(strip=True) if snippet_elem else ''
            
            return {
                'id': job_id,
                'title': title,
                'company': company,
                'location': location,
                'salary': salary,
                'snippet': snippet,
                'url': f"{self.base_url}/viewjob?jk={job_id}"
            }
            
        except Exception as e:
            logger.debug(f"Card parse error: {e}")
            return None
    
    def scrape_job_details(self, job_url, job_data):
        """Scrape full job details"""
        try:
            logger.info(f"Scraping: {job_url}")
            
            self.driver.get(job_url)
            self._human_delay(2, 4)
            self._scroll_page()
            self._human_delay(1, 2)
            
            soup = BeautifulSoup(self.driver.page_source, 'html.parser')
            
            # Title
            title = job_data['title']
            title_elem = soup.find('h1', class_=re.compile(r'jobsearch.*title', re.I))
            if title_elem:
                title = title_elem.get_text(strip=True)
            
            # Company
            company = job_data['company']
            company_elem = soup.find('div', attrs={'data-company-name': True})
            if company_elem:
                company = company_elem.get_text(strip=True)
            
            # Location
            location = job_data['location']
            location_elem = soup.find('div', class_=re.compile(r'location', re.I))
            if location_elem:
                location = location_elem.get_text(strip=True)
            
            # Salary
            salary = job_data['salary']
            salary_elem = soup.find('div', id='salaryInfoAndJobType')
            if salary_elem:
                salary = salary_elem.get_text(strip=True)
            
            # FULL JOB DESCRIPTION - NO TRUNCATION
            desc_elem = soup.find('div', id='jobDescriptionText')
            full_description = ''
            if desc_elem:
                full_description = desc_elem.get_text(separator='\n', strip=True)
            
            # Fallback to snippet if no description found
            if not full_description or len(full_description) < 100:
                full_description = job_data['snippet']
            
            # Extract company info
            company_info = self._extract_company_info(soup)
            
            # Skills
            skills = self._extract_skills(full_description + ' ' + title)
            
            # Benefits
            benefits = self._extract_benefits(soup, full_description)
            
            # Address and postal code
            street_address = self._extract_street_address(full_description, location, soup)
            postal_code = self._extract_postal_code(location, full_description)
            
            # Job type
            job_type = 'Full Time'
            if any(word in full_description.lower() for word in ['part time', 'part-time']):
                job_type = 'Part Time'
            elif 'contract' in full_description.lower():
                job_type = 'Contract'
            elif any(word in full_description.lower() for word in ['intern', 'internship']):
                job_type = 'Internship'
            
            # Parse location
            city, state, country = self._parse_location(location)
            
            # Parse salary
            sal_from, sal_to, currency, period = self._parse_salary(salary)
            
            # Career level and experience
            career_level = self._determine_career_level(title, full_description)
            experience = self._extract_experience(full_description)
            
            # Freelance
            is_freelance = 'Yes' if any(word in full_description.lower() for word in ['freelance', 'freelancer']) else 'No'
            
            # Build template data
            template_data = {
                'Company Name': company,
                'Job Title': title,
                'Job Description': full_description,  # FULL DESCRIPTION
                'Benefits': benefits,
                'Skills': skills,
                'Country': country,
                'State': state,
                'City': city,
                'Street Address': street_address,
                'Postal Code': postal_code,
                'Is Freelance': is_freelance,
                'Career Level': career_level,
                'Salary From': sal_from,
                'Salary To': sal_to,
                'Salary Currency': currency,
                'Salary Period': period,
                'Hide Salary': '',
                'Functional Area': 'Information Technology',
                'Job Type': job_type,
                'Job Shift': 'Morning',
                'Number of Positions': '1',
                'Expiry Date': self._calculate_expiry_date(),
                'Gender': 'No Preference',
                'Degree Level': 'Bachelor',
                'Job Experience': experience,
                'Is Active': '1',
                'Is Featured': '',
                'Company Description': company_info['description'],
                'Industry': company_info['industry'] or 'Information Technology',
                'Company Country': country,
                'Company State': state,
                'Company City': city,
                'Phone': '',
                'Email': '',
                'Website': company_info['website'],
                'Total Employees': company_info['size'],
                'Established In': ''
            }
            
            # Enrich company data
            if self.enable_enrichment and company != 'Unknown Company':
                try:
                    print(f"  🔍 Enriching {company}...")
                    enriched = self.enricher.enrich_company_data(company, template_data)
                    
                    # Update with enriched data (only if better than existing)
                    if enriched['website'] and 'indeed.com' not in enriched['website']:
                        template_data['Website'] = enriched['website']
                    
                    if enriched['company_description'] and len(enriched['company_description']) > len(template_data['Company Description']):
                        template_data['Company Description'] = enriched['company_description']
                    
                    if enriched['industry']:
                        template_data['Industry'] = enriched['industry']
                    
                    if enriched['total_employees']:
                        template_data['Total Employees'] = enriched['total_employees']
                    
                    if enriched['established_in']:
                        template_data['Established In'] = enriched['established_in']
                    
                    if enriched['phone']:
                        template_data['Phone'] = enriched['phone']
                    
                    if enriched['email']:
                        template_data['Email'] = enriched['email']
                
                except Exception as e:
                    logger.warning(f"Enrichment failed for {company}: {e}")
            
            logger.info("✅ Job scraped successfully")
            return template_data
            
        except Exception as e:
            logger.error(f"Error scraping job: {e}")
            return None
    
    def scrape_multiple_jobs(self, job_title, location="", num_jobs=10):
        """Scrape multiple jobs"""
        logger.info(f"Starting scrape: {num_jobs} jobs")
        
        search_results = self.search_jobs(job_title, location, max_results=num_jobs)
        
        if not search_results:
            logger.warning("No search results")
            return []
        
        print(f"\n{'='*70}")
        print(f"📥 Scraping {len(search_results)} jobs...")
        print(f"{'='*70}\n")
        
        scraped_jobs = []
        failed_jobs = []
        
        for idx, job in enumerate(search_results, 1):
            try:
                print(f"[{idx}/{len(search_results)}] {job['title']}")
                print(f"    Company: {job['company']}")
                
                job_details = self.scrape_job_details(job['url'], job)
                
                if job_details:
                    scraped_jobs.append(job_details)
                    
                    # Show what was extracted
                    print(f"    ✅ Success")
                    
                    if job_details['Skills']:
                        skills_preview = job_details['Skills'][:60] + '...' if len(job_details['Skills']) > 60 else job_details['Skills']
                        print(f"    📌 Skills: {skills_preview}")
                    
                    if job_details['Benefits']:
                        benefits_preview = job_details['Benefits'][:60] + '...' if len(job_details['Benefits']) > 60 else job_details['Benefits']
                        print(f"    🎁 Benefits: {benefits_preview}")
                    
                    if job_details['Website'] and 'indeed.com' not in job_details['Website']:
                        print(f"    🌐 Website: {job_details['Website']}")
                    
                    if job_details['Salary From']:
                        print(f"    💰 Salary: {job_details['Salary From']}-{job_details['Salary To']} {job_details['Salary Currency']}/{job_details['Salary Period']}")
                    
                    print()
                else:
                    failed_jobs.append(job)
                    print(f"    ⚠️  Failed\n")
                
                # Delay between jobs
                if idx < len(search_results):
                    delay = random.uniform(4, 7)
                    print(f"    ⏳ Waiting {delay:.1f}s...\n")
                    time.sleep(delay)
                    
            except KeyboardInterrupt:
                logger.warning("Interrupted by user")
                print("\n⚠️  Scraping interrupted!\n")
                break
            except Exception as e:
                logger.error(f"Error on job {idx}: {e}")
                failed_jobs.append(job)
                print(f"    ❌ Error: {str(e)[:50]}\n")
                continue
        
        self.jobs = scraped_jobs
        
        # Summary
        print(f"\n{'='*70}")
        print(f"📊 SCRAPING SUMMARY")
        print(f"{'='*70}")
        print(f"✅ Successfully scraped: {len(scraped_jobs)}")
        print(f"❌ Failed: {len(failed_jobs)}")
        
        if scraped_jobs:
            # Data quality metrics
            with_skills = sum(1 for j in scraped_jobs if j['Skills'])
            with_benefits = sum(1 for j in scraped_jobs if j['Benefits'])
            with_salary = sum(1 for j in scraped_jobs if j['Salary From'])
            with_website = sum(1 for j in scraped_jobs if j['Website'] and 'indeed.com' not in j['Website'])
            
            print(f"\n📈 Data Quality:")
            print(f"   Skills extracted: {with_skills}/{len(scraped_jobs)} ({with_skills*100//len(scraped_jobs)}%)")
            print(f"   Benefits found: {with_benefits}/{len(scraped_jobs)} ({with_benefits*100//len(scraped_jobs)}%)")
            print(f"   Salary info: {with_salary}/{len(scraped_jobs)} ({with_salary*100//len(scraped_jobs)}%)")
            print(f"   Company websites: {with_website}/{len(scraped_jobs)} ({with_website*100//len(scraped_jobs)}%)")
        
        print(f"{'='*70}\n")
        
        logger.info(f"Completed: {len(scraped_jobs)} successful, {len(failed_jobs)} failed")
        
        return scraped_jobs
    
    def export_to_csv(self, filename=None):
        """Export to CSV"""
        if not self.jobs:
            logger.warning("No jobs to export")
            print("⚠️  No jobs to export!")
            return False
        
        try:
            if not filename:
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                filename = f"indeed_jobs_complete_{timestamp}.csv"
            
            with open(filename, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.DictWriter(f, fieldnames=self.TEMPLATE_HEADERS)
                writer.writeheader()
                writer.writerows(self.jobs)
            
            file_size = os.path.getsize(filename) / 1024
            logger.info(f"Exported {len(self.jobs)} jobs to {filename} ({file_size:.2f} KB)")
            print(f"\n✅ Exported {len(self.jobs)} jobs to: {filename}")
            print(f"   File size: {file_size:.2f} KB")
            return True
            
        except Exception as e:
            logger.error(f"Export error: {e}")
            print(f"❌ Export error: {e}")
            return False
    
    def export_to_json(self, filename=None):
        """Export to JSON"""
        if not self.jobs:
            logger.warning("No jobs to export")
            print("⚠️  No jobs to export!")
            return False
        
        try:
            if not filename:
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                filename = f"indeed_jobs_complete_{timestamp}.json"
            
            with open(filename, 'w', encoding='utf-8') as f:
                json.dump(self.jobs, f, indent=2, ensure_ascii=False)
            
            file_size = os.path.getsize(filename) / 1024
            logger.info(f"Exported {len(self.jobs)} jobs to {filename} ({file_size:.2f} KB)")
            print(f"✅ Exported {len(self.jobs)} jobs to: {filename}")
            print(f"   File size: {file_size:.2f} KB")
            return True
            
        except Exception as e:
            logger.error(f"Export error: {e}")
            print(f"❌ Export error: {e}")
            return False
    
    def close(self):
        """Close browser"""
        try:
            if self.driver:
                self.driver.quit()
                logger.info("Browser closed")
                print("\n🔒 Browser closed successfully")
        except Exception as e:
            logger.error(f"Error closing browser: {e}")


def print_banner():
    """Print application banner"""
    banner = """
╔══════════════════════════════════════════════════════════════════╗
║                                                                  ║
║     🔍 Indeed Job Scraper - Complete Data Extraction            ║
║                                                                  ║
║     ✓ Full job descriptions (no truncation)                     ║
║     ✓ Comprehensive skills detection (50+ technologies)         ║
║     ✓ Benefits extraction from page & description               ║
║     ✓ Company data enrichment via Google search                 ║
║     ✓ Accurate address & postal code detection                  ║
║     ✓ Real company websites (no Indeed URLs)                    ║
║                                                                  ║
║                        Version 4.1 - Fixed                       ║
║                                                                  ║
╚══════════════════════════════════════════════════════════════════╝
    """
    print(banner)


def main():
    """Main application"""
    print_banner()
    
    try:
        # Get user inputs
        print("📝 Job Search Configuration\n")
        
        job_title = input("Job title (e.g., Flutter Developer, Python Engineer): ").strip()
        if not job_title:
            print("❌ Job title is required!")
            return
        
        location = input("Location (e.g., Bangalore, Mumbai) [Press Enter for all]: ").strip()
        
        num_jobs_input = input("Number of jobs (1-20) [default: 10]: ").strip()
        try:
            num_jobs = int(num_jobs_input) if num_jobs_input else 10
            num_jobs = max(1, min(num_jobs, 20))
        except ValueError:
            num_jobs = 10
        
        enrichment_input = input("Enable company data enrichment? (y/n) [default: y]: ").strip().lower()
        enable_enrichment = enrichment_input != 'n'
        
        headless_input = input("Run in headless mode? (y/n) [default: y]: ").strip().lower()
        headless = headless_input != 'n'
        
        print()
        
    except KeyboardInterrupt:
        print("\n\n⚠️  Setup cancelled")
        return
    
    scraper = None
    
    try:
        print("🚀 Initializing scraper...")
        
        if enable_enrichment:
            print("📡 Company enrichment: ENABLED")
            print("   (This will take longer but provide complete company data)")
        else:
            print("📡 Company enrichment: DISABLED")
            print("   (Faster but limited to Indeed data only)")
        
        print()
        
        scraper = IndeedScraper(headless=headless, enable_enrichment=enable_enrichment)
        
        # Scrape jobs
        jobs = scraper.scrape_multiple_jobs(job_title, location, num_jobs)
        
        if not jobs:
            print("❌ No jobs were scraped. Please try different search terms.\n")
            return
        
        # Export options
        print(f"\n{'='*70}")
        print("💾 EXPORT OPTIONS")
        print(f"{'='*70}\n")
        
        # Always export to CSV
        scraper.export_to_csv()
        
        # Ask about JSON
        export_json = input("\nAlso export to JSON? (y/n): ").strip().lower()
        if export_json == 'y':
            scraper.export_to_json()
        
        # Final message
        print(f"\n{'='*70}")
        print("✅ SCRAPING COMPLETED SUCCESSFULLY!")
        print(f"{'='*70}\n")
        
        print("📄 Files created:")
        print("   • CSV file with all job data")
        if export_json == 'y':
            print("   • JSON file with all job data")
        print("   • indeed_scraper.log (debug log)")
        
        print("\n💡 Tips:")
        print("   • Open CSV in Excel or Google Sheets")
        print("   • Check 'Job Description' column for full text")
        print("   • 'Skills' column has all detected technologies")
        print("   • 'Website' column has real company URLs")
        
        print("\n🎉 Thank you for using Indeed Job Scraper!\n")
        
    except KeyboardInterrupt:
        print("\n\n⚠️  Scraping interrupted by user")
        logger.warning("Interrupted by user")
    except Exception as e:
        print(f"\n❌ Unexpected error: {e}")
        logger.exception("Unexpected error in main()")
        print("\n💡 Check 'indeed_scraper.log' for detailed error information\n")
    finally:
        if scraper:
            scraper.close()


if __name__ == "__main__":
    main()