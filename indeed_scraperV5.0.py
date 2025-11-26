"""
Indeed Job Scraper - Multi-Industry with Fixed Multi-Page Extraction
Author: AI Assistant
Last Updated: 2024
Version: 5.1

Features:
- Multi-industry support (IT, Medical, Finance, Engineering, etc.)
- External Excel configuration for skills, benefits, industries
- FIXED: Multi-page scraping (up to 300+ jobs) - simplified logic from v4.0
- Complete company information scraping
- Flexible and maintainable architecture
"""

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup
import pandas as pd
import json
import csv
import time
import random
import re
from datetime import datetime, timedelta
from urllib.parse import quote_plus, urljoin
import sys
import os
import logging
from pathlib import Path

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


class DataConfigLoader:
    """Loads configuration data from Excel files"""
    
    def __init__(self, config_dir='scraper_config'):
        self.config_dir = config_dir
        self.skills_data = {}
        self.benefits_data = []
        self.industries_data = {}
        
        self._ensure_config_directory()
        self._load_or_create_config_files()
    
    def _ensure_config_directory(self):
        """Create config directory if it doesn't exist"""
        if not os.path.exists(self.config_dir):
            os.makedirs(self.config_dir)
            logger.info(f"Created configuration directory: {self.config_dir}")
    
    def _create_default_skills_file(self):
        """Create default skills Excel file with multi-industry data"""
        skills_data = {
            'Industry': [],
            'Category': [],
            'Skill': [],
            'Aliases': []
        }
        
        # IT & Software Skills
        it_skills = [
            ('Programming Languages', 'Python', 'python,py'),
            ('Programming Languages', 'Java', 'java,j2ee'),
            ('Programming Languages', 'JavaScript', 'javascript,js,es6'),
            ('Programming Languages', 'TypeScript', 'typescript,ts'),
            ('Programming Languages', 'C++', 'c++,cpp'),
            ('Programming Languages', 'C#', 'c#,csharp'),
            ('Programming Languages', 'PHP', 'php'),
            ('Programming Languages', 'Ruby', 'ruby'),
            ('Programming Languages', 'Go', 'go,golang'),
            ('Programming Languages', 'Rust', 'rust'),
            ('Web Frameworks', 'React', 'react,reactjs,react.js'),
            ('Web Frameworks', 'Angular', 'angular,angularjs'),
            ('Web Frameworks', 'Vue.js', 'vue,vuejs,vue.js'),
            ('Web Frameworks', 'Node.js', 'node,nodejs,node.js'),
            ('Web Frameworks', 'Django', 'django'),
            ('Web Frameworks', 'Flask', 'flask'),
            ('Web Frameworks', 'Spring Boot', 'spring boot,spring'),
            ('Databases', 'SQL', 'sql'),
            ('Databases', 'MySQL', 'mysql'),
            ('Databases', 'PostgreSQL', 'postgresql,postgres'),
            ('Databases', 'MongoDB', 'mongodb,mongo'),
            ('Databases', 'Redis', 'redis'),
            ('Cloud & DevOps', 'AWS', 'aws,amazon web services'),
            ('Cloud & DevOps', 'Azure', 'azure,microsoft azure'),
            ('Cloud & DevOps', 'GCP', 'gcp,google cloud'),
            ('Cloud & DevOps', 'Docker', 'docker'),
            ('Cloud & DevOps', 'Kubernetes', 'kubernetes,k8s'),
            ('Mobile Development', 'Android', 'android'),
            ('Mobile Development', 'iOS', 'ios,swift'),
            ('Mobile Development', 'React Native', 'react native'),
            ('Mobile Development', 'Flutter', 'flutter'),
            ('Data Science & AI', 'Machine Learning', 'machine learning,ml'),
            ('Data Science & AI', 'Deep Learning', 'deep learning,dl'),
            ('Data Science & AI', 'TensorFlow', 'tensorflow'),
            ('Data Science & AI', 'PyTorch', 'pytorch'),
            ('Data Science & AI', 'NLP', 'nlp,natural language processing'),
        ]
        
        for category, skill, aliases in it_skills:
            skills_data['Industry'].append('Information Technology')
            skills_data['Category'].append(category)
            skills_data['Skill'].append(skill)
            skills_data['Aliases'].append(aliases)
        
        # Healthcare/Medical Skills
        medical_skills = [
            ('Clinical Skills', 'Patient Care', 'patient care,bedside care'),
            ('Clinical Skills', 'Emergency Medicine', 'emergency medicine,er,trauma'),
            ('Clinical Skills', 'Surgery', 'surgery,surgical procedures'),
            ('Clinical Skills', 'Pediatrics', 'pediatrics,child care'),
            ('Clinical Skills', 'Cardiology', 'cardiology,cardiac care'),
            ('Clinical Skills', 'Radiology', 'radiology,x-ray,imaging'),
            ('Medical Software', 'EMR', 'emr,electronic medical records'),
            ('Medical Software', 'EHR', 'ehr,electronic health records'),
            ('Medical Software', 'PACS', 'pacs,picture archiving'),
            ('Medical Software', 'HL7', 'hl7,health level 7'),
            ('Nursing Skills', 'IV Therapy', 'iv therapy,intravenous'),
            ('Nursing Skills', 'Wound Care', 'wound care,dressing'),
            ('Nursing Skills', 'Medication Administration', 'medication,drug administration'),
            ('Pharmacy', 'Drug Dispensing', 'dispensing,pharmacy'),
            ('Pharmacy', 'Clinical Pharmacy', 'clinical pharmacy'),
            ('Pharmacy', 'Pharmacology', 'pharmacology'),
            ('Medical Devices', 'Ventilator', 'ventilator,respiratory'),
            ('Medical Devices', 'ECG', 'ecg,electrocardiogram,ekg'),
            ('Laboratory', 'Clinical Laboratory', 'lab,clinical lab'),
            ('Laboratory', 'Pathology', 'pathology'),
            ('Laboratory', 'Microbiology', 'microbiology'),
        ]
        
        for category, skill, aliases in medical_skills:
            skills_data['Industry'].append('Healthcare')
            skills_data['Category'].append(category)
            skills_data['Skill'].append(skill)
            skills_data['Aliases'].append(aliases)
        
        # Finance/Banking Skills
        finance_skills = [
            ('Financial Analysis', 'Financial Modeling', 'financial modeling,modeling'),
            ('Financial Analysis', 'Valuation', 'valuation,business valuation'),
            ('Financial Analysis', 'Risk Management', 'risk management,risk analysis'),
            ('Accounting', 'GAAP', 'gaap,accounting standards'),
            ('Accounting', 'IFRS', 'ifrs,international standards'),
            ('Accounting', 'Taxation', 'taxation,tax,income tax'),
            ('Accounting', 'Auditing', 'auditing,audit'),
            ('Banking', 'Credit Analysis', 'credit analysis,credit risk'),
            ('Banking', 'Investment Banking', 'investment banking,ib'),
            ('Banking', 'Retail Banking', 'retail banking'),
            ('Financial Software', 'SAP', 'sap,sap fico'),
            ('Financial Software', 'Oracle Financials', 'oracle financials'),
            ('Financial Software', 'QuickBooks', 'quickbooks'),
            ('Financial Software', 'Tally', 'tally,tally erp'),
            ('Trading', 'Equity Trading', 'equity trading,stocks'),
            ('Trading', 'Forex', 'forex,foreign exchange'),
            ('Compliance', 'KYC', 'kyc,know your customer'),
            ('Compliance', 'AML', 'aml,anti money laundering'),
        ]
        
        for category, skill, aliases in finance_skills:
            skills_data['Industry'].append('Finance')
            skills_data['Category'].append(category)
            skills_data['Skill'].append(skill)
            skills_data['Aliases'].append(aliases)
        
        # Engineering Skills
        engineering_skills = [
            ('Mechanical', 'CAD', 'cad,autocad,computer aided design'),
            ('Mechanical', 'SolidWorks', 'solidworks'),
            ('Mechanical', 'CATIA', 'catia'),
            ('Mechanical', 'AutoCAD', 'autocad'),
            ('Civil', 'Structural Analysis', 'structural analysis'),
            ('Civil', 'Construction Management', 'construction management'),
            ('Civil', 'Project Planning', 'project planning'),
            ('Electrical', 'Circuit Design', 'circuit design'),
            ('Electrical', 'PLC Programming', 'plc,programmable logic'),
            ('Electrical', 'Power Systems', 'power systems'),
            ('Chemical', 'Process Engineering', 'process engineering'),
            ('Chemical', 'Quality Control', 'quality control,qc'),
            ('Manufacturing', 'Lean Manufacturing', 'lean manufacturing,lean'),
            ('Manufacturing', 'Six Sigma', 'six sigma'),
            ('Manufacturing', 'Production Planning', 'production planning'),
        ]
        
        for category, skill, aliases in engineering_skills:
            skills_data['Industry'].append('Engineering')
            skills_data['Category'].append(category)
            skills_data['Skill'].append(skill)
            skills_data['Aliases'].append(aliases)
        
        # Marketing & Sales Skills
        marketing_skills = [
            ('Digital Marketing', 'SEO', 'seo,search engine optimization'),
            ('Digital Marketing', 'SEM', 'sem,search engine marketing'),
            ('Digital Marketing', 'Social Media Marketing', 'smm,social media'),
            ('Digital Marketing', 'Content Marketing', 'content marketing'),
            ('Digital Marketing', 'Email Marketing', 'email marketing'),
            ('Analytics', 'Google Analytics', 'google analytics,ga'),
            ('Analytics', 'Marketing Analytics', 'marketing analytics'),
            ('Sales', 'B2B Sales', 'b2b sales,business to business'),
            ('Sales', 'B2C Sales', 'b2c sales'),
            ('Sales', 'CRM', 'crm,salesforce,customer relationship'),
            ('Design', 'Graphic Design', 'graphic design'),
            ('Design', 'Adobe Photoshop', 'photoshop'),
            ('Design', 'Adobe Illustrator', 'illustrator'),
        ]
        
        for category, skill, aliases in marketing_skills:
            skills_data['Industry'].append('Marketing')
            skills_data['Category'].append(category)
            skills_data['Skill'].append(skill)
            skills_data['Aliases'].append(aliases)
        
        df = pd.DataFrame(skills_data)
        filepath = os.path.join(self.config_dir, 'skills_database.xlsx')
        df.to_excel(filepath, index=False, sheet_name='Skills')
        logger.info(f"Created default skills database: {filepath}")
        return df
    
    def _create_default_benefits_file(self):
        """Create default benefits Excel file"""
        benefits_data = {
            'Benefit': [
                'Health Insurance', 'Medical Insurance', 'Dental Insurance', 'Vision Insurance',
                'Life Insurance', 'Accidental Insurance', 'Disability Insurance',
                'Provident Fund', 'EPF', 'PF', 'Gratuity', 'Pension',
                'Paid Time Off', 'PTO', 'Casual Leave', 'Sick Leave', 'Earned Leave',
                'Maternity Leave', 'Paternity Leave', 'Parental Leave',
                'Work From Home', 'Remote Work', 'Flexible Hours', 'Flexible Schedule',
                'Performance Bonus', 'Annual Bonus', 'Incentive', 'Commission',
                'Stock Options', 'ESOP', 'Equity', 'RSU',
                'Relocation Assistance', 'Transportation Allowance', 'Cab Facility',
                'Meal Allowance', 'Food Allowance', 'Free Lunch', 'Subsidized Canteen',
                'Gym Membership', 'Wellness Program', 'Health Checkup',
                'Training', 'Certification', 'Education Assistance', 'Tuition Reimbursement',
                'Mobile Reimbursement', 'Internet Reimbursement',
                'Employee Discount', 'Referral Bonus', 'Joining Bonus'
            ],
            'Category': [
                'Insurance', 'Insurance', 'Insurance', 'Insurance',
                'Insurance', 'Insurance', 'Insurance',
                'Retirement', 'Retirement', 'Retirement', 'Retirement', 'Retirement',
                'Leave', 'Leave', 'Leave', 'Leave', 'Leave',
                'Leave', 'Leave', 'Leave',
                'Work Flexibility', 'Work Flexibility', 'Work Flexibility', 'Work Flexibility',
                'Compensation', 'Compensation', 'Compensation', 'Compensation',
                'Compensation', 'Compensation', 'Compensation', 'Compensation',
                'Allowances', 'Allowances', 'Allowances',
                'Allowances', 'Allowances', 'Allowances', 'Allowances',
                'Wellness', 'Wellness', 'Wellness',
                'Learning', 'Learning', 'Learning', 'Learning',
                'Reimbursements', 'Reimbursements',
                'Perks', 'Perks', 'Perks'
            ]
        }
        
        df = pd.DataFrame(benefits_data)
        filepath = os.path.join(self.config_dir, 'benefits_database.xlsx')
        df.to_excel(filepath, index=False, sheet_name='Benefits')
        logger.info(f"Created default benefits database: {filepath}")
        return df
    
    def _create_default_industries_file(self):
        """Create default industries Excel file"""
        industries_data = {
            'Industry': [
                'Information Technology', 'Healthcare', 'Finance', 'Banking',
                'Engineering', 'Manufacturing', 'Pharmaceuticals', 'Biotechnology',
                'Telecommunications', 'E-commerce', 'Retail', 'Education',
                'Consulting', 'Marketing', 'Advertising', 'Media',
                'Real Estate', 'Construction', 'Hospitality', 'Travel',
                'Logistics', 'Transportation', 'Energy', 'Utilities',
                'Agriculture', 'Food & Beverage', 'Automotive', 'Aerospace',
                'Insurance', 'Legal', 'Government', 'Non-Profit'
            ],
            'Functional_Area': [
                'Information Technology', 'Medical & Healthcare', 'Accounting & Finance', 'Banking',
                'Engineering', 'Production & Manufacturing', 'Pharmaceuticals', 'Research & Development',
                'Telecom', 'E-commerce', 'Sales & Retail', 'Education & Training',
                'Consulting', 'Marketing', 'Advertising', 'Media & Entertainment',
                'Real Estate', 'Construction', 'Hospitality', 'Travel & Tourism',
                'Supply Chain', 'Transportation', 'Energy', 'Utilities',
                'Agriculture', 'Food Services', 'Automotive', 'Aerospace',
                'Insurance', 'Legal Services', 'Public Sector', 'NGO'
            ],
            'Keywords': [
                'software,it,computer,tech', 'medical,health,hospital,doctor,nurse', 'finance,accounting,cpa', 'bank,banking,credit',
                'engineering,engineer', 'manufacturing,production', 'pharma,pharmaceutical,drug', 'biotech,research,lab',
                'telecom,network,communication', 'ecommerce,online,digital', 'retail,sales,store', 'education,teaching,training',
                'consulting,consultant,advisory', 'marketing,brand,campaign', 'advertising,creative,design', 'media,entertainment,content',
                'real estate,property', 'construction,building,civil', 'hotel,hospitality,restaurant', 'travel,tourism,airline',
                'logistics,supply chain,warehouse', 'transport,shipping,fleet', 'energy,power,renewable', 'utilities,water,electric',
                'agriculture,farming,crop', 'food,beverage,catering', 'automotive,automobile,vehicle', 'aerospace,aviation,aircraft',
                'insurance,policy,underwriting', 'legal,law,attorney', 'government,public sector', 'ngo,nonprofit,social'
            ]
        }
        
        df = pd.DataFrame(industries_data)
        filepath = os.path.join(self.config_dir, 'industries_database.xlsx')
        df.to_excel(filepath, index=False, sheet_name='Industries')
        logger.info(f"Created default industries database: {filepath}")
        return df
    
    def _load_or_create_config_files(self):
        """Load configuration files or create if not exist"""
        skills_file = os.path.join(self.config_dir, 'skills_database.xlsx')
        benefits_file = os.path.join(self.config_dir, 'benefits_database.xlsx')
        industries_file = os.path.join(self.config_dir, 'industries_database.xlsx')
        
        # Load or create skills
        if os.path.exists(skills_file):
            skills_df = pd.read_excel(skills_file)
            logger.info(f"Loaded skills database: {len(skills_df)} skills")
        else:
            skills_df = self._create_default_skills_file()
        
        # Load or create benefits
        if os.path.exists(benefits_file):
            benefits_df = pd.read_excel(benefits_file)
            logger.info(f"Loaded benefits database: {len(benefits_df)} benefits")
        else:
            benefits_df = self._create_default_benefits_file()
        
        # Load or create industries
        if os.path.exists(industries_file):
            industries_df = pd.read_excel(industries_file)
            logger.info(f"Loaded industries database: {len(industries_df)} industries")
        else:
            industries_df = self._create_default_industries_file()
        
        # Process skills data
        for industry in skills_df['Industry'].unique():
            industry_skills = skills_df[skills_df['Industry'] == industry]
            self.skills_data[industry] = []
            
            for _, row in industry_skills.iterrows():
                skill_entry = {
                    'skill': row['Skill'],
                    'aliases': [alias.strip().lower() for alias in str(row['Aliases']).split(',')],
                    'category': row['Category']
                }
                self.skills_data[industry].append(skill_entry)
        
        # Process benefits data
        self.benefits_data = benefits_df['Benefit'].str.lower().tolist()
        
        # Process industries data
        for _, row in industries_df.iterrows():
            self.industries_data[row['Industry']] = {
                'functional_area': row['Functional_Area'],
                'keywords': [kw.strip().lower() for kw in str(row['Keywords']).split(',')]
            }
    
    def get_skills_for_industry(self, industry):
        """Get skills list for specific industry"""
        return self.skills_data.get(industry, [])
    
    def get_all_skills(self):
        """Get all skills across industries"""
        all_skills = []
        for industry_skills in self.skills_data.values():
            all_skills.extend(industry_skills)
        return all_skills
    
    def get_benefits_list(self):
        """Get benefits list"""
        return self.benefits_data
    
    def get_industry_info(self, job_title, description):
        """Detect industry from job title and description"""
        combined_text = (job_title + ' ' + description).lower()
        
        matched_industries = []
        for industry, info in self.industries_data.items():
            keyword_matches = sum(1 for kw in info['keywords'] if kw in combined_text)
            if keyword_matches > 0:
                matched_industries.append((industry, keyword_matches, info['functional_area']))
        
        if matched_industries:
            matched_industries.sort(key=lambda x: x[1], reverse=True)
            return matched_industries[0][0], matched_industries[0][2]
        
        return 'Information Technology', 'Information Technology'


class IndeedScraper:
    """Enhanced Indeed job scraper with multi-industry support"""
    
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
    
    def __init__(self, headless=True, config_dir='scraper_config'):
        """Initialize the scraper with Chrome WebDriver"""
        self.base_url = "https://in.indeed.com"
        self.jobs = []
        self.driver = None
        self.headless = headless
        
        # Load configuration data
        print("📚 Loading configuration data from Excel files...")
        self.config_loader = DataConfigLoader(config_dir)
        print(f"✅ Configuration loaded successfully!")
        print(f"   - Industries: {len(self.config_loader.industries_data)}")
        print(f"   - Skills: {sum(len(v) for v in self.config_loader.skills_data.values())}")
        print(f"   - Benefits: {len(self.config_loader.benefits_data)}\n")
        
        self._initialize_driver()
    
    def _initialize_driver(self):
        """Initialize Chrome WebDriver with anti-detection measures"""
        try:
            logger.info("Initializing Chrome WebDriver...")
            
            chrome_options = Options()
            
            if self.headless:
                chrome_options.add_argument('--headless=new')
                logger.info("Running in headless mode")
            
            chrome_options.add_argument('--disable-blink-features=AutomationControlled')
            chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
            chrome_options.add_experimental_option('useAutomationExtension', False)
            chrome_options.add_argument('--disable-dev-shm-usage')
            chrome_options.add_argument('--no-sandbox')
            chrome_options.add_argument('--disable-gpu')
            chrome_options.add_argument('--window-size=1920,1080')
            chrome_options.add_argument('--start-maximized')
            chrome_options.add_argument('--disable-notifications')
            chrome_options.add_argument('--disable-popup-blocking')
            chrome_options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
            chrome_options.add_argument('--lang=en-US')
            
            prefs = {
                "profile.default_content_setting_values.notifications": 2,
                "profile.managed_default_content_settings.images": 2
            }
            chrome_options.add_experimental_option("prefs", prefs)
            
            service = Service(ChromeDriverManager().install())
            self.driver = webdriver.Chrome(service=service, options=chrome_options)
            
            self.driver.execute_cdp_cmd('Network.setUserAgentOverride', {
                "userAgent": 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
            })
            self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
            
            logger.info("✅ Chrome WebDriver initialized successfully")
            
        except Exception as e:
            logger.error(f"Failed to initialize WebDriver: {e}")
            raise
    
    def _human_delay(self, min_seconds=2, max_seconds=5):
        """Add random human-like delay"""
        delay = random.uniform(min_seconds, max_seconds)
        time.sleep(delay)
    
    def _scroll_page(self):
        """Simulate human scrolling behavior"""
        try:
            total_height = self.driver.execute_script("return document.body.scrollHeight")
            for i in range(1, 4):
                self.driver.execute_script(f"window.scrollTo(0, {total_height * i / 4});")
                time.sleep(random.uniform(0.5, 1))
        except Exception as e:
            logger.warning(f"Error during scrolling: {e}")
    
    def _extract_postal_code(self, location_str, description):
        """Extract postal code from location string or description"""
        if not location_str and not description:
            return ''
        
        postal_patterns = [
            r'\b\d{6}\b',
            r'\bpin\s*code?\s*:?\s*(\d{6})\b',
            r'\bpincode\s*:?\s*(\d{6})\b',
            r'\bpin\s*:?\s*(\d{6})\b',
        ]
        
        if location_str:
            for pattern in postal_patterns:
                match = re.search(pattern, location_str, re.IGNORECASE)
                if match:
                    postal = match.group(1) if match.lastindex else match.group(0)
                    return postal.strip()
        
        if description:
            for pattern in postal_patterns:
                match = re.search(pattern, description, re.IGNORECASE)
                if match:
                    postal = match.group(1) if match.lastindex else match.group(0)
                    return postal.strip()
        
        return ''
    
    def _extract_street_address(self, description, location_str):
        """Extract street address from job description or location"""
        if not description and not location_str:
            return ''
        
        address_patterns = [
            r'(?:address|location|office)\s*:?\s*([^.\n]{10,100}(?:road|street|lane|avenue|nagar|sector|phase|block|building|tower|plaza|complex|park)[^.\n]{0,50})',
            r'(?:located at|situated at|based at)\s*:?\s*([^.\n]{10,100})',
            r'\d+[,\s]+(?:[^,\n]{5,50}(?:road|street|lane|avenue|nagar|sector|phase|block|building|tower|plaza|complex|park)[^,\n]{0,30})',
        ]
        
        text_to_search = (description or '') + ' ' + (location_str or '')
        
        for pattern in address_patterns:
            match = re.search(pattern, text_to_search, re.IGNORECASE)
            if match:
                address = match.group(1) if match.lastindex else match.group(0)
                address = re.sub(r'\s+', ' ', address).strip()
                if len(address) > 150:
                    address = address[:150]
                return address
        
        return ''
    
    def _parse_location(self, location_str):
        """Parse location string into City, State, Country"""
        if not location_str or location_str == 'Unknown Location':
            return '', '', 'India'
        
        parts = [p.strip() for p in location_str.split(',')]
        
        if len(parts) >= 3:
            return parts[-2], parts[-1], 'India'
        elif len(parts) == 2:
            return parts[0], parts[1], 'India'
        elif len(parts) == 1:
            return parts[0], '', 'India'
        
        return '', '', 'India'
    
    def _parse_salary(self, salary_str):
        """Parse salary string into From, To, Currency, Period"""
        if not salary_str or salary_str == 'Not listed':
            return '', '', 'INR', 'Monthly'
        
        salary_clean = salary_str.replace('₹', '').replace(',', '').replace('Rs', '').strip()
        
        period = 'Monthly'
        if any(word in salary_str.lower() for word in ['year', 'annual', 'pa', 'per annum', 'lpa']):
            period = 'Yearly'
        elif any(word in salary_str.lower() for word in ['month', 'per month']):
            period = 'Monthly'
        elif any(word in salary_str.lower() for word in ['hour', 'per hour']):
            period = 'Hourly'
        elif any(word in salary_str.lower() for word in ['week', 'per week']):
            period = 'Weekly'
        
        numbers = re.findall(r'\d+(?:,\d+)*(?:\.\d+)?', salary_str.replace(',', ''))
        
        if len(numbers) >= 2:
            sal_from = numbers[0].replace(',', '')
            sal_to = numbers[1].replace(',', '')
            return sal_from, sal_to, 'INR', period
        elif len(numbers) == 1:
            sal = numbers[0].replace(',', '')
            return sal, sal, 'INR', period
        
        return '', '', 'INR', period
    
    def _extract_salary_from_description(self, description):
        """Extract salary information from job description"""
        if not description:
            return '', '', 'INR', 'Monthly'
        
        patterns = [
            r'(?:₹|Rs\.?|INR)\s*(\d+(?:,\d+)*(?:\.\d+)?)\s*(?:to|[-–])\s*(?:₹|Rs\.?|INR)?\s*(\d+(?:,\d+)*(?:\.\d+)?)',
            r'(\d+(?:,\d+)*)\s*(?:to|[-–])\s*(\d+(?:,\d+)*)\s*(?:LPA|lpa|per annum|pa)',
            r'(?:salary|ctc|compensation).*?(\d+(?:,\d+)*)\s*(?:to|[-–])\s*(\d+(?:,\d+)*)',
        ]
        
        for pattern in patterns:
            match = re.search(pattern, description, re.IGNORECASE)
            if match:
                sal_from = match.group(1).replace(',', '')
                sal_to = match.group(2).replace(',', '')
                
                context = description[max(0, match.start()-50):min(len(description), match.end()+50)].lower()
                period = 'Monthly'
                if any(word in context for word in ['year', 'annual', 'pa', 'lpa']):
                    period = 'Yearly'
                
                return sal_from, sal_to, 'INR', period
        
        return '', '', 'INR', 'Monthly'
    
    def _extract_skills_from_config(self, description, industry='Information Technology'):
        """Extract skills from description using config data"""
        if not description:
            return ''
        
        description_lower = description.lower()
        found_skills = []
        
        # Get skills for detected industry and general skills
        industry_skills = self.config_loader.get_skills_for_industry(industry)
        if not industry_skills:
            industry_skills = self.config_loader.get_all_skills()
        
        for skill_entry in industry_skills:
            skill_name = skill_entry['skill']
            aliases = skill_entry['aliases']
            
            # Check if skill or any alias is in description
            if skill_name.lower() in description_lower or any(alias in description_lower for alias in aliases):
                if skill_name not in found_skills:
                    found_skills.append(skill_name)
        
        return ','.join(found_skills[:15])
    
    def _extract_benefits_from_config(self, soup, description):
        """Extract benefits from description using config data"""
        benefits_found = []
        
        # Extract from Indeed's benefits section
        benefit_section = soup.find('div', class_='jobsearch-BenefitsSection')
        if not benefit_section:
            benefit_section = soup.find('div', id='benefits')
        if not benefit_section:
            benefit_section = soup.find_all('div', class_='attribute_snippet')
        
        if benefit_section:
            if isinstance(benefit_section, list):
                for section in benefit_section:
                    benefit_items = section.find_all(['div', 'li', 'span'])
                    for item in benefit_items:
                        text = item.get_text(strip=True)
                        if text and len(text) > 5 and len(text) < 100:
                            benefits_found.append(text)
            else:
                benefit_items = benefit_section.find_all(['div', 'li', 'span'])
                for item in benefit_items:
                    text = item.get_text(strip=True)
                    if text and len(text) > 5 and len(text) < 100:
                        benefits_found.append(text)
        
        # Match against config benefits
        if description:
            description_lower = description.lower()
            config_benefits = self.config_loader.get_benefits_list()
            
            for benefit in config_benefits:
                if benefit in description_lower and benefit not in [b.lower() for b in benefits_found]:
                    benefits_found.append(benefit.title())
        
        # Remove duplicates
        unique_benefits = []
        for benefit in benefits_found:
            if benefit not in unique_benefits:
                unique_benefits.append(benefit)
        
        return ', '.join(unique_benefits[:12])
    
    def _extract_company_info(self, soup, company_name):
        """Extract comprehensive company information"""
        company_info = {
            'description': '',
            'website': '',
            'employees': '',
            'phone': '',
            'email': ''
        }
        
        # Extract company description
        company_desc_elem = (
            soup.find('div', class_='jobsearch-CompanyInfoContainer') or
            soup.find('div', id='companyInfo') or
            soup.find('div', class_='jobsearch-CompanyReview')
        )
        
        if company_desc_elem:
            desc_text = company_desc_elem.get_text(strip=True)
            company_info['description'] = desc_text[:300] if desc_text else ''
        
        # Extract company website - look for actual company links
        website_elem = None
        
        # Try to find company website link (not Indeed link)
        all_links = soup.find_all('a', href=True)
        for link in all_links:
            href = link.get('href', '')
            # Skip Indeed internal links
            if href and 'indeed.com' not in href and any(domain in href for domain in ['.com', '.in', '.org', '.net', 'http']):
                # Check if it's in company info section
                if 'company' in str(link.parent).lower() or 'website' in link.get_text().lower():
                    website_elem = link
                    break
        
        # Alternative: look for company info div
        if not website_elem:
            company_links_div = soup.find('div', attrs={'data-testid': 'infoEntity-CompanyWebsite'})
            if company_links_div:
                website_elem = company_links_div.find('a', href=True)
        
        if website_elem:
            website = website_elem.get('href', '')
            # Clean up the URL
            if website and 'indeed.com' not in website:
                company_info['website'] = website
        
        # Extract company size/employees
        employees_elem = soup.find('div', attrs={'data-testid': 'infoEntity-CompanySize'})
        if not employees_elem:
            # Look for text patterns
            page_text = soup.get_text()
            employees_match = re.search(r'(\d+[\+\-to\s]*\d*)\s*employees?', page_text, re.IGNORECASE)
            if employees_match:
                company_info['employees'] = employees_match.group(1)
        else:
            company_info['employees'] = employees_elem.get_text(strip=True)
        
        # Extract phone from description
        if company_info['description']:
            phone_match = re.search(r'(?:\+91[\-\s]?)?[6-9]\d{9}', company_info['description'])
            if phone_match:
                company_info['phone'] = phone_match.group(0)
        
        # Extract email from description
        if company_info['description']:
            email_match = re.search(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', company_info['description'])
            if email_match:
                company_info['email'] = email_match.group(0)
        
        return company_info
    
    def _determine_career_level(self, title, description):
        """Determine career level from title and description"""
        title_lower = title.lower()
        desc_lower = description.lower() if description else ''
        
        if any(word in title_lower for word in ['senior', 'lead', 'principal', 'architect', 'manager', 'head', 'director']):
            return 'Senior Level'
        elif any(word in title_lower for word in ['junior', 'entry', 'fresher', 'trainee', 'intern', 'graduate']):
            return 'Entry Level'
        else:
            return 'Mid Level'
    
    def _determine_experience(self, description):
        """Extract experience requirement from description"""
        if not description:
            return ''
        
        patterns = [
            r'(\d+)\+?\s*(?:to|\-)\s*(\d+)\s*years?',
            r'(\d+)\s*\+?\s*years?',
        ]
        
        for pattern in patterns:
            match = re.search(pattern, description.lower())
            if match:
                if len(match.groups()) == 2:
                    return f"{match.group(1)}-{match.group(2)} Years"
                else:
                    return f"{match.group(1)}+ Years"
        
        return ''
    
    def _calculate_expiry_date(self):
        """Calculate expiry date (30 days from now)"""
        expiry = datetime.now() + timedelta(days=30)
        return expiry.strftime('%Y-%m-%d')
    
    def search_jobs_multi_page(self, job_title, location="", max_results=100):
        """Search for jobs across multiple pages - SIMPLIFIED LOGIC FROM v4.0"""
        logger.info(f"Searching for: '{job_title}' in '{location or 'All Locations'}' (Max: {max_results})")
        
        all_jobs = []
        page_num = 0
        
        while len(all_jobs) < max_results:
            try:
                # Calculate start parameter (0, 10, 20, 30...)
                start = page_num * 10
                
                search_params = f"q={quote_plus(job_title)}"
                if location:
                    search_params += f"&l={quote_plus(location)}"
                search_params += f"&start={start}"
                
                search_url = f"{self.base_url}/jobs?{search_params}"
                
                logger.info(f"Page {page_num + 1}: {search_url}")
                print(f"\n📄 Scraping page {page_num + 1}...")
                
                self.driver.get(search_url)
                self._human_delay(3, 5)
                self._scroll_page()
                self._human_delay(1, 2)
                
                soup = BeautifulSoup(self.driver.page_source, 'html.parser')
                
                # Find job cards - SIMPLE APPROACH
                job_cards = []
                selectors = [
                    'div.job_seen_beacon',
                    'div.cardOutline',
                    'td.resultContent',
                    'div.slider_item',
                    'div[data-jk]'
                ]
                
                for selector in selectors:
                    if '.' in selector:
                        class_name = selector.split('.')[1]
                        job_cards = soup.find_all('div', class_=class_name)
                    else:
                        job_cards = soup.find_all('div', attrs={'data-jk': True})
                    
                    if job_cards:
                        logger.info(f"Found {len(job_cards)} job cards on page {page_num + 1}")
                        break
                
                if not job_cards:
                    logger.warning(f"No job cards found on page {page_num + 1}")
                    break
                
                # Parse job cards
                page_jobs = []
                for idx, card in enumerate(job_cards):
                    try:
                        job_data = self._parse_job_card(card)
                        if job_data:
                            page_jobs.append(job_data)
                    except Exception as e:
                        logger.warning(f"Error parsing job card: {e}")
                        continue
                
                if not page_jobs:
                    logger.warning(f"No jobs parsed from page {page_num + 1}")
                    break
                
                all_jobs.extend(page_jobs)
                print(f"  ✅ Found {len(page_jobs)} jobs (Total: {len(all_jobs)})")
                
                # Check if we have enough jobs
                if len(all_jobs) >= max_results:
                    break
                
                # Check if there's a next page
                next_button = soup.find('a', attrs={'aria-label': 'Next Page'})
                if not next_button:
                    logger.info("No more pages available")
                    break
                
                page_num += 1
                
                # Delay between pages
                delay = random.uniform(4, 7)
                print(f"  ⏳ Waiting {delay:.1f}s before next page...")
                time.sleep(delay)
                
            except Exception as e:
                logger.error(f"Error on page {page_num + 1}: {e}")
                break
        
        logger.info(f"✅ Total jobs found across {page_num + 1} pages: {len(all_jobs)}")
        return all_jobs[:max_results]
    
    def _parse_job_card(self, card):
        """Parse individual job card from search results"""
        try:
            job_id = card.get('data-jk')
            if not job_id:
                job_link = card.find('a', attrs={'data-jk': True})
                job_id = job_link.get('data-jk') if job_link else None
            
            if not job_id:
                return None
            
            title_elem = (
                card.find('h2', class_='jobTitle') or
                card.find('a', class_='jcs-JobTitle') or
                card.find('span', id=lambda x: x and 'jobTitle' in x) or
                card.find('h2', class_='title') or
                card.find('a', attrs={'aria-label': True})
            )
            
            title = ''
            if title_elem:
                title_clone = BeautifulSoup(str(title_elem), 'html.parser')
                for unwanted in title_clone.find_all(['span']):
                    if unwanted.get_text(strip=True).lower() in ['new', '']:
                        unwanted.decompose()
                title = title_clone.get_text(strip=True)
            
            if not title or title == 'Unknown Title':
                link = card.find('a', href=lambda x: x and '/viewjob' in x)
                if link:
                    title = link.get('aria-label', '') or link.get_text(strip=True)
            
            if not title:
                title = 'Software Developer'
            
            company_elem = (
                card.find('span', class_='companyName') or
                card.find('span', attrs={'data-testid': 'company-name'})
            )
            company = company_elem.get_text(strip=True) if company_elem else 'Unknown Company'
            
            location_elem = (
                card.find('div', class_='companyLocation') or
                card.find('div', attrs={'data-testid': 'text-location'})
            )
            location = location_elem.get_text(strip=True) if location_elem else 'Unknown Location'
            
            salary_elem = (
                card.find('span', class_='salary-snippet') or
                card.find('div', class_='metadata salary-snippet-container') or
                card.find('div', class_='attribute_snippet')
            )
            salary = salary_elem.get_text(strip=True) if salary_elem else 'Not listed'
            
            snippet_elem = (
                card.find('div', class_='job-snippet') or
                card.find('div', attrs={'data-testid': 'job-snippet'}) or
                card.find('ul', class_='job-snippet')
            )
            snippet = snippet_elem.get_text(strip=True) if snippet_elem else ''
            
            job_url = f"{self.base_url}/viewjob?jk={job_id}"
            
            return {
                'id': job_id,
                'title': title,
                'company': company,
                'location': location,
                'salary': salary,
                'snippet': snippet[:200],
                'url': job_url
            }
            
        except Exception as e:
            logger.error(f"Error parsing job card: {e}")
            return None
    
    def scrape_job_details(self, job_url, job_data):
        """Scrape detailed information from individual job posting"""
        try:
            logger.info(f"Scraping details from: {job_url}")
            
            self.driver.get(job_url)
            self._human_delay(2, 4)
            self._scroll_page()
            self._human_delay(1, 2)
            
            soup = BeautifulSoup(self.driver.page_source, 'html.parser')
            
            # Extract title
            title = job_data['title']
            title_elem = (
                soup.find('h1', class_='jobsearch-JobInfoHeader-title') or
                soup.find('h2', class_='jobsearch-JobInfoHeader-title') or
                soup.find('h1', attrs={'data-testid': 'job-title'})
            )
            if title_elem:
                title = title_elem.get_text(strip=True)
            
            # Extract company
            company = job_data['company']
            company_elem = (
                soup.find('div', attrs={'data-company-name': 'true'}) or
                soup.find('a', class_='jobsearch-InlineCompanyRating-companyHeader') or
                soup.find('div', class_='jobsearch-CompanyInfoContainer') or
                soup.find('span', class_='companyName')
            )
            if company_elem:
                company = company_elem.get_text(strip=True)
            
            # Extract location
            location_text = job_data['location']
            location_elem = (
                soup.find('div', class_='jobsearch-JobInfoHeader-subtitle') or
                soup.find('div', attrs={'data-testid': 'job-location'})
            )
            if location_elem:
                location_text = location_elem.get_text(strip=True)
            
            # Extract salary
            salary_text = job_data['salary']
            salary_elem = (
                soup.find('div', id='salaryInfoAndJobType') or
                soup.find('span', class_='jobsearch-JobMetadataHeader-item') or
                soup.find('div', class_='jobsearch-JobMetadataHeader-item')
            )
            if salary_elem:
                salary_text = salary_elem.get_text(strip=True)
            
            # Get full description
            desc_elem = (
                soup.find('div', id='jobDescriptionText') or
                soup.find('div', class_='jobsearch-jobDescriptionText')
            )
            
            full_description = ''
            if desc_elem:
                full_description = desc_elem.get_text(separator=' ', strip=True)
            else:
                full_description = job_data['snippet']
            
            # Detect industry using config loader
            industry, functional_area = self.config_loader.get_industry_info(title, full_description)
            
            # Extract company information
            company_info = self._extract_company_info(soup, company)
            
            # Extract benefits using enhanced method with config
            benefits = self._extract_benefits_from_config(soup, full_description)
            
            # Extract skills using config for detected industry
            skills = self._extract_skills_from_config(full_description, industry)
            
            # Extract street address and postal code
            street_address = self._extract_street_address(full_description, location_text)
            postal_code = self._extract_postal_code(location_text, full_description)
            
            # Job type
            job_type_elem = (
                soup.find('div', attrs={'data-testid': 'job-type-label'}) or
                soup.find('div', class_='jobsearch-JobMetadataHeader-item')
            )
            job_type_text = job_type_elem.get_text(strip=True) if job_type_elem else ''
            
            job_type = 'Full Time'
            if 'part' in job_type_text.lower():
                job_type = 'Part Time'
            elif 'contract' in job_type_text.lower():
                job_type = 'Contract'
            elif 'temporary' in job_type_text.lower():
                job_type = 'Temporary'
            elif 'internship' in job_type_text.lower() or 'intern' in title.lower():
                job_type = 'Internship'
            
            # Parse location
            city, state, country = self._parse_location(location_text)
            
            # Parse salary
            salary_from, salary_to, salary_currency, salary_period = self._parse_salary(salary_text)
            
            if not salary_from and not salary_to:
                salary_from, salary_to, salary_currency, salary_period = self._extract_salary_from_description(full_description)
            
            # Determine career level
            career_level = self._determine_career_level(title, full_description)
            
            # Extract experience
            experience = self._determine_experience(full_description)
            
            # Is Freelance
            is_freelance = 'Yes' if 'freelance' in full_description.lower() or 'remote' in location_text.lower() else 'No'
            
            # Build template format
            template_data = {
                'Company Name': company,
                'Job Title': title,
                'Job Description': full_description[:1000] if full_description else job_data['snippet'],
                'Benefits': benefits,
                'Skills': skills,
                'Country': country,
                'State': state,
                'City': city,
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
                'Job Type': job_type,
                'Job Shift': 'Morning',
                'Number of Positions': '1',
                'Expiry Date': self._calculate_expiry_date(),
                'Gender': 'No Preference',
                'Degree Level': 'Bachelor',
                'Job Experience': experience,
                'Is Active': '1',
                'Is Featured': '',
                'Company Description': company_info['description'][:300] if company_info['description'] else '',
                'Industry': industry,
                'Company Country': country,
                'Company State': state,
                'Company City': city,
                'Phone': company_info['phone'],
                'Email': company_info['email'],
                'Website': company_info['website'],
                'Total Employees': company_info['employees'],
                'Established In': ''
            }
            
            logger.info(f"✅ Successfully scraped - Industry: {industry}")
            return template_data
            
        except Exception as e:
            logger.error(f"Error scraping job details: {e}")
            return None
    
    def scrape_multiple_jobs(self, job_title, location="", num_jobs=10):
        """Main method to search and scrape multiple jobs"""
        logger.info(f"Starting multi-job scraping: {num_jobs} jobs")
        
        # Use multi-page search with simplified logic
        search_results = self.search_jobs_multi_page(job_title, location, max_results=num_jobs)
        
        if not search_results:
            logger.warning("No search results found")
            return []
        
        logger.info(f"Found {len(search_results)} jobs to scrape")
        print(f"\n{'='*60}")
        print(f"📥 Scraping details for {len(search_results)} jobs...")
        print(f"{'='*60}\n")
        
        scraped_jobs = []
        failed_jobs = []
        
        for idx, job in enumerate(search_results, 1):
            try:
                print(f"[{idx}/{len(search_results)}] {job['title']} at {job['company']}")
                
                job_details = self.scrape_job_details(job['url'], job)
                
                if job_details:
                    scraped_jobs.append(job_details)
                    print(f"  ✅ Success - Industry: {job_details['Industry']}")
                    # Show some extracted info
                    if job_details['Skills']:
                        print(f"  🔧 Skills: {job_details['Skills'][:50]}...")
                    if job_details['Benefits']:
                        print(f"  💼 Benefits: {job_details['Benefits'][:50]}...")
                    print()
                else:
                    failed_jobs.append(job)
                    print(f"  ⚠️  Failed\n")
                
                if idx < len(search_results):
                    delay = random.uniform(3, 6)
                    print(f"  ⏳ Waiting {delay:.1f}s before next job...\n")
                    time.sleep(delay)
                    
            except KeyboardInterrupt:
                logger.warning("Scraping interrupted by user")
                break
            except Exception as e:
                logger.error(f"Unexpected error scraping job {idx}: {e}")
                failed_jobs.append(job)
                continue
        
        self.jobs = scraped_jobs
        
        print(f"\n{'='*60}")
        print(f"📊 Scraping Summary")
        print(f"{'='*60}")
        print(f"✅ Successfully scraped: {len(scraped_jobs)}")
        print(f"❌ Failed: {len(failed_jobs)}")
        print(f"📈 Success rate: {len(scraped_jobs)/len(search_results)*100:.1f}%")
        print(f"{'='*60}\n")
        
        logger.info(f"Scraping completed: {len(scraped_jobs)} successful, {len(failed_jobs)} failed")
        
        return scraped_jobs
    
    def export_to_csv(self, filename=None):
        """Export scraped jobs to CSV in template format"""
        if not self.jobs:
            logger.warning("No jobs to export")
            print("⚠️  No jobs to export!")
            return False
        
        try:
            if not filename:
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                filename = f"indeed_jobs_template_{timestamp}.csv"
            
            with open(filename, 'w', newline='', encoding='utf-8') as f:
                writer = csv.DictWriter(f, fieldnames=self.TEMPLATE_HEADERS)
                writer.writeheader()
                writer.writerows(self.jobs)
            
            file_size = os.path.getsize(filename) / 1024
            logger.info(f"Exported {len(self.jobs)} jobs to {filename} ({file_size:.2f} KB)")
            print(f"✅ Exported {len(self.jobs)} jobs to {filename}")
            print(f"📊 File size: {file_size:.2f} KB")
            return True
            
        except Exception as e:
            logger.error(f"Error exporting to CSV: {e}")
            print(f"❌ Error exporting to CSV: {e}")
            return False
    
    def export_to_json(self, filename=None):
        """Export scraped jobs to JSON file"""
        if not self.jobs:
            logger.warning("No jobs to export")
            print("⚠️  No jobs to export!")
            return False
        
        try:
            if not filename:
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                filename = f"indeed_jobs_template_{timestamp}.json"
            
            with open(filename, 'w', encoding='utf-8') as f:
                json.dump(self.jobs, f, indent=2, ensure_ascii=False)
            
            file_size = os.path.getsize(filename) / 1024
            logger.info(f"Exported {len(self.jobs)} jobs to {filename} ({file_size:.2f} KB)")
            print(f"✅ Exported {len(self.jobs)} jobs to {filename}")
            print(f"📊 File size: {file_size:.2f} KB")
            return True
            
        except Exception as e:
            logger.error(f"Error exporting to JSON: {e}")
            print(f"❌ Error exporting to JSON: {e}")
            return False
    
    def close(self):
        """Close the browser and cleanup"""
        try:
            if self.driver:
                self.driver.quit()
                logger.info("Browser closed successfully")
                print("🔒 Browser closed")
        except Exception as e:
            logger.error(f"Error closing browser: {e}")


def print_banner():
    """Print application banner"""
    banner = """
╔══════════════════════════════════════════════════════════════╗
║                                                              ║
║      🔍 Indeed Job Scraper - Multi-Industry Edition         ║
║                     Version 5.1 (FIXED)                     ║
║                                                              ║
║  ✨ Multi-page scraping (up to 300+ jobs) - FIXED          ║
║  🏥 Healthcare, IT, Finance, Engineering & More             ║
║  📊 External Excel configuration files                      ║
║  🔧 Industry-specific skills extraction                     ║
║  💼 Smart benefits detection                                ║
║  🏢 Complete company information                            ║
║                                                              ║
╚══════════════════════════════════════════════════════════════╝
    """
    print(banner)


def main():
    """Main application entry point"""
    print_banner()
    
    try:
        job_title = input("Enter job title (e.g., Software Engineer, Nurse, Accountant): ").strip()
        if not job_title:
            print("❌ Job title is required!")
            return
        
        location = input("Enter location (e.g., Delhi, Mumbai) [Optional]: ").strip()
        
        num_jobs_input = input("Number of jobs to scrape (default 20, max 300): ").strip()
        try:
            num_jobs = int(num_jobs_input) if num_jobs_input else 20
            num_jobs = min(num_jobs, 300)
        except ValueError:
            num_jobs = 20
        
        headless_input = input("Run in headless mode? (y/n) [default: y]: ").strip().lower()
        headless = headless_input != 'n'
        
    except KeyboardInterrupt:
        print("\n\n⚠️  Input cancelled by user")
        return
    
    scraper = None
    
    try:
        print("\n🚀 Starting Indeed Job Scraper...")
        print(f"📋 Target: {num_jobs} jobs for '{job_title}' in '{location or 'All Locations'}'")
        scraper = IndeedScraper(headless=headless)
        
        jobs = scraper.scrape_multiple_jobs(job_title, location, num_jobs)
        
        if not jobs:
            print("\n❌ No jobs were scraped. Please try again with different parameters.")
            return
        
        print(f"\n{'='*60}")
        print("💾 Export Options")
        print(f"{'='*60}\n")
        
        scraper.export_to_csv()
        
        export_json = input("\nAlso export to JSON? (y/n): ").strip().lower()
        if export_json == 'y':
            scraper.export_to_json()
        
        print(f"\n{'='*60}")
        print("✅ Scraping completed successfully!")
        print(f"{'='*60}\n")
        print("📝 Log file saved: indeed_scraper.log")
        print(f"📊 Total jobs scraped: {len(jobs)}")
        print(f"📁 Config files in: scraper_config/ directory")
        print("\n💡 Tip: Customize skills/benefits in Excel files for better extraction!")
        print("\nThank you for using Indeed Job Scraper! 🎉\n")
        
    except KeyboardInterrupt:
        print("\n\n⚠️  Scraping interrupted by user")
        logger.warning("Application interrupted by user")
    except Exception as e:
        print(f"\n❌ Unexpected error: {e}")
        logger.exception("Unexpected error in main()")
    finally:
        if scraper:
            scraper.close()


if __name__ == "__main__":
    main()