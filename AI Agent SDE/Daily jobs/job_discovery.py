#!/usr/bin/env python3
"""
Automated SDE Job Discovery System
Discovers jobs from Greenhouse, Lever, Ashby APIs and other public sources.
Designed for headless execution (GitHub Actions).
"""

import json
import os
import re
import sys
import time
import hashlib
from datetime import datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional, Any, Tuple
from urllib.parse import urlparse, urljoin

# Dependencies with auto-install
try:
    import requests
except ImportError:
    subprocess = __import__('subprocess')
    subprocess.run([sys.executable, "-m", "pip", "install", "requests", "--break-system-packages"], check=True)
    import requests

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    subprocess = __import__('subprocess')
    subprocess.run([sys.executable, "-m", "pip", "install", "openpyxl", "--break-system-packages"], check=True)
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

try:
    from bs4 import BeautifulSoup
except ImportError:
    subprocess = __import__('subprocess')
    subprocess.run([sys.executable, "-m", "pip", "install", "beautifulsoup4", "lxml", "--break-system-packages"], check=True)
    from bs4 import BeautifulSoup

try:
    import feedparser
except ImportError:
    subprocess = __import__('subprocess')
    subprocess.run([sys.executable, "-m", "pip", "install", "feedparser", "--break-system-packages"], check=True)
    import feedparser

# Configuration
BASE_DIR = Path(__file__).parent
SOURCES_FILE = BASE_DIR / "sources.json"
TRACKER_FILE = BASE_DIR / "job_tracker.json"
EMAIL_CONFIG_FILE = BASE_DIR / "email_config.json"
DISCOVERY_LOG_FILE = BASE_DIR / "discovery_log.json"
REPORTS_DIR = BASE_DIR

# Search configuration
EXCLUDED_ROLES = [
    'data analyst', 'data scientist', 'ai engineer', 'ml engineer',
    'machine learning engineer', 'devops', 'qa engineer', 'quality assurance',
    'test engineer', 'frontend developer', 'front-end developer',
    'ui developer', 'technical support', 'support engineer'
]
TARGET_GRAD_YEAR = 2028
TARGET_SKILLS = ['java', 'dsa', 'data structure', 'algorithm', 'oop', 'object oriented', 'python', 'cpp', 'c++']
INDIA_LOCATIONS = ['india', 'bangalore', 'bengaluru', 'hyderabad', 'chennai', 'pune', 'mumbai', 'delhi', 'gurugram', 'noida', 'remote', 'work from home']


def load_sources() -> Dict:
    """Load source configurations."""
    if SOURCES_FILE.exists():
        with open(SOURCES_FILE, 'r') as f:
            return json.load(f)
    return {}


def load_tracker() -> Dict:
    """Load job tracker (duplicate database)."""
    if TRACKER_FILE.exists():
        with open(TRACKER_FILE, 'r') as f:
            return json.load(f)
    return {
        "version": "2.0",
        "last_updated": datetime.now().strftime('%Y-%m-%d'),
        "seen_jobs": [],
        "statistics": {
            "total_processed": 0,
            "total_internships": 0,
            "total_fulltime": 0,
            "duplicates_removed": 0,
            "last_run": None
        }
    }


def save_tracker(tracker: Dict):
    """Save job tracker."""
    tracker["last_updated"] = datetime.now().strftime('%Y-%m-%d')
    with open(TRACKER_FILE, 'w') as f:
        json.dump(tracker, f, indent=2)


def load_discovery_log() -> Dict:
    """Load discovery log."""
    if DISCOVERY_LOG_FILE.exists():
        with open(DISCOVERY_LOG_FILE, 'r') as f:
            return json.load(f)
    return {"runs": []}


def save_discovery_log(log: Dict):
    """Save discovery log."""
    with open(DISCOVERY_LOG_FILE, 'w') as f:
        json.dump(log, f, indent=2)


def is_internship(title: str, description: str) -> bool:
    """Check if job is an internship."""
    text = f"{title} {description}".lower()
    return any(kw in text for kw in ['intern', 'internship', 'student program', 'summer intern'])

def is_excluded_role(title: str, description: str) -> bool:
    """Allow only SDE related roles."""

    title = title.lower()

    allowed_roles = [
        "software engineer",
        "software development engineer",
        "sde",
        "sde 1",
        "associate software engineer",
        "graduate software engineer",
        "software engineer intern",
        "sde intern"
    ]

    if any(role in title for role in allowed_roles):
        return False

    return True


def is_india_or_remote(title: str, description: str, location: str) -> bool:
    """Check if job is India-based or remote."""

    text = f"{title} {description} {location}".lower()

    blocked_locations = [
        "united states",
        "usa",
        "us-remote",
        "us remote",
        "canada",
        "uk",
        "london",
        "germany",
        "singapore",
        "australia"
    ]

    for country in blocked_locations:
        if country in text:
            return False

    # Check for India locations
   for loc in INDIA_LOCATIONS:
       if loc in location.lower():
           return True
           
    # Check for remote-friendly
    if 'remote' in text and ('india' in text or 'asia' in text or 'apac' in text):
        return True

    # If location is explicitly India
    location_lower = location.lower()

    for loc in INDIA_LOCATIONS:
        if loc in location_lower:
            return True

    return False


def check_2028_eligibility(description: str) -> Tuple[bool, str]:
    """Check if job mentions 2028 graduation year eligibility."""
    text = description.lower()

    # Find all graduation years mentioned
    grad_years = re.findall(r'(20\d{2})', text)
    unique_years = sorted(set(grad_years))

    if '2028' in grad_years:
        return True, f"2028 eligible ✓ (mentioned: {', '.join(unique_years)})"

    # Check for class of 2028 phrasing
    if 'class of 2028' in text or 'graduating in 2028' in text:
        return True, "2028 eligible ✓"

    # Check for year ranges that include 2028
    year_range_match = re.search(r'(?:graduation|graduating|class).?(?:year)?[:\s]*(\d{4})\s*[-–]\s*(\d{4})', text)
    if year_range_match:
        start, end = int(year_range_match.group(1)), int(year_range_match.group(2))
        if start <= 2028 <= end:
            return True, f"2028 eligible ✓ (range: {start}-{end})"

    # If no year info found
    if not unique_years:
        return False, "⚠️ Graduation year not specified - verify manually"

    # Years mentioned but not 2028
    return False, f"⚠️ Years mentioned: {', '.join(unique_years)} - 2028 not listed"


def extract_skills(description: str) -> str:
    """Extract relevant skills from job description."""
    text = description.lower()
    found = []

    for skill in TARGET_SKILLS:
        if skill in text:
            found.append(skill.upper() if len(skill) <= 3 else skill.title())

    return ", ".join(found) if found else "Not explicitly listed"


def generate_job_id(company: str, title: str, url: str) -> str:
    """Generate unique job ID for deduplication."""
    content = f"{company}|{title}|{url}"
    return hashlib.md5(content.encode()).hexdigest()[:16]


def is_duplicate(tracker: Dict, job_id: str) -> bool:
    """Check if job is duplicate."""
    return job_id in tracker["seen_jobs"]


def add_to_tracker(tracker: Dict, job_id: str, job_type: str):
    """Add job to tracker."""
    tracker["seen_jobs"].append(job_id)
    tracker["statistics"]["total_processed"] += 1
    if 'intern' in job_type.lower():
        tracker["statistics"]["total_internships"] += 1
    else:
        tracker["statistics"]["total_fulltime"] += 1


class JobDiscovery:
    """Discovers jobs from various ATS platforms."""

    def __init__(self):
        self.sources = load_sources()
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Accept': 'application/json, text/html, */*',
        })
        self.results = []
        self.stats = {
            "sources_attempted": 0,
            "sources_succeeded": 0,
            "sources_failed": 0,
            "total_jobs_found": 0,
            "jobs_filtered": 0,
            "duplicates_found": 0
        }
        self.errors = []

    def fetch_greenhouse(self, company: str, board: str) -> List[Dict]:
        """Fetch jobs from Greenhouse API."""
        base_url = self.sources.get("greenhouse", {}).get("base_url", "")
        if not base_url:
            return []

        url = base_url.format(board=board)
        params = {"content": True}

        try:
            resp = self.session.get(url, params=params, timeout=30)
            if resp.status_code != 200:
                self.errors.append(f"Greenhouse/{company}: HTTP {resp.status_code}")
                return []

            data = resp.json()
            jobs = []

            for job in data.get("jobs", []):
                title = job.get("title", "")
                location = job.get("location", {}).get("name", "")
                description = job.get("content", "") or ""

                # Filter: SDE roles only
                if is_excluded_role(title, description):
                    continue

                # Filter: India or remote
                if not is_india_or_remote(title, description, location):
                    continue

                # Determine job type
                job_type = "Internship" if is_internship(title, description) else "Full-time"

                # Check eligibility
                is_2028, eligibility_note = check_2028_eligibility(description)

                

                jobs.append({
                    "company": company.title(),
                    "title": title,
                    "type": job_type,
                    "location": location or "Not specified",
                    "eligibility": eligibility_note,
                    "eligibility_status": "2028 Eligible ✓" if is_2028 else eligibility_note,
                    "skills": extract_skills(description),
                    "posted_date": datetime.now().strftime('%Y-%m-%d'),
                    "deadline": "Not specified",
                    "link": job.get("absolute_url", ""),
                    "source": "Greenhouse",
                    "is_2028_eligible": is_2028,
                    "raw_description": description[:500]
                })

            return jobs

        except Exception as e:
            self.errors.append(f"Greenhouse/{company}: {str(e)}")
            return []

    def fetch_lever(self, company: str, board: str) -> List[Dict]:
        """Fetch jobs from Lever API."""
        base_url = self.sources.get("lever", {}).get("base_url", "")
        if not base_url:
            return []

        url = base_url.format(company=board)

        try:
            resp = self.session.get(url, timeout=30)
            if resp.status_code != 200:
                self.errors.append(f"Lever/{company}: HTTP {resp.status_code}")
                return []

            data = resp.json()
            jobs = []

            for job in data:
                title = job.get("text", "")
                location = job.get("location", "")
                description = job.get("description", "") or ""
                apply_url = job.get("applyUrl", "")

                # Filter: SDE roles only
                if is_excluded_role(title, description):
                    continue

                # Filter: India or remote
                if not is_india_or_remote(title, description, location):
                    continue

                # Determine job type
                job_type = "Internship" if is_internship(title, description) else "Full-time"

                # Check eligibility
                is_2028, eligibility_note = check_2028_eligibility(description)

               

                jobs.append({
                    "company": company.title(),
                    "title": title,
                    "type": job_type,
                    "location": location or "Not specified",
                    "eligibility": eligibility_note,
                    "eligibility_status": "2028 Eligible ✓" if is_2028 else eligibility_note,
                    "skills": extract_skills(description),
                    "posted_date": datetime.now().strftime('%Y-%m-%d'),
                    "deadline": "Not specified",
                    "link": apply_url,
                    "source": "Lever",
                    "is_2028_eligible": is_2028,
                    "raw_description": description[:500]
                })

            return jobs

        except Exception as e:
            self.errors.append(f"Lever/{company}: {str(e)}")
            return []

    def fetch_ashby(self, company: str, org_name: str) -> List[Dict]:
        """Fetch jobs from Ashby GraphQL API."""
        base_url = self.sources.get("ashby", {}).get("base_url", "")
        graphql_query = self.sources.get("ashby", {}).get("graphql_query", "")

        if not base_url or not graphql_query:
            return []

        try:
            payload = {
                "query": graphql_query,
                "variables": {"organizationHostedJobsPageName": org_name}
            }

            resp = self.session.post(base_url, json=payload, timeout=30)
            if resp.status_code != 200:
                self.errors.append(f"Ashby/{company}: HTTP {resp.status_code}")
                return []

            data = resp.json()
            jobs = []

            edges = data.get("data", {}).get("jobBoard", {}).get("jobPostings", {}).get("edges", [])

            for edge in edges:
                job = edge.get("node", {})
                title = job.get("title", "")
                location = job.get("locationName", "")
                description = job.get("descriptionPlainText", "")
                apply_url = job.get("applyUrl", "")

                # Filter: SDE roles only
                if is_excluded_role(title, description):
                    continue

                # Filter: India or remote
                if not is_india_or_remote(title, description, location):
                    continue

                # Determine job type
                emp_type = job.get("employmentType", "")
                job_type = "Internship" if 'intern' in emp_type.lower() or is_internship(title, description) else "Full-time"

                # Check eligibility
                is_2028, eligibility_note = check_2028_eligibility(description)
                
                jobs.append({
                    "company": company.title(),
                    "title": title,
                    "type": job_type,
                    "location": location or "Not specified",
                    "eligibility": eligibility_note,
                    "eligibility_status": "2028 Eligible ✓" if is_2028 else eligibility_note,
                    "skills": extract_skills(description),
                    "posted_date": datetime.now().strftime('%Y-%m-%d'),
                    "deadline": "Not specified",
                    "link": apply_url,
                    "source": "Ashby",
                    "is_2028_eligible": is_2028,
                    "raw_description": description[:500]
                })

            return jobs

        except Exception as e:
            self.errors.append(f"Ashby/{company}: {str(e)}")
            return []

    def fetch_workday_rss(self, company: str, rss_url: str) -> List[Dict]:
        """Fetch jobs from Workday RSS feed."""
        try:
            resp = self.session.get(rss_url, timeout=30)
            if resp.status_code != 200:
                self.errors.append(f"Workday/{company}: HTTP {resp.status_code}")
                return []

            feed = feedparser.parse(resp.text)
            jobs = []

            for entry in feed.entries[:20]:  # Limit to 20 most recent
                title = entry.get("title", "")
                description = entry.get("description", "") or ""
                link = entry.get("link", "")

                # Filter: SDE roles only
                if is_excluded_role(title, description):
                    continue

                # Filter: India or remote
                if not is_india_or_remote(title, description, ""):
                    continue

                # Determine job type
                job_type = "Internship" if is_internship(title, description) else "Full-time"

                # Check eligibility
                is_2028, eligibility_note = check_2028_eligibility(description)
              
                # Parse posted date
                posted_date = datetime.now().strftime('%Y-%m-%d')
                if hasattr(entry, "published_parsed") and entry.published_parsed:
                    try:
                        posted_date = time.strftime('%Y-%m-%d', entry.published_parsed)
                    except:
                        pass

                jobs.append({
                    "company": company.title(),
                    "title": title,
                    "type": job_type,
                    "location": "India (from RSS)",
                    "eligibility": eligibility_note,
                    "eligibility_status": "2028 Eligible ✓" if is_2028 else eligibility_note,
                    "skills": extract_skills(description),
                    "posted_date": posted_date,
                    "deadline": "Not specified",
                    "link": link,
                    "source": "Workday RSS",
                    "is_2028_eligible": is_2028,
                    "raw_description": description[:500]
                })

            return jobs

        except Exception as e:
            self.errors.append(f"Workday/{company}: {str(e)}")
            return []

    def discover_all(self) -> List[Dict]:
        """Discover jobs from all configured sources."""
        print("🔍 Starting job discovery...")
        print("=" * 50)

        # Greenhouse companies
        greenhouse_companies = self.sources.get("greenhouse", {}).get("companies", {})
        print(f"\n📌 Greenhouse: {len(greenhouse_companies)} companies")
        self.stats["sources_attempted"] += len(greenhouse_companies)

        for company, board in greenhouse_companies.items():
            print(f"  Fetching: {company}...", end=" ")
            jobs = self.fetch_greenhouse(company, board)
            if jobs:
                self.results.extend(jobs)
                print(f"✓ {len(jobs)} jobs")
                self.stats["sources_succeeded"] += 1
            else:
                print("✗ no jobs or error")
                self.stats["sources_failed"] += 1
            time.sleep(0.5)  # Rate limiting

        # Lever companies
        lever_companies = self.sources.get("lever", {}).get("companies", {})
        print(f"\n📌 Lever: {len(lever_companies)} companies")
        self.stats["sources_attempted"] += len(lever_companies)

        for company, board in lever_companies.items():
            print(f"  Fetching: {company}...", end=" ")
            jobs = self.fetch_lever(company, board)
            if jobs:
                self.results.extend(jobs)
                print(f"✓ {len(jobs)} jobs")
                self.stats["sources_succeeded"] += 1
            else:
                print("✗ no jobs or error")
                self.stats["sources_failed"] += 1
            time.sleep(0.5)

        # Ashby companies (limited due to rate limits)
        ashby_companies = self.sources.get("ashby", {}).get("companies", {})
        print(f"\n📌 Ashby: {len(ashby_companies)} companies")
        self.stats["sources_attempted"] += len(ashby_companies)

        for company, org in list(ashby_companies.items())[:5]:  # Limit to 5
            print(f"  Fetching: {company}...", end=" ")
            jobs = self.fetch_ashby(company, org)
            if jobs:
                self.results.extend(jobs)
                print(f"✓ {len(jobs)} jobs")
                self.stats["sources_succeeded"] += 1
            else:
                print("✗ no jobs or error")
                self.stats["sources_failed"] += 1
            time.sleep(1)

        # Workday RSS
        workday_companies = self.sources.get("workday_rss", {}).get("companies", {})
        print(f"\n📌 Workday RSS: {len(workday_companies)} companies")
        self.stats["sources_attempted"] += len(workday_companies)

        for company, rss_url in workday_companies.items():
            print(f"  Fetching: {company}...", end=" ")
            jobs = self.fetch_workday_rss(company, rss_url)
            if jobs:
                self.results.extend(jobs)
                print(f"✓ {len(jobs)} jobs")
                self.stats["sources_succeeded"] += 1
            else:
                print("✗ no jobs or error")
                self.stats["sources_failed"] += 1
            time.sleep(1)

        self.stats["total_jobs_found"] = len(self.results)
        print(f"\n{'=' * 50}")
        print(f"Total jobs found: {len(self.results)}")
        print(f"Sources succeeded: {self.stats['sources_succeeded']}/{self.stats['sources_attempted']}")

        return self.results

    def filter_and_deduplicate(self, tracker: Dict) -> List[Dict]:
        """Filter for SDE roles and remove duplicates."""
        print("\n🔧 Filtering and deduplicating...")

        new_jobs = []
        for job in self.results:
            job_id = generate_job_id(job["company"], job["title"], job["link"])

            if is_duplicate(tracker, job_id):
                print(f"  🔄 Duplicate: {job['company']} - {job['title'][:50]}")
                tracker["statistics"]["duplicates_removed"] += 1
                continue

            new_jobs.append(job)
            add_to_tracker(tracker, job_id, job["type"])
            print(f"  ✓ New: {job['company']} - {job['title'][:50]}")

        self.stats["jobs_filtered"] = len(new_jobs)
        print(f"\nNew jobs after filtering: {len(new_jobs)}")

        return new_jobs


class ReportGenerator:
    """Generates Excel reports and sends emails."""

    def __init__(self, jobs: List[Dict], tracker: Dict):
        self.jobs = jobs
        self.tracker = tracker

    def generate_excel(self, report_date: str = None) -> str:
        """Generate Excel report."""
        if report_date is None:
            report_date = datetime.now().strftime('%Y-%m-%d')

        filename = f"sde_jobs_{report_date}.xlsx"
        filepath = REPORTS_DIR / filename

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Daily SDE Jobs Report'

        # Headers
        headers = [
            'Date', 'Company', 'Job Title', 'Type (Intern/Full-time)',
            'Location', 'Eligibility (Grad Year)', 'Required Skills',
            'Posted Date', 'Application Deadline', 'Direct Application Link',
            'Status', 'Source', 'Notes'
        ]

        # Styles
        header_font = Font(bold=True, color='FFFFFF', size=11)
        header_fill = PatternFill(start_color='2F5496', end_color='2F5496', fill_type='solid')
        header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        green_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
        yellow_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')

        # Write headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        # Write jobs
        for row_idx, job in enumerate(self.jobs, 2):
            row_data = [
                report_date,
                job.get('company', ''),
                job.get('title', ''),
                job.get('type', ''),
                job.get('location', ''),
                job.get('eligibility', ''),
                job.get('skills', ''),
                job.get('posted_date', ''),
                job.get('deadline', ''),
                job.get('link', ''),
                'NEW',
                job.get('source', ''),
                job.get('eligibility_status', '')
            ]

            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(vertical='top', wrap_text=True)

                # Color code eligibility
                if col_idx == 13:
                    if '✓' in str(value):
                        cell.fill = green_fill
                    elif '⚠️' in str(value) or 'Verify' in str(value):
                        cell.fill = yellow_fill

        # Column widths
        col_widths = [12, 20, 35, 18, 25, 35, 35, 14, 18, 50, 10, 15, 35]
        for i, width in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width

        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(self.jobs)+1}'

        # Summary sheet
        ws2 = wb.create_sheet('Summary')
        intern_count = sum(1 for j in self.jobs if 'intern' in j.get('type', '').lower())
        fulltime_count = sum(1 for j in self.jobs if 'full' in j.get('type', '').lower())
        eligible_2028 = sum(1 for j in self.jobs if j.get('is_2028_eligible', False))

        summary_data = [
            ['Metric', 'Value'],
            ['Report Date', report_date],
            ['Total New Jobs Found', len(self.jobs)],
            ['Internships', intern_count],
            ['Full-time', fulltime_count],
            ['2028 Eligible ✓', eligible_2028],
            ['Need Verification ⚠️', len(self.jobs) - eligible_2028],
            ['Sources Queried', self.tracker.get('stats', {}).get('sources_attempted', 0)],
            ['Sources Successful', self.tracker.get('stats', {}).get('sources_succeeded', 0)],
            ['Duplicates Removed', self.tracker["statistics"]["duplicates_removed"]],
            ['Total Jobs Tracked (all time)', self.tracker["statistics"]["total_processed"]],
        ]

        for row_idx, row_data in enumerate(summary_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws2.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                if row_idx == 1:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = header_alignment

        ws2.column_dimensions['A'].width = 35
        ws2.column_dimensions['B'].width = 50

        wb.save(filepath)
        print(f"\n✅ Report saved: {filepath}")
        return str(filepath)

    def send_email(self, report_path: str, config: Dict) -> bool:
        """Send email with report attachment."""
        import smtplib
        import ssl
        from email.message import EmailMessage

        if not config.get("enabled", False):
            print("📧 Email not enabled")
            return False

        app_password = os.environ.get("GMAIL_APP_PASSWORD", "")
        if not all([config.get("sender_email"), app_password, config.get("recipient_email")]):
            print("📧 Email config incomplete")
            return False

        try:
            msg = EmailMessage()
            msg["Subject"] = f"📋 Daily SDE Jobs Report - {datetime.now().strftime('%Y-%m-%d')}"
            msg["From"] = config["sender_email"]
            msg["To"] = config["recipient_email"]

            # Email body
            intern_count = sum(1 for j in self.jobs if 'intern' in j.get('type', '').lower())
            fulltime_count = sum(1 for j in self.jobs if 'full' in j.get('type', '').lower())
            eligible_2028 = sum(1 for j in self.jobs if j.get('is_2028_eligible', False))

            if self.jobs:
                body = f"""Daily SDE Job Report - {datetime.now().strftime('%Y-%m-%d')}

Summary:
- Total New Jobs: {len(self.jobs)}
- Internships: {intern_count}
- Full-time: {fulltime_count}
- 2028 Eligible: {eligible_2028}
- Need Verification: {len(self.jobs) - eligible_2028}

Top Opportunities:
"""
                for i, job in enumerate(self.jobs[:5], 1):
                    status = "✅" if job.get('is_2028_eligible') else "⚠️"
                    body += f"{i}. {status} {job['company']} - {job['title']}\n"
                    body += f"   📍 {job['location']} | 🔗 {job['link']}\n\n"
            else:
                body = f"""Daily SDE Job Report - {datetime.now().strftime('%Y-%m-%d')}

No new SDE jobs found today.

This is normal - job postings vary by day. The system will continue searching daily.

Tips:
- Check back tomorrow for new postings
- Some top companies (Amazon, Google, Microsoft) require manual checking
- Consider expanding search to include related roles if needed

Full report attached (empty).
"""

            body += f"\nFull report attached: {Path(report_path).name}\n"
            body += f"Total tracked jobs (all time): {self.tracker['statistics']['total_processed']}"

            msg.set_content(body)

            # Attach Excel file
            with open(report_path, "rb") as f:
                file_data = f.read()
                file_name = Path(report_path).name
            msg.add_attachment(
                file_data,
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=file_name
            )

            # Send via Gmail SMTP
            context = ssl.create_default_context()
            with smtplib.SMTP(config["smtp_server"], config["smtp_port"]) as server:
                server.starttls(context=context)
                server.login(config["sender_email"], app_password)
                server.send_message(msg)

            print(f"📧 Email sent successfully to {config['recipient_email']}")
            return True

        except Exception as e:
            print(f"📧 Email failed: {e}")
            return False


def load_email_config() -> Dict:
    """Load email configuration."""
    config = {
        "smtp_server": "smtp.gmail.com",
        "smtp_port": 587,
        "sender_email": "",
        "recipient_email": "",
        "enabled": False
    }
    if EMAIL_CONFIG_FILE.exists():
        with open(EMAIL_CONFIG_FILE, 'r') as f:
            file_config = json.load(f)
            config.update(file_config)
    return config


def main():
    """Main entry point for headless execution."""
    print("=" * 60)
    print("SDE JOB DISCOVERY SYSTEM - Automated")
    print(f"Run time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 60)

    # Initialize
    discovery = JobDiscovery()
    tracker = load_tracker()

    # Discover jobs
    all_jobs = discovery.discover_all()

    # Filter and deduplicate
    new_jobs = discovery.filter_and_deduplicate(tracker)

    # Update tracker stats
    tracker["stats"] = discovery.stats
    tracker["statistics"]["last_run"] = datetime.now().isoformat()
    save_tracker(tracker)

    # Generate report
    report_date = datetime.now().strftime('%Y-%m-%d')
    report_gen = ReportGenerator(new_jobs, tracker)
    report_path = report_gen.generate_excel(report_date)

    # Send email
    email_config = load_email_config()
    email_sent = report_gen.send_email(report_path, email_config)

    # Save discovery log
    log = load_discovery_log()
    log["runs"].append({
        "timestamp": datetime.now().isoformat(),
        "jobs_found": len(new_jobs),
        "sources_succeeded": discovery.stats["sources_succeeded"],
        "sources_failed": discovery.stats["sources_failed"],
        "email_sent": email_sent,
        "report_path": report_path
    })
    # Keep only last 30 runs
    log["runs"] = log["runs"][-30:]
    save_discovery_log(log)

    # Final summary
    print("\n" + "=" * 60)
    print("RUN COMPLETE")
    print("=" * 60)
    print(f"Jobs found: {len(new_jobs)}")
    print(f"Email sent: {email_sent}")
    print(f"Report: {report_path}")
    print(f"Discovery log updated")

    # Exit with appropriate code
    if email_sent:
        print("\n✅ Success!")
        sys.exit(0)
    else:
        print("\n⚠️ Completed but email not sent")
        sys.exit(1)


if __name__ == "__main__":
    main()
