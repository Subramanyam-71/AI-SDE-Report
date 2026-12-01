#!/usr/bin/env python3
"""
SDE Job Processor
Processes job URLs/text, extracts structured data, filters for 2028 eligibility,
deduplicates, and generates daily Excel reports.
"""

import json
import os
import re
import smtplib
import ssl
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Dict, List, Optional, Any
from urllib.parse import urlparse

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Installing openpyxl...")
    import subprocess
    subprocess.run(["pip", "install", "openpyxl", "--break-system-packages"], check=True)
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

try:
    import requests
except ImportError:
    print("Installing requests...")
    import subprocess
    subprocess.run(["pip", "install", "requests", "--break-system-packages"], check=True)
    import requests

from bs4 import BeautifulSoup

# Configuration
BASE_DIR = Path(__file__).parent
TRACKER_FILE = BASE_DIR / "job_tracker.json"
EMAIL_CONFIG_FILE = BASE_DIR / "email_config.json"
REPORTS_DIR = BASE_DIR
EXCLUDED_ROLES = [
    'data analyst', 'data scientist', 'ai engineer', 'ml engineer',
    'machine learning engineer', 'devops', 'qa engineer', 'quality assurance',
    'test engineer', 'frontend developer', 'front-end developer',
    'ui developer', 'technical support', 'support engineer'
]
TARGET_GRAD_YEAR = 2028
TARGET_SKILLS = ['java', 'dsa', 'data structure', 'algorithm', 'oop', 'object oriented']


def load_email_config() -> Dict:
    """Load email configuration from JSON file (without app_password)."""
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

    # Read app_password from environment variable (never from file)
    config["app_password"] = os.environ.get("GMAIL_APP_PASSWORD", "")
    return config


def save_email_config(config: Dict):
    """Save email configuration to JSON file (without app_password)."""
    # Create a copy without app_password for file storage
    safe_config = {k: v for k, v in config.items() if k != "app_password"}
    with open(EMAIL_CONFIG_FILE, 'w') as f:
        json.dump(safe_config, f, indent=2)


def send_email_report(report_path: str, jobs: List[Dict], config: Dict) -> bool:
    """Send daily job report via email with Excel attachment."""
    if not config.get("enabled", False):
        print("📧 Email not enabled (set enabled: true in email_config.json)")
        return False

    app_password = config.get("app_password", "") or os.environ.get("GMAIL_APP_PASSWORD", "")
    if not all([config.get("sender_email"), app_password, config.get("recipient_email")]):
        print("📧 Email config incomplete:")
        print("  - sender_email & recipient_email: set in email_config.json")
        print("  - GMAIL_APP_PASSWORD: set as Windows environment variable")
        return False

    try:
        # Create email
        msg = EmailMessage()
        msg["Subject"] = f"📋 Daily SDE Job Report - {datetime.now().strftime('%Y-%m-%d')}"
        msg["From"] = config["sender_email"]
        msg["To"] = config["recipient_email"]

        # Email body
        intern_count = sum(1 for j in jobs if 'intern' in j.get('type', '').lower())
        fulltime_count = sum(1 for j in jobs if 'full' in j.get('type', '').lower())
        eligible_2028 = sum(1 for j in jobs if j.get('is_2028_eligible', False))

        body = f"""Daily SDE Job Report - {datetime.now().strftime('%Y-%m-%d')}

Summary:
- Total New Jobs: {len(jobs)}
- Internships: {intern_count}
- Full-time: {fulltime_count}
- 2028 Eligible: {eligible_2028}
- Need Verification: {len(jobs) - eligible_2028}

Top Opportunities:
"""

        for i, job in enumerate(jobs[:5], 1):
            status = "✅" if job.get('is_2028_eligible') else "⚠️"
            body += f"{i}. {status} {job['company']} - {job['title']} ({job['type']})\n"
            body += f"   📍 {job['location']} | 🔗 {job['link']}\n\n"

        body += f"\nFull report attached: {Path(report_path).name}\n"
        body += f"Tracked jobs total: {len(jobs)}"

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


class JobTracker:
    """Manages seen jobs to avoid duplicates."""

    def __init__(self, tracker_file: Path):
        self.tracker_file = tracker_file
        self.data = self._load()

    def _load(self) -> Dict:
        if self.tracker_file.exists():
            with open(self.tracker_file, 'r') as f:
                return json.load(f)
        return {
            "version": "1.0",
            "last_updated": datetime.now().strftime('%Y-%m-%d'),
            "seen_jobs": [],
            "statistics": {
                "total_processed": 0,
                "total_internships": 0,
                "total_fulltime": 0,
                "duplicates_removed": 0
            }
        }

    def save(self):
        self.data["last_updated"] = datetime.now().strftime('%Y-%m-%d')
        with open(self.tracker_file, 'w') as f:
            json.dump(self.data, f, indent=2)

    def is_duplicate(self, job: Dict) -> bool:
        """Check if job is duplicate based on company + title + link."""
        job_key = f"{job.get('company', '')}|{job.get('title', '')}|{job.get('link', '')}"
        return job_key in self.data["seen_jobs"]

    def add_job(self, job: Dict):
        job_key = f"{job.get('company', '')}|{job.get('title', '')}|{job.get('link', '')}"
        self.data["seen_jobs"].append(job_key)
        self.data["statistics"]["total_processed"] += 1
        if 'intern' in job.get('type', '').lower():
            self.data["statistics"]["total_internships"] += 1
        else:
            self.data["statistics"]["total_fulltime"] += 1
        self.save()

    def mark_duplicate(self):
        self.data["statistics"]["duplicates_removed"] += 1
        self.save()


class JobProcessor:
    """Processes job postings and generates reports."""

    def __init__(self):
        self.tracker = JobTracker(TRACKER_FILE)
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
        })

    def fetch_job_page(self, url: str) -> Optional[str]:
        """Fetch job page content."""
        try:
            resp = self.session.get(url, timeout=15)
            if resp.status_code == 200:
                return resp.text
            print(f"  ⚠️  HTTP {resp.status_code} for {url}")
        except Exception as e:
            print(f"  ⚠️  Error fetching {url}: {e}")
        return None

    def extract_job_data(self, html: str, url: str) -> Dict:
        """Extract structured job data from HTML."""
        soup = BeautifulSoup(html, 'html.parser')

        # Try to extract from common patterns
        text = soup.get_text(separator=' ', strip=True)

        # Extract title
        title = ""
        for selector in ['h1', 'h2', '[data-testid="job-title"]', '.job-title', '.position-title']:
            elem = soup.select_one(selector)
            if elem:
                title = elem.get_text(strip=True)
                break

        # Extract company
        company = ""
        for selector in ['[data-testid="company-name"]', '.company-name', '.employer-name', 'meta[property="og:site_name"]']:
            elem = soup.select_one(selector)
            if elem:
                company = elem.get('content') if elem.name == 'meta' else elem.get_text(strip=True)
                break

        # If not found, try from URL
        if not company:
            domain = urlparse(url).netloc.replace('www.', '')
            company = domain.split('.')[0].title()

        # Extract location
        location = ""
        location_patterns = [
            r'(bangalore|bengaluru|hyderabad|chennai|pune|mumbai|delhi|gurugram|noida|kolkata|ahmedabad|remote|india)',
        ]
        for pattern in location_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                location = match.group(1).title()
                break

        # Extract eligibility / graduation year
        eligibility = ""
        grad_years = re.findall(r'(20\d{2})', text)
        if grad_years:
            eligibility = f"Graduation years mentioned: {', '.join(sorted(set(grad_years)))}"
        else:
            eligibility = "Not specified - verify manually"

        # Check 2028 eligibility
        is_2028_eligible = '2028' in grad_years or '2028' in text
        eligibility_status = "2028 Eligible ✓" if is_2028_eligible else "⚠️ Verify 2028 eligibility"

        # Extract skills
        skills_found = []
        text_lower = text.lower()
        for skill in TARGET_SKILLS:
            if skill in text_lower:
                skills_found.append(skill.title())
        skills = ", ".join(skills_found) if skills_found else "Not explicitly listed"

        # Extract posted date
        posted_date = ""
        date_patterns = [
            r'posted\s+(\d{1,2}\s+\w+\s+\d{4})',
            r'posted\s+(\d{1,2}/\d{1,2}/\d{4})',
            r'(\d{1,2}\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\w*\s+\d{4})',
        ]
        for pattern in date_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                posted_date = match.group(1)
                break
        if not posted_date:
            posted_date = datetime.now().strftime('%Y-%m-%d')

        # Extract deadline
        deadline = ""
        deadline_patterns = [
            r'(deadline|apply by|closes?|last date)[:\s]+(\d{1,2}\s+\w+\s+\d{4})',
            r'(deadline|apply by|closes?|last date)[:\s]+(\d{1,2}/\d{1,2}/\d{4})',
        ]
        for pattern in deadline_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                deadline = match.group(2)
                break
        if not deadline:
            deadline = (datetime.now() + timedelta(days=30)).strftime('%Y-%m-%d')

        # Determine job type
        job_type = "Internship" if any(kw in text_lower for kw in ['intern', 'internship']) else "Full-time"

        # Check if excluded role
        is_excluded = any(excl in text_lower for excl in EXCLUDED_ROLES)

        return {
            'company': company,
            'title': title or "SDE Position",
            'type': job_type,
            'location': location or "India / Remote",
            'eligibility': eligibility,
            'eligibility_status': eligibility_status,
            'skills': skills,
            'posted_date': posted_date,
            'deadline': deadline,
            'link': url,
            'is_excluded': is_excluded,
            'is_2028_eligible': is_2028_eligible,
            'raw_text': text[:500]  # First 500 chars for reference
        }

    def process_urls(self, urls: List[str]) -> List[Dict]:
        """Process a list of job URLs."""
        jobs = []
        for url in urls:
            print(f"Processing: {url}")
            html = self.fetch_job_page(url)
            if html:
                job = self.extract_job_data(html, url)
                if not job['is_excluded']:
                    jobs.append(job)
                else:
                    print(f"  ⏭️  Excluded role detected")
            else:
                print(f"  ❌ Failed to fetch")
        return jobs

    def process_text(self, text: str, source: str = "Manual") -> Dict:
        """Process raw job description text."""
        # Create a mock HTML for extraction
        html = f"<html><body>{text}</body></html>"
        job = self.extract_job_data(html, f"manual://{source}")
        job['link'] = f"Manual entry: {source}"
        return job

    def filter_new_jobs(self, jobs: List[Dict]) -> List[Dict]:
        """Filter out duplicates and already seen jobs."""
        new_jobs = []
        for job in jobs:
            if self.tracker.is_duplicate(job):
                print(f"  🔄 Duplicate: {job['company']} - {job['title']}")
                self.tracker.mark_duplicate()
            else:
                new_jobs.append(job)
                self.tracker.add_job(job)
        return new_jobs

    def generate_report(self, jobs: List[Dict], report_date: str = None) -> str:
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
        red_fill = PatternFill(start_color='FCE4EC', end_color='FCE4EC', fill_type='solid')

        # Write headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        # Write jobs
        for row_idx, job in enumerate(jobs, 2):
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
                'Web Search',  # Would be actual source
                job.get('eligibility_status', '')
            ]

            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.border = thin_border
                cell.alignment = Alignment(vertical='top', wrap_text=True)

                # Color code eligibility
                if col_idx == 13:  # Notes column
                    if '✓' in str(value):
                        cell.fill = green_fill
                    elif 'Verify' in str(value):
                        cell.fill = yellow_fill
                    elif 'Excluded' in str(value) or 'excluded' in str(value).lower():
                        cell.fill = red_fill

        # Column widths
        col_widths = [12, 20, 30, 18, 25, 30, 35, 14, 18, 50, 10, 18, 30]
        for i, width in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width

        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(jobs)+1}'

        # Summary sheet
        ws2 = wb.create_sheet('Summary')
        intern_count = sum(1 for j in jobs if 'intern' in j.get('type', '').lower())
        fulltime_count = sum(1 for j in jobs if 'full' in j.get('type', '').lower())
        eligible_2028 = sum(1 for j in jobs if j.get('is_2028_eligible', False))
        uncertain = sum(1 for j in jobs if not j.get('is_2028_eligible', False))

        summary_data = [
            ['Metric', 'Value'],
            ['Report Date', report_date],
            ['Total New Jobs Found', len(jobs)],
            ['Internships', intern_count],
            ['Full-time', fulltime_count],
            ['2028 Eligible ✓', eligible_2028],
            ['Eligibility Uncertain ⚠️', uncertain],
            ['Duplicates Removed (this run)', self.tracker.data["statistics"]["duplicates_removed"]],
            ['Total Jobs Tracked', self.tracker.data["statistics"]["total_processed"]],
            ['', ''],
            ['Next Scheduled Run', (datetime.now() + timedelta(days=1)).strftime('%Y-%m-%d 08:00 IST')],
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

    def print_summary(self, jobs: List[Dict]):
        """Print console summary."""
        print(f"\n{'='*60}")
        print(f"DAILY SDE JOB REPORT - {datetime.now().strftime('%Y-%m-%d')}")
        print(f"{'='*60}")
        print(f"Total new jobs: {len(jobs)}")
        print(f"  Internships: {sum(1 for j in jobs if 'intern' in j.get('type', '').lower())}")
        print(f"  Full-time: {sum(1 for j in jobs if 'full' in j.get('type', '').lower())}")
        print(f"  2028 Eligible: {sum(1 for j in jobs if j.get('is_2028_eligible', False))}")
        print(f"  Need verification: {sum(1 for j in jobs if not j.get('is_2028_eligible', False))}")
        print(f"\nDuplicates removed (total): {self.tracker.data['statistics']['duplicates_removed']}")
        print(f"Total jobs tracked: {self.tracker.data['statistics']['total_processed']}")
        print(f"{'='*60}")

        for i, job in enumerate(jobs, 1):
            status = "✅" if job.get('is_2028_eligible') else "⚠️"
            print(f"{i}. {status} {job['company']} - {job['title']} ({job['type']})")
            print(f"   📍 {job['location']} | 🔗 {job['link']}")
            if job.get('eligibility_status'):
                print(f"   📋 {job['eligibility_status']}")


def setup_email_config():
    """Interactive email configuration setup (secure - no password stored in file)."""
    config = load_email_config()
    print("\n📧 Email Configuration Setup (Secure)")
    print("=" * 50)
    print("⚠️  Gmail App Password is NOT stored in email_config.json")
    print("   It must be set as Windows environment variable: GMAIL_APP_PASSWORD")
    print()
    print("For Gmail, you need an App Password (not your regular password).")
    print("Get it from: Google Account → Security → 2-Step Verification → App Passwords")
    print()

    config["sender_email"] = input(f"Sender Gmail [{config.get('sender_email', '')}]: ").strip() or config.get("sender_email", "")
    config["recipient_email"] = input(f"Recipient Email [{config.get('recipient_email', '')}]: ").strip() or config.get("recipient_email", "")

    print("\n🔐 App Password: Set via Windows environment variable (see instructions below)")
    print("   Do NOT enter it here - it won't be saved to file.")

    enable = input("\nEnable email sending? (y/N): ").strip().lower()
    config["enabled"] = enable == 'y'

    save_email_config(config)
    print("\n✅ Email config saved to email_config.json (without password)")
    print("\n📋 NEXT STEP: Set GMAIL_APP_PASSWORD environment variable:")
    print("   1. Press Win+R, type: sysdm.cpl → Enter")
    print("   2. Advanced tab → Environment Variables")
    print("   3. Under 'User variables', click 'New...'")
    print("   4. Variable name: GMAIL_APP_PASSWORD")
    print("   5. Variable value: (paste your 16-char App Password)")
    print("   6. OK → OK → OK")
    print("   7. RESTART your terminal/command prompt")
    return config


def main():
    """Main entry point - demo with sample URLs or manual input."""
    processor = JobProcessor()

    print("SDE Job Processor")
    print("=" * 40)
    print("Options:")
    print("1. Process job URLs (paste URLs, one per line, empty line to finish)")
    print("2. Process job description text (paste text, Ctrl+D to finish)")
    print("3. Generate sample report (demo)")
    print("4. Show tracking statistics")
    print("5. Setup/Update Email Configuration")
    print("6. Test Email Sending (with last report)")

    choice = input("\nEnter choice (1-6): ").strip()

    if choice == "1":
        print("\nPaste job URLs (one per line, empty line to finish):")
        urls = []
        while True:
            url = input().strip()
            if not url:
                break
            urls.append(url)

        if urls:
            jobs = processor.process_urls(urls)
            new_jobs = processor.filter_new_jobs(jobs)
            processor.print_summary(new_jobs)
            if new_jobs:
                report_path = processor.generate_report(new_jobs)
                # Try to send email
                config = load_email_config()
                if config.get("enabled"):
                    send_email_report(report_path, new_jobs, config)

    elif choice == "2":
        print("\nPaste job description text (Ctrl+D when done):")
        import sys
        text = sys.stdin.read()
        if text.strip():
            job = processor.process_text(text, "Manual Entry")
            new_jobs = processor.filter_new_jobs([job])
            processor.print_summary(new_jobs)
            if new_jobs:
                report_path = processor.generate_report(new_jobs)
                config = load_email_config()
                if config.get("enabled"):
                    send_email_report(report_path, new_jobs, config)

    elif choice == "3":
        # Generate sample report
        sample_jobs = [
            {
                'company': 'Microsoft India',
                'title': 'Software Development Engineer Intern',
                'type': 'Internship',
                'location': 'Bangalore, Hyderabad (Hybrid)',
                'eligibility': '2025, 2026, 2027, 2028 graduates',
                'eligibility_status': '2028 Eligible ✓',
                'skills': 'Java, DSA, OOP, CS Fundamentals',
                'posted_date': (datetime.now() - timedelta(days=1)).strftime('%Y-%m-%d'),
                'deadline': (datetime.now() + timedelta(days=30)).strftime('%Y-%m-%d'),
                'link': 'https://careers.microsoft.com/us/en/job/123456',
                'is_2028_eligible': True
            },
            {
                'company': 'Amazon India',
                'title': 'Software Development Engineer Intern',
                'type': 'Internship',
                'location': 'Bangalore, Chennai, Hyderabad',
                'eligibility': '2026, 2027, 2028 graduates',
                'eligibility_status': '2028 Eligible ✓',
                'skills': 'Java, Data Structures, Algorithms, OOP',
                'posted_date': (datetime.now() - timedelta(days=1)).strftime('%Y-%m-%d'),
                'deadline': (datetime.now() + timedelta(days=30)).strftime('%Y-%m-%d'),
                'link': 'https://amazon.jobs/en/jobs/789012',
                'is_2028_eligible': True
            },
        ]
        processor.tracker.data["statistics"]["total_processed"] = 2
        processor.tracker.data["statistics"]["total_internships"] = 2
        processor.tracker.save()
        processor.print_summary(sample_jobs)
        report_path = processor.generate_report(sample_jobs)
        config = load_email_config()
        if config.get("enabled"):
            send_email_report(report_path, sample_jobs, config)

    elif choice == "4":
        print(f"\nTracking Statistics:")
        print(json.dumps(processor.tracker.data["statistics"], indent=2))
        print(f"\nTotal unique jobs tracked: {len(processor.tracker.data['seen_jobs'])}")

    elif choice == "5":
        setup_email_config()

    elif choice == "6":
        # Test email with latest report
        config = load_email_config()
        app_password = config.get("app_password", "") or os.environ.get("GMAIL_APP_PASSWORD", "")
        if not app_password:
            print("❌ GMAIL_APP_PASSWORD environment variable not set!")
            print("   Set it first (see option 5 instructions), then restart terminal.")
            return

        # Find latest report
        reports = list(REPORTS_DIR.glob("sde_jobs_*.xlsx"))
        if reports:
            latest = max(reports, key=lambda p: p.stat().st_mtime)
            # Load some sample jobs for email body
            sample_jobs = [
                {'company': 'Test Company', 'title': 'SDE Intern', 'type': 'Internship', 'location': 'Bangalore', 'link': 'https://example.com', 'is_2028_eligible': True}
            ]
            send_email_report(str(latest), sample_jobs, config)
        else:
            print("No reports found to test with")

    else:
        print("Invalid choice")


if __name__ == "__main__":
    main()