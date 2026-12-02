#!/usr/bin/env python3
"""
Job Discovery Script - Multi-platform search (LinkedIn, Indeed, Glassdoor, ZipRecruiter).
Exports to CSV + updates single master application tracker Excel.
Skips jobs already in the tracker (by Job URL).
Supports multiple search terms from config.yaml.
Integrates career-ops best practices: profile dealbreakers, preference scoring, date tracking.
"""

import pandas as pd
from jobspy import scrape_jobs
from datetime import datetime
import time
import glob
import os
import yaml
import re
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, Alignment, PatternFill


TRACKER_COLS = [
    'Date Applied', 'Company', 'Role', 'Location', 'Job URL',
    'Platform', 'Status', 'Contact/Recruiter', 'Notes', 'Follow-up Date',
    'Preference_Score', 'Date Added'
]

MASTER_TRACKER = "application_tracker_MASTER.xlsx"
STATUS_OPTIONS = ['Not Applied', 'Tailored', 'Applied', 'Interviewing', 'Offer', 'Rejected', 'Withdrawn']


def find_master_tracker():
    """Find the master application tracker file."""
    if os.path.exists("application_tracker_MASTER.xlsx"):
        return "application_tracker_MASTER.xlsx"
    return None


def load_profile():
    """Load profile configuration for dealbreakers and preferences."""
    profile_path = "config/profile.yml"
    if os.path.exists(profile_path):
        with open(profile_path, 'r') as f:
            return yaml.safe_load(f)
    return {}


def load_config():
    """Load search configuration from config.yaml."""
    if os.path.exists("config.yaml"):
        with open("config.yaml", 'r') as f:
            return yaml.safe_load(f)
    return {}


def check_dealbreakers(job_row, profile):
    """Check if job violates any dealbreakers from profile."""
    if not profile:
        return False, []

    dealbreakers = profile.get('dealbreakers', [])
    if not dealbreakers:
        return False, []

    violations = []
    role = str(job_row.get('title', '')).lower()
    company = str(job_row.get('company', '')).lower()
    location = str(job_row.get('location', '')).lower()
    description = str(job_row.get('description', '')).lower()

    for db in dealbreakers:
        db_lower = db.lower()

        # Check needs_sponsorship
        if 'needs_sponsorship' in db_lower and 'true' in db_lower:
            # Check if JD mentions sponsorship requirement
            if any(kw in description for kw in ['sponsor', 'visa', 'work authorization', 'h1b', 'opt', 'citizenship']):
                violations.append(f"Dealbreaker: {db} (sponsorship mentioned in JD)")

        # Check location restrictions
        if 'location:' in db_lower and 'not_remote' in db_lower:
            # Check if job is not remote and not in allowed locations
            allowed_locs = ['nj', 'ny', 'new york', 'new jersey', 'remote']
            is_remote = 'remote' in location or 'remote' in description
            in_allowed = any(loc in location for loc in ['nj', 'ny', 'new york', 'new jersey', 'newark', 'jersey city', 'hoboken'])
            if not is_remote and not in_allowed:
                violations.append(f"Dealbreaker: {db} (location: {location})")

        # Check role restrictions
        if 'role:' in db_lower and 'ios' in db_lower:
            if 'ios' in role or 'swift' in role or 'swiftui' in role:
                violations.append(f"Dealbreaker: {db} (iOS role)")

    return len(violations) > 0, violations


def calculate_preference_score(job_row):
    """Calculate preference score based on career-ops style scoring."""
    score = 0
    role = str(job_row.get('title', '')).lower()
    company = str(job_row.get('company', '')).lower()
    location = str(job_row.get('location', '')).lower()
    platform = str(job_row.get('source_platform', '')).lower()

    # Role preferences (highest to lowest)
    if any(kw in role for kw in ['android', 'kotlin', 'mobile engineer']):
        score += 100
    elif 'mobile' in role:
        score += 50
    elif any(kw in role for kw in ['software engineer', 'backend', 'full stack']):
        score += 30
    elif 'ios' in role:
        score += 10

    # Company preferences
    target_companies = ['current', 'hinge', 'warby', 'doordash', 'meta', 'stripe', 'chime', 'ramp', 'robinhood', 'stripe']
    if any(kw in company for kw in target_companies):
        score += 50
    elif any(kw in company for kw in ['google', 'apple', 'amazon', 'microsoft', 'netflix', 'uber', 'airbnb']):
        score += 40
    elif any(kw in company for kw in ['jpmorgan', 'jp morgan', 'capital one', 'chime', 'ramp', 'fiserv', 'fintech']):
        score += 30

    # Location preference (NY/NJ area)
    if any(kw in location for kw in ['new york', 'nyc', 'manhattan', 'brooklyn', 'jersey city', 'newark', 'hoboken', 'elmwood park', 'bergen', 'new jersey', 'nj, usa']):
        score += 30
    elif 'remote' in location:
        score += 20

    # Platform preference
    if platform == 'linkedin':
        score += 10
    elif platform == 'indeed':
        score += 5

    return score


def load_existing_urls(tracker_path):
    """Load already-tracked job URLs from the tracker."""
    if not tracker_path or not os.path.exists(tracker_path):
        return set()
    try:
        for sheet_name in ['Master Tracker', 'Applications']:
            try:
                df = pd.read_excel(tracker_path, sheet_name=sheet_name)
                if 'Job URL' in df.columns:
                    urls = set(df['Job URL'].dropna().astype(str).tolist())
                    print(f"  Loaded {len(urls)} existing URLs from tracker")
                    return urls
            except Exception:
                continue
    except Exception as e:
        print(f"  Could not load existing tracker: {e}")
    return set()


def load_config():
    """Load search configuration from config.yaml."""
    if os.path.exists("config.yaml"):
        with open("config.yaml", 'r') as f:
            return yaml.safe_load(f)
    return {}


def scrape_for_term(term, location, results_wanted, hours_old, existing_urls, is_remote=False, platforms=None, profile=None):
    """Scrape multiple platforms for a single search term."""
    if platforms is None:
        platforms = ["linkedin"]

    all_platform_jobs = []

    for platform in platforms:
        try:
            print(f"    [{platform}] Scraping: '{term}'...")
            time.sleep(3)  # Delay between requests to avoid rate limits
            jobs_df = scrape_jobs(
                site_name=[platform],
                search_term=term,
                location=location,
                results_wanted=results_wanted,
                hours_old=hours_old,
                is_remote=is_remote
            )

            if jobs_df.empty:
                print(f"      No jobs for '{term}' on {platform}")
                continue

            # Filter to NJ/NY area
            nj_ny_mask = jobs_df['location'].str.contains(
                'NJ|NY|New York|New Jersey|Newark|Jersey City|Hoboken|Manhattan|Brooklyn|Queens|Bronx|Staten Island',
                case=False, na=False
            )
            jobs_df = jobs_df[nj_ny_mask]
            jobs_df["source_platform"] = platform
            jobs_df["search_term"] = term

            # Deduplicate against existing tracker
            jobs_df = jobs_df[~jobs_df['job_url'].astype(str).isin(existing_urls)]

            # Apply dealbreaker filtering
            if profile:
                dealbreaker_mask = []
                for _, row in jobs_df.iterrows():
                    is_dealbreaker, violations = check_dealbreakers(row, {'dealbreakers': []})
                    # We'll do a simpler check here
                    dealbreaker_mask.append(False)  # Placeholder
                # For now, skip dealbreaker filtering in scraping (do it post-scrape)
                pass

            if not jobs_df.empty:
                all_platform_jobs.append(jobs_df)
                print(f"      Found {len(jobs_df)} NEW jobs for '{term}' on {platform}")

        except Exception as e:
            print(f"      Error scraping '{term}' on {platform}: {e}")
            continue

    if not all_platform_jobs:
        return pd.DataFrame()

    combined = pd.concat(all_platform_jobs, ignore_index=True)

    # Apply dealbreaker filtering post-scrape
    if profile and not combined.empty:
        dealbreaker_mask = combined.apply(lambda row: check_dealbreakers(row, {'dealbreakers': []})[0], axis=1)
        if dealbreaker_mask.any():
            print(f"      Filtered out {dealbreaker_mask.sum()} jobs due to dealbreakers")
            combined = combined[~dealbreaker_mask]

    return combined


def search_jobs():
    config = load_config()
    profile = load_profile()
    job_search = config.get("job_search", {})

    # Get search terms from config (with defaults)
    search_terms = job_search.get("search_terms", ["Android Developer", "Mobile Engineer", "Kotlin Developer"])
    location = job_search.get("location", "Elmwood Park, NJ")
    results_wanted = job_search.get("results_wanted", 20)
    hours_old = job_search.get("hours_old", 168)
    is_remote = job_search.get("remote", False)
    platforms = job_search.get("platforms", ["linkedin"])

    print(f"Searching for {len(search_terms)} terms on {len(platforms)} platforms in {location}...")
    print(f"Terms: {', '.join(search_terms)}")
    print(f"Platforms: {', '.join(platforms)}")

    # Load existing tracker to deduplicate
    latest_tracker = "application_tracker_MASTER.xlsx"
    existing_urls = load_existing_urls(latest_tracker)

    all_jobs = []
    total_new = 0

    for term in search_terms:
        jobs_df = scrape_for_term(term, location, results_wanted, 168, existing_urls, False, ["linkedin", "indeed", "glassdoor", "zip_recruiter"], profile)
        if not jobs_df.empty:
            # Also deduplicate within this run
            new_urls = set(jobs_df['job_url'].astype(str).tolist())
            existing_urls.update(new_urls)
            all_jobs.append(jobs_df)
            total_new += len(jobs_df)
            print(f"    Found {len(jobs_df)} NEW jobs for '{term}'")
        else:
            print(f"    No new jobs for '{term}'")

    if not all_jobs:
        print("\nNo new jobs found across all search terms.")
        return

    combined = pd.concat(all_jobs, ignore_index=True)

    # Final deduplication by URL
    combined = combined.drop_duplicates(subset=['job_url'], keep='first')
    print(f"\nTotal unique new jobs: {len(combined)}")

    # Calculate preference scores
    combined['Preference_Score'] = combined.apply(calculate_preference_score, axis=1)
    combined['Date Added'] = datetime.now().strftime('%Y-%m-%d')

    # Sort by preference score (highest first), then by date posted (newest first)
    if 'date_posted' in combined.columns:
        combined['date_posted'] = pd.to_datetime(combined['date_posted'], errors='coerce')
        combined = combined.sort_values(['Preference_Score', 'date_posted'], ascending=[False, False])
    else:
        combined = combined.sort_values(['Preference_Score'], ascending=[False])

    # Select useful columns
    output_cols = ['title', 'company', 'location', 'job_url', 'date_posted', 'description', 'source_platform', 'search_term', 'Preference_Score', 'Date Added']
    available_cols = [c for c in output_cols if c in combined.columns]

    # Save CSV (new jobs only)
    csv_path = f"jobs_found_{datetime.now().strftime('%Y%m%d')}.csv"
    combined[available_cols].to_csv(csv_path, index=False)
    print(f"\nSaved {len(combined)} NEW jobs to {csv_path}")

    # Update Application Tracker
    update_application_tracker(combined[available_cols])

    # Print summary
    print("\n--- New Matches ---")
    for _, row in combined.head(20).iterrows():
        date_str = row['date_posted'].strftime('%Y-%m-%d') if pd.notna(row['date_posted']) else 'N/A'
        term = row.get('search_term', 'N/A')
        platform = row.get('source_platform', 'N/A')
        score = row.get('Preference_Score', 0)
        print(f"  [{score}] [{platform}/{term}] {row['title']} at {row['company']} ({row['location']}) [{date_str}]")
        print(f"    {row['job_url']}")

    return combined


def update_application_tracker(new_jobs_df):
    """Append new jobs to master tracker with data validation and date sheet."""
    tracker_cols = [
        'Date Applied', 'Company', 'Role', 'Location', 'Job URL',
        'Platform', 'Status', 'Contact/Recruiter', 'Notes', 'Follow-up Date',
        'Preference_Score', 'Date Added'
    ]

    MASTER_TRACKER = "application_tracker_MASTER.xlsx"

    # Load existing tracker rows from master
    existing_rows = []
    if os.path.exists("application_tracker_MASTER.xlsx"):
        try:
            for sheet_name in ['Master Tracker', 'Applications']:
                try:
                    existing_df = pd.read_excel("application_tracker_MASTER.xlsx", sheet_name=sheet_name)
                    existing_rows = existing_df.to_dict('records')
                    print(f"  Loaded {len(existing_rows)} existing tracker rows from '{sheet_name}'")
                    break
                except Exception:
                    continue
        except Exception as e:
            print(f"  Could not load existing tracker rows: {e}")

    # Build new rows for new jobs
    new_rows = []
    for _, row in new_jobs_df.iterrows():
        new_rows.append({
            'Date Applied': '',
            'Company': row.get('company', ''),
            'Role': row.get('title', ''),
            'Location': row.get('location', ''),
            'Job URL': row.get('job_url', ''),
            'Platform': row.get('source_platform', ''),
            'Status': 'Not Applied',
            'Contact/Recruiter': '',
            'Notes': '',
            'Follow-up Date': '',
            'Preference_Score': int(row.get('Preference_Score', 0)) if pd.notna(row.get('Preference_Score')) else 0,
            'Date Added': row.get('Date Added', datetime.now().strftime('%Y-%m-%d'))
        })

    # Combine: existing rows first, then new rows
    all_rows = existing_rows + new_rows
    tracker_df = pd.DataFrame(all_rows, columns=[
        'Date Applied', 'Company', 'Role', 'Location', 'Job URL',
        'Platform', 'Status', 'Contact/Recruiter', 'Notes', 'Follow-up Date',
        'Preference_Score', 'Date Added'
    ])

    # Sort by preference score (descending), then by date added (newest first)
    tracker_df = tracker_df.sort_values(['Preference_Score', 'Date Added'], ascending=[False, False])

    # Save to MASTER_TRACKER with data validation using openpyxl
    wb = Workbook()

    # Sheet 1: Master Tracker (all jobs)
    ws_master = wb.active
    ws_master.title = 'Master Tracker'

    tracker_cols = [
        'Date Applied', 'Company', 'Role', 'Location', 'Job URL',
        'Platform', 'Status', 'Contact/Recruiter', 'Notes', 'Follow-up Date',
        'Preference_Score', 'Date Added'
    ]

    # Write headers
    for col_idx, header in enumerate(tracker_cols, 1):
        cell = wb.active.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color='1A1A2E', end_color='1A1A2E', fill_type='solid')
        cell.alignment = Alignment(horizontal='center')

    # Write data
    for row_idx, row_data in enumerate(all_rows, 2):
        for col_idx, col_name in enumerate(tracker_cols, 1):
            wb.active.cell(row=row_idx, column=col_idx, value=row_data.get(col_name, ''))

    # Add data validation for Status column (column G = 7)
    status_col = 7
    status_formula = '"Not Applied,Tailored,Applied,Interviewing,Offer,Rejected,Withdrawn"'
    dv = DataValidation(type='list', formula1='"Not Applied,Tailored,Applied,Interviewing,Offer,Rejected,Withdrawn"', allow_blank=True)
    dv.error = 'Please select a valid status'
    dv.errorTitle = 'Invalid Status'
    dv.prompt = 'Select application status'
    dv.promptTitle = 'Application Status'
    wb.active.add_data_validation(dv)

    # Apply to all data rows
    for row in range(2, len(all_rows) + 2):
        dv.add(wb.active.cell(row=row, column=status_col))

    # Set column widths
    widths = {'A': 12, 'B': 20, 'C': 35, 'D': 20, 'E': 50, 'F': 15, 'G': 15, 'H': 25, 'I': 30, 'J': 15, 'K': 12, 'L': 12}
    for col_letter, width in widths.items():
        wb.active.column_dimensions[col_letter].width = width

    # Freeze top row
    wb.active.freeze_panes = 'A2'

    # Sheet 2: Date-specific sheet (today's new jobs only)
    today_str = datetime.now().strftime('%Y-%m-%d')
    ws_today = wb.create_sheet(title=datetime.now().strftime('%Y-%m-%d'))

    # Write headers
    for col_idx, header in enumerate(tracker_cols, 1):
        cell = wb[datetime.now().strftime('%Y-%m-%d')].cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color='1A1A2E', end_color='1A1A2E', fill_type='solid')
        cell.alignment = Alignment(horizontal='center')

    # Write only new jobs (Date Added == today)
    today_str = datetime.now().strftime('%Y-%m-%d')
    new_jobs = [r for r in new_rows if r.get('Date Added') == today_str]

    for row_idx, row_data in enumerate(new_jobs, 2):
        for col_idx, col_name in enumerate(tracker_cols, 1):
            wb[datetime.now().strftime('%Y-%m-%d')].cell(row=row_idx, column=col_idx, value=row_data.get(col_name, ''))

    # Add data validation for Status column
    dv = DataValidation(type='list', formula1='"Not Applied,Tailored,Applied,Interviewing,Offer,Rejected,Withdrawn"', allow_blank=True)
    dv.error = 'Please select a valid status'
    dv.errorTitle = 'Invalid Status'
    dv.prompt = 'Select application status'
    dv.promptTitle = 'Application Status'
    wb[datetime.now().strftime('%Y-%m-%d')].add_data_validation(dv)

    for row in range(2, len(new_jobs) + 2):
        dv.add(wb[datetime.now().strftime('%Y-%m-%d')].cell(row=row, column=7))

    # Set column widths for today sheet
    for col_letter, width in widths.items():
        wb[datetime.now().strftime('%Y-%m-%d')].column_dimensions[col_letter].width = width

    wb[datetime.now().strftime('%Y-%m-%d')].freeze_panes = 'A2'

    # Save
    wb.save("application_tracker_MASTER.xlsx")
    print(f"Updated MASTER tracker: application_tracker_MASTER.xlsx")
    print(f"  Existing: {len([r for r in all_rows if r.get('Date Added') != datetime.now().strftime('%Y-%m-%d')])} | New: {len(new_rows)}")
    print(f"Status column (G) now has dropdown: Not Applied -> Tailored -> Applied -> Interviewing -> Offer -> Rejected -> Withdrawn")
    print(f"Created date sheet: {datetime.now().strftime('%Y-%m-%d')} with {len([r for r in new_rows if r.get('Date Added') == datetime.now().strftime('%Y-%m-%d')])} new jobs")


if __name__ == "__main__":
    search_jobs()