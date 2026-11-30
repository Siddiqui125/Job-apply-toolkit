#!/usr/bin/env python3
"""
Job Discovery Script — Multi-platform search (LinkedIn, Indeed, Glassdoor, ZipRecruiter).
Exports to CSV + updates single master application tracker Excel.
Skips jobs already in the tracker (by Job URL).
Supports multiple search terms from config.yaml.
"""

import pandas as pd
from jobspy import scrape_jobs
from datetime import datetime
import time
import glob
import os
import yaml
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, Alignment, PatternFill


TRACKER_COLS = [
    'Date Applied', 'Company', 'Role', 'Location', 'Job URL',
    'Platform', 'Status', 'Contact/Recruiter', 'Notes', 'Follow-up Date'
]

MASTER_TRACKER = "application_tracker_MASTER.xlsx"
STATUS_OPTIONS = ['Not Applied', 'Tailored', 'Applied', 'Interviewing', 'Offer', 'Rejected', 'Withdrawn']


def find_master_tracker():
    """Find the master application tracker file."""
    if os.path.exists(MASTER_TRACKER):
        return MASTER_TRACKER
    return None


def load_existing_urls(tracker_path):
    """Load already-tracked job URLs from the tracker."""
    if not tracker_path or not os.path.exists(tracker_path):
        return set()
    try:
        # Try 'Master Tracker' sheet first, then 'Applications'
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


def scrape_for_term(term, location, results_wanted, hours_old, existing_urls, is_remote=False, platforms=None):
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

            if not jobs_df.empty:
                all_platform_jobs.append(jobs_df)
                print(f"      Found {len(jobs_df)} NEW jobs for '{term}' on {platform}")

        except Exception as e:
            print(f"      Error scraping '{term}' on {platform}: {e}")
            continue

    if not all_platform_jobs:
        return pd.DataFrame()

    return pd.concat(all_platform_jobs, ignore_index=True)


def search_jobs():
    config = load_config()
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
    latest_tracker = find_master_tracker()
    existing_urls = load_existing_urls(latest_tracker)

    all_jobs = []
    total_new = 0

    for term in search_terms:
        jobs_df = scrape_for_term(term, location, results_wanted, hours_old, existing_urls, is_remote, platforms)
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

    # Sort by date (newest first)
    if 'date_posted' in combined.columns:
        combined['date_posted'] = pd.to_datetime(combined['date_posted'], errors='coerce')
        combined = combined.sort_values('date_posted', ascending=False)

    # Select useful columns
    output_cols = ['title', 'company', 'location', 'job_url', 'date_posted', 'description', 'source_platform', 'search_term']
    available_cols = [c for c in output_cols if c in combined.columns]

    # Save CSV (new jobs only)
    csv_path = f"jobs_found_{datetime.now().strftime('%Y%m%d')}.csv"
    combined[available_cols].to_csv(csv_path, index=False)
    print(f"\nSaved {len(combined)} NEW jobs to {csv_path}")

    # Update Application Tracker
    update_application_tracker(combined[available_cols], latest_tracker)

    # Print summary
    print("\n--- New Matches ---")
    for _, row in combined.head(20).iterrows():
        date_str = row['date_posted'].strftime('%Y-%m-%d') if pd.notna(row['date_posted']) else 'N/A'
        term = row.get('search_term', 'N/A')
        platform = row.get('source_platform', 'N/A')
        print(f"  [{platform}/{term}] {row['title']} at {row['company']} ({row['location']}) [{date_str}]")
        print(f"    {row['job_url']}")

    return combined


def update_application_tracker(new_jobs_df, existing_tracker_path):
    """Append new jobs to master tracker with data validation."""
    tracker_cols = TRACKER_COLS

    # Load existing tracker rows from master
    existing_rows = []
    if existing_tracker_path and os.path.exists(existing_tracker_path):
        try:
            for sheet_name in ['Master Tracker', 'Applications']:
                try:
                    existing_df = pd.read_excel(existing_tracker_path, sheet_name=sheet_name)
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
            'Follow-up Date': ''
        })

    # Combine: existing rows first, then new rows
    all_rows = existing_rows + new_rows
    tracker_df = pd.DataFrame(all_rows, columns=tracker_cols)

    # Save to MASTER_TRACKER with data validation using openpyxl
    wb = Workbook()
    ws = wb.active
    ws.title = 'Master Tracker'

    # Write headers
    for col_idx, header in enumerate(tracker_cols, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color='1A1A2E', end_color='1A1A2E', fill_type='solid')
        cell.alignment = Alignment(horizontal='center')

    # Write data
    for row_idx, row_data in enumerate(all_rows, 2):
        for col_idx, col_name in enumerate(tracker_cols, 1):
            ws.cell(row=row_idx, column=col_idx, value=row_data.get(col_name, ''))

    # Add data validation for Status column (column G = 7)
    status_col = 7
    status_formula = '"' + ','.join(STATUS_OPTIONS) + '"'
    dv = DataValidation(type='list', formula1=status_formula, allow_blank=True)
    dv.error = 'Please select a valid status'
    dv.errorTitle = 'Invalid Status'
    dv.prompt = 'Select application status'
    dv.promptTitle = 'Application Status'
    ws.add_data_validation(dv)

    # Apply to all data rows
    for row in range(2, len(all_rows) + 2):
        dv.add(ws.cell(row=row, column=status_col))

    # Set column widths
    widths = {'A': 12, 'B': 20, 'C': 35, 'D': 20, 'E': 50, 'F': 15, 'G': 15, 'H': 25, 'I': 30, 'J': 15}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    # Freeze top row
    ws.freeze_panes = 'A2'

    # Save
    wb.save(MASTER_TRACKER)
    print(f"Updated MASTER tracker: {MASTER_TRACKER} ({len(existing_rows)} existing + {len(new_rows)} new)")
    print(f"Status column (G) now has dropdown: {STATUS_OPTIONS}")


if __name__ == "__main__":
    search_jobs()