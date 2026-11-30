#!/usr/bin/env python3
"""
Tailor Resume for Today's High-Probability Jobs

Usage:
  python tailor_today.py              # Auto-picks top 3 jobs from latest tracker
  python tailor_today.py --count 5    # Pick top 5 jobs
  python tailor_today.py --job-url "https://..."  # Tailor for specific URL
  python tailor_today.py --interactive  # Interactive selection
"""

import sys
import argparse
import pandas as pd
import glob
import os
from datetime import datetime
from tailor_resume import generate_tailored_content, load_resume_baseline


def find_latest_tracker():
    """Find the most recent application tracker file."""
    trackers = glob.glob("application_tracker_*.xlsx")
    if not trackers:
        return None
    return max(trackers, key=os.path.getmtime)


def load_jobs_from_tracker(tracker_path, status_filter=None):
    """Load jobs from tracker, optionally filtered by status."""
    if not tracker_path or not os.path.exists(tracker_path):
        return pd.DataFrame()
    df = pd.read_excel(tracker_path, sheet_name='Applications')
    if status_filter:
        df = df[df['Status'].isin(status_filter)]
    return df


def get_job_description(job_url):
    """Fetch job description from URL (placeholder - manual input needed)."""
    print(f"\n  Job URL: {job_url}")
    print("  Since automated scraping is blocked, please:")
    print("  1. Open the URL in your browser")
    print("  2. Copy the full job description")
    print("  3. Paste it below (press Ctrl+Z then Enter on Windows, or Ctrl+D on Mac/Linux when done)")
    print("  --- PASTE JOB DESCRIPTION HERE ---")
    try:
        jd = sys.stdin.read()
        return jd.strip()
    except KeyboardInterrupt:
        return ""


def select_jobs_interactively(df, count=3):
    """Let user pick which jobs to tailor for."""
    print(f"\nAvailable jobs (showing 'Not Applied' and 'Applied'):")
    print("-" * 80)
    for i, (_, row) in enumerate(df.iterrows()):
        status = row.get('Status', 'Not Applied')
        print(f"  [{i+1}] {row['Role']} at {row['Company']} ({row['Location']}) - {status}")
        print(f"      {row['Job URL']}")
    print("-" * 80)

    if len(df) <= count:
        print(f"Selecting all {len(df)} jobs.")
        return df

    while True:
        try:
            choices = input(f"Enter job numbers to tailor (1-{len(df)}, comma-separated, max {count}): ").strip()
            if not choices:
                return df.head(count)
            indices = [int(x.strip()) - 1 for x in choices.split(',')]
            indices = [i for i in indices if 0 <= i < len(df)]
            if indices:
                return df.iloc[indices]
            print("Invalid selection. Try again.")
        except (ValueError, KeyboardInterrupt):
            return df.head(count)


def get_job_description(job_url):
    """Fetch job description from URL (placeholder - manual input needed)."""
    print(f"\n  Job URL: {job_url}")
    print("  Since automated scraping is blocked, please:")
    print("  1. Open the URL in your browser")
    print("  2. Copy the full job description")
    print("  3. Paste it below (press Ctrl+Z then Enter on Windows, or Ctrl+D on Mac/Linux when done)")
    print("  --- PASTE JOB DESCRIPTION HERE ---")
    try:
        jd = sys.stdin.read()
        return jd.strip()
    except KeyboardInterrupt:
        return ""


def main():
    parser = argparse.ArgumentParser(description="Tailor resume for today's high-probability jobs")
    parser.add_argument('--count', '-c', type=int, default=3, help='Number of jobs to tailor (default: 3)')
    parser.add_argument('--job-url', '-u', help='Tailor for specific job URL')
    parser.add_argument('--interactive', '-i', action='store_true', help='Interactive job selection')
    parser.add_argument('--status', '-s', nargs='+', default=['Not Applied', 'Applied'],
                        help='Status filter (default: Not Applied, Applied)')
    parser.add_argument('--batch', '-b', action='store_true', help='Batch mode: skip prompts, no tracker update')
    args = parser.parse_args()

    # Find latest tracker
    tracker_path = find_latest_tracker()
    if not tracker_path:
        print("❌ No application tracker found. Run search_jobs.py first.")
        return 1

    print(f"[TRACKER] Using tracker: {tracker_path}")

    # Load jobs
    jobs_df = load_jobs_from_tracker(tracker_path, args.status)
    if jobs_df.empty:
        print("[ERROR] No jobs found with the given status filter.")
        return 1

    print(f"[INFO] Found {len(jobs_df)} jobs with status: {args.status}")

    # Determine which jobs to tailor
    if args.job_url:
        # Find the specific job
        job_row = jobs_df[jobs_df['Job URL'] == args.job_url]
        if job_row.empty:
            print(f"[ERROR] Job URL not found in tracker: {args.job_url}")
            return 1
        selected_jobs = job_row
    elif args.interactive:
        selected_jobs = select_jobs_interactively(jobs_df, args.count)
    else:
        # Auto-pick: prioritize "Not Applied", then by date (newest first)
        priority_order = {'Not Applied': 0, 'Applied': 1, 'Interviewing': 2, 'Offer': 3, 'Rejected': 4}
        jobs_df['priority'] = jobs_df['Status'].map(priority_order).fillna(99)
        if 'Date Applied' in jobs_df.columns:
            jobs_df['Date Applied'] = pd.to_datetime(jobs_df['Date Applied'], errors='coerce')
        selected_jobs = jobs_df.sort_values(['priority', 'Date Applied']).head(args.count)

    print(f"\n[INFO] Tailoring resume for {len(selected_jobs)} job(s)...\n")

    all_outputs = []

    for _, job in selected_jobs.iterrows():
        print(f"[TARGET] {job['Role']} at {job['Company']} ({job['Location']})")
        print(f"   URL: {job['Job URL']}")

        # Get job description
        jd = get_job_description(job['Job URL'])
        if not jd:
            print("   [WARN] No job description provided, skipping...")
            continue

        # Generate tailored content
        result = generate_tailored_content(jd)

        # Add job header
        header = f"\n{'='*70}\nTAILORED FOR: {job['Role']} at {job['Company']}\nURL: {job['Job URL']}\n{'='*70}\n"
        all_outputs.append(header + result)

    if not all_outputs:
        print("No content generated.")
        return 1

    # Save combined output
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_file = f"tailored_today_{timestamp}.txt"
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write("\n\n".join(all_outputs))
    print(f"\n[OK] Saved tailored content to: {output_file}")

    # Optionally update tracker (skip in batch mode)
    if not args.batch:
        try:
            update = input("\nUpdate tracker status to 'Tailored' for these jobs? (y/N): ").strip().lower()
        except EOFError:
            update = 'n'
    else:
        update = 'n'
    if update == 'y':
        # Reload tracker to get fresh data
        tracker_df = pd.read_excel(tracker_path, sheet_name='Applications')
        for _, job in selected_jobs.iterrows():
            if job.get('Status') == 'Not Applied':
                tracker_df.loc[tracker_df['Job URL'] == job['Job URL'], 'Status'] = 'Tailored'
                tracker_df.loc[tracker_df['Job URL'] == job['Job URL'], 'Notes'] = f"Tailored resume/CL on {datetime.now().strftime('%Y-%m-%d')}"
        new_tracker_path = f"application_tracker_{datetime.now().strftime('%Y%m%d')}.xlsx"
        with pd.ExcelWriter(new_tracker_path, engine='openpyxl') as writer:
            tracker_df.to_excel(writer, index=False, sheet_name='Applications')
            ws = writer.sheets['Applications']
            widths = {'A': 12, 'B': 20, 'C': 35, 'D': 20, 'E': 50, 'F': 15, 'G': 15, 'H': 25, 'I': 30, 'J': 15}
            for col, width in widths.items():
                ws.column_dimensions[col].width = width
        print(f"[OK] Updated tracker: {new_tracker_path}")

    return 0


if __name__ == "__main__":
    sys.exit(main())