# Job Application Toolkit — Skill Documentation

## Overview
This toolkit automates job search, application tracking, and resume tailoring for Android engineering roles. It searches multiple platforms, deduplicates against a master tracker, and generates tailored resumes/cover letters.

## Core Components

### 1. Job Search (`search_jobs.py`)
Searches LinkedIn, Indeed, Glassdoor, ZipRecruiter via JobSpy.

**Key Features:**
- Multi-platform search from `config.yaml`
- **Deduplication by Job URL** against `application_tracker_MASTER.xlsx`
- **Date-based sheets**: Creates `YYYY-MM-DD` sheet with ONLY new jobs from that run
- **Master Tracker**: Single source of truth with all jobs + `Date Added` column
- **Preference Scoring**: Ranks jobs by role match, company, location, platform

**Deduplication Logic:**
```python
# 1. Load existing URLs from Master Tracker
existing_urls = load_existing_urls(MASTER_TRACKER)

# 2. Filter scraped jobs
jobs_df = jobs_df[~jobs_df['job_url'].astype(str).isin(existing_urls)]

# 3. Final deduplication
combined = combined.drop_duplicates(subset=['job_url'], keep='first')
```

**Date Tracking:**
```python
# Add Date Added column to new jobs
new_rows['Date Added'] = datetime.now().strftime('%Y-%m-%d')

# Create date-specific sheet with ONLY new jobs
ws_today = wb.create_sheet(title=today_str)
# Write only jobs where Date Added == today
```

### 2. Master Tracker (`application_tracker_MASTER.xlsx`)
**Structure:**
- **Master Tracker** sheet: All unique jobs, sorted by preference score
- **YYYY-MM-DD** sheets: Only jobs added on that date
- **Columns:** Date Applied, Company, Role, Location, Job URL, Platform, Status, Contact/Recruiter, Notes, Follow-up Date, Preference_Score, Date Added

**Status Dropdown (Column G):**
`Not Applied` → `Tailored` → `Applied` → `Interviewing` → `Offer` → `Rejected` → `Withdrawn`

**Preference Scoring:**
- Target role (Android/Kotlin): +100
- Target companies (FinTech, Big Tech): +50
- NY/NJ location: +30
- Remote: +20
- LinkedIn platform: +10

### 3. Resume Tailoring (`tailor_resume.py`, `tailor_today.py`)
- Loads profile from `personal.yaml` (gitignored)
- Extracts keywords from job description
- Generates tailored bullets + cover letter
- Outputs to `agent_skill/resumes/` and `agent_skill/cover_letters/`

### 4. Configuration Files (Templates + Gitignored)
| Template | Actual (gitignored) | Purpose |
|----------|---------------------|---------|
| `config.template.yaml` | `config.yaml` | Search terms, platforms, location, personal info |
| `personal.template.yaml` | `personal.yaml` | Profile for resume tailoring |

## Agent Skill Folder Structure
```
agent_skill/
├── resumes/
│   ├── Umer_Siddiqui_Android.docx          # Base Android resume
│   ├── Umer_Siddiqui_Meta.docx             # Meta-tailored
│   ├── Umer_Siddiqui_Warby.docx            # Warby Parker-tailored
│   ├── Umer_Siddiqui_Hinge.docx            # Hinge-tailored
│   ├── Umer_Siddiqui_Current.docx          # Current-tailored
│   └── Umer_Siddiqui_<Company>.docx        # Future tailored
└── cover_letters/
    ├── Cover Letter - <Company>.docx
    └── tailored_<company>_<date>.txt
```

## Daily Workflow
```bash
# 1. Search for new jobs (deduplicates, adds date sheets)
python search_jobs.py

# 2. Tailor for top 5 "Not Applied" jobs
python tailor_today.py --count 5

# 3. Apply & update tracker Status column (dropdown)
```

## Key Rules (Never Break These)
1. **Never commit personal data** — `config.yaml`, `personal.yaml`, `application_tracker_MASTER.xlsx`, `*.pdf`, `agent_skill/` outputs are all gitignored
2. **Deduplicate by Job URL** — Always check against Master Tracker before adding
3. **Date sheets = new jobs only** — Each `YYYY-MM-DD` sheet contains ONLY jobs added that day
3. **Master Tracker = single source of truth** — Contains all jobs + `Date Added` column
4. **Templates only in repo** — `config.template.yaml`, `personal.template.yaml` are the only configs in git
5. **Status workflow** — Not Applied → Tailored → Applied → Interviewing → Offer/Rejected

## Adding New Tailored Resumes
```bash
# 1. Save JD to jd_<company>.txt
# 2. Generate tailored content
python tailor_resume.py jd_<company>.txt

# 3. Create .docx files
python create_<company>_docs.py

# Output goes to:
# agent_skill/resumes/Umer_Siddiqui_<Company>.docx
# agent_skill/cover_letters/Cover Letter - <Company>.docx
```

## Automation
- **Weekly cron:** `0 9 * * 1 python search_jobs.py` (Monday 9 AM)
- **Manual run:** `python search_jobs.py` anytime
- **Tracker updates:** Manual dropdown in Excel or `tailor_today.py` can auto-update

## Common Issues & Fixes
| Issue | Fix |
|-------|-----|
| Duplicate jobs in tracker | Run `fix_duplicates.py` — adds `Date Added`, rebuilds date sheets |
| LinkedIn 429 rate limit | Add proxy to `config.yaml`, increase delays |
| Date sheet has all jobs | Run `fix_duplicates.py` — rebuilds date sheet with only new jobs |
| Preference score missing | Re-run `search_jobs.py` — recalculates and re-sorts |
| Missing `Date Added` column | Run `fix_duplicates.py` — adds column, rebuilds date sheets |