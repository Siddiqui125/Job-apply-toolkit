# Job Application Toolkit

A Python-based toolkit for automating job search and application tailoring. Search across multiple platforms, track applications in a master Excel file with status dropdowns, and generate tailored resumes/cover letters for each role.

## Features

- **Multi-Platform Job Search** — LinkedIn, Indeed, Glassdoor, ZipRecruiter via JobSpy
- **Smart Deduplication** — Single master tracker, deduplicates by Job URL
- **Status Tracking** — Excel with data validation (dropdown): Not Applied → Tailored → Applied → Interviewing → Offer → Rejected → Withdrawn
- **Resume Tailoring** — Paste a job description, get tailored resume bullets + cover letter draft
- **Configuration-Driven** — All settings in YAML templates (no hardcoded values)
- **Weekly Automation** — Schedule via cron/Task Scheduler

## Quick Start

### 1. Clone & Setup
```bash
git clone https://github.com/Siddiqui125/Job-apply-toolkit.git
cd Job-apply-toolkit

# Create virtual environment
python -m venv venv
source venv/bin/activate  # Windows: venv\Scripts\activate

# Install dependencies
pip install -r requirements.txt
```

### 2. Configure
```bash
# Copy templates and fill in your details
cp config.template.yaml config.yaml
cp personal.template.yaml personal.yaml

# Edit config.yaml with your search preferences
# Edit personal.yaml with your profile for resume tailoring
```

### 3. Run Job Search
```bash
python search_jobs.py
```
Searches all configured platforms/terms, deduplicates against `application_tracker_MASTER.xlsx`, appends new jobs with "Not Applied" status.

### 4. Tailor Resume for Top Jobs
```bash
# Auto-pick top 3 "Not Applied" jobs
python tailor_today.py --count 3

# Batch mode (pipe JD from file)
python tailor_today.py --job-url "https://linkedin.com/jobs/view/..." --batch < jd.txt

# One-off tailoring
python tailor_resume.py job_description.txt
```

### 5. Track Applications
Open `application_tracker_MASTER.xlsx` → **Master Tracker** sheet → Column G (Status) has dropdown validation.

## Configuration

### `config.yaml` (from `config.template.yaml`)
```yaml
personal:
  name: "Your Name"
  phone: "Your Phone"
  location: "Your City, State"
  resume_path: "/absolute/path/to/resume.pdf"
  # ... other personal details

job_search:
  search_terms:
    - "Android Developer"
    - "Mobile Engineer"
    - "Kotlin Developer"
  location: "Your City, State"
  remote: false
  results_wanted: 20
  hours_old: 168
  platforms:
    - linkedin
    - indeed
    - glassdoor
    - zip_recruiter
```

### `personal.yaml` (from `personal.template.yaml`)
Used by `tailor_resume.py` to generate tailored content with your metrics (years experience, crash reduction %, test coverage, etc.)

## Project Structure
```
Job-apply-toolkit/
├── agent_skill/           # Output templates
│   ├── resumes/
│   └── cover_letters/
├── application_tracker_MASTER.xlsx  # Generated after first search
├── config.yaml            # Your search config (gitignored)
├── personal.yaml          # Your profile for tailoring (gitignored)
├── config.template.yaml   # Template for config.yaml
├── personal.template.yaml # Template for personal.yaml
├── search_jobs.py         # Multi-platform job search
├── tailor_today.py        # Daily top-jobs tailoring
├── tailor_resume.py       # One-off JD tailoring
├── requirements.txt
└── README.md
```

## Automation

### Weekly Search (cron)
```bash
# Runs every Monday 9 AM
0 9 * * 1 cd /path/to/Job-apply-toolkit && /path/to/venv/bin/python search_jobs.py
```

### Windows Task Scheduler
Create a basic task running `venv\Scripts\python.exe search_jobs.py` weekly.

## Requirements
- Python 3.8+
- Google Chrome (for Playwright-based apply bots in `main.py`)
- JobSpy, Playwright, pandas, openpyxl, PyYAML

## License
MIT

## Disclaimer
This tool is for personal job search assistance. Respect platform Terms of Service. Automated applications may violate LinkedIn/Indeed policies — use the search + manual apply workflow for compliance.