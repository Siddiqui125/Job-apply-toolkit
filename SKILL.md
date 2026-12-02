# Job Application Toolkit — Skill Documentation

## Overview
This toolkit automates job search, application tracking, and resume tailoring for Android engineering roles. It searches multiple platforms, deduplicates against a master tracker, and generates tailored resumes/cover letters. **Inspired by career-ops** — adopts A-H evaluation framework, two-pass triage, profile-driven dealbreakers, and provider modules.

## Core Components

### 1. Job Search (`search_jobs.py`)
Searches LinkedIn, Indeed, Glassdoor, ZipRecruiter via JobSpy.

**Key Features:**
- Multi-platform search from `config.yaml`
- **Deduplication by Job URL** against `application_tracker_MASTER.xlsx`
- **Date-based sheets**: Creates `YYYY-MM-DD` sheet with ONLY new jobs from that run
- **Master Tracker**: Single source of truth with all jobs + `Date Added` column
- **Preference Scoring**: Ranks jobs by role match, company, location, platform
- **Dealbreaker Filtering**: Uses `config/profile.yml` dealbreakers (visa, location, role)
- **Profile Integration**: Loads `config/profile.yml` for dealbreakers and preferences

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

**Dealbreaker Filtering:**
```python
# Load dealbreakers from config/profile.yml
profile = load_profile()
# Check each job against dealbreakers (visa, location, role)
is_dealbreaker, violations = check_dealbreakers(job_row, profile)
```

**Preference Scoring (career-ops style):**
```python
def calculate_preference_score(job_row):
    score = 0
    # Target role (Android/Kotlin): +100
    # Target companies (FinTech, Big Tech): +50
    # NY/NJ location: +30
    # Remote: +20
    # LinkedIn platform: +10
    return score
```

### 2. Master Tracker (`application_tracker_MASTER.xlsx`)
**Structure:**
- **Master Tracker** sheet: All unique jobs, sorted by preference score
- **YYYY-MM-DD** sheets: Only jobs added on that date
- **Columns:** Date Applied, Company, Role, Location, Job URL, Platform, Status, Contact/Recruiter, Notes, Follow-up Date, Preference_Score, Date Added

**Status Dropdown (Column G):**
`Not Applied` → `Tailored` → `Applied` → `Interviewing` → `Offer` → `Rejected` → `Withdrawn`

**Preference Scoring (career-ops style):**
- Target role (Android/Kotlin): +100
- Target companies (FinTech, Big Tech): +50
- NY/NJ location: +30
- Remote: +20
- LinkedIn platform: +10

### 3. Profile Configuration (`config/profile.yml`)
**Single source of truth** (career-ops pattern):
```yaml
candidate:
  name: "Umer M. Siddiqui"
  email: "umer.siddiqui@gmail.com"
  location: "Elmwood Park, NJ"
  # ...

target_roles:
  primary: "Senior Android Engineer"
  archetypes:
    - name: "Senior Android Engineer"
      fit: "primary"
    - name: "Mobile Platform Engineer"
      fit: "secondary"

dealbreakers:
  - "needs_sponsorship: true"
  - "location: not_remote AND NOT IN [NJ, NY, NYC, Remote]"
  - "role: iOS-only"

pipeline:
  triage_threshold: 3.5
  triage_min_urls: 5
  auto_pdf_score_threshold: 4.0
  prescore:
    enabled: false
    gate_threshold: 3.0

evidence_freshness:
  enabled: true
  max_age_days: 30
  min_new_merged_prs: 5
```

### 3. Resume Tailoring (`tailor_resume.py`, `tailor_today.py`)
- Loads profile from `config/profile.yml` (gitignored)
- Extracts keywords from job description
- Generates tailored bullets + cover letter
- Outputs to `agent_skill/resumes/` and `agent_skill/cover_letters/`

### 4. Configuration Files (Templates + Gitignored)
| Template | Actual (gitignored) | Purpose |
|----------|---------------------|---------|
| `config.template.yaml` | `config.yaml` | Search terms, platforms, location |
| `personal.template.yaml` | `personal.yaml` | Profile for resume tailoring |
| `config/profile.example.yml` | `config/profile.yml` | Career-ops style profile with dealbreakers, pipeline controls |

### 5. Career-Ops Inspired Features (New)

#### A-H Evaluation Framework (Planned)
- **A) Role Summary** — archetype, domain, seniority, remote, culture screen
- **B) Match with CV** — requirement→evidence table (≤12 rows, importance bands)
- **C) Level & Strategy** — level match, "sell senior" / "if downleveled" plans
- **D) Comp & Demand** — company type classification, comp reliability tiers
- **E) Customization Plan** — top 5 CV/LinkedIn changes
- **F) Interview Plan** — 6-10 STAR+R stories, case study, red-flag answers
- **G) Posting Legitimacy** — 22 signals (freshness, hiring signals, reposting, etc.)
- **H) Draft Application Answers** — only when score ≥ 4.5

#### Two-Pass Triage System
1. **Pass 1 (Triage)**: Lightweight filter (~50% token reduction)
   - Score < 3.0 = filtered silently
   - Score 3.0–threshold = MARGINAL (shown to user)
2. **Pass 2 (Full Evaluation)**: Full A-H evaluation for passing candidates

#### Provider Modules (55+ in career-ops, we'll adopt key ones)
- LinkedIn, Indeed, Glassdoor (via JobSpy)
- Greenhouse, Lever, Workday, Ashby, SmartRecruiters (planned)

#### Two-Pass Triage Gates
1. **Liveness Gate** — Verify job URL accessible
2. **Blacklist Gate** — Check against `data/blacklist.md`
3. **Dealbreaker Gate** — Hard rules from profile
4. **Agency Gate** — Detect intermediary/recruiter
5. **Evidence Freshness** — Check GitHub evidence freshness

#### TSV Tracker (Planned)
- `data/tracker.tsv` — Machine-readable, version-controllable
- `scripts/merge_tracker.py` — Deduplication script

#### Auto-PDF with Score Threshold
- Only generate tailored PDF if score ≥ threshold (default 4.0)
- Saves 30-60s/render per offer

#### Evidence Freshness Check
- Compares GitHub evidence vs merged PRs
- Warns if stale (>30 days or <5 new merged PRs)
- Adds warning line to report, never changes score

### 6. Configuration Files (Templates + Gitignored)
| Template | Actual (gitignored) | Purpose |
|----------|---------------------|---------|
| `config.template.yaml` | `config.yaml` | Search terms, platforms, location |
| `personal.template.yaml` | `personal.yaml` | Profile for resume tailoring |
| `config/profile.example.yml` | `config/profile.yml` | Career-ops style profile |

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
# 1. Search for new jobs (deduplicates, adds date sheets, dealbreaker filtering)
python search_jobs.py

# 2. Tailor for top 5 "Not Applied" jobs
python tailor_today.py --count 5

# 3. Apply & update tracker Status column (dropdown)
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
| Permission denied on Excel | Close Excel before running `search_jobs.py` |

## Key Rules (Never Break These)
1. **Never commit personal data** — `config.yaml`, `personal.yaml`, `config/profile.yml`, `application_tracker_MASTER.xlsx`, `*.pdf`, `agent_skill/` outputs are all gitignored
2. **Deduplicate by Job URL** — Always check against Master Tracker before adding
3. **Date sheets = new jobs only** — Each `YYYY-MM-DD` sheet contains ONLY jobs added that day
4. **Master Tracker = single source of truth** — Contains all jobs + `Date Added` column
5. **Templates only in repo** — `config.template.yaml`, `personal.template.yaml`, `config/profile.example.yml` are the only configs in git
6. **Status workflow** — Not Applied → Tailored → Applied → Interviewing → Offer/Rejected
7. **NO em-dashes (—) in resumes/cover letters** — Use regular hyphens (-) or colons (:) instead. Em-dashes are a telltale AI signature that signals automated content to recruiters and ATS systems.