# Job Application Toolkit

## 📁 Project Structure
```
F:\job-apply-combo\
├── agent_skill/
│   ├── resumes/
│   │   ├── Umer_Siddiqui.docx                      # Original resume
│   │   └── Umer_Siddiqui_Android_Tailored.docx    # Android-focused resume (NO iOS)
│   └── cover_letters/
│       ├── Cover Letter — Software Engineer, MLB.docx
│       └── tailored_mlb_20261129.txt
├── application_tracker_MASTER.xlsx                 # SINGLE master tracker (88 jobs)
├── config.yaml                                     # Search configuration
├── search_jobs.py                                  # Multi-platform job search
├── tailor_today.py                                 # Daily resume tailoring
├── tailor_resume.py                                # One-off JD tailoring
├── main.py                                         # Original auto-apply (legacy)
├── setup.bat / run.bat                             # Setup & run scripts
├── requirements.txt
└── venv/                                           # Python virtual environment
```

---

## 🎯 Key Files

| File | Purpose |
|------|---------|
| `application_tracker_MASTER.xlsx` | **Single master tracker** — 88 jobs, "Master Tracker" sheet, Status column has dropdown (Not Applied → Tailored → Applied → Interviewing → Offer → Rejected → Withdrawn) |
| `agent_skill/resumes/Umer_Siddiqui_Android_Tailored.docx` | **Android-only resume** — Senior Android Engineer focus, no iOS/Swift references |
| `agent_skill/cover_letters/` | MLB cover letter + template |
| `search_jobs.py` | Searches LinkedIn, Indeed, Glassdoor, ZipRecruiter; deduplicates against master tracker |
| `tailor_today.py` | Auto-picks top "Not Applied" jobs, prompts for JD, generates tailored resume + cover letter |
| `tailor_resume.py` | One-off tailoring: `python tailor_resume.py job_description.txt` |

---

## 🔍 Job Search (Multi-Platform)
```bash
cd F:\job-apply-combo
./venv/Scripts/python.exe search_jobs.py
```
- Searches **LinkedIn, Indeed, Glassdoor, ZipRecruiter** (from config.yaml)
- 5 search terms: Android Developer, Mobile Engineer, Kotlin Developer, Senior Android Engineer, Staff Android Engineer
- Deduplicates against `application_tracker_MASTER.xlsx` (by Job URL)
- Appends new jobs to master tracker with Status = "Not Applied"
- Status column (G) has **dropdown validation** in Excel

---

## ✍️ Daily Resume Tailoring
```bash
# Auto-pick top 3 "Not Applied" jobs
./venv/Scripts/python.exe tailor_today.py --count 3

# Batch mode (pipe JD from file)
./venv/Scripts/python.exe tailor_today.py --job-url "URL" --batch < jd.txt

# Interactive selection
./venv/Scripts/python.exe tailor_today.py --interactive
```

---

## ⏰ Weekly Automation
**Scheduled Task:** `weekly-job-search` (runs every Monday 9:00 AM)
```bash
# Manual run
./venv/Scripts/python.exe search_jobs.py
```

---

## 📊 Tracker Usage
1. Open `application_tracker_MASTER.xlsx`
2. Sheet: **"Master Tracker"** (all 88 jobs)
3. Column **G (Status)** → click cell → **dropdown appears** → select status
4. Status flow: `Not Applied` → `Tailored` → `Applied` → `Interviewing` → `Offer` / `Rejected`

---

## 🧹 Clean State
- **Single master tracker** (no date-suffixed duplicates)
- **Single Android resume** (no iOS)
- **Clean root folder** (only essential files)
- **Agent skill folder** organized: `resumes/` + `cover_letters/`