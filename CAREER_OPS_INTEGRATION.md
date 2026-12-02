# Career-Ops Integration Plan

## Adopted Features from Career-Ops

### 1. Profile Configuration (Single Source of Truth)
**File:** `config/profile.yml` (from `config/profile.example.yml`)
- Candidate details, target roles, narrative, compensation, location/authorization
- Culture screen, cover letter preferences, contact preferences
- Pipeline controls (triage thresholds, auto-PDF score threshold, prescore gate)
- Re-apply cooldown per company
- Evidence freshness check settings

### 2. A-H Evaluation Framework (Adapted for Our Use)
**Blocks A-G (always produced):**
- **A) Role Summary** — archetype, domain, seniority, remote, culture screen, geo-mismatch, work-auth flags
- **B) Match with CV** — requirement→evidence table (≤12 rows, importance bands, evidence tiers)
- **C) Level & Strategy** — level match, "sell senior" / "if downleveled" plans
- **D) Comp & Demand** — company type classification, comp reliability tiers, HR verification questions
- **E) Customization Plan** — top 5 CV/LinkedIn changes
- **F) Interview Plan** — 6-10 STAR+R stories, case study, red-flag answers
- **G) Posting Legitimacy** — 22 signals (freshness, hiring signals, reposting, market context, etc.)

**Verdict & Risk Summary:**
- Lead verdict: Apply/Consider/Research first/Skip
- Risk Summary: 14-row table aggregating risk signals
- Score Evidence: per-dimension evidence confidence

### 3. Two-Pass Triage System
**Pass 1 (Lightweight Triage):**
- Quick filter using brief prompt (~50% token reduction)
- Filters clear disqualifications before full A-G evaluation
- Score < 3.0 = filtered silently
- Score 3.0–threshold = MARGINAL (shown to user)

**Pass 2 (Full Evaluation):**
- Only runs on candidates passing triage
- Full A-H evaluation with artifact generation

### 3. Provider Modules (55+ ATS/Board Integrations)
**Our Strategy:** Start with 5-10 key providers, expand over time
- Priority: LinkedIn, Indeed, Glassdoor, Greenhouse, Lever, Workday, Ashby, SmartRecruiters
- Use existing provider modules as reference for API patterns

### 4. Two-Pass Triage Gates (Adopted)
1. **Liveness Gate** — Verify job URL is accessible, not expired
2. **Blacklist Gate** — Check against user's do-not-apply list
2. **Dealbreaker Gate** — Hard rules from profile (visa, location, role)
3. **Agency Gate** — Detect if JD suggests intermediary/recruiter
4. **Evidence Freshness** — Check GitHub evidence freshness (optional)

### 5. TSV Tracker (Machine-Readable)
**Format:** `data/tracker.tsv` (tab-separated)
- Machine-readable, easy to script, version-controllable
- Fields: timestamp, company, role, url, score, verdict, status, date_added, etc.
- Merge script for deduplication: `merge-tracker.mjs`

### 6. Auto-PDF with Score Threshold
- Only generate tailored PDF if score ≥ threshold (default 3.0, configurable 4.0)
- Saves 30-60s/render per offer
- Lower scores remain report-only; PDF generatable on demand

### 6. Evidence Freshness Check
- Compares GitHub evidence vs merged PRs
- Warns if stale (>30 days or <5 new merged PRs)
- Adds warning line to report, never changes score

### 7. Tracker TSV + Merge Script
- TSV format for easy scripting and version control
- `merge-tracker.mjs` for deduplication
- Fields: timestamp, company, role, url, score, verdict, status, date_added

### 8. Batch Processing
- Headless worker for processing batches of URLs
- Two-pass: triage → full evaluation
- Discard log for auditable skips

---

## Implementation Priority

### Phase 1: Core Configuration & Profile (Week 1)
- [ ] Create `config/profile.example.yml` based on career-ops template
- [ ] Create `config/profile.yml` (gitignored) from template
- [ ] Update `search_jobs.py` to use profile for dealbreaker checks

### Phase 2: Evaluation Framework (Week 2)
- [ ] Create `evaluate_job.py` with A-H blocks
- [ ] Implement requirement→evidence matching (Block B)
- [ ] Add verdict scoring (1-5) with verdict logic

### Phase 3: Two-Pass Triage (Week 3)
- [ ] Lightweight triage pass (brief evaluation)
- [ ] Full evaluation only for passing candidates
- [ ] Score threshold configuration

### Phase 4: Provider Modules (Ongoing)
- [ ] LinkedIn provider (already have via JobSpy)
- [ ] Indeed provider (already have via JobSpy)
- [ ] Add Greenhouse, Lever, Workday, Ashby providers

### Phase 4: TSV Tracker & Reports (Week 4)
- [ ] Convert Excel tracker to TSV
- [ ] Generate markdown reports per job
- [ ] Merge script for deduplication

### Phase 5: Auto-PDF & Batch (Week 5)
- [ ] Auto-PDF generation with score threshold
- [ ] Batch processing script
- [ ] Evidence freshness check (optional)

---

## Files to Create/Update

### New Files
```
config/profile.example.yml      # Profile template
config/profile.yml              # User profile (gitignored)
evaluate_job.py                 # A-H evaluation engine
modes/
  triage.md                     # Lightweight triage prompt
  evaluate.md                   # Full evaluation prompt
  report.md                     # Report generation
providers/
  __init__.py
  linkedin.py
  indeed.py
  greenhouse.py
  lever.py
  workday.py
  ashby.py
data/
  tracker.tsv                   # Machine-readable tracker (gitignored)
  blacklist.md                  # Do-not-apply list
reports/                        # Per-job evaluation reports (gitignored)
scripts/
  merge_tracker.py              # Deduplication script
  batch_run.py                  # Batch processing
```

### Updated Files
- `search_jobs.py` — Integrate profile dealbreakers, triage gate
- `tailor_resume.py` — Use evaluation output for customization
- `SKILL.md` — Document new architecture

---

## Configuration Example

```yaml
# config/profile.yml (gitignored)
candidate:
  name: "Umer M. Siddiqui"
  email: "umer.siddiqui@gmail.com"
  phone: "862-290-1214"
  location: "Elmwood Park, NJ"
  linkedin: "https://linkedin.com/in/umersiddiqui"
  github: "https://github.com/umersiddiqui"

target_roles:
  primary: "Senior Android Engineer"
  archetypes:
    - name: "Senior Android Engineer"
      fit: "primary"
    - name: "Mobile Platform Engineer"
      fit: "secondary"
    - name: "Staff Android Engineer"
      fit: "adjacent"

compensation:
  target_range: "$180k-$230k"
  minimum: "$160k"
  location_flexibility: "NYC Metro, NJ, Remote"

authorization:
  country: "US"
  city: "Elmwood Park"
  visa_status: "citizen"
  authorized_in: ["US"]
  needs_sponsorship: false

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

---

## Next Steps

1. **Immediate:** Create `config/profile.example.yml` and `config/profile.yml`
2. **This week:** Build evaluation engine with A-H blocks
3. **Next week:** Add two-pass triage to search pipeline
4. **Ongoing:** Add provider modules for major ATS boards