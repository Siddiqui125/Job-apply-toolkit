import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, Alignment, PatternFill
from datetime import datetime

# New job URLs from today's search
new_job_urls = [
    'https://www.linkedin.com/jobs/view/4495981258',  # Fonzi AI Mobile Engineer
    'https://www.linkedin.com/jobs/view/4453756740',  # Affirm Staff Software Engineer, Mobile
    'https://www.linkedin.com/jobs/view/4491517358',  # Salesforce Senior Staff Android
    'https://www.linkedin.com/jobs/view/4490951775',  # Slack Senior Staff Android
    'https://www.linkedin.com/jobs/view/4303072764',  # JPMorganChase Lead Java/Kotlin
    'https://www.glassdoor.com/job-listing/j?jl=1010338355216',  # TECHNOLOGY & INNOVATION Desktop Support
    'https://www.indeed.com/viewjob?jk=81953227ac267770',  # TECHNOLOGY & INNOVATION Desktop Support
    'https://www.linkedin.com/jobs/view/4488114751',  # SpaceX Sr. Mobile iOS Engineer
    'https://www.linkedin.com/jobs/view/4485857965',  # Betterment Mobile Engineer
    'https://www.glassdoor.com/job-listing/j?jl=1010335932501',  # DeepMind Member of Technical Staff
    'https://www.glassdoor.com/job-listing/j?jl=1010335847755',  # Wyckoff Heights Medical Center EHR Interface Analyst
    'https://www.glassdoor.com/job-listing/j?jl=1010335877009',  # White Plains Hospital MLW-Mobile Phlebotomist
    'https://www.glassdoor.com/job-listing/j?jl=1010335801794',  # Two Trees IT Support Specialist
    'https://www.glassdoor.com/job-listing/j?jl=1010336754051',  # Helprise Senior Continuous Improvement
    'https://www.glassdoor.com/job-listing/j?jl=1010336119421',  # Pfizer Director AIA
    'https://www.linkedin.com/jobs/view/4489924902',  # Orbis Group Senior/Staff/Principal Mobile
    'https://www.linkedin.com/jobs/view/4487297657',  # JPMorganChase iOS Software Engineer III
    'https://www.indeed.com/viewjob?jk=6166b62cd0bff0e6',  # Pfizer Director AIA
    'https://www.indeed.com/viewjob?jk=52ed0a5a5414a343',  # Helprise Senior Continuous Improvement
    'https://www.indeed.com/viewjob?jk=2428ea66cf23af8f',  # EAPPS TECH Healthcare Integration Engineer
]

print(f'Number of new job URLs from today: {len(new_job_urls)}')

# Load master tracker
df = pd.read_excel('application_tracker_MASTER.xlsx', sheet_name='Master Tracker')
df['Date Added'] = '2026-11-30'  # Default for existing

# Mark the new jobs
for url in new_job_urls:
    mask = df['Job URL'].astype(str) == url
    if mask.any():
        df.loc[mask, 'Date Added'] = '2026-12-01'
        print(f'Marked: {url}')
    else:
        print(f'NOT FOUND: {url}')

print(f'Total with 2026-12-01: {(df["Date Added"] == "2026-12-01").sum()}')
print(f'Total with 2026-11-30: {(df["Date Added"] == "2026-11-30").sum()}')

# Save updated master with openpyxl to preserve formatting
wb = load_workbook('application_tracker_MASTER.xlsx')
ws_master = wb['Master Tracker']

# Find Date Added column (should be K=11)
date_added_col = 11

# Update Date Added values
for row in range(2, ws_master.max_row + 1):
    url = ws_master.cell(row=row, column=5).value  # Job URL is column E
    if url and str(url) in new_job_urls:
        ws_master.cell(row=row, column=11, value='2026-12-01')
    else:
        ws_master.cell(row=row, column=11, value='2026-11-30')

# Ensure header
ws_master.cell(row=1, column=11, value='Date Added')
ws_master.cell(row=1, column=11).font = Font(bold=True, color='FFFFFF')
ws_master.cell(row=1, column=11).fill = PatternFill(start_color='1A1A2E', end_color='1A1A2E', fill_type='solid')
ws_master.cell(row=1, column=11).alignment = Alignment(horizontal='center')

# Set column width for Date Added (column K)
ws_master.column_dimensions['K'].width = 12

# Save master
wb.save('application_tracker_MASTER.xlsx')
print('Master tracker updated with Date Added column')

# Now create proper 2026-12-01 sheet with ONLY the new jobs
wb = load_workbook('application_tracker_MASTER.xlsx')

# Remove old 2026-12-01 sheet if exists
if '2026-12-01' in wb.sheetnames:
    wb.remove(wb['2026-12-01'])

ws_today = wb.create_sheet(title='2026-12-01')

# Headers
tracker_cols = ['Date Applied', 'Company', 'Role', 'Location', 'Job URL',
    'Platform', 'Status', 'Contact/Recruiter', 'Notes', 'Follow-up Date', 'Preference_Score', 'Date Added']

# Write headers with formatting
for col_idx, header in enumerate(tracker_cols, 1):
    cell = ws_master.cell(row=1, column=col_idx) if col_idx <= 11 else None
    cell = ws_today.cell(row=1, column=col_idx, value=header)
    cell.font = Font(bold=True, color='FFFFFF')
    cell.fill = PatternFill(start_color='1A1A2E', end_color='1A1A2E', fill_type='solid')
    cell.alignment = Alignment(horizontal='center')

# Write only new jobs (Date Added == 2026-12-01)
df_all = pd.read_excel('application_tracker_MASTER.xlsx', sheet_name='Master Tracker')
new_jobs = df_all[df_all['Date Added'] == '2026-12-01']

print(f'New jobs for today sheet: {len(new_jobs)}')

# Use enumerate for proper row numbering
for row_idx, (_, row_data) in enumerate(new_jobs.iterrows()):
    for col_idx, col_name in enumerate([
        'Date Applied', 'Company', 'Role', 'Location', 'Job URL',
        'Platform', 'Status', 'Contact/Recruiter', 'Notes', 'Follow-up Date',
        'Preference_Score', 'Date Added'
    ], 1):
        val = row_data.get(col_name, '')
        if col_name == 'Preference_Score':
            val = int(val) if pd.notna(val) and str(val).strip() != '' else 0
        ws_today.cell(row=row_idx + 2, column=col_idx, value=val)

# Add data validation for Status column
status_formula = '"Not Applied,Tailored,Applied,Interviewing,Offer,Rejected,Withdrawn"'
dv = DataValidation(type='list', formula1='"Not Applied,Tailored,Applied,Interviewing,Offer,Rejected,Withdrawn"', allow_blank=True)
ws_today.add_data_validation(dv)
for row in range(2, len(new_jobs) + 2):
    dv.add(ws_today.cell(row=row, column=7))

# Column widths
widths = {'A': 12, 'B': 20, 'C': 35, 'D': 20, 'E': 50, 'F': 15, 'G': 15, 'H': 25, 'I': 30, 'J': 15, 'K': 12, 'L': 12}
for col_letter, width in widths.items():
    ws_today.column_dimensions[col_letter].width = width

ws_today.freeze_panes = 'A2'

# Save
wb.save('application_tracker_MASTER.xlsx')
print('Done! Fixed 2026-12-01 sheet with only new jobs.')