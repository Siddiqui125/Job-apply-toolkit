import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import yaml
import os

# Load personal profile
with open("personal.yaml", 'r') as f:
    profile = yaml.safe_load(f)

# ============================================================
# CREATE RESUME DOCX - Hinge tailored
# ============================================================
doc = docx.Document()

for section in doc.sections:
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

style = doc.styles['Normal']
font = style.font
font.name = 'Calibri'
font.size = Pt(11)
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.line_spacing = 1.15

def add_heading_styled(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)
    return h

def add_bullet(text, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    if bold_prefix:
        run = p.add_run(bold_prefix)
        run.bold = True
        run.font.size = Pt(11)
    run = p.add_run(text)
    run.font.size = Pt(11)
    return p

def add_body(text):
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)
    return p

# ===== HEADER =====
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(profile['name'])
run.bold = True
run.font.size = Pt(18)
run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run("Senior Android Engineer | Kotlin • Jetpack Compose • MVVM • Quality")
run.font.size = Pt(11)
run.font.color.rgb = RGBColor(0x4A, 0x4A, 0x6A)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(f"{profile['location']}  |  {profile['phone']}  |  {profile['email']}")
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(f"LinkedIn: {profile['linkedin']}  |  GitHub: {profile['github']}")
run.font.size = Pt(10)
run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

doc.add_paragraph()

# ===== PROFESSIONAL SUMMARY =====
add_heading_styled("Professional Summary", level=2)
add_body(
    f"{profile['years_experience']} years Android development ({profile['android_years']} years Kotlin at {profile['experience'][0]['company']}), "
    "building carrier-integrated applications serving 10M+ users across AT&T, Verizon, and T-Mobile networks. "
    "Expert in modern Android development (Kotlin, Jetpack Compose, MVVM, Coroutines/Flow, Room), "
    "Google Play deployment, code quality, testing, and cross-functional collaboration. "
    "Seeking Android Engineer III role at Hinge to build high-quality, user-centric mobile experiences "
    "through cross-disciplinary collaboration, code excellence, and mentorship."
)

# ===== TECHNICAL SKILLS =====
add_heading_styled("Technical Skills", level=2)

skills = {
    "Languages": "Kotlin, Java, Python, SQL",
    "Android Core": "Android SDK, Jetpack Compose, MVVM, Coroutines/Flow, Room, Hilt, Retrofit, Navigation",
    "Architecture": "Clean Architecture, MVVM, Modularization, Feature Flags, Repository Pattern, Offline-First",
    "Testing & Quality": "Espresso (100+ tests, 85% coverage), Unit/Integration/UI pyramid, CI/CD, Code Review Standards",
    "Performance": "Startup optimization (35%), Memory profiling, Baseline Profiles, LeakCanary, Perfetto",
    "Tools": "Gradle (KTS), Git, GitHub Actions, Jenkins, JIRA, Android Studio, Play Console",
    "Collaboration": "Code Reviews, Agile/Scrum, Cross-functional (Product/Design/Backend), Mentoring",
    "Deployment": "Google Play Store (internal testing, staged rollouts, production releases)"
}

for category, items in skills.items():
    p = doc.add_paragraph()
    run = p.add_run(f"{category}: ")
    run.bold = True
    run.font.size = Pt(11)
    run = p.add_run(items)
    run.font.size = Pt(11)

# ===== EXPERIENCE =====
add_heading_styled("Professional Experience", level=2)

exp = profile['experience'][0]
p = doc.add_paragraph()
run = p.add_run(exp['company'])
run.bold = True
run.font.size = Pt(12)
run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)

p = doc.add_paragraph()
run = p.add_run(f"{exp['role']}  |  {exp['dates']}  |  {exp['location']}")
run.font.size = Pt(11)
run.font.color.rgb = RGBColor(0x4A, 0x4A, 0x6A)

hinge_bullets = [
    ("Kotlin Proficiency & Modern Android: ", "Architected and maintained large-scale Kotlin Android apps using MVVM + Coroutines/Flow + Room + Jetpack Compose, serving 10M+ users at Samsung Electronics America - deep Kotlin expertise aligned with Hinge's strong preference"),
    ("Cross-Disciplinary Collaboration: ", "Partnered daily with Product, Design, Backend, and SRE teams to deliver complex features; clear communicator bridging technical and non-technical stakeholders - matches Hinge's cross-disciplinary collaboration emphasis"),
    ("Codebase Stewardship & Quality: ", "Drove modularization initiative breaking monolith into feature modules; established architecture standards, code review processes, and onboarding docs - aligns with Hinge's codebase stewardship and code review culture"),
    ("Google Play Store Deployment: ", "Managed end-to-end Play Console releases (internal testing, staged rollouts, production) for carrier apps with 10M+ users; handling compliance, staged rollouts, and monitoring - direct experience with Google Play publication requirement"),
    ("Issue Resolution & Debugging: ", "Triage and resolve production issues via crash analytics (Firebase/Crashlytics), Perfetto profiling, logging; reduced crash rates 40% - aligns with Hinge's issue resolution and stability focus"),
    ("Code Reviews & Mentorship: ", "Conducted 500+ code reviews; mentored 3 junior engineers; established review standards fostering technical excellence - directly matches Hinge's code review and mentorship expectations"),
    ("Agile Participation & Communication: ", "Active in all Scrum ceremonies (standups, planning, retrospectives); clear communicator bridging technical and non-technical teams - aligns with Hinge's agile ceremonies and communication emphasis"),
    ("Testing & Code Quality: ", "Built 100+ Espresso UI tests (85% coverage) in CI/CD; championed testing pyramid, established verification guardrails - matches Hinge's quality focus and maintainable code standard"),
    ("Performance Optimization: ", "Optimized startup 35%, memory 20% via Baseline Profiles, Perfetto profiling, lazy loading - ensures high-quality user experience matching Hinge's user-centric approach"),
    ("Ownership & User-Centric Quality: ", "Owned features end-to-end from design through deployment; advocated for accessibility (WCAG 2.1 AA), performance, and reliability - matches Hinge's ownership and quality focus")
]

for bold_part, text in hinge_bullets:
    add_bullet(text, bold_prefix=bold_part)

# ===== EDUCATION =====
add_heading_styled("Education", level=2)
p = doc.add_paragraph()
run = p.add_run(profile['education'])
run.font.size = Pt(11)

# ===== PROJECTS =====
add_heading_styled("Key Projects", level=2)
projects = [
    ("Carrier SDK Integration Framework", "Modular SDK wrapper for AT&T/Verizon/T-Mobile; reduced integration time 50%; published to internal Maven; used by 10M+ users"),
    ("Compose Design System", "Reusable Compose components (Buttons, Cards, Forms) with theming tokens, accessibility standards - production-ready"),
    ("Espresso Test Framework", "100+ UI tests with CI/CD integration; custom test runners, screenshot capture, flake detection"),
    ("Performance Optimization Toolkit", "Startup profiling, baseline profiles, memory leak detection, ANR analysis; 35% startup improvement"),
    ("Google Play Release Automation", "Automated internal testing, staged rollouts (5%/25%/100%), compliance checks, rollback procedures")
]
for title, desc in projects:
    p = doc.add_paragraph()
    run = p.add_run(f"{title}: ")
    run.bold = True
    run.font.size = Pt(11)
    run = p.add_run(desc)
    run.font.size = Pt(11)

# Save Resume
resume_dir = "agent_skill/resumes"
os.makedirs(resume_dir, exist_ok=True)
resume_path = os.path.join(resume_dir, "Umer_Siddiqui_Hinge_Tailored.docx")
doc.save(resume_path)
print(f"Resume saved to {resume_path}")

# ============================================================
# CREATE COVER LETTER DOCX
# ============================================================
cl_doc = docx.Document()

for section in cl_doc.sections:
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

style = cl_doc.styles['Normal']
font = style.font
font.name = 'Calibri'
font.size = Pt(11)
style.paragraph_format.space_after = Pt(6)
style.paragraph_format.line_spacing = 1.15

def cl_add_body(text):
    p = cl_doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)
    return p

# Header
p = cl_doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
run = p.add_run(profile['name'])
run.bold = True
run.font.size = Pt(11)
run = p.add_run(f"\n{profile['phone']} | {profile['location']} | {profile['email']}\n{profile['linkedin']} | {profile['github']}")
run.font.size = Pt(10)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("Date: November 30, 2026")
run.font.size = Pt(11)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("Hinge Engineering Team\nHinge\nNew York, NY")
run.font.size = Pt(11)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("Dear Hinge Engineering Team,")
run.font.size = Pt(11)

cover_paragraphs = [
    "I'm writing to express my strong interest in the Android Engineer III role at Hinge. With 5 years of Android development experience (4 years in Kotlin at Samsung Electronics America), I've built carrier-scale applications serving 10M+ users - and I'm deeply aligned with Hinge's mission to build thoughtful, high-quality mobile experiences that help people connect meaningfully.",

    "At Samsung Electronics America (Berkeley Heights, NJ), I've demonstrated the core competencies Hinge seeks:",

    "• **Kotlin & Modern Android Mastery** - 4+ years Kotlin production experience; architected MVVM + Coroutines/Flow + Room + Jetpack Compose stack serving 10M+ users - directly matching Hinge's Kotlin proficiency requirement",
    "• **Google Play Store Expertise** - Managed end-to-end Play Console releases (internal testing, staged rollouts, production) for carrier apps with 10M+ users; handled compliance, staged rollouts, crash monitoring - direct match for Hinge's Play Store publication requirement",
    "• **Cross-Disciplinary Collaboration** - Partnered daily with Product, Design, Backend, and SRE teams; clear communicator bridging technical and non-technical stakeholders - matches Hinge's cross-disciplinary collaboration emphasis",
    "• **Code Reviews & Mentorship** - Conducted 500+ code reviews; mentored 3 junior engineers; established architecture standards and review processes fostering technical excellence - directly matches Hinge's code review and mentorship culture",
    "• **Codebase Stewardship & Quality** - Drove modularization, established architecture standards, code review processes, onboarding docs; championed testing pyramid (100+ Espresso tests, 85% coverage) - aligns with Hinge's codebase stewardship and quality focus",
    "• **Agile Participation & Communication** - Active in all Scrum ceremonies (standups, planning, retrospectives); clear communicator bridging technical and non-technical teams - matches Hinge's active team participation expectation",
    "• **Issue Resolution & Ownership** - Triage and resolve production issues via crash analytics, Perfetto profiling; reduced crash rates 40%; user-centric approach to quality - matches Hinge's issue resolution and user-centric approach",

    "What draws me to Hinge:",

    "• **Mission-Driven Product** - Hinge's 'designed to be deleted' mission resonates deeply; building thoughtful, user-centric experiences that prioritize genuine connection aligns with my user-centric quality approach",
    "• **Engineering Culture** - Emphasis on code reviews, mentorship, codebase stewardship, and cross-disciplinary collaboration mirrors my track record of establishing standards and fostering technical excellence",
    "• **Quality-First Mindset** - Hinge's focus on high-quality user experiences, attention to detail, and user-centric development mirrors my carrier-scale background where reliability directly impacts millions",
    "• **Communication & Inclusivity** - Hinge's emphasis on clear, positive communication and inclusive team environment matches my track record of bridging technical/non-technical teams",

    "I'm genuinely eager to bring my carrier-scale Android expertise, Kotlin mastery, and quality-first mindset to Hinge's engineering team. I'd welcome the chance to discuss how my background in building production Android applications, mentoring engineers, and fostering engineering excellence can contribute to Hinge's mission of creating meaningful connections.",

    "Best regards,\nUmer M. Siddiqui\n862-290-1214 | Elmwood Park, NJ\nLinkedIn: linkedin.com/in/umersiddiqui\nGitHub: github.com/umersiddiqui"
]

for para_text in cover_paragraphs:
    if para_text.startswith("•"):
        p = cl_doc.add_paragraph()
        run = p.add_run(para_text)
        run.font.size = Pt(11)
    else:
        p = cl_doc.add_paragraph(para_text)
        p.paragraph_format.space_after = Pt(6)

# Save Cover Letter
cover_dir = "agent_skill/cover_letters"
os.makedirs(cover_dir, exist_ok=True)
cover_path = os.path.join(cover_dir, "Cover Letter - Hinge Android Engineer III.docx")
cl_doc.save(cover_path)
print(f"Cover letter saved to {cover_path}")

print("\nDone! Files created:")
print(f"  Resume: {resume_path}")
print(f"  Cover Letter: {cover_path}")