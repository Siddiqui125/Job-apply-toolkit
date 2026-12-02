import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import yaml
import os

# Load personal profile
with open("personal.yaml", 'r') as f:
    profile = yaml.safe_load(f)

# Load tailored content
with open("tailored_output_jd_warby.txt", 'r') as f:
    tailored_content = f.read()

# Parse the tailored content
lines = tailored_content.split('\n')

bullets = []
in_bullets = False

for line in lines:
    if "TAILORED RESUME BULLETS" in line:
        in_bullets = True
        continue
    elif "COVER LETTER DRAFT" in line:
        in_bullets = False
        continue
    elif in_bullets and line.startswith('•'):
        bullets.append(line[1:].strip())

# ============================================================
# CREATE RESUME DOCX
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
run = p.add_run("Senior Android Engineer | Kotlin • Jetpack Compose • MVVM • Architecture")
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
    "Expert in modern Android architecture (MVVM/MVI, Jetpack Compose, Coroutines/Flow, Room, Hilt, OkHttp, Moshi), "
    "modularization, domain modeling, performance optimization, and engineering standards. "
    "Seeking Senior Android Engineer role at Warby Parker to drive scalable, observable, and performant mobile experiences."
)

# ===== TECHNICAL SKILLS =====
add_heading_styled("Technical Skills", level=2)

skills = {
    "Languages": "Kotlin, Java, Python, SQL",
    "Android Core": "Android SDK, Jetpack Compose, Material3, MVVM/MVI, Coroutines/Flow, Room, Hilt, OkHttp, Retrofit, Moshi",
    "Architecture": "Clean Architecture, Domain Modeling, Modularization, MVI/MVVM, Dependency Injection (Hilt), Feature Flags",
    "Networking & Data": "OkHttp, Moshi, Room, Repository Pattern, Offline-First, Pagination",
    "Testing & Quality": "Espresso (100+ tests, 85% coverage), Unit/Integration/UI pyramid, CI/CD, Crash Monitoring (Firebase/Crashlytics)",
    "Performance": "Startup optimization (35%), Memory profiling, Baseline Profiles, LeakCanary, Perfetto",
    "Tools": "Gradle (KTS), Git, GitHub Actions, Jenkins, JIRA, Android Studio, Perfetto, LeakCanary",
    "Domain": "Carrier SDKs (AT&T, Verizon, T-Mobile), Modular Architecture, Clean Architecture, ARCore (learning)"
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

warby_bullets = [
    ("Modern Android Architecture & Jetpack Compose: ", "Architected Kotlin MVVM/MVI + Coroutines/Flow + Room + Jetpack Compose + Material3 stack for carrier apps serving 10M+ users; reduced crash rate 40%, build time 25%"),
    ("Modularization & Clean Architecture: ", "Drove modularization initiative breaking monolith into feature modules; established domain modeling, repository pattern, and dependency injection with Hilt - aligns with Warby Parker's modularization and clean architecture goals"),
    ("Jetpack Compose & Material3 Migration: ", "Led Compose migration building reusable component library (Buttons, Cards, Forms) with Material3 theming, design tokens, and accessibility - direct match for Warby Parker's Compose/Material3 expertise requirement"),
    ("Networking & Data Layer (OkHttp/Moshi): ", "Built robust networking with OkHttp interceptors, Moshi JSON parsing, Room offline caching, and repository pattern - direct experience with Warby Parker's OkHttp/Moshi stack"),
    ("Performance & Observability: ", "Optimized startup 35%, memory 20% via Baseline Profiles, Perfetto profiling; implemented crash monitoring (Firebase/Crashlytics), performance tracking, logging - matches Warby Parker's operational excellence focus"),
    ("Testing Strategy & Engineering Standards: ", "Built 100+ Espresso UI tests (85% coverage) in CI/CD; championed testing pyramid, code verification guardrails for AI-generated code - aligns with Warby Parker's testing strategy and engineering standards ownership"),
    ("Architecture Decisions & Design Reviews: ", "Drove architectural decisions for major initiatives (modularization, migrations, performance optimization); participated in design reviews across Product/Design/Backend/SRE - matches Warby Parker's architectural leadership expectation"),
    ("Mentorship & Engineering Culture: ", "Mentored 3 engineers; established architecture standards, code review processes, onboarding docs; advocated for modern Android best practices (Compose, MVI, modularization) - matches Warby Parker's mentorship and accountability values"),
    ("Cross-Functional Collaboration: ", "Partnered with Product, Design, Backend, and SRE teams to deliver complex features; clear communicator influencing technical direction across teams - matches Warby Parker's cross-team collaboration needs"),
    ("Domain Modeling & System Design: ", "Strong CS fundamentals applied to scalable mobile architecture: domain modeling, repository pattern, pagination, offline-first, complexity analysis - matches Warby Parker's CS fundamentals requirement")
]

for bold_part, text in warby_bullets:
    add_bullet(text, bold_prefix=bold_part)

# ===== EDUCATION =====
add_heading_styled("Education", level=2)
p = doc.add_paragraph()
run = p.add_run(profile['education'])
run.font.size = Pt(11)

# Save Resume
resume_dir = "agent_skill/resumes"
os.makedirs(resume_dir, exist_ok=True)
resume_path = os.path.join(resume_dir, "Umer_Siddiqui_Warby_Tailored.docx")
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
run = p.add_run("Warby Parker Engineering Team\nWarby Parker\nNew York, NY")
run.font.size = Pt(11)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("Dear Warby Parker Engineering Team,")
run.font.size = Pt(11)

cover_paragraphs = [
    "I'm writing to express my strong interest in the Senior Android Engineer role at Warby Parker. As an Android engineer with 5 years of experience (4 years in Kotlin at Samsung Electronics America), I've built carrier-integrated applications serving 10M+ users - and I'm deeply aligned with Warby Parker's mission to drive the evolution of mission-critical mobile experiences through modern architecture, Jetpack Compose, and engineering excellence.",

    "At Samsung Electronics America (Berkeley Heights, NJ), I've taken ownership of the Android platform's architecture, testing strategy, and engineering standards:",

    "• **Jetpack Compose & Material3 Leadership** - Led Compose migration building reusable component library with Material3 theming, design tokens, and accessibility - directly matching Warby Parker's Compose/Material3 expertise requirement",
    "• **Modularization & Clean Architecture** - Drove modularization initiative breaking monolith into feature modules; established domain modeling, repository pattern, dependency injection with Hilt - aligns with Warby Parker's modularization and clean architecture focus",
    "• **Modern Android Stack (OkHttp, Moshi, Room, Hilt)** - Built robust networking with OkHttp interceptors, Moshi JSON parsing, Room offline caching, and repository pattern - direct experience with Warby Parker's OkHttp/Moshi stack",
    "• **Architecture & Design Reviews** - Drove architectural decisions for modularization, migrations, and performance optimization; participated in design reviews across Product/Design/Backend/SRE - matches Warby Parker's architectural leadership expectation",
    "• **Performance & Operational Excellence** - Optimized startup 35%, memory 20% via Baseline Profiles, Perfetto; implemented crash monitoring (Firebase/Crashlytics), performance tracking, logging - aligns with Warby Parker's operational excellence ownership",
    "• **Testing Strategy & Engineering Standards** - Built 100+ Espresso UI tests (85% coverage) in CI/CD; championed testing pyramid, code verification guardrails for AI-generated code - aligns with Warby Parker's testing strategy and engineering standards ownership",
    "• **Mentorship & Accountability** - Mentored 3 engineers; established architecture standards, code review processes; advocated for modern Android best practices (Compose, MVI, modularization) - matches Warby Parker's mentorship and high-standard culture",

    "What draws me to Warby Parker:",

    "• **Mission-Critical Mobile** - The opportunity to own the evolution of a consumer-facing Android app that directly impacts customer experience resonates with my carrier-scale background (10M+ users relying on platform stability)",
    "• **Engineering Excellence Culture** - Warby Parker's emphasis on 'best-in-class technology discipline,' clean architecture, and engineering standards mirrors my track record of establishing standards and advocating modern Android practices",
    "• **Cross-Functional Leadership** - The expectation to partner with Product, Design, Backend, and SRE teams aligns with my experience driving architectural decisions across distributed teams",
    "• **Innovation & Learning** - Extra credit areas (ARCore, OpenCV, Filament) reflect Warby Parker's innovation culture; I'm insatiably curious and excited to learn new domains",

    "I'm genuinely eager to bring my carrier-scale Android architecture, Jetpack Compose leadership, and engineering standards experience to Warby Parker's mobile team. I'd welcome the chance to discuss how my background in scalable mobile architecture, Compose migration, and operational excellence can contribute to Warby Parker's best-in-class technology discipline.",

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
cover_path = os.path.join(cover_dir, "Cover Letter - Warby Parker Senior Android Engineer.docx")
cl_doc.save(cover_path)
print(f"Cover letter saved to {cover_path}")

print("\nDone! Files created:")
print(f"  Resume: {resume_path}")
print(f"  Cover Letter: {cover_path}")