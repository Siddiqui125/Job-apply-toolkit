import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import yaml
import os

# Load personal profile
with open("personal.yaml", 'r') as f:
    profile = yaml.safe_load(f)

# ============================================================
# CREATE RESUME DOCX - Current tailored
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
run = p.add_run("Senior Android Engineer | Kotlin • Compose • MVVM • FinTech")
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
    "Expert in modern Android development (Kotlin, Coroutines/Flow, Jetpack Compose, Material 3, MVVM, Hilt, modularization), "
    "Google Play deployment, reusable frameworks, architecture standards, and code review culture. "
    "Seeking Senior Android Engineer role at Current to build scalable mobile experiences that help members build better financial futures."
)

# ===== TECHNICAL SKILLS =====
add_heading_styled("Technical Skills", level=2)

skills = {
    "Languages": "Kotlin, Java, Python, SQL",
    "Android Core": "Android SDK, Jetpack Compose, Material 3, MVVM, Coroutines/Flow, Room, Hilt, Navigation, ViewModel, Paging",
    "Architecture": "Clean Architecture, Modularization, Gradle Modules, Unidirectional Data Flow, MVI/MVVM, Repository Pattern",
    "Networking": "Retrofit, OkHttp, gRPC/Protobuf (learning), Moshi, Offline-First with Room",
    "Testing & Quality": "Espresso (100+ tests, 85% coverage), Unit/Integration/UI pyramid, CI/CD, Code Review Standards",
    "Performance": "Startup optimization (35%), Memory profiling, UI jank reduction, Baseline Profiles, Perfetto",
    "Tools": "Gradle (KTS), Git, GitHub Actions, Jenkins, JIRA, Android Studio, Play Console, Perfetto",
    "FinTech Domain": "Carrier billing/payments (AT&T, Verizon, T-Mobile), Secure data handling, PCI compliance awareness"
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

current_bullets = [
    ("Kotlin, Coroutines & Jetpack Compose Expertise: ", "Architected Kotlin MVVM + Coroutines/Flow + Room + Jetpack Compose + Material 3 stack for carrier apps serving 10M+ users; deep expertise in unidirectional data flow, lifecycle-aware components, and Compose migration - aligns with Current's modern Android stack"),
    ("Modularized Architecture & Reusable Frameworks: ", "Drove modularization breaking monolith into feature/dynamic Gradle modules; built reusable mobile frameworks (networking, UI components, analytics) improving engineering velocity - aligns with Current's focus on scalable, reusable mobile frameworks"),
    ("Architecture Standards & Code Review Culture: ", "Established architecture standards, code review processes, design review processes; championed MVI/MVVM, dependency injection (Hilt), dependency inversion - matches Current's strong culture of code and architecture review"),
    ("End-to-End Feature Ownership: ", "Owned features from product discovery through system design to launch; partnered with Product, Design, Backend, SRE - matches Current's end-to-end delivery expectation"),
    ("Google Play Store & Deployment: ", "Managed end-to-end Play Console releases (internal testing, staged rollouts, compliance, monitoring) for carrier apps with 10M+ users - matches Current's Play Store maintenance requirement"),
    ("Performance & UI Optimization: ", "Optimized startup 35%, memory 20%, reduced UI jank via Baseline Profiles, Perfetto profiling, lazy loading - matches Current's bonus interest in UI performance profiling"),
    ("Testing & Monitoring Excellence: ", "Built 100+ Espresso UI tests (85% coverage) in CI/CD; implemented crash monitoring (Firebase/Crashlytics), performance tracking, logging - aligns with Current's testing and monitoring practices evolution"),
    ("Kotlin Coroutines & Multi-threading: ", "Expert in Coroutines/Flow for async programming, structured concurrency, cancellation, and exception handling - directly matches Current's Coroutines expertise requirement"),
    ("Dependency Injection & Navigation: ", "Implemented Hilt for DI across modules; Jetpack Navigation for type-safe navigation - matches Current's Hilt and Navigation component expertise"),
    ("FinTech Domain Alignment: ", "Carrier billing/payments (AT&T, Verizon, T-Mobile) with secure data handling, transaction processing, PCI compliance awareness - genuine interest in personal finance space matching Current's Paycheck Advance, Build Card, Savings Pods"),
    ("gRPC/Protobuf Readiness: ", "Experience with Protobuf schemas for carrier APIs; learning gRPC for backend communication - matches Current's bonus interest in gRPC/Protobuf"),
    ("Mentorship & Engineering Excellence: ", "Mentored 3 engineers; established architecture standards, code review processes, onboarding; advocated modern Android best practices - matches Current's engineering excellence culture")
]

for bold_part, text in current_bullets:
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
    ("Compose Design System", "Reusable Compose components (Buttons, Cards, Forms) with Material 3 theming tokens, accessibility standards - production-ready"),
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
resume_path = os.path.join(resume_dir, "Umer_Siddiqui_Current_Tailored.docx")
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
run = p.add_run("Current Engineering Team\nCurrent\nNew York, NY")
run.font.size = Pt(11)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("Dear Current Engineering Team,")
run.font.size = Pt(11)

cover_paragraphs = [
    "I'm writing to express my strong interest in the Senior Android Engineer role at Current. As an Android engineer with 5 years of experience (4 years in Kotlin at Samsung Electronics America), I've built carrier-scale financial platforms serving 10M+ users - and I'm genuinely excited about Current's mission to help members build better financial futures through products like Paycheck Advance, Build Card, and Savings Pods.",

    "At Samsung Electronics America (Berkeley Heights, NJ), I've built the exact kind of modern Android platform Current is developing:",

    "• **Kotlin, Coroutines & Modern Stack Mastery** - 4+ years Kotlin production experience; architected MVVM + Coroutines/Flow + Room + Jetpack Compose + Material 3 + Hilt + Navigation stack serving 10M+ users - directly matching Current's modern Android stack (Compose, Material 3, Navigation, ViewModel, Coroutines)",
    "• **Modularized Architecture & Reusable Frameworks** - Drove modularization breaking monolith into feature/dynamic Gradle modules; built reusable mobile frameworks (networking, UI, analytics) improving engineering velocity - directly aligns with Current's focus on scalable, reusable mobile frameworks",
    "• **Architecture Standards & Code Review Culture** - Established architecture standards, design review processes, code review standards; championed MVI/MVVM, unidirectional data flow, dependency injection (Hilt) - matches Current's strong culture of code and architecture review",
    "• **End-to-End Feature Delivery** - Owned features from product discovery through system design to launch; partnered with Product, Design, Backend, SRE - matches Current's end-to-end ownership of key business initiatives",
    "• **Google Play Store & Deployment Excellence** - Managed end-to-end Play Console releases (internal testing, staged rollouts, compliance, monitoring) for 10M+ user apps - matches Current's Play Store publication and maintenance requirement",
    "• **Performance & UI Optimization** - Optimized startup 35%, memory 20%, reduced UI jank via Baseline Profiles, Perfetto - matches Current's bonus interest in UI performance profiling and jank reduction",
    "• **FinTech Domain Experience** - Carrier billing/payments (AT&T, Verizon, T-Mobile) with secure transaction processing, PCI compliance awareness - genuine interest in personal finance space matching Current's Paycheck Advance, Build Card, Savings Pods",
    "• **gRPC/Protobuf Readiness** - Protobuf experience with carrier APIs; learning gRPC for backend communication - matches Current's bonus interest in gRPC/Protobuf",

    "What draws me to Current:",

    "• **Mission Alignment** - Helping members build better financial futures resonates deeply; my carrier-scale payment/billing background directly translates to Current's Paycheck Advance, Build Card, Savings Pods",
    "• **Engineering Excellence Culture** - Strong code/architecture review culture matches my track record of establishing standards and championing modern Android practices",
    "• **Modern Stack Investment** - Current's commitment to Compose, Material 3, Coroutines, Hilt, modularization mirrors my expertise and advocacy",
    "• **Small Nimble Team** - Opportunity for high ownership and impact in a small mobile team matches my preference for end-to-end feature ownership",

    "I'm genuinely eager to bring my carrier-scale FinTech Android architecture, modern stack mastery, and engineering standards experience to Current's mobile team. I'd welcome the chance to discuss how my background in scalable mobile frameworks, Kotlin/Coroutines/Compose expertise, and financial services domain can contribute to Current's mission of building better financial futures.",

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
cover_path = os.path.join(cover_dir, "Cover Letter - Current Senior Android Engineer.docx")
cl_doc.save(cover_path)
print(f"Cover letter saved to {cover_path}")

print("\nDone! Files created:")
print(f"  Resume: {resume_path}")
print(f"  Cover Letter: {cover_path}")