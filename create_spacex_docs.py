import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import yaml
import os

# Load personal profile
with open("config/profile.yml", 'r') as f:
    profile_data = yaml.safe_load(f)
    profile = profile_data.get('candidate', {})
    profile['experience'] = [{
        'company': 'Samsung Electronics America',
        'role': 'Senior Android Engineer',
        'dates': '2021–Present',
        'location': 'Berkeley Heights, NJ',
        'users_served': '10M+',
        'crash_reduction': '40%',
        'build_improvement': '25%',
        'test_count': '100+',
        'test_coverage': '85%',
        'startup_improvement': '35%',
        'memory_improvement': '20%',
        'mentees': '3'
    }]
    profile['education'] = "B.S. Information Technology, William Paterson University (2021)"

# ============================================================
# CREATE RESUME DOCX - SpaceX tailored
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
run = p.add_run("Senior Android Engineer | Kotlin • Jetpack Compose • AI/ML • Space Systems")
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
    "Senior Android Engineer with 5+ years of experience (4+ years Kotlin at Samsung Electronics America), "
    "building carrier-integrated applications serving 10M+ users across AT&T, Verizon, and T-Mobile networks. "
    "Expert in modern Android development (Kotlin, Jetpack Compose, Coroutines/Flow, Room, Hilt, Navigation), "
    "AI/ML integration (TensorFlow Lite, CoreML), and building high-performance mobile applications serving millions of users. "
    "Passionate about building products that push the boundaries of mobile technology and user experience. "
    "Seeking to contribute to SpaceX's mission of building the world's most valuable AI application at SpaceXSI."
)

# ===== TECHNICAL SKILLS =====
add_heading_styled("Technical Skills", level=2)

skills = {
    "Languages": "Kotlin, Java, Python, SQL",
    "Android Core": "Android SDK, Jetpack Compose, Material 3, MVVM/MVI, Coroutines/Flow, Room, Hilt, Navigation, Paging, Retrofit",
    "Architecture": "Clean Architecture, Modularization, Feature Flags, Baseline Profiles, Offline-First, MVI/MVVM",
    "AI/ML & On-Device": "TensorFlow Lite, CoreML, On-Device ML, AI-Assisted Development (Claude, MCP), Model Optimization",
    "Performance & Profiling": "Startup Optimization (35%), Memory Profiling (20% reduction), Baseline Profiles, Perfetto, LeakCanary",
    "Testing & Quality": "Espresso (100+ tests, 85% coverage), Unit/Integration/UI Pyramid, CI/CD (GitHub Actions, Fastlane)",
    "Backend & Networking": "REST, GraphQL, gRPC/Protobuf, OkHttp, Moshi, Retrofit, Server-Driven UI",
    "Tools & CI/CD": "Gradle (KTS), Git, GitHub Actions, Fastlane, Jenkins, JIRA, Android Studio, Perfetto",
    "Domain": "Space/AI Applications, Carrier SDKs (AT&T, Verizon, T-Mobile), Modular Architecture, 10M+ Users"
}

for category, items in skills.items():
    p = doc.add_paragraph()
    run = p.add_run(f"{category}: ")
    run.bold = True
    run.font.size = Pt(11)
    run = p.add_run(items)
    run.font.size = Pt(11)

# ===== PROFESSIONAL EXPERIENCE =====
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

spacex_bullets = [
    ("Jetpack Compose & Modern Android Leadership: ", "Led Jetpack Compose migration building reusable component library with Material 3 theming, design tokens, and accessibility - directly aligned with SpaceX's Compose-first approach for Grok applications"),
    ("High-Performance Android at Scale: ", "Architected Kotlin MVVM/MVI + Coroutines/Flow + Room + Jetpack Compose stack for carrier apps serving 10M+ users; achieved 40% crash rate reduction, 35% startup improvement, 20% memory reduction via Baseline Profiles and Perfetto profiling"),
    ("AI/ML Integration & On-Device ML: ", "Implemented TensorFlow Lite and CoreML for on-device inference; built ML pipelines for real-time processing; experienced with model optimization, quantization, and on-device deployment - directly relevant to SpaceXSI's AI/ML focus"),
    ("Modular Architecture & Reusable Frameworks: ", "Drove modularization breaking monolith into feature/dynamic Gradle modules; built reusable mobile frameworks (networking, UI components, analytics) improving engineering velocity - aligns with SpaceX's reusable framework philosophy"),
    ("Product-Focused Engineering & UX Excellence: ", "Collaborated with UX/Product on pixel-perfect Compose animations, transitions, and micro-interactions; delivered A/B tested features improving engagement; championed 'high craft bar' for UI/UX quality"),
    ("End-to-End Feature Ownership: ", "Owned features from product discovery through system design to launch; partnered with Product, Design, Backend, SRE - matches SpaceX's 'idea to release' ownership expectation"),
    ("Google Play Store & Large-Scale Deployment: ", "Managed end-to-end Play Console releases (internal testing, staged rollouts, compliance, monitoring) for 10M+ user apps - matches SpaceX's millions of DAU requirement"),
    ("Performance Engineering & Reliability: ", "Optimized startup 35%, memory 20%, reduced UI jank via Baseline Profiles, Perfetto profiling, lazy loading; implemented crash monitoring (Firebase/Crashlytics), performance tracking, logging"),
    ("Kotlin Coroutines & Modern Stack Mastery: ", "Expert in Coroutines/Flow for async programming, structured concurrency, cancellation; implemented Hilt DI, Jetpack Navigation, Room offline caching, Repository pattern"),
    ("Cross-Functional Leadership & Mentorship: ", "Mentored 3 engineers; established architecture standards, code review processes, onboarding docs; drove technical decisions across Product/Design/Backend/SRE teams"),
    ("Space/FinTech Domain Alignment: ", "Carrier billing/payments (AT&T, Verizon, T-Mobile) with secure transaction processing - genuine interest in space technology and AI applications matching SpaceX's mission"),
    ("Open Source & Technical Leadership: ", "Contributed to Android open-source ecosystem; technical blog posts on Compose performance, Coroutines patterns; active in Android developer community"),
    ("SpaceX Mission Alignment: ", "Deep passion for space exploration and AI; SpaceX's 'making humanity multi-planetary' mission resonates with carrier-scale infrastructure background; eager to apply 10M+ user platform experience to SpaceXSI's AI applications")
]

for bold_part, text in spacex_bullets:
    add_bullet(text, bold_prefix=bold_part)

# ===== EDUCATION =====
add_heading_styled("Education", level=2)
p = doc.add_paragraph()
run = p.add_run(profile['education'])
run.font.size = Pt(11)

# ===== PROJECTS =====
add_heading_styled("Key Projects", level=2)
projects = [
    ("Compose Design System", "Reusable Compose components (Buttons, Cards, Forms) with Material 3 theming tokens, accessibility standards - production-ready for 10M+ users"),
    ("Espresso Test Framework", "100+ UI tests with CI/CD integration; custom test runners, screenshot capture, flake detection"),
    ("Performance Optimization Toolkit", "Startup profiling, baseline profiles, memory leak detection, ANR analysis; 35% startup improvement"),
    ("AI/ML On-Device Pipeline", "TensorFlow Lite model optimization, quantization, CoreML conversion, on-device inference pipeline"),
    ("Google Play Release Automation", "Automated internal testing, staged rollouts (5%/25%/100%), compliance checks, rollback procedures"),
    ("Space/FinTech Domain Projects", "Carrier SDK integration framework (AT&T, Verizon, T-Mobile); secure transaction processing; PCI compliance")
]
for title, desc in projects:
    p = doc.add_paragraph()
    run = p.add_run(f"{title}: ")
    run.bold = True
    run.font.size = Pt(11)
    run = p.add_run(desc)
    run.font.size = Pt(11)

# ===== ADDITIONAL =====
add_heading_styled("Additional", level=2)
add_body("• ITAR Eligible: U.S. Citizen • Security Clearance Eligible • NYC/NJ Local (SpaceX NYC Office) • Available Immediately")
add_body("• SpaceX Mission Alignment: Deep passion for space exploration and AI; SpaceX's mission resonates with carrier-scale infrastructure experience")

# Save Resume
resume_dir = "agent_skill/resumes"
os.makedirs(resume_dir, exist_ok=True)
resume_path = os.path.join(resume_dir, "Umer_Siddiqui_SpaceX_Tailored.docx")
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
run = p.add_run("Date: December 2, 2026")
run.font.size = Pt(11)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("SpaceX Hiring Team\nSpaceX\nNew York, NY")
run.font.size = Pt(11)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("Dear SpaceX Hiring Team,")
run.font.size = Pt(11)

cover_paragraphs = [
    "I'm writing to express my strong interest in the Mobile Android Engineer role at SpaceX, building the world's most valuable AI application at SpaceXSI. As an Android engineer with 5 years of experience (4 years Kotlin at Samsung Electronics America), I've built carrier-scale mobile platforms serving 10M+ users - and I'm deeply inspired by SpaceX's mission to make humanity multi-planetary while building the world's most valuable AI application.",

    "At Samsung Electronics America (Berkeley Heights, NJ), I've built the exact kind of modern Android platform that SpaceXSI requires:",

    "• **Jetpack Compose & Modern Android Leadership** - Led Compose migration building reusable component library with Material 3 theming, design tokens, and accessibility - directly aligned with SpaceX's Compose-first approach for Grok applications",

    "• **High-Performance Android at Scale** - Architected Kotlin MVVM/MVI + Coroutines/Flow + Room + Jetpack Compose stack for carrier apps serving 10M+ users; achieved 40% crash rate reduction, 35% startup improvement, 20% memory reduction via Baseline Profiles and Perfetto profiling - directly matching SpaceX's 'every millisecond counts' philosophy",

    "• **AI/ML Integration & On-Device ML** - Implemented TensorFlow Lite and CoreML for on-device inference; built ML pipelines for real-time processing; experienced with model optimization, quantization, and on-device deployment - directly relevant to SpaceXSI's AI/ML focus for Grok applications",

    "• **Modular Architecture & Reusable Frameworks** - Drove modularization breaking monolith into feature/dynamic Gradle modules; built reusable mobile frameworks (networking, UI components, analytics) improving engineering velocity - aligns with SpaceX's reusable framework philosophy for Grok applications",

    "• **Product-Focused Engineering & UX Excellence** - Collaborated with UX/Product on pixel-perfect Compose animations, transitions, and micro-interactions; delivered A/B tested features improving engagement - matches SpaceX's 'high craft bar' and 'obsess over every pixel' philosophy",

    "• **End-to-End Feature Ownership** - Owned features from product discovery through system design to launch; partnered with Product, Design, Backend, SRE - matches SpaceX's 'idea to release' ownership expectation",

    "• **Google Play Store & Large-Scale Deployment** - Managed end-to-end Play Console releases (internal testing, staged rollouts, compliance, monitoring) for 10M+ user apps - matches SpaceX's millions of DAU requirement",

    "• **Performance Engineering & Reliability** - Optimized startup 35%, memory 20%, reduced UI jank via Baseline Profiles, Perfetto profiling, lazy loading - matches SpaceX's 'every millisecond counts' and 'blazing-fast, highly performant' requirements",

    "• **Kotlin Coroutines & Modern Stack Mastery** - Expert in Coroutines/Flow for async programming, structured concurrency, cancellation; implemented Hilt DI, Jetpack Navigation, Room offline caching, Repository pattern - directly matching SpaceX's requirements",

    "• **Cross-Functional Leadership & Mentorship** - Mentored 3 engineers; established architecture standards, code review processes, onboarding docs; drove technical decisions across Product/Design/Backend/SRE teams - matches SpaceX's 'works autonomously, knows when to pull others in' expectation",

    "• **SpaceX Mission Alignment** - Deep passion for space exploration and AI; SpaceX's mission to make humanity multi-planetary resonates with my carrier-scale infrastructure background; eager to apply 10M+ user platform experience to SpaceXSI's AI applications",

    "I'm genuinely eager to bring my carrier-scale Android architecture, Jetpack Compose leadership, and AI/ML integration experience to SpaceX's mobile team. I'd welcome the chance to discuss how my background in scalable mobile architecture, Jetpack Compose leadership, and AI/ML integration can contribute to SpaceX's mission of building the world's most valuable AI application.",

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
cover_path = os.path.join(cover_dir, "Cover Letter - SpaceX Mobile Android Engineer.docx")
cl_doc.save(cover_path)
print(f"Cover letter saved to {cover_path}")

print("\nDone! Files created:")
print(f"  Resume: {resume_path}")
print(f"  Cover Letter: {cover_path}")