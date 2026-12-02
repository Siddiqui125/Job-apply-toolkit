import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
import os

# Load personal profile
import yaml
with open("personal.yaml", 'r') as f:
    profile = yaml.safe_load(f)

# Load tailored content
with open("tailored_output_jd_meta.txt", 'r') as f:
    tailored_content = f.read()

# Parse the tailored content to extract bullets and cover letter
lines = tailored_content.split('\n')

# Extract bullets section
bullets = []
cover_letter = []
in_bullets = False
in_cover = False

for line in lines:
    if "TAILORED RESUME BULLETS" in line:
        in_bullets = True
        continue
    elif "COVER LETTER DRAFT" in line:
        in_bullets = False
        in_cover = True
        continue
    elif in_bullets and line.startswith('•'):
        bullets.append(line[1:].strip())
    elif in_cover:
        cover_letter.append(line)

# ============================================================
# CREATE RESUME DOCX
# ============================================================
doc = docx.Document()

# Page setup
for section in doc.sections:
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

# Styles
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
run = p.add_run("Senior Android Engineer | Kotlin • Jetpack Compose • MVVM • Performance")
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
    "Expert in modern Android architecture (MVVM/MVI, Jetpack Compose, Coroutines/Flow, Room, Hilt), "
    "performance optimization (startup, memory, battery), testing culture (100+ Espresso tests), "
    "and cross-functional delivery. Seeking Senior Android Engineer role at Meta to build world-class "
    "Android experiences for billions of users."
)

# ===== TECHNICAL SKILLS =====
add_heading_styled("Technical Skills", level=2)

skills = {
    "Languages": "Kotlin, Java, Python, SQL",
    "Android Core": "Android SDK, Jetpack Compose, MVVM/MVI, Coroutines/Flow, Room, Hilt, Retrofit, AIDL, Services, Permissions",
    "Architecture": "Clean Architecture, Modular Architecture, Feature Flags, Baseline Profiles, Offline-First",
    "Performance": "Startup optimization (35% improvement), Memory profiling, Battery optimization, Frame rate analysis, Perfetto",
    "Testing & Quality": "Espresso (100+ tests, 85% coverage), Unit/Integration/UI pyramid, CI/CD pipelines, Flake detection",
    "Tools": "Gradle (KTS), Git, GitHub Actions, Jenkins, JIRA, Android Studio, Perfetto, Baseline Profiles, Cline/MCP (AI-assisted)",
    "Domain": "Carrier SDKs (AT&T, Verizon, T-Mobile), RCS messaging, Network optimization, Android TV/Fire TV parity"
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

for bullet in bullets:
    add_bullet(bullet)

# ===== EDUCATION =====
add_heading_styled("Education", level=2)
p = doc.add_paragraph()
run = p.add_run(profile['education'])
run.font.size = Pt(11)

# Save Resume
resume_dir = "agent_skill/resumes"
os.makedirs(resume_dir, exist_ok=True)
resume_path = os.path.join(resume_dir, "Umer_Siddiqui_Meta_Tailored.docx")
doc.save(resume_path)
print(f"Resume saved to {resume_path}")

# ============================================================
# CREATE COVER LETTER DOCX
# ============================================================
cl_doc = docx.Document()

# Page setup
for section in cl_doc.sections:
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.75)
    section.right_margin = Inches(0.75)

# Styles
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
run = p.add_run("Meta Engineering Team\nMeta\nNew York, NY")
run.font.size = Pt(11)

cl_doc.add_paragraph()
p = cl_doc.add_paragraph()
run = p.add_run("Dear Meta Engineering Team,")
run.font.size = Pt(11)

# Cover letter content (from tailored output, with Meta-specific customization)
cover_paragraphs = [
    "I'm writing to express my strong interest in the Senior Android Engineer position at Meta. With 5 years of Android development experience (4 years in Kotlin at Samsung Electronics America), I've built carrier-integrated applications serving 10M+ users across AT&T, Verizon, and T-Mobile networks - experience that directly aligns with Meta's mobile engineering needs for billions of users.",

    "At Samsung Electronics America (Berkeley Heights, NJ), I:",

    "• Architected MVVM + Coroutines + Room + Jetpack Compose stacks reducing crash rates by 40%",
    "• Integrated Carrier SDKs for RCS messaging, VoLTE, and network optimization features",
    "• Built 100+ Espresso UI tests (85% coverage) in CI/CD pipelines",
    "• Mentored junior engineers and established architecture/code review standards",
    "• Optimized app startup by 35% and memory by 20% via Baseline Profiles and profiling",
    "• Led Jetpack Compose migration building reusable component library with design tokens",

    "What draws me to Meta's Android engineering team:",

    "• **Scale & Impact** - Building Android experiences for billions of users across Meta's family of apps aligns with my carrier-scale background (10M+ users across 3 major carriers)",
    "• **Jetpack Compose Migration** - Your investment in modern Android UI resonates with my experience leading Compose adoption and building reusable design systems",
    "• **Performance Engineering** - Meta's focus on startup time, memory efficiency, and frame rates matches my specialization in Baseline Profiles, Perfetto profiling, and battery optimization",
    "• **Testing Culture** - Your emphasis on unit/integration/UI testing mirrors my 100+ Espresso test suite with CI/CD integration",
    "• **Cross-Platform Parity** - Experience ensuring Android/iOS feature parity through shared contracts and design systems",

    "I'm genuinely eager to bring my carrier-scale Android architecture expertise to Meta's mobile platform. I'd welcome the chance to discuss how my background in large-scale Kotlin/Android development, performance optimization, and testing culture can contribute to Meta's engineering excellence.",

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
cover_path = os.path.join(cover_dir, "Cover Letter - Meta Senior Android Engineer.docx")
cl_doc.save(cover_path)
print(f"Cover letter saved to {cover_path}")

print("\n✅ Done! Files created:")
print(f"  Resume: {resume_path}")
print(f"  Cover Letter: {cover_path}")