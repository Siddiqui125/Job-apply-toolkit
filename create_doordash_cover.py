import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import yaml
import os

# Load personal profile
with open("personal.yaml", 'r') as f:
    profile = yaml.safe_load(f)

# Load tailored content
with open("tailored_output_jd_doordash.txt", 'r') as f:
    tailored_content = f.read()

# Parse the tailored content to extract bullets and cover letter
lines = tailored_content.split('\n')

# Extract bullets section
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
# CREATE COVER LETTER DOCX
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

def add_body(text):
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)
    return p

# Header
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
run = p.add_run(profile['name'])
run.bold = True
run.font.size = Pt(11)
run = p.add_run(f"\n{profile['phone']} | {profile['location']} | {profile['email']}\n{profile['linkedin']} | {profile['github']}")
run.font.size = Pt(10)

doc.add_paragraph()
p = doc.add_paragraph()
run = p.add_run("Date: November 30, 2026")
run.font.size = Pt(11)

doc.add_paragraph()
p = doc.add_paragraph()
run = p.add_run("DoorDash Engineering Team\nDoorDash\nNew York, NY")
run.font.size = Pt(11)

doc.add_paragraph()
p = doc.add_paragraph()
run = p.add_run("Dear DoorDash Engineering Team,")
run.font.size = Pt(11)

cover_paragraphs = [
    "I'm writing to express my strong interest in the Senior Android Engineer role on the Developer Experience team at DoorDash. As an Android engineer with 5 years of experience (4 years in Kotlin at Samsung Electronics America), I've built carrier-scale mobile platforms serving 10M+ users - and I'm deeply passionate about developer experience, platform engineering, and empowering mobile engineers to be more productive.",

    "At Samsung Electronics America (Berkeley Heights, NJ), I've spent the last 4+ years building the foundational layers that mobile engineers rely on daily:",

    "• **Platform Libraries & SDKs** - Architected and maintained carrier-integrated Android libraries (MVVM, Coroutines/Flow, Room, Jetpack Compose) serving 10M+ users across AT&T, Verizon, and T-Mobile - directly aligning with DoorDash's mission to build runtime libraries and frameworks for mobile engineers",
    "• **Developer Experience Focus** - Built internal tooling, CI/CD pipelines, and testing infrastructure (100+ Espresso tests, 85% coverage) that reduced regression bugs by 60% and improved engineer productivity - mirroring DoorDash's focus on build systems and development tools",
    "• **Platform Architecture** - Designed modular, clean architecture with feature flags, baseline profiles, and offline-first capabilities that enabled rapid iteration across multiple product teams",
    "• **Mentorship & Community** - Mentored 3 junior engineers; established architecture standards, code review processes, and onboarding documentation - directly matching DoorDash's emphasis on mentorship and being a 'culture carrier' for mobile engineers",
    "• **Cross-Functional Collaboration** - Partnered with UX/Product/Backend teams to deliver large-scale initiatives, translating complex technical requirements into reliable platform services",

    "What excites me about DoorDash's Developer Experience team:",

    "• **Force Multiplier Impact** - The opportunity to build tools and libraries that empower hundreds of mobile engineers aligns perfectly with my carrier-scale platform experience - my work has always been about enabling other engineers to ship faster",
    "• **Build Systems & Developer Tooling** - Deep experience with Gradle (KTS), CI/CD (GitHub Actions/Jenkins), and testing infrastructure directly applies to building DoorDash's mobile foundations",
    "• **Platform Mindset** - My background building carrier SDKs (AT&T, Verizon, T-Mobile) required the same product-minded platform thinking: stable APIs, backward compatibility, clear documentation, and reliable releases",
    "• **Mobile Community Leadership** - DoorDash's emphasis on mentorship, best practices, and technical excellence matches my track record of establishing standards and fostering engineering culture",

    "I'm genuinely excited about the opportunity to bring my carrier-scale platform engineering experience to DoorDash's Developer Experience team. The mission to make mobile engineers 'among the most productive in the industry' resonates deeply with my career focus on building platforms that developers love to use.",

    "I'd welcome the chance to discuss how my platform engineering background can contribute to DoorDash's mobile foundation and developer experience.",

    "Best regards,\nUmer M. Siddiqui\n862-290-1214 | Elmwood Park, NJ\nLinkedIn: linkedin.com/in/umersiddiqui\nGitHub: github.com/umersiddiqui"
]

for para_text in cover_paragraphs:
    if para_text.startswith("•"):
        p = doc.add_paragraph()
        run = p.add_run(para_text)
        run.font.size = Pt(11)
    else:
        p = doc.add_paragraph(para_text)
        p.paragraph_format.space_after = Pt(6)

# Save Cover Letter
cover_dir = "agent_skill/cover_letters"
os.makedirs(cover_dir, exist_ok=True)
cover_path = os.path.join(cover_dir, "Cover Letter - DoorDash Senior Android Engineer.docx")
doc.save(cover_path)
print(f"Cover letter saved to {cover_path}")
print("✅ Done!")