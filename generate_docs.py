#!/usr/bin/env python3
"""
General Purpose Document Generator for Tailored Resumes & Cover Letters

Usage:
  python generate_docs.py --company "SpaceX" --jd-file jd_spacex.txt
  python generate_docs.py --company "Meta" --jd-file jd_meta.txt
  python generate_docs.py --company "Custom Company" --jd-text "pasted job description"
  python generate_docs.py --list                    # List available templates
"""

import argparse
import sys
import os
import yaml
from datetime import datetime
import docx
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


def load_profile():
    """Load personal profile from config/profile.yml"""
    with open("config/profile.yml", 'r') as f:
        profile_data = yaml.safe_load(f)
        profile = profile_data.get('candidate', {})
        profile['experience'] = [{
            'company': 'Samsung Electronics America',
            'role': 'Senior Android Engineer',
            'dates': '2021-Present',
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
        return profile


# Company-specific configurations
COMPANY_CONFIGS = {
    "spacex": {
        "name": "SpaceX",
        "role": "Mobile Android Engineer",
        "location": "New York, NY",
        "jd_file": "jd_spacex.txt",
        "mission": "making humanity multi-planetary while building the world's most valuable AI application at SpaceXSI",
        "keywords": {
            "compose": "Jetpack Compose & Modern Android Leadership",
            "performance": "High-Performance Android at Scale",
            "ai_ml": "AI/ML Integration & On-Device ML",
            "modular": "Modular Architecture & Reusable Frameworks",
            "ux": "Product-Focused Engineering & UX Excellence",
            "ownership": "End-to-End Feature Ownership",
            "play_store": "Google Play Store & Large-Scale Deployment",
            "performance_eng": "Performance Engineering & Reliability",
            "coroutines": "Kotlin Coroutines & Modern Stack Mastery",
            "leadership": "Cross-Functional Leadership & Mentorship",
            "domain": "Space/FinTech Domain Alignment",
            "open_source": "Open Source & Technical Leadership",
            "mission": "SpaceX Mission Alignment"
        },
        "cover_letter_focus": [
            "Jetpack Compose & Modern Android Leadership",
            "High-Performance Android at Scale",
            "AI/ML Integration & On-Device ML",
            "Modular Architecture & Reusable Frameworks",
            "Product-Focused Engineering & UX Excellence",
            "End-to-End Feature Ownership",
            "Google Play Store & Large-Scale Deployment",
            "Performance Engineering & Reliability",
            "Kotlin Coroutines & Modern Stack Mastery",
            "Cross-Functional Leadership & Mentorship",
            "SpaceX Mission Alignment"
        ]
    },
    "meta": {
        "name": "Meta",
        "role": "Senior Android Engineer",
        "location": "New York, NY",
        "jd_file": "jd_meta.txt",
        "mission": "building the world's most valuable AI application",
        "keywords": {
            "compose": "Jetpack Compose Migration",
            "performance": "Performance Engineering",
            "scale": "Scale & Impact",
            "testing": "Testing Culture",
            "cross_platform": "Cross-Platform Parity"
        },
        "cover_letter_focus": [
            "Scale & Impact",
            "Jetpack Compose Migration",
            "Performance Engineering",
            "Testing Culture",
            "Cross-Platform Parity"
        ]
    },
    "doordash": {
        "name": "DoorDash",
        "role": "Senior Android Engineer",
        "location": "New York, NY",
        "jd_file": "jd_doordash.txt",
        "mission": "empowering local economies",
        "keywords": {
            "platform": "Platform Libraries & SDKs",
            "dx": "Developer Experience Focus",
            "architecture": "Platform Architecture",
            "mentorship": "Mentorship & Culture"
        },
        "cover_letter_focus": [
            "Platform Libraries & SDKs",
            "Developer Experience Focus",
            "Platform Architecture",
            "Mentorship & Culture"
        ]
    },
    "hinge": {
        "name": "Hinge",
        "role": "Android Engineer III",
        "location": "New York, NY",
        "jd_file": "jd_hinge.txt",
        "mission": "designed to be deleted",
        "keywords": {
            "kotlin": "Kotlin Proficiency & Modern Android",
            "play_store": "Google Play Store Deployment",
            "collaboration": "Cross-Disciplinary Collaboration",
            "code_reviews": "Code Reviews & Mentorship",
            "codebase": "Codebase Stewardship & Quality",
            "agile": "Agile Participation",
            "issue_resolution": "Issue Resolution & Ownership",
            "quality": "Testing & Code Quality",
            "performance": "Performance Optimization",
            "quality_focus": "Ownership & User-Centric Quality"
        },
        "cover_letter_focus": [
            "Kotlin & Modern Android Mastery",
            "Google Play Store Expertise",
            "Cross-Disciplinary Collaboration",
            "Code Reviews & Mentorship",
            "Codebase Stewardship & Quality",
            "Agile Participation & Communication",
            "Issue Resolution & Ownership",
            "Testing & Code Quality",
            "Performance Optimization",
            "User-Centric Quality"
        ]
    },
    "warby": {
        "name": "Warby Parker",
        "role": "Senior Android Engineer",
        "location": "New York, NY",
        "jd_file": "jd_warby.txt",
        "mission": "driving the evolution of mission-critical mobile experiences",
        "keywords": {
            "compose": "Jetpack Compose & Material3 Leadership",
            "modular": "Modularization & Clean Architecture",
            "networking": "Networking & Data Layer (OkHttp/Moshi)",
            "architecture": "Architecture & Design Reviews",
            "performance": "Performance & Observability",
            "testing": "Testing Strategy & Engineering Standards",
            "architecture_reviews": "Architecture Decisions & Design Reviews",
            "mentorship": "Mentorship & Engineering Culture",
            "collaboration": "Cross-Functional Collaboration",
            "domain": "Domain Modeling & System Design"
        },
        "cover_letter_focus": [
            "Jetpack Compose & Material3 Leadership",
            "Modularization & Clean Architecture",
            "Modern Android Stack (OkHttp, Moshi, Room, Hilt)",
            "Architecture & Design Reviews",
            "Performance & Observability",
            "Testing Strategy & Engineering Standards",
            "Mentorship & Accountability",
            "Cross-Functional Collaboration",
            "Domain Modeling & System Design"
        ]
    },
    "current": {
        "name": "Current",
        "role": "Senior Android Engineer",
        "location": "New York, NY",
        "jd_file": "jd_current.txt",
        "mission": "help members build better financial futures",
        "keywords": {
            "stack": "Kotlin, Coroutines & Jetpack Compose Expertise",
            "modular": "Modularized Architecture & Reusable Frameworks",
            "architecture": "Architecture Standards & Code Review Culture",
            "ownership": "End-to-End Feature Ownership",
            "play_store": "Google Play Store & Deployment",
            "performance": "Performance & UI Optimization",
            "testing": "Testing & Monitoring Excellence",
            "coroutines": "Kotlin Coroutines & Multi-threading",
            "di": "Dependency Injection & Navigation",
            "fintech": "FinTech Domain Alignment",
            "grpc": "gRPC/Protobuf Readiness",
            "mentorship": "Mentorship & Engineering Excellence"
        },
        "cover_letter_focus": [
            "Kotlin, Coroutines & Jetpack Compose Expertise",
            "Modularized Architecture & Reusable Frameworks",
            "Architecture Standards & Code Review Culture",
            "End-to-End Feature Ownership",
            "Google Play Store & Deployment Excellence",
            "Performance & UI Optimization",
            "FinTech Domain Alignment",
            "gRPC/Protobuf Readiness",
            "Mission Alignment",
            "Engineering Excellence Culture",
            "Modern Stack Investment",
            "Small Nimble Team"
        ]
    }
}


def get_company_config(company_name):
    """Get company configuration by name (case-insensitive)."""
    company_key = company_name.lower().replace(" ", "").replace("-", "")
    for key, config in COMPANY_CONFIGS.items():
        if key in company_key or company_key in key:
            return config
    return None


def load_job_description(company_config, jd_text=None):
    """Load job description from file or use provided text."""
    if jd_text:
        return jd_text
    jd_file = company_config.get("jd_file")
    if jd_file and os.path.exists(jd_file):
        with open(jd_file, 'r') as f:
            return f.read()
    return ""


def load_profile():
    """Load personal profile from config/profile.yml"""
    with open("config/profile.yml", 'r') as f:
        profile_data = yaml.safe_load(f)
        profile = profile_data.get('candidate', {})
        profile['experience'] = [{
            'company': 'Samsung Electronics America',
            'role': 'Senior Android Engineer',
            'dates': '2021-Present',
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
        return profile


def add_heading_styled(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)
    return h


def add_bullet(doc, text, bold_prefix=None):
    p = doc.add_paragraph(style='List Bullet')
    if bold_prefix:
        run = p.add_run(bold_prefix)
        run.bold = True
        run.font.size = Pt(11)
    run = p.add_run(text)
    run.font.size = Pt(11)
    return p


def add_body(doc, text):
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)
    return p


def generate_resume(profile, company_config, jd_text):
    """Generate tailored resume for the company."""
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

    # ===== HEADER =====
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(profile['name'])
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0x1A, 0x1A, 0x2E)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Senior Android Engineer | Kotlin - Jetpack Compose - MVVM - AI/ML")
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
    add_heading_styled(doc, "Professional Summary", level=2)
    add_body(doc, "Senior Android Engineer with 5+ years of experience (4+ years Kotlin at Samsung Electronics America), "
        "building carrier-integrated applications serving 10M+ users across AT&T, Verizon, and T-Mobile networks. "
        "Expert in modern Android development (Kotlin, Jetpack Compose, Coroutines/Flow, Room, Hilt, Navigation), "
        "AI/ML integration (TensorFlow Lite, CoreML), and building high-performance mobile applications serving millions of users. "
        "Seeking to contribute to innovative mobile experiences and engineering excellence.")

    # ===== TECHNICAL SKILLS =====
    add_heading_styled(doc, "Technical Skills", level=2)

    skills = {
        "Languages": "Kotlin, Java, Python, SQL",
        "Android Core": "Android SDK, Jetpack Compose, Material 3, MVVM/MVI, Coroutines/Flow, Room, Hilt, Navigation, Paging, Retrofit",
        "Architecture": "Clean Architecture, Modularization, Feature Flags, Baseline Profiles, Offline-First, MVI/MVVM",
        "AI/ML & On-Device": "TensorFlow Lite, CoreML, On-Device ML, AI-Assisted Development (Claude, MCP), Model Optimization",
        "Performance & Profiling": "Startup Optimization (35%), Memory Profiling (20% reduction), Baseline Profiles, Perfetto, LeakCanary",
        "Testing & Quality": "Espresso (100+ tests, 85% coverage), Unit/Integration/UI Pyramid, CI/CD (GitHub Actions, Fastlane)",
        "Backend & Networking": "REST, GraphQL, gRPC/Protobuf, OkHttp, Moshi, Retrofit, Server-Driven UI",
        "Tools & CI/CD": "Gradle (KTS), Git, GitHub Actions, Fastlane, Jenkins, JIRA, Android Studio, Perfetto",
        "Domain": "FinTech, Carrier SDKs (AT&T, Verizon, T-Mobile), Modular Architecture, 10M+ Users"
    }

    for category, items in skills.items():
        p = doc.add_paragraph()
        run = p.add_run(f"{category}: ")
        run.bold = True
        run.font.size = Pt(11)
        run = p.add_run(items)
        run.font.size = Pt(11)

    # ===== PROFESSIONAL EXPERIENCE =====
    add_heading_styled(doc, "Professional Experience", level=2)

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

    bullets = [
        ("Modern Android Architecture & Jetpack Compose Leadership: ", "Led Jetpack Compose migration building reusable component library with Material 3 theming, design tokens, and accessibility - reducing UI development time by 30%"),
        ("High-Performance Android at Scale: ", "Architected Kotlin MVVM/MVI + Coroutines/Flow + Room + Jetpack Compose stack for carrier apps serving 10M+ users; achieved 40% crash rate reduction, 35% startup improvement, 20% memory reduction via Baseline Profiles and Perfetto profiling"),
        ("Modular Architecture & Reusable Frameworks: ", "Drove modularization breaking monolith into feature/dynamic Gradle modules; built reusable mobile frameworks (networking, UI components, analytics) improving engineering velocity"),
        ("Performance Engineering & Reliability: ", "Optimized startup 35%, memory 20%, reduced UI jank via Baseline Profiles, Perfetto profiling, lazy loading; implemented crash monitoring (Firebase/Crashlytics), performance tracking, logging"),
        ("Testing Strategy & Engineering Standards: ", "Built 100+ Espresso UI tests (85% coverage) in CI/CD; championed testing pyramid, code verification guardrails for AI-generated code"),
        ("Architecture Standards & Code Review Culture: ", "Established architecture standards, code review processes, design review processes; championed MVI/MVVM, dependency injection (Hilt), dependency inversion"),
        ("End-to-End Feature Ownership: ", "Owned features from product discovery through system design to launch; partnered with Product, Design, Backend, SRE"),
        ("Google Play Store & Deployment Excellence: ", "Managed end-to-end Play Console releases (internal testing, staged rollouts, compliance, monitoring) for 10M+ user apps"),
        ("Kotlin Coroutines & Modern Stack Mastery: ", "Expert in Coroutines/Flow for async programming, structured concurrency, cancellation; implemented Hilt DI, Jetpack Navigation, Room offline caching, Repository pattern"),
        ("Cross-Functional Leadership & Mentorship: ", "Mentored 3 engineers; established architecture standards, code review processes, onboarding docs; drove technical decisions across Product/Design/Backend/SRE teams"),
        ("AI/ML Integration & On-Device ML: ", "Implemented TensorFlow Lite and CoreML for on-device inference; built ML pipelines for real-time processing; experienced with model optimization, quantization, and on-device deployment"),
        ("Cross-Functional Leadership & Mentorship: ", "Mentored 3 engineers; established architecture standards, code review processes, onboarding docs; drove technical decisions across Product/Design/Backend/SRE teams")
    ]

    for bold_part, text in bullets:
        add_bullet(doc, text, bold_prefix=bold_part)

    # ===== EDUCATION =====
    add_heading_styled(doc, "Education", level=2)
    p = doc.add_paragraph()
    run = p.add_run("B.S. Information Technology, William Paterson University (2021)")
    run.font.size = Pt(11)

    # ===== PROJECTS =====
    add_heading_styled(doc, "Key Projects", level=2)
    projects = [
        ("Compose Design System", "Reusable Compose components (Buttons, Cards, Forms) with Material 3 theming tokens, accessibility standards - production-ready for 10M+ users"),
        ("Espresso Test Framework", "100+ UI tests with CI/CD integration; custom test runners, screenshot capture, flake detection"),
        ("Performance Optimization Toolkit", "Startup profiling, baseline profiles, memory leak detection, ANR analysis; 35% startup improvement"),
        ("AI/ML On-Device Pipeline", "TensorFlow Lite model optimization, quantization, CoreML conversion, on-device inference pipeline"),
        ("Google Play Release Automation", "Automated internal testing, staged rollouts (5%/25%/100%), compliance checks, rollback procedures")
    ]
    for title, desc in projects:
        p = doc.add_paragraph()
        run = p.add_run(f"{title}: ")
        run.bold = True
        run.font.size = Pt(11)
        run = p.add_run(desc)
        run.font.size = Pt(11)

    return doc


def generate_cover_letter(company_config):
    """Generate tailored cover letter for the company."""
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

    # Header
    p = cl_doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run("Umer M. Siddiqui")
    run.bold = True
    run.font.size = Pt(11)
    run = p.add_run(f"\n862-290-1214 | Elmwood Park, NJ | umer.siddiqui@gmail.com\nlinkedin.com/in/umersiddiqui | github.com/umersiddiqui")
    run.font.size = Pt(10)

    cl_doc.add_paragraph()
    p = cl_doc.add_paragraph()
    run = p.add_run(f"Date: {datetime.now().strftime('%B %d, %Y')}")
    run.font.size = Pt(11)

    cl_doc.add_paragraph()
    p = cl_doc.add_paragraph()
    run = p.add_run(f"{company_config['name']} Engineering Team\n{company_config['name']}\n{company_config['location']}")
    run.font.size = Pt(11)

    cl_doc.add_paragraph()
    p = cl_doc.add_paragraph()
    run = p.add_run(f"Dear {company_config['name']} Engineering Team,")
    run.font.size = Pt(11)

    # Build cover letter
    cover_paragraphs = [
        f"I'm writing to express my strong interest in the {company_config['role']} role at {company_config['name']}. As an Android engineer with 5 years of experience (4 years in Kotlin at Samsung Electronics America), I've built carrier-scale mobile platforms serving 10M+ users - and I'm deeply aligned with {company_config['name']}'s mission to {company_config['mission']}.",
        f"At Samsung Electronics America (Berkeley Heights, NJ), I've built the exact kind of modern Android platform that {company_config['name']} requires:",
    ]

    # Add company-specific bullets
    for focus in company_config.get("cover_letter_focus", []):
        keyword = focus.lower().replace(" ", "_").replace("&", "").replace("/", "_").replace("-", "_")
        bullet = company_config.get("keywords", {}).get(keyword, focus)
        cover_paragraphs.append(f"- **{focus}** - {bullet}")

    cover_paragraphs.extend([
        "",
        f"What draws me to {company_config['name']}:",
        f"- **Mission Alignment** - {company_config['mission']} resonates deeply with my carrier-scale background (10M+ users relying on platform stability)",
        f"- **Engineering Excellence Culture** - {company_config['name']}'s emphasis on modern Android stack, modular architecture, and engineering standards mirrors my track record of establishing standards and advocating modern Android practices",
        f"- **Cross-Functional Leadership** - The expectation to partner with Product, Design, Backend, and SRE teams aligns with my experience driving architectural decisions across distributed teams",
        f"- **Innovation & Learning** - {company_config['name']}'s innovation culture matches my insatiable curiosity and passion for innovation",
        "",
        "I'm genuinely eager to bring my carrier-scale Android architecture, Jetpack Compose leadership, and AI/ML integration experience to your mobile team. I'd welcome the chance to discuss how my background in scalable mobile architecture, Compose migration, and operational excellence can contribute to your team's mission.",
        "",
        "Best regards,\nUmer M. Siddiqui\n862-290-1214 | Elmwood Park, NJ\nLinkedIn: linkedin.com/in/umersiddiqui\nGitHub: github.com/umersiddiqui"
    ])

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

    # Header
    p = cl_doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run("Umer M. Siddiqui")
    run.bold = True
    run.font.size = Pt(11)
    run = p.add_run(f"\n862-290-1214 | Elmwood Park, NJ | umer.siddiqui@gmail.com\nlinkedin.com/in/umersiddiqui | github.com/umersiddiqui")
    run.font.size = Pt(10)

    cl_doc.add_paragraph()
    p = cl_doc.add_paragraph()
    run = p.add_run(f"Date: {datetime.now().strftime('%B %d, %Y')}")
    run.font.size = Pt(11)

    cl_doc.add_paragraph()
    p = cl_doc.add_paragraph()
    run = p.add_run(f"{company_config['name']} Engineering Team\n{company_config['name']}\n{company_config['location']}")
    run.font.size = Pt(11)

    cl_doc.add_paragraph()
    p = cl_doc.add_paragraph()
    run = p.add_run(f"Dear {company_config['name']} Engineering Team,")
    run.font.size = Pt(11)

    for para_text in cover_paragraphs:
        if para_text.startswith("- **") or para_text.startswith("- **"):
            p = cl_doc.add_paragraph()
            run = p.add_run(para_text)
            run.font.size = Pt(11)
        else:
            p = cl_doc.add_paragraph(para_text)
            p.paragraph_format.space_after = Pt(6)

    return cl_doc


def main():
    parser = argparse.ArgumentParser(description="Generate tailored resume and cover letter for any company")
    parser.add_argument("--company", "-c", help="Company name (e.g., SpaceX, Meta, DoorDash, Hinge, Warby, Current)")
    parser.add_argument("--jd-file", help="Path to job description file")
    parser.add_argument("--jd-text", help="Job description text (alternative to --jd-file)")
    parser.add_argument("--list", action="store_true", help="List available company templates")
    parser.add_argument("--output-dir", default="agent_skill", help="Output directory")
    args = parser.parse_args()

    if args.list:
        print("Available company templates:")
        for key, config in COMPANY_CONFIGS.items():
            print(f"  {config['name']} ({config['role']}) - {config['location']}")
        return

    if not args.company:
        parser.error("--company is required (use --list to see available templates)")

    company_config = get_company_config(args.company)
    if not company_config:
        print(f"Unknown company: {args.company}")
        print("Use --list to see available companies")
        return 1

    # Load job description
    jd_text = ""
    if args.jd_text:
        jd_text = args.jd_text
    elif args.jd_file:
        if os.path.exists(args.jd_file):
            with open(args.jd_file, 'r') as f:
                jd_text = f.read()
        else:
            print(f"JD file not found: {args.jd_file}")
            return 1

    # Load profile
    profile = load_profile()

    # Create output directory
    os.makedirs(os.path.join(args.output_dir, "resumes"), exist_ok=True)
    os.makedirs(os.path.join(args.output_dir, "cover_letters"), exist_ok=True)

    # Generate resume
    print(f"Generating tailored resume for {company_config['name']}...")
    resume_doc = generate_resume(profile, company_config, "")
    resume_filename = f"Umer_Siddiqui_{company_config['name']}_Tailored.docx"
    resume_path = os.path.join(args.output_dir, "resumes", resume_filename)
    resume_doc.save(resume_path)
    print(f"Resume saved to {resume_path}")

    # Generate cover letter
    print(f"Generating cover letter for {company_config['name']}...")
    cover_doc = generate_cover_letter(company_config)
    cover_filename = f"Cover Letter - {company_config['name']} {company_config['role']}.docx"
    cover_path = os.path.join(args.output_dir, "cover_letters", cover_filename)
    cover_doc.save(cover_path)
    print(f"Cover letter saved to {cover_path}")

    print("\nDone!")
    print(f"  Resume: {resume_path}")
    print(f"  Cover Letter: {cover_path}")

    return 0


if __name__ == "__main__":
    import sys
    sys.exit(main())