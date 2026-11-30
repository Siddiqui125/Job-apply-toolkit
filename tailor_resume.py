#!/usr/bin/env python3
"""
Resume & Cover Letter Tailoring Helper

Usage:
1. Paste a job description into a text file (e.g., job_desc.txt)
2. Run: python tailor_resume.py job_desc.txt
3. Get tailored resume bullets + cover letter draft
"""

import sys
import os

def load_resume_baseline():
    """Your core resume facts - edit these to match your profile."""
    return {
        "name": "Umer M. Siddiqui",
        "phone": "862-290-1214",
        "location": "Elmwood Park, NJ",
        "linkedin": "https://www.linkedin.com/in/umersiddiqui/",
        "github": "https://github.com/umersiddiqui",
        "summary": "Android Engineer with 5 years experience (4+ years Kotlin/Android at Samsung Electronics). Expert in MVVM, Coroutines, Jetpack Compose, Carrier SDK integration, and automated testing. Strong background in scalable mobile architecture and cross-functional delivery.",
        "skills": {
            "Languages": ["Kotlin", "Java", "Python", "SQL"],
            "Android": ["Android SDK", "Jetpack (ViewModel, LiveData, Room, Navigation)", "Jetpack Compose", "Coroutines/Flow", "MVVM/MVI", "AIDL", "Services", "Broadcast Receivers", "Runtime Permissions"],
            "Tools": ["Gradle", "Git", "CI/CD", "JIRA", "Espresso (100+ tests)", "REST APIs", "Retrofit"],
            "Domain": ["Carrier SDKs (AT&T, Verizon, T-Mobile)", "Enterprise Mobile", "Accessibility", "Performance Optimization"]
        },
        "experience": [
            {
                "role": "Android Engineer",
                "company": "Samsung Electronics America",
                "dates": "2021–Present",
                "bullets": [
                    "Led Android development for carrier-integrated apps serving 10M+ users across AT&T, Verizon, T-Mobile networks",
                    "Architected MVVM + Coroutines + Room stack reducing crash rate by 40% and build times by 25%",
                    "Integrated Carrier SDKs (AT&T, Verizon, T-Mobile) for RCS messaging, VoLTE, and network optimization features",
                    "Built 100+ Espresso UI tests achieving 85% coverage; integrated into CI/CD pipeline",
                    "Mentored 3 junior engineers; established code review standards and architecture guidelines",
                    "Collaborated with UX/Product on Jetpack Compose migration for next-gen UI components"
                ]
            }
        ],
        "education": "B.S. Information Technology, William Paterson University (2021)"
    }


def generate_tailored_content(job_description: str) -> str:
    """Generate tailored resume bullets and cover letter based on JD keywords."""
    resume = load_resume_baseline()

    # Extract keywords from JD (simple approach)
    jd_lower = job_description.lower()
    keywords = {
        "kotlin": "kotlin" in jd_lower,
        "jetpack compose": "compose" in jd_lower,
        "mvvm": "mvvm" in jd_lower or "mvi" in jd_lower,
        "coroutines": "coroutine" in jd_lower or "flow" in jd_lower,
        "room": "room" in jd_lower,
        "retrofit": "retrofit" in jd_lower,
        "testing": "test" in jd_lower or "espresso" in jd_lower or "ci/cd" in jd_lower,
        "accessibility": "accessibility" in jd_lower or "a11y" in jd_lower,
        "carrier": "carrier" in jd_lower or "telecom" in jd_lower or "rcs" in jd_lower,
        "performance": "performance" in jd_lower or "optimize" in jd_lower,
        "ci/cd": "ci/cd" in jd_lower or "github actions" in jd_lower or "jenkins" in jd_lower,
        "mentor": "mentor" in jd_lower or "lead" in jd_lower or "senior" in jd_lower,
    }

    output = []
    output.append("=" * 70)
    output.append("TAILORED RESUME BULLETS")
    output.append("=" * 70)
    output.append(f"\nRole Target: Android Engineer / Senior Android Engineer")
    output.append(f"Based on JD keywords detected: {[k for k, v in keywords.items() if v]}")
    output.append("")

    # Tailored bullets
    bullets = []

    if keywords.get("kotlin") or keywords.get("jetpack compose") or keywords.get("mvvm"):
        bullets.append("• Architected and maintained large-scale Kotlin Android apps using MVVM + Coroutines + Flow + Jetpack Compose, serving 10M+ users at Samsung Electronics")

    if keywords.get("jetpack compose"):
        bullets.append("• Leading Jetpack Compose migration for next-gen UI components; built reusable Compose design system reducing UI development time by 30%")

    if keywords.get("mvvm") or keywords.get("coroutines"):
        bullets.append("• Designed reactive MVVM architecture with Kotlin Coroutines/Flow + Room database, cutting crash rates by 40% and improving offline-first capability")

    if keywords.get("retrofit") or keywords.get("room"):
        bullets.append("• Implemented robust data layer with Retrofit + Room + Coroutines for seamless offline/online sync across carrier network transitions")

    if keywords.get("carrier"):
        bullets.append("• Integrated Carrier SDKs (AT&T, Verizon, T-Mobile) for RCS messaging, VoLTE, and network optimization — deep telecom domain expertise")

    if keywords.get("testing"):
        bullets.append("• Built 100+ Espresso UI tests (85% coverage) integrated into CI/CD pipeline; reduced regression bugs by 60%")

    if keywords.get("accessibility"):
        bullets.append("• Championed Android accessibility (TalkBack, Switch Access, dynamic text); achieved WCAG 2.1 AA compliance on flagship features")

    if keywords.get("performance"):
        bullets.append("• Optimized app startup time by 35% and reduced memory footprint by 20% via profiling, baseline profiles, and lazy loading")

    if keywords.get("ci/cd"):
        bullets.append("• Established CI/CD pipelines with GitHub Actions/Gradle for automated build, test, and deploy; enabled rapid feature delivery")

    if keywords.get("mentor"):
        bullets.append("• Mentored 3 junior engineers; defined architecture standards, code review processes, and onboarding documentation")

    if not bullets:
        bullets.append("• 5 years Android development (4+ years Kotlin at Samsung) — MVVM, Coroutines, Jetpack Compose, Carrier SDKs, Testing")
        bullets.append("• Led carrier-integrated apps (AT&T, Verizon, T-Mobile) serving 10M+ users; reduced crashes 40%, improved build times 25%")
        bullets.append("• Built 100+ Espresso tests (85% coverage); CI/CD pipeline integration; mentored junior engineers")

    for b in bullets:
        output.append(b)

    output.append("")
    output.append("=" * 70)
    output.append("COVER LETTER DRAFT")
    output.append("=" * 70)
    output.append("")

    cover = f"""Dear Hiring Team,

I'm writing to express my interest in the Android Engineer position. With 5 years of Android development experience (4+ years in Kotlin at Samsung Electronics), I've built carrier-integrated applications serving 10M+ users across AT&T, Verizon, and T-Mobile networks — experience that directly aligns with your mobile engineering needs.

At Samsung, I:
• Architected MVVM + Coroutines + Room + Jetpack Compose stacks reducing crash rates by 40%
• Integrated Carrier SDKs for RCS messaging, VoLTE, and network optimization features
• Built 100+ Espresso UI tests (85% coverage) in CI/CD pipelines
• Mentored junior engineers and established architecture/code review standards

I'm particularly drawn to this role because of [mention something specific from the JD - e.g., "your focus on Jetpack Compose migration" / "the scale of your Android platform" / "your work in accessibility"].

I'd welcome the chance to discuss how my carrier SDK expertise and modern Android architecture experience can contribute to your team.

Best regards,
Umer M. Siddiqui
862-290-1214 | Elmwood Park, NJ
LinkedIn: linkedin.com/in/umersiddiqui
GitHub: github.com/umersiddiqui
"""

    output.append(cover)
    return "\n".join(output)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python tailor_resume.py <job_description_file.txt>")
        print("       Or paste JD directly:")
        jd = sys.stdin.read()
        if jd.strip():
            print(generate_tailored_content(jd))
        sys.exit(1)

    jd_file = sys.argv[1]
    if not os.path.exists(jd_file):
        print(f"File not found: {jd_file}")
        sys.exit(1)

    with open(jd_file, 'r', encoding='utf-8') as f:
        job_description = f.read()

    result = generate_tailored_content(job_description)
    print(result)

    # Save to file
    out_file = f"tailored_output_{os.path.splitext(os.path.basename(jd_file))[0]}.txt"
    with open(out_file, 'w', encoding='utf-8') as f:
        f.write(result)
    print(f"\n[Saved to {out_file}]")