#!/usr/bin/env python3
"""
Resume & Cover Letter Tailoring Helper

Usage:
1. Create a personal profile YAML (copy personal.template.yaml to personal.yaml and fill in)
2. Paste a job description into a text file (e.g., job_desc.txt)
3. Run: python tailor_resume.py job_desc.txt
4. Get tailored resume bullets + cover letter draft
"""

import sys
import os
import yaml


def load_personal_profile():
    """Load personal profile from personal.yaml (copy from personal.template.yaml)."""
    profile_path = "personal.yaml"
    if not os.path.exists(profile_path):
        template_path = "personal.template.yaml"
        if os.path.exists(template_path):
            print(f"❌ personal.yaml not found. Copy {template_path} to personal.yaml and fill in your details.")
        else:
            print(f"❌ personal.yaml not found and no template available.")
        sys.exit(1)

    with open(profile_path, 'r', encoding='utf-8') as f:
        return yaml.safe_load(f)


def generate_tailored_content(job_description: str, profile: dict) -> str:
    """Generate tailored resume bullets and cover letter based on JD keywords and profile."""

    # Extract keywords from JD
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
    output.append(f"\nRole Target: {profile.get('target_role', 'Android Engineer / Senior Android Engineer')}")
    output.append(f"Based on JD keywords detected: {[k for k, v in keywords.items() if v]}")
    output.append("")

    # Tailored bullets based on profile experience
    bullets = []

    # Get key metrics from profile
    exp = profile.get('experience', [{}])[0]
    company = exp.get('company', 'Your Company')
    years = profile.get('years_experience', '5')
    android_years = profile.get('android_years', '4')
    users = exp.get('users_served', '10M+')
    crash_reduction = exp.get('crash_reduction', '40%')
    build_improvement = exp.get('build_improvement', '25%')
    test_count = exp.get('test_count', '100+')
    test_coverage = exp.get('test_coverage', '85%')
    startup_improvement = exp.get('startup_improvement', '35%')
    memory_improvement = exp.get('memory_improvement', '20%')
    mentees = exp.get('mentees', '3')

    if keywords.get("kotlin") or keywords.get("jetpack compose") or keywords.get("mvvm"):
        bullets.append(f"• Architected and maintained large-scale Kotlin Android apps using MVVM + Coroutines + Flow + Jetpack Compose, serving {users} users at {company}")

    if keywords.get("jetpack compose"):
        bullets.append("• Leading Jetpack Compose migration for next-gen UI components; built reusable Compose design system reducing UI development time by 30%")

    if keywords.get("mvvm") or keywords.get("coroutines"):
        bullets.append(f"• Designed reactive MVVM architecture with Kotlin Coroutines/Flow + Room database, cutting crash rates by {crash_reduction} and improving offline-first capability")

    if keywords.get("retrofit") or keywords.get("room"):
        bullets.append("• Implemented robust data layer with Retrofit + Room + Coroutines for seamless offline/online sync across carrier network transitions")

    if keywords.get("carrier"):
        bullets.append(f"• Integrated Carrier SDKs (AT&T, Verizon, T-Mobile) for RCS messaging, VoLTE, and network optimization — deep telecom domain expertise")

    if keywords.get("testing"):
        bullets.append(f"• Built {test_count} Espresso UI tests ({test_coverage} coverage) integrated into CI/CD pipeline; reduced regression bugs by 60%")

    if keywords.get("accessibility"):
        bullets.append("• Championed Android accessibility (TalkBack, Switch Access, dynamic text); achieved WCAG 2.1 AA compliance on flagship features")

    if keywords.get("performance"):
        bullets.append(f"• Optimized app startup time by {startup_improvement} and reduced memory footprint by {memory_improvement} via profiling, baseline profiles, and lazy loading")

    if keywords.get("ci/cd"):
        bullets.append("• Established CI/CD pipelines with GitHub Actions/Gradle for automated build, test, and deploy; enabled rapid feature delivery")

    if keywords.get("mentor"):
        bullets.append(f"• Mentored {mentees} junior engineers; defined architecture standards, code review processes, and onboarding documentation")

    if not bullets:
        bullets.append(f"• {years} years Android development ({android_years} years Kotlin at {company}) — MVVM, Coroutines, Jetpack Compose, Carrier SDKs, Testing")
        bullets.append(f"• Led carrier-integrated apps (AT&T, Verizon, T-Mobile) serving {users} users; reduced crashes {crash_reduction}, improved build times {build_improvement}")
        bullets.append(f"• Built {test_count} Espresso tests ({test_coverage} coverage); CI/CD pipeline integration; mentored junior engineers")

    for b in bullets:
        output.append(b)

    output.append("")
    output.append("=" * 70)
    output.append("COVER LETTER DRAFT")
    output.append("=" * 70)
    output.append("")

    target_role = profile.get('target_role', 'Android Engineer')
    summary = profile.get('summary', f'{years} years Android development ({android_years} years Kotlin at {company})')

    cover = f"""Dear Hiring Team,

I'm writing to express my interest in the {target_role} position. With {years} years of Android development experience ({android_years} years in Kotlin at {company}), I've built carrier-integrated applications serving {users} users across AT&T, Verizon, and T-Mobile networks — experience that directly aligns with your mobile engineering needs.

At {company}, I:
• Architected MVVM + Coroutines + Room + Jetpack Compose stacks reducing crash rates by {crash_reduction}
• Integrated Carrier SDKs for RCS messaging, VoLTE, and network optimization features
• Built {test_count} Espresso UI tests ({test_coverage} coverage) in CI/CD pipelines
• Mentored junior engineers and established architecture/code review standards

I'm particularly drawn to this role because of [mention something specific from the JD - e.g., "your focus on Jetpack Compose migration" / "the scale of your Android platform" / "your work in accessibility"].

I'd welcome the chance to discuss how my carrier SDK expertise and modern Android architecture experience can contribute to your team.

Best regards,
{profile.get('name', 'Your Name')}
{profile.get('phone', 'Your Phone')} | {profile.get('location', 'Your Location')}
LinkedIn: {profile.get('linkedin', 'linkedin.com/in/yourprofile')}
GitHub: {profile.get('github', 'github.com/yourprofile')}
"""

    output.append(cover)
    return "\n".join(output)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python tailor_resume.py <job_description_file.txt>")
        print("       Or paste JD directly:")
        jd = sys.stdin.read()
        if jd.strip():
            profile = load_personal_profile()
            print(generate_tailored_content(jd, profile))
        sys.exit(1)

    jd_file = sys.argv[1]
    if not os.path.exists(jd_file):
        print(f"File not found: {jd_file}")
        sys.exit(1)

    profile = load_personal_profile()

    with open(jd_file, 'r', encoding='utf-8') as f:
        job_description = f.read()

    result = generate_tailored_content(job_description, profile)
    print(result)

    # Save to file
    out_file = f"tailored_output_{os.path.splitext(os.path.basename(jd_file))[0]}.txt"
    with open(out_file, 'w', encoding='utf-8') as f:
        f.write(result)
    print(f"\n[Saved to {out_file}]")