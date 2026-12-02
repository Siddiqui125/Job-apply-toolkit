#!/usr/bin/env python3
"""
Decision Tool - Choose the best job search method automatically.

Usage:
  python decide.py <search_term>          # Search for jobs using our toolkit
  python decide.py --url <URL>           # Evaluate a job URL using career-ops if available
  python decide.py --help                # Show help

The script automatically:
1. If a URL is provided → tries career-ops evaluation (if available), falls back to our evaluation
2. If a search term is provided → uses our job discovery pipeline (search_jobs.py)
3. Returns results and updates the tracker accordingly
"""

import sys
import os
import subprocess
import sys

def find_careerops_evaluate():
    """Check if career-ops is available and find its evaluate command."""
    try:
        result = subprocess.run(
            ["which", "career-ops"],
            capture_output=True,
            text=True,
            cwd="F:/job-apply-combo"
        )
        if result.returncode == 0 and "career-ops" in str(result.stdout):
            return True
    except Exception:
        pass
    return False

def evaluate_with_careerops(url):
    """Try to evaluate a job URL using career-ops."""
    try:
        result = subprocess.run(
            ["career-ops", "evaluate", url],
            capture_output=True,
            text=True,
            timeout=30,
            cwd="F:/job-apply-combo"
        )
        return result.stdout, result.returncode
    except Exception as e:
        return str(e), -1

def search_with_our_tool(search_term):
    """Run our job search pipeline."""
    result = subprocess.run(
        ["F:/job-apply-combo/venv/Scripts/python.exe", "search_jobs.py", search_term],
            capture_output=True,
            text=True,
            cwd="F:/job-apply-combo"
        )
    return result.stdout, result.returncode

def decide_prompt(prompt):
    """Determine if the input is a URL or a search term."""
    if "https://" in prompt or "http://" in prompt:
        return "url"
    elif "linkedin.com/jobs/view/" in prompt:
        return "url"
    else:
        return "search"

def main():
    if len(sys.argv) < 2:
        print("Usage: python decide.py <search_term_or_url>")
        print("  python decide.py 'Android Developer in NJ'   - Search for jobs")
        print("  python decide.py --url 'https://linkedin.com/jobs/view/XXXXX'  - Evaluate a job")
        print("  python decide.py --help                     - Show help")
        return 1

    prompt = sys.argv[1]

    # Determine if it's a URL or search term
    if len(sys.argv) > 2 and sys.argv[1] == "--url":
        url = sys.argv[2]
        evaluator = "career-ops"
    else:
        # Check if it looks like a URL
        if "https://" in sys.argv[1] or "http://" in sys.argv[1] or "linkedin.com/jobs/view/" in sys.argv[1]:
            evaluator = "career-ops"
            url = sys.argv[1]
        else:
            evaluator = "search"
            search_term = sys.argv[1]

    if evaluator == "career-ops":
        print("[INFO] Attempting career-ops evaluation...")
        output, returncode = evaluate_with_careerops(sys.argv[1])
        if returncode == 0 and "ERROR" not in str(output).upper():
            print("\n--- career-ops Evaluation Results ---")
            print(output)
            return 0
        else:
            print("[INFO] career-ops not available or failed. Falling back to our toolkit...")
            # Fall back to our toolkit
            output, returncode = search_with_our_tool(sys.argv[1])
            print("\n--- Our Toolkit Results ---")
            print(output)
    else:
        # Search mode
        output, returncode = search_with_our_tool(sys.argv[1])
        print("\n--- Job Search Results ---")
        print(output)

    return 0


if __name__ == "__main__":
    sys.exit(main())