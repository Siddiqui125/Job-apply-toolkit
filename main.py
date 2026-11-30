#!/usr/bin/env python3
"""
Job Search + Apply Combo — Unified async launcher
1. Uses JobSpy to search LinkedIn, Indeed, ZipRecruiter, Glassdoor
2. Feeds job URLs to application bots (LinkedIn Easy Apply, Indeed Smart Apply)
"""

import sys
import asyncio
import yaml
import logging
import colorlog
from pathlib import Path
from datetime import datetime


def setup_logging():
    # ── Console handler (coloured) ────────────────────────────
    console = colorlog.StreamHandler(sys.stdout)
    console.setFormatter(colorlog.ColoredFormatter(
        "%(log_color)s%(asctime)s  %(levelname)-8s  %(message)s%(reset)s",
        datefmt="%H:%M:%S",
        log_colors={
            "DEBUG":    "cyan",
            "INFO":     "green",
            "WARNING":  "yellow",
            "ERROR":    "red",
            "CRITICAL": "bold_red",
        },
    ))

    # ── File handler (plain text, saved to logs/) ─────────────
    log_dir = Path("logs")
    log_dir.mkdir(exist_ok=True)
    log_file = log_dir / f"session_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.log"
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setFormatter(logging.Formatter(
        "%(asctime)s  %(levelname)-8s  %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    ))

    root = logging.getLogger()
    root.setLevel(logging.INFO)
    root.handlers.clear()
    root.addHandler(console)
    root.addHandler(file_handler)

    logging.info(f"Log file: {log_file.resolve()}")
    return log_file


def load_config(path: str = "config.yaml") -> dict:
    p = Path(path)
    if not p.exists():
        print("\n[ERROR] config.yaml not found.")
        print("  Copy config.example.yaml to config.yaml and fill in your details.\n")
        sys.exit(1)
    with open(p, encoding="utf-8") as f:
        return yaml.safe_load(f)


async def main():
    log_file = setup_logging()
    config   = load_config()

    from src.job_search import JobSearcher

    # ── Phase 1: Job Search via JobSpy ────────────────────────
    print("\n" + "=" * 60)
    print("   Phase 1: Job Search (JobSpy)")
    print("=" * 60)

    searcher = JobSearcher(config)
    jobs_df = searcher.search()

    if jobs_df.empty:
        logging.error("No jobs found. Exiting.")
        return

    # Get job URLs grouped by platform
    job_urls_by_platform = searcher.get_job_urls_by_platform(jobs_df)

    # Inject job URLs into config for bots
    config["_job_urls"] = job_urls_by_platform

    total_urls = sum(len(urls) for urls in job_urls_by_platform.values())
    logging.info(f"Total job URLs for application: {total_urls}")

    # ── Phase 2: Apply via bots ───────────────────────────────
    print("\n" + "=" * 60)
    print("   Phase 2: Job Application (Playwright bots)")
    print("=" * 60)

    apply_platforms = config.get("application", {}).get("platforms", ["linkedin", "indeed"])

    tasks = []
    for platform in apply_platforms:
        if platform == "linkedin":
            from bots.linkedin_bot import LinkedInBot
            bot = LinkedInBot(config)
            tasks.append(bot.run())
        elif platform == "indeed":
            from bots.indeed_bot import IndeedBot
            bot = IndeedBot(config)
            tasks.append(bot.run())
        else:
            logging.warning(f"Unknown platform: {platform} — skipping")

    if tasks:
        await asyncio.gather(*tasks, return_exceptions=True)

    logging.info("=" * 60)
    logging.info("All done!")
    logging.info(f"Full log saved to: {log_file.resolve()}")
    logging.info("=" * 60)


if __name__ == "__main__":
    asyncio.run(main())