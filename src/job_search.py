"""
Job Search Module — Uses JobSpy to scrape jobs from multiple platforms.
Outputs a unified list of jobs with platform info for the application bots.
"""

import time
import logging
import pandas as pd
from typing import List, Dict, Optional
from jobspy import scrape_jobs

logger = logging.getLogger(__name__)


class JobSearcher:
    """Searches for jobs across multiple platforms using JobSpy."""

    def __init__(self, config: dict):
        self.config = config
        self.search_config = config.get("job_search", {})
        self.application_config = config.get("application", {})

    def search(self) -> pd.DataFrame:
        """
        Search for jobs across all configured platforms.
        Returns a DataFrame with job details and platform source.
        """
        keywords = self.search_config.get("keywords", "Software Engineer")
        location = self.search_config.get("location", "San Francisco, CA")
        remote = self.search_config.get("remote", False)
        results_wanted = self.search_config.get("results_wanted", 100)
        hours_old = self.search_config.get("hours_old", 72)
        platforms = self.search_config.get("platforms", ["linkedin", "indeed", "zip_recruiter", "glassdoor"])

        # Filter to only platforms that support auto-apply
        apply_platforms = self.application_config.get("platforms", ["linkedin", "indeed"])
        platforms_to_search = [p for p in platforms if p in apply_platforms]

        logger.info(f"Searching for '{keywords}' in '{location}' across: {platforms_to_search}")

        all_jobs = []

        for platform in platforms_to_search:
            try:
                logger.info(f"Scraping {platform}...")
                if platform == "linkedin":
                    # Add delay to reduce rate limiting risk
                    time.sleep(3)

                # Build scrape_jobs kwargs
                scrape_kwargs = dict(
                    site_name=[platform],
                    search_term=keywords,
                    location=location,
                    results_wanted=results_wanted,
                    hours_old=hours_old,
                    is_remote=remote,
                )

                # Add proxy if configured
                proxy = self.search_config.get("proxy")
                if proxy:
                    scrape_kwargs["proxy"] = proxy
                    logger.info(f"[{platform}] Using proxy: {proxy}")

                jobs_df = scrape_jobs(**scrape_kwargs)

                if not jobs_df.empty:
                    # Add platform column
                    jobs_df["source_platform"] = platform
                    # Keep only relevant columns
                    cols_to_keep = [
                        "title", "company", "location", "job_url", "source_platform",
                        "description", "date_posted", "job_type", "salary_min",
                        "salary_max", "salary_currency", "is_remote"
                    ]
                    existing_cols = [c for c in cols_to_keep if c in jobs_df.columns]
                    jobs_df = jobs_df[existing_cols]
                    all_jobs.append(jobs_df)
                    logger.info(f"Found {len(jobs_df)} jobs on {platform}")
                else:
                    logger.info(f"No jobs found on {platform}")

            except Exception as e:
                logger.error(f"Error scraping {platform}: {e}")

        if not all_jobs:
            logger.warning("No jobs found across all platforms")
            return pd.DataFrame()

        combined = pd.concat(all_jobs, ignore_index=True)
        logger.info(f"Total jobs found: {len(combined)}")
        return combined

    def filter_eligible_jobs(self, jobs_df: pd.DataFrame) -> pd.DataFrame:
        """
        Filter jobs to only those that have Easy Apply / Smart Apply available.
        JobSpy doesn't directly tell us this, so we rely on the application bots
        to filter during the apply phase.
        """
        return jobs_df

    def get_job_urls_by_platform(self, jobs_df: pd.DataFrame) -> Dict[str, List[str]]:
        """Group job URLs by platform for the application bots."""
        urls_by_platform = {}
        for platform in self.application_config.get("platforms", ["linkedin", "indeed"]):
            platform_jobs = jobs_df[jobs_df["source_platform"] == platform]
            urls = platform_jobs["job_url"].dropna().unique().tolist()
            urls_by_platform[platform] = urls
            logger.info(f"{platform}: {len(urls)} job URLs ready for application")
        return urls_by_platform