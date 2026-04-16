"""
Run scraper for missing URL files only.
Usage: python run_missing.py
"""
import csv_scraper
from run_multi import MISSING_JOBS, run_job

if __name__ == "__main__":
    for job in MISSING_JOBS:
        run_job(job)
    csv_scraper.log.info("Missing jobs complete.")
