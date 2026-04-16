"""
Run scraper for Betsy & Adam brand.
Usage: python run_besty.py
"""
import csv_scraper
from run_multi import run_job

JOB = {
    "input":  "input/output_besty.csv",
    "excel":  "output/betsy_adam_report.xlsx",
    "brand":  "Betsy & Adam",
}

if __name__ == "__main__":
    run_job(JOB)
    csv_scraper.log.info("Betsy & Adam scrape complete.")
