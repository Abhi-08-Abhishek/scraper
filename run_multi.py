"""
Run csv_scraper for multiple brands back-to-back.
Usage: python run_multi.py
"""
import os
import csv_scraper
from datetime import datetime

JOBS = [
    {
        "input":   "output_donna.csv",
        "excel":   "output/donna_morgan_report.xlsx",
        "brand":   "Donna Morgan",
    },
    {
        "input":   "output_london_times.csv",
        "excel":   "output/london_times_report.xlsx",
        "brand":   "London Times",
    },
]

MISSING_JOBS = [
    {
        "input":   "input/missing_dm.csv",
        "excel":   "output/donna_morgan_missing_report.xlsx",
        "brand":   "Donna Morgan",
    },
    {
        "input":   "input/missing_ml.csv",
        "excel":   "output/maggy_london_missing_report.xlsx",
        "brand":   "Maggy London",
    },
    {
        "input":   "input/missing_lt.csv",
        "excel":   "output/london_times_missing_report.xlsx",
        "brand":   "London Times",
    },
]

log = csv_scraper.log

def run_job(job):
    csv_scraper.INPUT_CSV    = job["input"]
    csv_scraper.BRAND        = job["brand"]

    # Generate timestamped Excel path so each run creates a new file
    base, ext = os.path.splitext(job["excel"])
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_path = f"{base}_{timestamp}{ext}"

    log.info("=" * 60)
    log.info(f"  BRAND : {job['brand']}")
    log.info(f"  Input : {job['input']}")
    log.info(f"  Output: {excel_path}")
    log.info("=" * 60)
    start = datetime.now()

    ordered_skus, sku_urls = csv_scraper.load_csv(job["input"])
    total_urls = sum(len(v) for v in sku_urls.values())
    log.info(f"Loaded {total_urls} unique URLs for {len(ordered_skus)} SKUs")

    all_results = []
    shopify_tasks, http_tasks, scraperapi_tasks, chrome_tasks = [], [], [], []
    skip_count = 0
    junk_count = 0

    for sku in ordered_skus:
        for url in sku_urls[sku]:
            d = csv_scraper.get_domain(url)
            if d in csv_scraper.SKIP_DOMAINS:
                skip_count += 1
                all_results.append(csv_scraper.Row(sku=sku, brand=csv_scraper.BRAND, retailer=csv_scraper.retailer(url), url=url, phase="skipped"))
            elif csv_scraper._is_junk_url(url):
                junk_count += 1
                all_results.append(csv_scraper.Row(sku=sku, brand=csv_scraper.BRAND, retailer=csv_scraper.retailer(url), url=url, phase="junk_url"))
            elif d in csv_scraper.SHOPIFY_DOMAINS:    shopify_tasks.append((url, sku))
            elif d in csv_scraper.SCRAPERAPI_DOMAINS: scraperapi_tasks.append((url, sku))
            elif d in csv_scraper.CHROME_DOMAINS:     chrome_tasks.append((url, sku))
            else:                                      http_tasks.append((url, sku))

    log.info(f"Skip:{skip_count}  Junk:{junk_count}  Shopify:{len(shopify_tasks)}  HTTP:{len(http_tasks)}  ScraperAPI:{len(scraperapi_tasks)}  Chrome:{len(chrome_tasks)}")

    log.info(f"\n[PHASE 1] Shopify — {len(shopify_tasks)} URLs")
    all_results.extend(csv_scraper.run_batch(shopify_tasks, "shopify"))
    p1 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 1: {p1} rows priced")

    log.info(f"\n[PHASE 2] HTTP — {len(http_tasks)} URLs")
    all_results.extend(csv_scraper.run_batch(http_tasks, "http"))
    p2 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 2: {p2} rows priced (gained {p2-p1})")

    log.info(f"\n[PHASE 3b] ScraperAPI — {len(scraperapi_tasks)} URLs")
    all_results.extend(csv_scraper.run_scraperapi_phase(scraperapi_tasks))
    p3b = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 3b: {p3b} rows priced (gained {p3b-p2})")

    log.info(f"\n[PHASE 3] Chrome — {len(chrome_tasks)} URLs")
    all_results.extend(csv_scraper.run_chrome_phase(chrome_tasks))
    p3 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 3: {p3} rows priced (gained {p3-p3b})")

    log.info(f"\n[PHASE 4] Retry unpriced — {sum(1 for r in all_results if not r.price_usd)} URLs")
    csv_scraper.run_retry_phase(all_results)
    p4 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 4: {p4} rows priced (gained {p4-p3})")

    log.info(f"\n[PHASE 5] Serper Shopping")
    csv_scraper.run_serper_phase(all_results, ordered_skus)
    p5 = sum(1 for r in all_results if r.price_usd)
    log.info(f"After Phase 5: {p5} rows priced (gained {p5-p4})")

    summaries = csv_scraper.build_summaries(all_results, ordered_skus)
    priced_skus = sum(1 for s in summaries if s.priced_count > 0)

    log.info(f"\n{'='*60}")
    log.info(f"  FINAL: {p4}/{len(all_results)} rows priced | {priced_skus}/{len(ordered_skus)} SKUs")
    log.info(f"{'='*60}")

    csv_scraper.save_excel(summaries, excel_path)


    elapsed = (datetime.now() - start).seconds
    log.info(f"Done in {elapsed}s -> {excel_path}\n")


if __name__ == "__main__":
    for job in JOBS:
        run_job(job)
    log.info("All jobs complete.")
