# Dynamic Price Scraper Pipeline

A robust, multi-phase web scraping pipeline designed to extract product prices and details from various fashion retail domains. It supports multiple scraping tactics, from simple JSON APIs to full browser rendering.

## 🚀 Features

- **3-Phase Pipeline**:
  - **Phase 1 (Shopify)**: Instant extraction using Shopify's `.json` API.
  - **Phase 2 (HTTP)**: Parallelized extraction using `requests` and `BeautifulSoup` for JSON-LD, meta tags, and CSS selectors.
  - **Phase 3 (Chrome)**: Full browser rendering via `undetected-chromedriver` for JS-heavy or bot-protected sites (Amazon, Walmart, Belk, etc.).
  - **Phase 3b (ScraperAPI)**: Integration with ScraperAPI for residential proxies and bypass of difficult bot-blockers.
  - **Phase 5 (Serper)**: Fallback to Google Shopping results via Serper.dev for unpriced items.
- **Multi-Brand Support**: Orchestrate multiple scraping jobs back-to-back.
- **Automated Reporting**: Generates timestamped Excel reports with pricing summaries (Min/Max/Cheapest Retailer).
- **Smart Filtering**: Automatically skips non-product URLs (categories, searches, social media) to save time and resources.

## 🛠️ Installation

1. **Clone the repository**:
   ```bash
   git clone <repository-url>
   cd <repository-directory>
   ```

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

3. **Configure Environment**:
   Copy `.env.example` to `.env` and fill in your API keys:
   ```bash
   cp .env.example .env
   ```
   *Note: `SERPER_API_KEY` and `SCRAPER_API_KEY` are required for full functionality.*

## 📖 Usage

### Running a specific brand
To run the scraper for the "Betsy & Adam" brand:
```bash
python run_besty.py
```

### Running multiple brands
To run the full suite of configured brand jobs:
```bash
python run_multi.py
```

### Configuration
You can modify the brand jobs and input/output paths in `run_multi.py` or create your own script similar to `run_besty.py`.

## 📂 Project Structure

- `csv_scraper.py`: Core logic for the scraping pipeline.
- `run_multi.py`: Orchestrator for multiple brand jobs.
- `run_besty.py`: Example entry point for a single brand.
- `input/`: Directory for input CSV files containing SKUs and URLs.
- `output/`: Directory where Excel reports are saved.

## 📜 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.
