# Chodniki Catalog Exporter

A standalone, GitHub Actions-powered catalog extractor for https://eu.chodniki.com/. It runs in GitHub's hosted runner; no local computer, terminal, or installation is required.


This first version deliberately does **not** deploy the Firecrawl server or use a paid Firecrawl API. It uses a lightweight Python fetcher inside the existing repository's GitHub Actions runner to keep the first test simple and cost-free. If the target site's pages require browser rendering or variant APIs, we will improve the extractor after checking the sample.

## Run it from GitHub

1. Open this repository → **Actions**.
2. Select **Chodniki Catalog Export**.
3. Press **Run workflow**.
4. Choose **sample** (first run) or **full**.
5. Download the chodniki-catalog.xlsx artifact from the completed run.

Sample mode is capped at 20 detected products by default. Full mode is bounded by the maximum page setting to avoid accidental unlimited crawling. The workflow is manually triggered and does not run on a schedule.

## Workbook sheets

- **Products** — one row per parent product, descriptions, manufacturer, source page, price summary, categories and parent SKU.
- **Variations** — one row per explicit purchasable variant, or a clearly flagged option-only combination when the page does not expose a concrete SKU/combination. Inferred combinations are never treated as verified.
- **Images** — image URLs, product/variant relationship, image order and primary-image flag.
- **Attributes** — normalized product and variation attributes.
- **Categories** — category URL and breadcrumb/category path observed during crawling.
- **WooCommerce** — import-oriented rows; variable parents and child variations are kept separate.
- **Quality Control** — missing/duplicate identifiers, price/image/description gaps, and uncertain variation data.
- **Run Summary** — crawl totals, settings and timestamp.

## Data quality principles

- Product IDs are stable internal identifiers derived from canonical product URLs.
- Product SKU/reference is preserved as found; we do not invent source SKUs.
- Variations are linked to a parent product.
- Option-only combinations are marked REVIEW — inferred from options; they are not represented as verified SKU/price combinations.
- Missing source data stays blank and is flagged.
- URLs and original image links are preserved.
- The script obeys same-site crawling, limits, and a polite request delay.

## Limitations

This initial extractor uses sitemap discovery, HTML links, metadata and structured data (JSON-LD), plus common PrestaShop selectors. Product pages that rely on browser-only scripts or complex variant APIs may require a site-specific improvement after reviewing the first sample. Do not treat the first sample as production-ready until its quality-control sheet is reviewed.
