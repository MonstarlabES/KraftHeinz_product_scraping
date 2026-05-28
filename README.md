# UFS Product Catalog Scraper (Playwright)

Python Playwright scraper for Unilever Food Solutions catalogs across:
- Spain
- Brazil
- Germany
- Mexico
- China
- USA

It extracts:
- `country`
- `product_name`
- `brand` (if visible)
- `pack_size` (if visible)
- `quantity` (if visible)
- `visible_size_unit` (if visible)
- `product_url`

If size/pack information is not visible, fields are left blank.

## Catalog URLs used
- Spain: `https://www.unileverfoodsolutions.es/productos.html`
- Brazil: `https://www.unileverfoodsolutions.com.br/catalogo-de-produtos.html`
- Germany: `https://www.unileverfoodsolutions.de/produktuebersicht.html`
- Mexico: `https://www.unileverfoodsolutions.com.mx/productos.html`
- China: `https://www.unileverfoodsolutions.com.cn/brands-products`
- USA: `https://www.unileverfoodsolutions.us/product-catalog.html`

## Setup
1. Create and activate a virtual environment (recommended).
2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
3. Install Playwright browser binaries:
   ```bash
   python -m playwright install chromium
   ```

## Run
Default run (headless):
```bash
python ufs_scraper.py
```

Run with visible browser:
```bash
python ufs_scraper.py --headful
```

Optional flags:
- `--max-load-more-clicks 120`
- `--raw-csv ufs_products_raw.csv`
- `--clean-xlsx ufs_products_clean.xlsx`
- `--verbose`

## Outputs
- Raw CSV: `ufs_products_raw.csv`
- Clean Excel: `ufs_products_clean.xlsx`

## Logging
The script logs:
- Number of product card URLs found per country
- Number of product detail pages parsed successfully per country
- Failed product detail page URLs
