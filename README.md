# Marketplace Price Updater

Updates Tokopedia / Shopee / Blibli Excel price files from a vendor CSV pricelist.
Matches products via MPN — from a dedicated column or extracted from the product title.

## Requirements

```bash
pip install openpyxl pandas
```

## Vendor CSV format

Must have `mpn` and `price` columns:

```
mpn,price
GBH2-26,750000
GSB18V,1250000
```

## Usage

```bash
# Dry run first — always
python update_marketplace_prices.py --marketplace tokopedia --excel tokopedia_products.xlsx --csv vendor.csv --dry-run

# Live update
python update_marketplace_prices.py --marketplace tokopedia --excel tokopedia_products.xlsx --csv vendor.csv

# With markup (+15% margin) and audit log
python update_marketplace_prices.py --marketplace shopee --excel shopee_products.xlsx --csv vendor.csv --markup 1.15 --log shopee_log.csv

# Blibli
python update_marketplace_prices.py --marketplace blibli --excel blibli_products.xlsx --csv vendor.csv --markup 1.20
```

## Options

| Flag            | Description                                              |
|-----------------|----------------------------------------------------------|
| `--marketplace` | `tokopedia`, `shopee`, or `blibli`                       |
| `--excel`       | Path to marketplace Excel file                           |
| `--csv`         | Path to vendor pricelist CSV                             |
| `--markup`      | Price multiplier (e.g. `1.15` = vendor price × 1.15)    |
| `--dry-run`     | Preview changes only, no file written                    |
| `--log`         | Save update log to CSV for audit trail                   |

## Configuring your column names

Edit `MARKETPLACE_PROFILES` at the top of the script:

```python
MARKETPLACE_PROFILES = {
    "tokopedia": {
        "mpn_col":    "No. SKU",       # your actual MPN column header
        "name_col":   "Nama Produk",   # product title column
        "price_cols": ["Harga"],       # list of price columns to update
        "header_row": 1,               # which row has the headers
        "data_start": 2,               # which row data starts
    },
    ...
}
```

## Output

- Original file is **never modified**
- Updated file saved as: `original_name_updated_YYYYMMDD_HHMMSS.xlsx`
- Updated price cells highlighted **green**
- Flagged cells (>50% change) highlighted **orange** for manual review

## MPN matching logic

1. Checks dedicated MPN column first (if configured)
2. Falls back to extracting MPN from product title:
   - Tokenizes title into word chunks
   - Tests all combinations against the vendor MPN list
   - Works for titles like `"Bosch GBH 2-26 Rotary Hammer"` → matches `GBH2-26`
3. MPNs normalized before matching (whitespace stripped, uppercased)
