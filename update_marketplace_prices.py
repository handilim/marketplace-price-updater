#!/usr/bin/env python3
"""
update_marketplace_prices.py
Updates marketplace Excel price files from a vendor CSV pricelist using MPN matching.

Usage:
    python update_marketplace_prices.py --marketplace tiktok  --excel file.xlsx --csv vendor.csv
    python update_marketplace_prices.py --marketplace shopee  --excel file.xlsx --csv vendor.csv --brand bosch --dry-run
    python update_marketplace_prices.py --marketplace blibli  --excel file.xlsx --csv vendor.csv --markup 1.15
    python update_marketplace_prices.py --marketplace tiktok  --excel file.xlsx --csv vendor.csv --markup-rules rules.json --rounding charm-990

Vendor CSV format:
    mpn,price
    GBH2-26,750000
    TX417,48000
"""

import argparse
import csv
import json
import re
import sys
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
import pandas as pd
from openpyxl.styles import PatternFill

# ─── MARKETPLACE PROFILES ────────────────────────────────────────────────────
# Calibrated against actual export files from each platform.
#
# mpn_col     : column header for dedicated MPN/SKU (None = not available)
# name_col    : product name column header (also used for brand matching)
# price_cols  : list of price column headers to update
# header_row  : 1-based row index containing column headers
# data_start  : 1-based row index where product data begins

MARKETPLACE_PROFILES = {

    # TikTok Shop batch edit — Sales Information template
    # Row 1 = machine keys, Rows 2-5 = metadata/instructions, Row 6 = data
    # Also covers Tokopedia (same platform and template format)
    "tiktok": {
        "label":      "TikTok Shop / Tokopedia",
        "mpn_col":    "seller_sku",
        "name_col":   "product_name",
        "price_cols": ["price"],
        "header_row": 1,
        "data_start": 6,
    },

    # Shopee mass update sales info template (Bahasa Indonesia headers)
    # Row 1 = machine keys, Rows 2-6 = metadata/instructions, Row 7 = data
    "shopee": {
        "label":      "Shopee",
        "mpn_col":    "et_title_parent_sku",
        "name_col":   "et_title_product_name",
        "price_cols": ["et_title_variation_price"],
        "header_row": 1,
        "data_start": 7,
    },

    # Blibli bulk update product template
    # Row 1 = headers, Rows 2-4 = instructions, Row 5 = data
    "blibli": {
        "label":      "Blibli",
        "mpn_col":    "Seller SKU",
        "name_col":   "Nama Produk",
        "price_cols": ["Harga (Rp)", "Harga Penjualan (Rp)"],
        "header_row": 1,
        "data_start": 5,
    },
}

# ─── COLUMN ALIASES ──────────────────────────────────────────────────────────
# Fallback column name matching for when marketplace templates change headers.
# Resolution order: exact match first, then aliases in order listed.

COLUMN_ALIASES: Dict[str, List[str]] = {
    # TikTok
    "seller_sku":              ["seller_sku", "Seller SKU", "SKU"],
    "product_name":            ["product_name", "Product Name", "Nama Produk"],
    "price":                   ["price", "Harga", "Price", "Harga Jual"],
    # Shopee
    "et_title_parent_sku":     ["et_title_parent_sku", "Seller SKU", "SKU Induk", "SKU"],
    "et_title_product_name":   ["et_title_product_name", "Product Name", "Nama Produk"],
    "et_title_variation_price":["et_title_variation_price", "Harga", "Price"],
    # Blibli
    "Seller SKU":              ["Seller SKU", "seller_sku", "SKU", "Kode SKU"],
    "Nama Produk":             ["Nama Produk", "Product Name", "Nama Barang"],
    "Harga (Rp)":              ["Harga (Rp)", "Harga", "Normal Price", "Price"],
    "Harga Penjualan (Rp)":   ["Harga Penjualan (Rp)", "Promo Price", "Sale Price", "Harga Promo"],
}

# ─── SETTINGS ────────────────────────────────────────────────────────────────

CSV_MPN_COL          = "mpn"
CSV_PRICE_COL        = "price"
MAX_PRICE_CHANGE_PCT = 50       # flag rows where price changes more than this % (0 = disable)

UPDATED_FILL = PatternFill("solid", fgColor="C6EFCE")   # green  — price updated
FLAGGED_FILL = PatternFill("solid", fgColor="FFEB9C")   # orange — change exceeds limit

# ─── MPN NORMALIZATION ───────────────────────────────────────────────────────

def normalize_mpn(mpn: str) -> str:
    """Uppercase + strip whitespace. Preserves dashes/dots for exact matching."""
    return re.sub(r"\s+", "", str(mpn)).upper().strip()

def clean_mpn(mpn: str) -> str:
    """Strip ALL non-alphanumeric chars for fuzzy matching (e.g. GBH-2-26 → GBH226)."""
    return re.sub(r"[^A-Z0-9]", "", str(mpn).upper())

# ─── MPN EXTRACTION FROM TITLE ───────────────────────────────────────────────

def extract_mpn_from_title(title: str, cleaned_vendor_map: Dict[str, str]) -> Optional[str]:
    """
    Find a known vendor MPN embedded in a product title.

    Strategy (in order):
    1. Direct substring: normalize full title and check if any MPN appears in it.
       Fast for exact/near-exact matches like 'Bosch GBH226 ...' → GBH226.
    2. Sliding window over tokens: split title into word chunks and test all
       combinations against vendor MPNs. Handles spaced MPNs like 'GBH 2-26'.
    3. Fuzzy substring fallback: clean both title and MPNs (strip all symbols),
       check substring. Only for MPNs ≥4 chars to prevent false positives.
    """
    if not title:
        return None

    # 1. Sliding window over whitespace/symbol-split tokens
    #    Handles spaced/hyphenated MPNs like 'GBH 2-26' → GBH226
    tokens = re.split(r"[\s\-_/]+", title.upper().strip())
    for size in range(len(tokens), 0, -1):
        for i in range(len(tokens) - size + 1):
            candidate = clean_mpn("".join(tokens[i:i + size]))
            if candidate in cleaned_vendor_map:
                return cleaned_vendor_map[candidate]

    # 2. Fuzzy substring fallback on fully cleaned title
    #    Catches MPNs embedded mid-word or with unusual separators.
    #    ≥4 chars only to prevent short codes causing false positives.
    title_clean = clean_mpn(title)
    for cleaned, original in cleaned_vendor_map.items():
        if len(cleaned) >= 4 and cleaned in title_clean:
            return original

    return None

# ─── BRAND MATCHING ──────────────────────────────────────────────────────────

def brand_matches(product_name: str, brand: str) -> bool:
    """
    Returns True if product_name contains the brand (case-insensitive).

    Primary check: name starts with brand as a whole word.
      'Bosch GBH 2-26' → matches 'bosch', won't match 'boschmann'
    Fallback: brand appears as whole word in first 40 chars.
      Catches occasional reordered titles.
    Supports multi-word brands: 'stanley fatmax', 'bosch pro'.
    """
    name_l  = (product_name or "").strip().lower()
    brand_l = brand.strip().lower()

    # Primary: starts with brand (whole word boundary)
    if name_l.startswith(brand_l):
        rest = name_l[len(brand_l):]
        if not rest or not rest[0].isalnum():
            return True

    # Fallback: whole word anywhere in first 40 chars
    snippet = name_l[:40]
    if re.search(r'\b' + re.escape(brand_l) + r'\b', snippet):
        return True

    return False

# ─── TIERED MARKUP ───────────────────────────────────────────────────────────

@dataclass
class MarkupTier:
    max_vendor_price: Optional[float]   # None = catch-all tier
    markup: float

def load_markup_rules(path: Path) -> List[MarkupTier]:
    """
    Load tiered markup rules from JSON. Example rules.json:
    [
        {"max_vendor_price": 100000,  "markup": 1.25},
        {"max_vendor_price": 500000,  "markup": 1.20},
        {"max_vendor_price": null,    "markup": 1.15}
    ]
    Tiers are sorted ascending; first matching tier is used.
    """
    with open(path) as f:
        data = json.load(f)
    rules = []
    for entry in data:
        max_price = entry.get("max_vendor_price")
        rules.append(MarkupTier(
            float(max_price) if max_price is not None else None,
            float(entry["markup"])
        ))
    rules.sort(key=lambda r: r.max_vendor_price if r.max_vendor_price is not None else float("inf"))
    return rules

def apply_markup(base_price: float, rules: List[MarkupTier]) -> float:
    for tier in rules:
        if tier.max_vendor_price is None or base_price <= tier.max_vendor_price:
            return base_price * tier.markup
    return base_price  # fallback: no markup

# ─── IDR ROUNDING ────────────────────────────────────────────────────────────

def apply_rounding(price: float, mode: Optional[str]) -> int:
    """
    Apply IDR-friendly rounding to final price.

    Modes:
      nearest-100   : round to nearest 100       (e.g. 85,340 → 85,300)
      nearest-500   : round to nearest 500       (e.g. 85,340 → 85,500)
      nearest-1000  : round to nearest 1,000     (e.g. 85,340 → 85,000)
      charm-900     : nearest 1000 minus 100     (e.g. 85,340 → 84,900)
      charm-990     : nearest 1000 minus 10      (e.g. 85,340 → 84,990)
      none/unset    : standard Python round()
    """
    if not mode or mode == "none":
        return round(price)
    base1000 = round(price / 1000) * 1000
    if mode == "nearest-100":  return round(price / 100) * 100
    if mode == "nearest-500":  return round(price / 500) * 500
    if mode == "nearest-1000": return base1000
    if mode == "charm-900":    return max(base1000 - 100, 0)
    if mode == "charm-990":    return max(base1000 - 10, 0)
    return round(price)

# ─── SHOPEE XML AUTO-FIX ─────────────────────────────────────────────────────

# Shopee exports use snake_case activePane values which are invalid per OOXML spec.
# openpyxl rejects these with a ValueError. We patch them before loading.
_PANE_FIXES = {
    'activePane="bottom_left"':  'activePane="bottomLeft"',
    'activePane="bottom_right"': 'activePane="bottomRight"',
    'activePane="top_left"':     'activePane="topLeft"',
    'activePane="top_right"':    'activePane="topRight"',
}

def load_workbook_safe(path: Path):
    """Load workbook, transparently fixing Shopee's invalid XML if needed."""
    try:
        return openpyxl.load_workbook(path)
    except ValueError:
        pass
    tmp = Path("/tmp") / f"_pu_fixed_{path.name}"
    with zipfile.ZipFile(path, "r") as zin, \
         zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                for bad, good in _PANE_FIXES.items():
                    text = text.replace(bad, good)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    wb = openpyxl.load_workbook(tmp)
    tmp.unlink()
    return wb

# ─── SHEET RESOLUTION ────────────────────────────────────────────────────────

def resolve_sheet(wb, profile: dict, sheet_name: Optional[str]):
    """
    Return the correct worksheet from a workbook.

    Priority:
    1. --sheet name provided → use it (error if not found)
    2. Single sheet → use it directly
    3. Multiple sheets → find the first one whose header row contains
       the expected name_col or mpn_col (handles workbooks with
       instruction/summary sheets before the data sheet)
    """
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            sys.exit(
                f"ERROR: Sheet '{sheet_name}' not found.\n"
                f"Available sheets: {', '.join(wb.sheetnames)}"
            )
        return wb[sheet_name]

    if len(wb.sheetnames) == 1:
        return wb.active

    # Auto-detect: find sheet whose header row contains a known column
    header_row   = profile["header_row"]
    target_cols  = {
        c.lower() for c in
        ([profile["mpn_col"]] if profile["mpn_col"] else []) +
        [profile["name_col"]] +
        profile["price_cols"]
    }
    for name in wb.sheetnames:
        ws      = wb[name]
        headers = {
            str(ws.cell(header_row, c).value or "").strip().lower()
            for c in range(1, ws.max_column + 1)
        }
        if target_cols & headers:   # any overlap → this is the data sheet
            return ws

    # Fallback: active sheet (let column resolver surface the mismatch)
    print(f"  [WARN] Could not auto-detect data sheet from: {', '.join(wb.sheetnames)} — using active sheet.")
    return wb.active


# ─── VENDOR CSV ──────────────────────────────────────────────────────────────

def load_vendor_prices(csv_path: Path) -> Dict[str, float]:
    """Returns {normalized_mpn: price}. First occurrence wins on duplicates."""
    prices: Dict[str, float] = {}
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader  = csv.DictReader(f)
        headers = [h.lower().strip() for h in (reader.fieldnames or [])]
        if CSV_MPN_COL not in headers or CSV_PRICE_COL not in headers:
            sys.exit(
                f"ERROR: Vendor CSV must have '{CSV_MPN_COL}' and '{CSV_PRICE_COL}' columns.\n"
                f"Found: {', '.join(headers)}"
            )
        for row in reader:
            mpn   = row.get(CSV_MPN_COL, "").strip()
            price = row.get(CSV_PRICE_COL, "").strip()
            if not mpn or not price:
                continue
            try:
                price_val = float(re.sub(r"[,\s]", "", price))
            except ValueError:
                continue
            key = normalize_mpn(mpn)
            if key not in prices:
                prices[key] = price_val
    return prices

# ─── COLUMN RESOLUTION ───────────────────────────────────────────────────────

def build_col_map(ws, header_row: int) -> Dict[str, int]:
    """Maps header cell value → 1-based column index."""
    col_map: Dict[str, int] = {}
    for col_idx, cell in enumerate(ws[header_row], start=1):
        val = str(cell.value or "").strip()
        if val:
            col_map[val] = col_idx
    return col_map

def _resolve_col(name: str, col_map: Dict[str, int]) -> Optional[int]:
    """Find column index by name or alias (case-insensitive)."""
    col_map_lower = {k.lower(): v for k, v in col_map.items()}
    candidates = [name] + COLUMN_ALIASES.get(name, [])
    for c in candidates:
        idx = col_map_lower.get(c.lower())
        if idx is not None:
            return idx
    return None

def resolve_columns(col_map: Dict[str, int], profile: dict, marketplace: str):
    errors = []

    name_col_idx = _resolve_col(profile["name_col"], col_map)
    if not name_col_idx:
        errors.append(f"  Name column '{profile['name_col']}' not found.")

    mpn_col_idx = None
    if profile["mpn_col"]:
        mpn_col_idx = _resolve_col(profile["mpn_col"], col_map)
        if not mpn_col_idx:
            print(f"  [WARN] MPN column '{profile['mpn_col']}' not found — falling back to title extraction.")

    price_col_indices: Dict[str, int] = {}
    for pc in profile["price_cols"]:
        idx = _resolve_col(pc, col_map)
        if not idx:
            errors.append(f"  Price column '{pc}' not found.")
        else:
            price_col_indices[pc] = idx

    if errors:
        print(f"\nERROR: Column mismatch for '{marketplace}':")
        for e in errors:
            print(e)
        print(f"\nAvailable columns: {', '.join(col_map.keys())}")
        sys.exit(1)

    return name_col_idx, mpn_col_idx, price_col_indices

# ─── MAIN UPDATE ─────────────────────────────────────────────────────────────

def update_excel(
    marketplace:       str,
    excel_path:        Path,
    vendor_prices:     Dict[str, float],
    markup:            float,
    markup_rules_path: Optional[Path],
    rounding:          Optional[str],
    brand:             Optional[str],
    dry_run:           bool,
    sheet_name:        Optional[str] = None,
) -> dict:
    profile           = MARKETPLACE_PROFILES[marketplace]
    cleaned_vendor_map = {clean_mpn(k): k for k in vendor_prices}

    markup_rules: Optional[List[MarkupTier]] = None
    if markup_rules_path:
        markup_rules = load_markup_rules(markup_rules_path)

    wb = load_workbook_safe(excel_path)
    ws = resolve_sheet(wb, profile, sheet_name)

    col_map = build_col_map(ws, profile["header_row"])
    name_col_idx, mpn_col_idx, price_col_indices = resolve_columns(col_map, profile, marketplace)

    stats = {
        "updated":       0,
        "unchanged":     0,
        "not_found":     0,   # SKU present but not in vendor CSV
        "flagged":       0,   # price change exceeds MAX_PRICE_CHANGE_PCT
        "no_mpn":        0,   # couldn't identify MPN at all
        "skipped_brand": 0,   # filtered out by --brand
    }
    log_rows = []

    for row in ws.iter_rows(min_row=profile["data_start"], max_row=ws.max_row):
        if all(cell.value is None for cell in row):
            continue

        product_name = str(row[name_col_idx - 1].value or "")
        raw_sku      = str(row[mpn_col_idx - 1].value or "") if mpn_col_idx else ""

        # ── Brand filter ──
        if brand and not brand_matches(product_name, brand):
            stats["skipped_brand"] += 1
            continue

        # ── Resolve MPN ──
        # Priority: dedicated SKU column (exact → fuzzy) → title extraction
        matched_mpn          = None
        mpn_source           = ""
        had_sku_not_in_csv   = False

        if mpn_col_idx and raw_sku:
            # Exact match
            key = normalize_mpn(raw_sku)
            if key in vendor_prices:
                matched_mpn = key
                mpn_source  = "sku_col"
            else:
                # Fuzzy match (strip symbols)
                cleaned = clean_mpn(key)
                if cleaned in cleaned_vendor_map:
                    matched_mpn = cleaned_vendor_map[cleaned]
                    mpn_source  = "sku_col_fuzzy"
                else:
                    had_sku_not_in_csv = True

        if not matched_mpn and product_name:
            matched_mpn = extract_mpn_from_title(product_name, cleaned_vendor_map)
            if matched_mpn:
                mpn_source = "title_extract"

        product_label = product_name[:60]

        # ── No match ──
        if not matched_mpn:
            if had_sku_not_in_csv:
                stats["not_found"] += 1
                log_rows.append({
                    "product": product_label, "sku": raw_sku, "mpn_source": "sku_col",
                    "price_col": "", "old_price": "", "new_price": "",
                    "status": "NOT_FOUND", "note": "SKU present but not in vendor CSV",
                })
            else:
                stats["no_mpn"] += 1
                log_rows.append({
                    "product": product_label, "sku": "", "mpn_source": "",
                    "price_col": "", "old_price": "", "new_price": "",
                    "status": "NO_MPN", "note": "Could not identify MPN",
                })
            continue

        # ── Compute final price ──
        base_price  = vendor_prices[matched_mpn]
        raw_price   = apply_markup(base_price, markup_rules) if markup_rules else base_price * markup
        final_price = apply_rounding(raw_price, rounding)

        # ── Update each price column ──
        for price_col_name, price_col_idx in price_col_indices.items():
            cell = row[price_col_idx - 1]
            try:
                old_price = float(cell.value or 0)
            except (ValueError, TypeError):
                old_price = 0

            if abs(final_price - old_price) < 1:
                stats["unchanged"] += 1
                log_rows.append({
                    "product": product_label, "sku": matched_mpn, "mpn_source": mpn_source,
                    "price_col": price_col_name, "old_price": old_price, "new_price": final_price,
                    "status": "UNCHANGED", "note": "",
                })
                continue

            # Sanity check: large price swings
            if MAX_PRICE_CHANGE_PCT > 0 and old_price > 0:
                change_pct = abs((final_price - old_price) / old_price) * 100
                if change_pct > MAX_PRICE_CHANGE_PCT:
                    note = f"Change {change_pct:.1f}% > limit {MAX_PRICE_CHANGE_PCT}%"
                    stats["flagged"] += 1
                    if not dry_run:
                        cell.fill = FLAGGED_FILL
                    log_rows.append({
                        "product": product_label, "sku": matched_mpn, "mpn_source": mpn_source,
                        "price_col": price_col_name, "old_price": old_price, "new_price": final_price,
                        "status": "FLAGGED", "note": note,
                    })
                    continue

            direction = "▲" if final_price > old_price else "▼"
            print(f"  [{direction}] {product_label[:38]:<38} | {matched_mpn:<12} | {old_price:>10,.0f} → {final_price:>10,.0f}")

            if not dry_run:
                cell.value = final_price
                cell.fill  = UPDATED_FILL

            stats["updated"] += 1
            log_rows.append({
                "product": product_label, "sku": matched_mpn, "mpn_source": mpn_source,
                "price_col": price_col_name, "old_price": old_price, "new_price": final_price,
                "status": "DRY_RUN" if dry_run else "UPDATED", "note": "",
            })

    # ── Save output ──
    output_path = None
    if not dry_run:
        brand_slug  = f"_{brand.lower().replace(' ', '-')}" if brand else ""
        ts          = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = excel_path.parent / f"{excel_path.stem}{brand_slug}_updated_{ts}{excel_path.suffix}"
        wb.save(output_path)
        print(f"\n  Saved → {output_path.name}")
    else:
        print("\n  (Dry run — no file written)")

    return {
        "stats":       stats,
        "log":         log_rows,
        "output_path": output_path,   # None when dry_run=True — callers must check
        "dry_run":     dry_run,
    }

# ─── CLI ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Update marketplace Excel prices from vendor CSV",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
examples:
  python update_marketplace_prices.py --marketplace tiktok --excel tiktok.xlsx --csv vendor.csv
  python update_marketplace_prices.py --marketplace shopee --excel shopee.xlsx --csv bosch.csv --brand bosch --markup 1.15
  python update_marketplace_prices.py --marketplace blibli --excel blibli.xlsx --csv vendor.csv --markup-rules rules.json --rounding charm-990 --dry-run

markup rules JSON format (rules.json):
  [
    {"max_vendor_price": 100000, "markup": 1.25},
    {"max_vendor_price": 500000, "markup": 1.20},
    {"max_vendor_price": null,   "markup": 1.15}
  ]
        """
    )
    parser.add_argument("--marketplace",  required=True, choices=MARKETPLACE_PROFILES.keys())
    parser.add_argument("--excel",        required=True, help="Path to marketplace Excel file")
    parser.add_argument("--csv",          required=True, help="Path to vendor pricelist CSV")
    parser.add_argument("--brand",        default=None,  help="Filter by brand name, e.g. --brand bosch")
    parser.add_argument("--markup",       type=float, default=1.0,
                        help="Price multiplier e.g. 1.15 for +15%% margin (default: 1.0)")
    parser.add_argument("--markup-rules", type=Path, default=None,
                        help="JSON file with tiered markup rules (overrides --markup)")
    parser.add_argument("--rounding",     default=None,
                        choices=["nearest-100", "nearest-500", "nearest-1000", "charm-900", "charm-990"],
                        help="IDR rounding mode for final prices")
    parser.add_argument("--sheet",        default=None,
                        help="Sheet name to update (auto-detected if omitted)")
    parser.add_argument("--dry-run",      action="store_true", help="Preview changes, no file written")
    parser.add_argument("--log",          help="Save update log to this CSV path")
    args = parser.parse_args()

    excel_path = Path(args.excel)
    csv_path   = Path(args.csv)

    if not excel_path.exists():      sys.exit(f"ERROR: Excel not found: {excel_path}")
    if not csv_path.exists():        sys.exit(f"ERROR: CSV not found: {csv_path}")
    if args.markup_rules and not args.markup_rules.exists():
        sys.exit(f"ERROR: Markup rules file not found: {args.markup_rules}")

    profile = MARKETPLACE_PROFILES[args.marketplace]

    print(f"\n{'='*58}")
    print(f"  Marketplace : {profile['label']}")
    print(f"  Excel       : {excel_path.name}")
    print(f"  Vendor CSV  : {csv_path.name}")
    print(f"  Brand       : {args.brand.upper() if args.brand else 'ALL (no filter)'}")
    if args.markup_rules:
        print(f"  Markup      : tiered rules ({args.markup_rules.name})")
    else:
        print(f"  Markup      : x{args.markup}" + (" — ⚠ no margin applied" if args.markup == 1.0 else ""))
    if args.sheet:
        print(f"  Sheet       : {args.sheet}")
    if args.rounding:
        print(f"  Rounding    : {args.rounding}")
    print(f"  Mode        : {'DRY RUN' if args.dry_run else 'LIVE'}")
    print(f"{'='*58}\n")

    vendor_prices = load_vendor_prices(csv_path)
    print(f"Loaded {len(vendor_prices)} MPNs from vendor CSV.\n")

    result = update_excel(
        args.marketplace, excel_path, vendor_prices,
        args.markup, args.markup_rules, args.rounding,
        args.brand, args.dry_run, args.sheet,
    )
    stats = result["stats"]

    print(f"\n{'='*58}")
    print(f"  SUMMARY {'(DRY RUN) ' if args.dry_run else ''}")
    print(f"{'='*58}")
    if args.brand:
        total_skipped = stats["skipped_brand"]
        print(f"  Brand scope : {args.brand.upper()} ({total_skipped} other-brand rows skipped)")
    print(f"  Updated     : {stats['updated']}")
    print(f"  Unchanged   : {stats['unchanged']}")
    print(f"  Not found   : {stats['not_found']}  (SKU present but missing from vendor CSV)")
    print(f"  Flagged     : {stats['flagged']}  (>{MAX_PRICE_CHANGE_PCT}% change, review manually)")
    print(f"  No MPN      : {stats['no_mpn']}  (couldn't identify MPN)")

    if args.log:
        pd.DataFrame(result["log"]).to_csv(args.log, index=False)
        print(f"\n  Log saved → {args.log}")
    print()


if __name__ == "__main__":
    main()