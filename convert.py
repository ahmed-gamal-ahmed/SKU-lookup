"""Convert an Excel product sheet (data.xlsx) into a minified products.json map."""

from __future__ import annotations

import json
import math
import sys
from pathlib import Path

import pandas as pd


DEFAULT_INPUT = Path("data.xlsx")
DEFAULT_OUTPUT = Path("products.json")
REQUIRED_COLUMNS = ("Product Name", "WAC", "Sku")


def clean_wac(value: object) -> float | str | None:
    """Normalize WAC by replacing commas with dots and rounding to 4 decimals.

    Falls back to a stripped string for non-numeric values, or None if missing.
    """
    if pd.isna(value):
        return None

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        num = float(value)
        return round(num, 4) if math.isfinite(num) else None

    raw = str(value).strip()
    if not raw:
        return None

    normalized = raw.replace(",", ".")
    try:
        num = float(normalized)
    except ValueError:
        return raw

    if not math.isfinite(num):
        return raw

    return round(num, 4)


def convert_excel_to_json(input_path: Path, output_path: Path) -> None:
    """Read Excel SKU data and export a compact O(1) lookup JSON dictionary."""
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    df = pd.read_excel(input_path, dtype={"Sku": str})
    df.columns = [str(col).strip() for col in df.columns]

    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns in {input_path}: {', '.join(missing)}")

    products: dict[str, dict[str, object]] = {}
    skipped_empty_sku = 0
    duplicate_skus = 0

    for row in df[list(REQUIRED_COLUMNS)].itertuples(index=False, name=None):
        product_name_raw, wac_raw, sku_raw = row

        if pd.isna(sku_raw):
            skipped_empty_sku += 1
            continue

        sku = str(sku_raw).strip().upper()
        if not sku:
            skipped_empty_sku += 1
            continue

        if sku in products:
            duplicate_skus += 1

        product_name = "" if pd.isna(product_name_raw) else str(product_name_raw).strip()
        wac = clean_wac(wac_raw)

        products[sku] = {
            "n": product_name,
            "w": wac,
        }

    with output_path.open("w", encoding="utf-8") as fh:
        json.dump(products, fh, separators=(",", ":"), ensure_ascii=False)

    size_mb = output_path.stat().st_size / (1024 * 1024)
    print(f"Rows read: {len(df):,}")
    print(f"Unique SKUs exported: {len(products):,}")
    if skipped_empty_sku:
        print(f"Skipped rows (empty SKU): {skipped_empty_sku:,}")
    if duplicate_skus:
        print(f"Duplicate SKUs overwritten: {duplicate_skus:,}")
    print(f"Output written to {output_path} ({size_mb:.2f} MB)")


def main() -> int:
    """CLI entry point."""
    input_path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_INPUT
    output_path = Path(sys.argv[2]) if len(sys.argv) > 2 else DEFAULT_OUTPUT

    try:
        convert_excel_to_json(input_path, output_path)
    except Exception as exc:  # noqa: BLE001
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
