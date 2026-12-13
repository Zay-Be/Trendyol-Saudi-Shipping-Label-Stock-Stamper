"""
CLI runner for Shipping Label Stock & Pick-List PDF Stamper.
Usage:
    python cli.py --pdf labels.pdf --orders orders.csv --sort sku_most_units
"""

import argparse
import os
from label_stamper import (
    load_orders_from_csv_or_excel,
    load_sku_map_file,
    stamp_stock_on_uploaded_label_pdf,
)


def main():
    parser = argparse.ArgumentParser(description="Stamp warehouse stock codes & pick quantities onto shipping label PDFs.")
    parser.add_argument("--pdf", required=True, help="Path to carrier shipping labels PDF (100x150mm).")
    parser.add_argument("--orders", required=True, help="Path to orders CSV or XLSX file.")
    parser.add_argument("--sku-map", default="", help="Optional CSV/XLSX mapping marketplace_sku -> warehouse_sku.")
    parser.add_argument("--position", default="top_left", choices=["top_left", "top_center", "top_right", "bottom", "bottom_right"])
    parser.add_argument("--sort", default="sku_most_units", choices=["original", "sku_most_units", "sku_asc", "sku_desc", "single_first", "multi_first", "order_asc", "courier_sku"])
    parser.add_argument("--width-cm", type=float, default=2.8, help="Stamp box width in cm (default: 2.8).")
    parser.add_argument("--max-height-cm", type=float, default=1.4, help="Stamp box max height in cm (default: 1.4).")
    parser.add_argument("--font-pt", type=float, default=9.0, help="Font size in points (default: 9.0).")
    parser.add_argument("--out-dir", default="stamped_output", help="Output folder for stamped PDF.")
    args = parser.parse_args()

    packages = load_orders_from_csv_or_excel(args.orders)
    sku_map = load_sku_map_file(args.sku_map) if args.sku_map else {}

    out_pdf, total_pages, matched, unmatched, _, reasons, _ = stamp_stock_on_uploaded_label_pdf(
        src_pdf_path=args.pdf,
        packages=packages,
        sku_map=sku_map,
        position=args.position,
        width_cm=args.width_cm,
        max_height_cm=args.max_height_cm,
        font_pt=args.font_pt,
        sort_mode=args.sort,
        out_dir=os.path.abspath(args.out_dir),
    )
    print(f"Done! Output: {out_pdf}")
    print(f"Total Pages: {total_pages} | Matched & Stamped: {matched} | Unmatched: {len(unmatched)}")
    for r in reasons[:15]:
        print(" -", r)


if __name__ == "__main__":
    main()
