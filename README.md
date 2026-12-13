# Shipping Label Stock & Pick-List PDF Stamper

A fast, zero-bloat Python utility that stamps warehouse **Stock Codes (SKUs)**, **Bin Locations**, and **Pick Quantities** directly onto `100x150mm` (`4x6"`) thermal shipping label PDFs (Trendyol, JoyExpress, Aramex, SMSA, etc.) using a **pure-Python vector PDF overlay** (sharp, searchable text with zero ReportLab or system-font dependencies).

## Key Features
- **Pure-Python Vector Overlay (`PDF 1.4`):** Generates crisp vector text boxes in memory and merges them cleanly onto carrier labels without pixelation or SKU cutoff.
- **Exact Package / AWB Matching:** Matches each PDF label strictly by its shipment tracking / AWB / package ID so multi-package orders never get mislabeled.
- **Continuation Page Protection:** Detects 2-page carrier labels (such as JoyExpress overflow item pages), marks Page 1 with `PG 1/2`, and keeps Page 2 unstamped and paired behind Page 1 even when sorting.
- **Warehouse Batch Sorting:** Reorders output pages by `sku_most_units` (highest-volume SKU batches first), `single_first`, `multi_first`, `sku_asc`, `courier_sku`, or `original`.

## Installation
```bash
pip install -r requirements.txt
```

## Quick CLI Usage
```bash
python cli.py --pdf sample_labels.pdf --orders sample_orders.csv --sort sku_most_units
```

## Python API Usage
```python
from label_stamper import (
    load_orders_from_csv_or_excel,
    load_sku_map_file,
    stamp_stock_on_uploaded_label_pdf,
)

packages = load_orders_from_csv_or_excel("sample_orders.csv")
sku_map = load_sku_map_file("sample_sku_map.csv")

out_pdf, pages, matched, unmatched, _, reasons, _ = stamp_stock_on_uploaded_label_pdf(
    src_pdf_path="sample_labels.pdf",
    packages=packages,
    sku_map=sku_map,
    position="top_left",
    sort_mode="sku_most_units",
)
print("Stamped PDF saved to:", out_pdf)
```
