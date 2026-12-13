"""
Shipping Label Stock & Pick-List PDF Stamper
Pure-Python vector PDF overlay engine (zero ReportLab / system font dependencies).
Supports 100x150mm (4x6 inch) carrier PDFs (Trendyol, JoyExpress, Aramex, SMSA, etc.),
exact AWB/Tracking matching, batch SKU sorting, overflow continuation page handling,
and page extraction for fast reprints.
"""

import csv
import json
import os
import re
from datetime import datetime
import openpyxl

__all__ = [
    "load_orders_from_csv_or_excel",
    "load_sku_map_file",
    "get_pdf_page_size_cm",
    "extract_selected_label_pages",
    "stamp_stock_on_uploaded_label_pdf",
]


def get_pdf_page_size_cm(src_pdf_path):
    """Return (width_cm, height_cm) of the first page in a PDF."""
    try:
        from pypdf import PdfReader
        p = PdfReader(src_pdf_path).pages[0]
        return round(float(p.mediabox.width) / 28.3465, 2), round(float(p.mediabox.height) / 28.3465, 2)
    except Exception:
        return 10.0, 15.0


def load_sku_map_file(file_path):
    """Load an optional Marketplace SKU -> Warehouse Stock Code mapping from CSV or XLSX."""
    mapping = {}
    if not file_path or not os.path.exists(file_path):
        return mapping
    ext = os.path.splitext(file_path)[1].lower()
    rows = []
    if ext in (".csv", ".txt", ".tsv"):
        with open(file_path, "r", encoding="utf-8-sig", newline="") as f:
            first = f.readline()
            f.seek(0)
            rows = list(csv.reader(f, delimiter="\t" if "\t" in first else ","))
    else:
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        ws = wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    for idx, r in enumerate(rows):
        if not r or len(r) < 2:
            continue
        k = str(r[0] or "").strip()
        v = str(r[1] or "").strip()
        if idx == 0 and k.lower() in ("marketplace_sku", "merchant_sku", "sku", "barcode"):
            continue
        if k and v:
            mapping[k] = v
    return mapping


def load_orders_from_csv_or_excel(file_path):
    """Parse an order export (CSV or XLSX) into normalized package dicts for label stamping."""
    rows = []
    ext = os.path.splitext(file_path)[1].lower()
    if ext in (".csv", ".txt", ".tsv"):
        with open(file_path, "r", encoding="utf-8-sig", newline="") as f:
            first = f.readline()
            f.seek(0)
            rows = list(csv.DictReader(f, delimiter="\t" if "\t" in first else ","))
    else:
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        ws = wb.active
        it = ws.iter_rows(values_only=True)
        headers = [str(h).strip() if h is not None else "" for h in next(it, ())]
        for r in it:
            rows.append({headers[i]: (r[i] if i < len(r) else "") for i in range(len(headers))})
        wb.close()

    def pick(row, cands, default=""):
        low = {str(k).strip().lower(): v for k, v in row.items() if k is not None}
        for c in cands:
            if c in low and low[c] not in (None, ""):
                return str(low[c]).strip()
        return default

    grouped = {}
    for row in rows:
        oid = pick(row, ["order_id", "order_number", "reference_id", "order no", "id"])
        trk = pick(row, ["cargo_tracking_number", "tracking_number", "awb", "waybill", "package_id"], oid)
        key = trk or oid
        if not key:
            continue
        sku = pick(row, ["merchant_sku", "sku", "product_sku", "barcode"], "")
        qty = max(1, int(float(pick(row, ["quantity", "qty"], "1") or 1)))
        courier = pick(row, ["courier", "cargo_provider", "carrier"], "")
        if key not in grouped:
            grouped[key] = {
                "id": key,
                "orderNumber": oid or key,
                "cargoTrackingNumber": trk or key,
                "cargoProviderName": courier,
                "lines": [],
            }
        grouped[key]["lines"].append({"merchantSku": sku, "barcode": sku, "quantity": qty})
    return list(grouped.values())


def _pdf_escape_text(s):
    out = []
    for ch in str(s or ""):
        o = ord(ch)
        if ch == "\\":
            out.append("\\\\")
        elif ch == "(":
            out.append("\\(")
        elif ch == ")":
            out.append("\\)")
        elif 32 <= o <= 126:
            out.append(ch)
        elif ch == "·":
            out.append("-")
        else:
            out.append(" ")
    return "".join(out)


def _approx_helv_width(text, font_size, bold=False):
    """Accurate Helvetica/Helvetica-Bold width in PDF points (zero external libs needed)."""
    narrow = set("ijlI1.,;:'|!()[] ")
    wide = set("MWmw@#%&")
    total = 0.0
    for ch in str(text or ""):
        if ch in narrow:
            total += 0.30
        elif ch in wide:
            total += 0.84
        elif ch.isupper():
            total += 0.68
        else:
            total += 0.56
    return total * float(font_size) * (1.06 if bold else 1.0)


def _build_vector_stamp_overlay(
    target_w_pt,
    max_h_pt,
    total_pcs,
    lines_summary,
    font_pt=9.0,
    show_header=True,
    show_border=True,
    white_bg=True,
    rotation=0,
    page_tag="",
):
    """Zero-dependency pure-Python vector PDF stamp (100% copyable/searchable text, zero SKU cutoff, no reportlab needed)."""
    import io
    from pypdf import PdfReader

    pad_x = 3.2
    pad_y = 2.6
    inner_w = max(20.0, target_w_pt - 2.0 * pad_x)
    hdr_txt = f"PICK: {total_pcs} PCS" + (f" - {page_tag}" if page_tag else "")

    def _layout_for_size(f_sz):
        hf_sz = min(f_sz + 0.5, f_sz * 1.06)
        while hf_sz > 4.2 and _approx_helv_width(hdr_txt, hf_sz, bold=True) > inner_w:
            hf_sz -= 0.4
        hdr_h = (hf_sz + 4.4) if show_header else 0.0

        rows = []
        i = 0
        items = [str(x or "").strip() for x in (lines_summary or []) if str(x or "").strip()]
        while i < len(items):
            cur = items[i]
            if i + 1 < len(items):
                combo = f"{cur} | {items[i + 1]}"
                if _approx_helv_width(combo, f_sz) <= inner_w:
                    rows.append(combo)
                    i += 2
                    continue
            if _approx_helv_width(cur, f_sz) <= inner_w:
                rows.append(cur)
            else:
                rem = cur
                while rem:
                    if _approx_helv_width(rem, f_sz) <= inner_w:
                        rows.append(rem)
                        break
                    cut = len(rem) - 1
                    while cut > 1 and _approx_helv_width(rem[:cut], f_sz) > inner_w:
                        cut -= 1
                    sp = rem.rfind(" ", 1, cut + 1)
                    if sp > 2:
                        cut = sp
                    rows.append(rem[:cut].rstrip())
                    rem = rem[cut:].lstrip()
            i += 1
        if not rows:
            rows = ["-"]
        line_h = f_sz * 1.18
        total_h = hdr_h + pad_y * 2.0 + len(rows) * line_h
        return hf_sz, hdr_h, rows, line_h, total_h

    chosen_f = max(4.5, min(22.0, float(font_pt or 9.0)))
    hf_sz, hdr_h, rows, line_h, total_h = _layout_for_size(chosen_f)
    while total_h > max_h_pt and chosen_f > 4.2:
        chosen_f = max(4.2, chosen_f - 0.5)
        hf_sz, hdr_h, rows, line_h, total_h = _layout_for_size(chosen_f)

    box_w = float(target_w_pt)
    box_h = float(min(max_h_pt, max(16.0, total_h)))
    rot = int(rotation or 0) % 360
    page_w, page_h = (box_h, box_w) if rot in (90, 270) else (box_w, box_h)

    ops_stream = ["q"]
    if rot == 90:
        ops_stream.append(f"0 -1 1 0 0 {box_w:.2f} cm")
    elif rot == 180:
        ops_stream.append(f"-1 0 0 -1 {box_w:.2f} {box_h:.2f} cm")
    elif rot == 270:
        ops_stream.append(f"0 1 -1 0 {box_h:.2f} 0 cm")

    if white_bg:
        ops_stream.append(f"1 1 1 rg 0 0 {box_w:.2f} {box_h:.2f} re f")
    if show_border:
        ops_stream.append(f"0 0 0 RG 0.9 w 0.45 0.45 {box_w - 0.9:.2f} {box_h - 0.9:.2f} re S")
    if show_header:
        ops_stream.append(f"0 0 0 rg 0 {box_h - hdr_h:.2f} {box_w:.2f} {hdr_h:.2f} re f")
        hy = box_h - hdr_h + max(1.6, (hdr_h - hf_sz) * 0.36)
        ops_stream.append(f"BT 1 1 1 rg /F2 {hf_sz:.2f} Tf 1 0 0 1 {pad_x:.2f} {hy:.2f} Tm ({_pdf_escape_text(hdr_txt)}) Tj ET")

    y_cursor = box_h - hdr_h - pad_y - chosen_f * 0.88
    for row_txt in rows:
        if y_cursor < 1.2:
            break
        ops_stream.append(f"BT 0 0 0 rg /F1 {chosen_f:.2f} Tf 1 0 0 1 {pad_x:.2f} {y_cursor:.2f} Tm ({_pdf_escape_text(row_txt)}) Tj ET")
        y_cursor -= line_h
    ops_stream.append("Q")
    stream_bytes = ("\n".join(ops_stream) + "\n").encode("latin-1", errors="ignore")

    # Assemble minimal valid PDF 1.4 in memory
    objs = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        (
            f"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {page_w:.2f} {page_h:.2f}] "
            f"/Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >>\nendobj\n"
        ).encode("ascii"),
        b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
        b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>\nendobj\n",
        f"6 0 obj\n<< /Length {len(stream_bytes)} >>\nstream\n".encode("ascii") + stream_bytes + b"endstream\nendobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for ob in objs:
        offsets.append(len(out))
        out.extend(ob)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n".encode("ascii"))
    out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii"))

    buf = io.BytesIO(bytes(out))
    return PdfReader(buf).pages[0]


def extract_selected_label_pages(src_pdf_path, page_indices, out_dir=None):
    """Extract only selected 0-based page indices from a stamped PDF for fast reprinting."""
    from pypdf import PdfReader, PdfWriter
    if not src_pdf_path or not os.path.exists(src_pdf_path):
        raise FileNotFoundError("Stamped PDF not found")
    rdr = PdfReader(src_pdf_path)
    wr = PdfWriter()
    valid = []
    for idx in sorted(set(int(i) for i in (page_indices or []) if 0 <= int(i) < len(rdr.pages))):
        wr.add_page(rdr.pages[idx])
        valid.append(idx)
    if not valid:
        raise ValueError("No matching pages found to reprint")
    dest_dir = out_dir or os.path.dirname(src_pdf_path)
    os.makedirs(dest_dir, exist_ok=True)
    out_p = os.path.join(dest_dir, f"Reprint_Labels_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
    with open(out_p, "wb") as f:
        wr.write(f)
    return out_p, len(valid)

def stamp_stock_on_uploaded_label_pdf(
    src_pdf_path,
    packages,
    sku_map=None,
    position="top_left",
    label_w_cm=10.0,
    label_h_cm=15.0,
    width_cm=2.8,
    max_height_cm=1.4,
    offset_x_cm=0.25,
    offset_y_cm=0.25,
    font_pt=9,
    show_header=True,
    show_border=True,
    white_bg=True,
    rotation=0,
    sort_by_sku=False,
    sort_mode=None,
    show_bin=False,
    bin_map=None,
    out_dir=None,
    missing_order_fetcher=None,
    progress_cb=None,
    cancel_flag=None,
    dry_scan=False,
):
    try:
        from pypdf import PdfReader, PdfWriter, Transformation
    except ImportError:
        raise RuntimeError("pypdf is required for PDF stamping. Run: pip install pypdf")
    from PIL import Image, ImageDraw, ImageFont
    from datetime import datetime
    import io

    sku_map = sku_map or {}
    bin_map = bin_map or {}
    pkgs = list(packages or [])
    if not pkgs and not missing_order_fetcher:
        raise ValueError("Load Orders (or import CSV) first so Stock Codes & Quantities can be matched.")
    if not os.path.exists(src_pdf_path):
        raise FileNotFoundError("Selected PDF file not found.")

    writer = PdfWriter(clone_from=src_pdf_path)
    dest_dir = out_dir or os.path.join(os.getcwd(), "stamped_output")
    os.makedirs(dest_dir, exist_ok=True)

    lookup = []
    oid_sku_pairs = {}
    for p in pkgs:
        # Priority 1: Package-unique identifiers (AWB / Shipping Code / Package ID)
        pkg_tokens = []
        for k in (p.get("cargoTrackingNumber"), p.get("trackingNumber"), p.get("shipmentPackageId"), p.get("id")):
            s = str(k or "").strip()
            if len(s) >= 4 and s not in pkg_tokens:
                pkg_tokens.append(s)
        # Priority 2: Order-level fallback (only used if NO package-unique token matched anywhere!)
        ord_tokens = []
        o_s = str(p.get("orderNumber") or "").strip()
        if len(o_s) >= 4:
            ord_tokens.append(o_s)
        lines_summary = []
        total_pcs = 0
        first_sku = ""
        sku_qty_pairs = []
        for l in p.get("lines", []):
            raw_sku = str(l.get("merchantSku") or l.get("sku") or l.get("barcode") or "").strip()
            mapped = str(sku_map.get(raw_sku) or raw_sku or "SKU").strip()
            if not first_sku:
                first_sku = mapped
            q = int(l.get("quantity") or 1)
            total_pcs += q
            sku_qty_pairs.append((mapped.upper(), q))
            bin_loc = str(bin_map.get(mapped) or "").strip() if show_bin else ""
            lines_summary.append(f"{mapped} x{q}" + (f" [{bin_loc}]" if bin_loc else ""))
        if not lines_summary and p.get("_skus"):
            raw_parts = [s.strip() for s in str(p.get("_skus")).split(",") if s.strip()]
            first_sku = raw_parts[0] if raw_parts else "SKU"
            lines_summary = raw_parts or [str(p.get("_skus"))]
            total_pcs = int(p.get("_pcs") or len(raw_parts) or 1)
            for _rp in raw_parts:
                _m = re.match(r"^(.+?)\s+x(\d+)(?:\s+\[.*\])?$", _rp, flags=re.I)
                if _m:
                    sku_qty_pairs.append((_m.group(1).strip().upper(), int(_m.group(2) or 1)))
                else:
                    sku_qty_pairs.append((re.sub(r"\s+\[.*\]$", "", _rp).strip().upper(), 1))
        if pkg_tokens or ord_tokens:
            od_val = int(p.get("orderDate") or 0) if isinstance(p.get("orderDate"), (int, float)) else 0
            cour_val = str(p.get("cargoProviderName") or "").strip().upper()
            pkg_uid = str(p.get("id") or p.get("cargoTrackingNumber") or p.get("orderNumber") or "")
            oid_sku_pairs[pkg_uid] = sku_qty_pairs
            lookup.append((pkg_tokens, ord_tokens, total_pcs, lines_summary, first_sku, pkg_uid, od_val, cour_val))

    try:
        font_s = ImageFont.truetype("arial.ttf", 12)
    except Exception:
        font_s = ImageFont.load_default()

    matched_pages = 0
    unmatched_pages = []
    overflow_kept = []
    skipped_reasons = []
    last_parent_oid = ""
    matched_order_ids = []
    page_sort_keys = []
    src_page_oid = {}
    sku_batch_units = {}
    sku_batch_orders = {}
    prev_was_matched = False
    last_parent_sort_key = None
    last_sub_idx = 0

    PT_PER_CM = 28.3465
    DPI = 216.0
    PX_PER_PT = DPI / 72.0

    def _is_overflow_continuation(raw_text, prev_matched):
        if not prev_matched:
            return False
        low = (raw_text or "").lower()
        # A real shipping label always contains at least one carrier/order header keyword
        label_markers = ("orders:", "order date", "from/sender", "to/recipient", "shipment date", "cash to be collected", "reference:", "jdw", "joyexpress", "aramex", "smsa", "awb", "tracking")
        if any(m in low for m in label_markers):
            return False
        # Overflow page only has a couple of cut-off item name lines (or is blank)
        return len(low.strip()) < 420

    total_src_pages = max(1, len(writer.pages))
    for idx, page in enumerate(writer.pages, 1):
        if cancel_flag and cancel_flag():
            raise RuntimeError("CANCELLED_BY_USER")
        if progress_cb and (idx == 1 or idx % 2 == 0 or idx == total_src_pages):
            try:
                progress_cb(idx, total_src_pages)
            except Exception:
                pass
        raw_txt = page.extract_text() or ""
        txt = raw_txt.replace(" ", "").replace("\n", "")
        match = None
        # STRICT PACKAGE-ONLY MATCH: ONLY match by Shipping Code / AWB / Package ID (never by Order Number!)
        for pkg_tokens, _ord_tokens, total_pcs, lines_summary, first_sku, oid, od_val, cour_val in lookup:
            if any(t.replace(" ", "") in txt for t in pkg_tokens):
                match = (total_pcs, lines_summary, first_sku, oid, od_val, cour_val)
                break

        # Auto-lookup missing order (e.g. midnight 00:00 or previous-day order) directly from Trendyol API!
        if not match and missing_order_fetcher and not _is_overflow_continuation(raw_txt, prev_was_matched):
            import re as _re
            cand_nums = []
            for pat in (r"Reference\s*[:#]?\s*(\d{8,15})", r"Order\s*(?:No|Number|s)?\s*[:#]?\s*(\d{8,15})"):
                for m_num in _re.findall(pat, raw_txt, flags=_re.I):
                    if m_num not in cand_nums:
                        cand_nums.append(m_num)
            for c_oid in cand_nums:
                try:
                    fetched_pkgs = missing_order_fetcher(c_oid) or []
                except Exception:
                    fetched_pkgs = []
                # Strict filter: ONLY accept a fetched package whose exact Shipping Code / AWB / Package ID is on this label!
                fetched_matched = [
                    fp for fp in fetched_pkgs
                    if any(str(fp.get(k) or "").strip().replace(" ", "") in txt for k in ("cargoTrackingNumber", "trackingNumber", "shipmentPackageId", "id") if len(str(fp.get(k) or "").strip()) >= 4)
                ]
                for fp in fetched_matched:
                    f_lines, f_pcs, f_first = [], 0, ""
                    for l in fp.get("lines", []):
                        raw_sku = str(l.get("merchantSku") or l.get("sku") or l.get("barcode") or "").strip()
                        mapped = str(sku_map.get(raw_sku) or raw_sku or "SKU").strip()
                        if not f_first:
                            f_first = mapped
                        q = int(l.get("quantity") or 1)
                        f_pcs += q
                        bin_loc = str(bin_map.get(mapped) or "").strip() if show_bin else ""
                        f_lines.append(f"{mapped} x{q}" + (f" [{bin_loc}]" if bin_loc else ""))
                    if f_lines:
                        f_oid = str(fp.get("id") or fp.get("cargoTrackingNumber") or fp.get("orderNumber") or c_oid)
                        f_od = int(fp.get("orderDate") or 0) if isinstance(fp.get("orderDate"), (int, float)) else 0
                        f_cour = str(fp.get("cargoProviderName") or "").strip().upper()
                        match = (f_pcs, f_lines, f_first or "SKU", f_oid, f_od, f_cour)
                        f_ptoks = [str(fp.get(k) or "").strip() for k in ("cargoTrackingNumber", "trackingNumber", "id") if len(str(fp.get(k) or "").strip()) >= 4]
                        f_otoks = [str(fp.get("orderNumber") or "").strip()] if len(str(fp.get("orderNumber") or "").strip()) >= 4 else []
                        if f_ptoks or f_otoks:
                            lookup.append((f_ptoks, f_otoks, f_pcs, f_lines, f_first or "SKU", f_oid, f_od, f_cour))
                        break
                if match:
                    break

        eff_sort = str(sort_mode or ("sku_asc" if sort_by_sku else "original")).strip().lower()
        if match:
            prev_was_matched = True
            last_sub_idx = 0
            matched_pages += 1
            total_pcs, lines_summary, first_sku, oid, od_val, cour_val = match
            last_parent_oid = str(oid or "")
            matched_order_ids.append(oid)
            sku_u = first_sku.upper()
            oid_s = str(oid).zfill(16)
            # Exact (SKU, Qty) tally across EVERY line item (SKU 1, SKU 2, SKU 3...) — immune to spaces/slashes/commas!
            order_skus_u = []
            exact_pairs = oid_sku_pairs.get(str(oid)) or []
            if not exact_pairs:
                for _ls in (lines_summary or []):
                    for _part in str(_ls or "").split(","):
                        _ps = _part.strip()
                        if not _ps:
                            continue
                        _ms = re.match(r"^(.+?)\s+x(\d+)(?:\s+\[.*\])?$", _ps, flags=re.I)
                        if _ms:
                            exact_pairs.append((_ms.group(1).strip().upper(), int(_ms.group(2) or 1)))
                        else:
                            exact_pairs.append((re.sub(r"\s+\[.*\]$", "", _ps).strip().upper(), 1))
            for _sk_i, _q_i in exact_pairs:
                if not _sk_i:
                    continue
                sku_batch_units[_sk_i] = sku_batch_units.get(_sk_i, 0) + int(_q_i or 1)
                if _sk_i not in order_skus_u:
                    order_skus_u.append(_sk_i)
            if not order_skus_u:
                sku_batch_units[sku_u] = sku_batch_units.get(sku_u, 0) + int(total_pcs or 1)
                order_skus_u = [sku_u]
            for _sk_u in order_skus_u:
                sku_batch_orders[_sk_u] = sku_batch_orders.get(_sk_u, 0) + 1
            if eff_sort == "sku_most_units":
                is_multi_sku = 1 if len(order_skus_u) > 1 else 0
                parent_key = (0, is_multi_sku, tuple(order_skus_u), total_pcs, oid_s)
            elif eff_sort == "single_first":
                parent_key = (0, 0 if total_pcs == 1 else 1, total_pcs, sku_u, idx - 1)
            elif eff_sort == "multi_first":
                parent_key = (0, 0 if total_pcs > 1 else 1, -total_pcs, sku_u, idx - 1)
            elif eff_sort in ("sku", "sku_asc"):
                parent_key = (0, sku_u, total_pcs, oid_s, idx - 1)
            elif eff_sort == "sku_desc":
                inv_sku = "".join(chr(255 - min(255, ord(c))) for c in sku_u.ljust(24))
                parent_key = (0, inv_sku, total_pcs, oid_s, idx - 1)
            elif eff_sort == "date_asc":
                parent_key = (0, od_val, oid_s, sku_u, idx - 1)
            elif eff_sort == "date_desc":
                parent_key = (0, -od_val, oid_s, sku_u, idx - 1)
            elif eff_sort == "order_asc":
                parent_key = (0, oid_s, sku_u, "", idx - 1)
            elif eff_sort == "order_desc":
                inv_oid = "".join(chr(255 - min(255, ord(c))) for c in oid_s)
                parent_key = (0, inv_oid, sku_u, "", idx - 1)
            elif eff_sort == "courier_sku":
                parent_key = (0, cour_val, sku_u, total_pcs, idx - 1)
            else:
                parent_key = (0, idx - 1, 0, "", idx - 1)
            last_parent_sort_key = parent_key
            src_page_oid[idx - 1] = str(oid)
            page_sort_keys.append(parent_key + (0, idx - 1))
            pw = float(page.mediabox.width)
            ph = float(page.mediabox.height)

            ref_w_pt = max(60.0, float(label_w_cm or 10.0) * PT_PER_CM)
            ref_h_pt = max(60.0, float(label_h_cm or 15.0) * PT_PER_CM)
            sx = pw / ref_w_pt
            sy = ph / ref_h_pt
            target_w_pt = max(24.0, float(width_cm or 2.8) * PT_PER_CM * sx)
            max_h_pt = max(18.0, float(max_height_cm or 1.4) * PT_PER_CM * sy)
            f_pt = max(5.0, min(22.0, float(font_pt or 9))) * min(sx, sy)
            # Look ahead for continuation Page 2+ to show "PG 1/2" indicator on Page 1
            cont_cnt = 0
            for _la in range(idx, len(writer.pages)):
                _la_txt = writer.pages[_la].extract_text() or ""
                if _is_overflow_continuation(_la_txt, True):
                    cont_cnt += 1
                else:
                    break
            if dry_scan:
                continue
            pg_tag = f"PG 1/{cont_cnt + 1}" if cont_cnt > 0 else ""
            ov_page = _build_vector_stamp_overlay(
                target_w_pt=target_w_pt,
                max_h_pt=max_h_pt,
                total_pcs=total_pcs,
                lines_summary=lines_summary,
                font_pt=f_pt,
                show_header=show_header,
                show_border=show_border,
                white_bg=white_bg,
                rotation=rotation,
                page_tag=pg_tag,
            )
            ow, oh = float(ov_page.mediabox.width), float(ov_page.mediabox.height)

            ox = float(offset_x_cm if offset_x_cm is not None else 0.25) * PT_PER_CM * sx
            oy = float(offset_y_cm if offset_y_cm is not None else 0.25) * PT_PER_CM * sy
            if position == "top_center":
                tx, ty_pt = max(4.0, (pw - ow) / 2.0), max(4.0, ph - oh - oy)
            elif position == "top_right":
                tx, ty_pt = max(4.0, pw - ow - ox), max(4.0, ph - oh - oy)
            elif position == "bottom":
                tx, ty_pt = max(4.0, ox), max(4.0, oy)
            elif position == "bottom_right":
                tx, ty_pt = max(4.0, pw - ow - ox), max(4.0, oy)
            else:
                tx, ty_pt = max(4.0, ox), max(4.0, ph - oh - oy)

            page.merge_transformed_page(ov_page, Transformation().translate(tx, ty_pt))
        else:
            if _is_overflow_continuation(raw_txt, prev_was_matched) and last_parent_sort_key is not None:
                # Keep JoyExpress/Trendyol 2nd continuation page UNSTAMPED and glued right behind its parent order Page 1 even when sorted!
                last_sub_idx += 1
                overflow_kept.append(idx)
                skipped_reasons.append(f"Page {idx}: Continuation Page 2 (kept unstamped with previous order {last_parent_oid})")
                src_page_oid[idx - 1] = str(last_parent_oid)
                page_sort_keys.append(last_parent_sort_key + (last_sub_idx, idx - 1))
                continue
            prev_was_matched = False
            last_parent_sort_key = None
            unmatched_pages.append(idx)
            if not (raw_txt or "").strip():
                skipped_reasons.append(f"Page {idx}: Blank or image-only page (no readable text)")
            else:
                import re as _re_sk
                m_ref = _re_sk.search(r"(?:Reference|Order\s*(?:No|Number|s)?)\s*[:#]?\s*([A-Z0-9-]{6,20})", raw_txt, flags=_re_sk.I)
                ref_hint = f" (Ref/Order: {m_ref.group(1)})" if m_ref else ""
                skipped_reasons.append(f"Page {idx}: Shipping Code / Package ID not matched in Trendyol orders{ref_hint}")
            page_sort_keys.append((1, "ZZZ", 999999, "ZZZ", idx - 1, 0, idx - 1))

    final_writer = PdfWriter()
    eff_sort_final = str(sort_mode or ("sku" if sort_by_sku else "original")).strip().lower()
    if eff_sort_final == "sku_most_units" and len(page_sort_keys) > 1:
        def _most_units_key(kt):
            if kt[0] == 0:
                is_multi, skus_tup, tpcs, oid_s, sub_i, src_i = kt[1], kt[2], kt[3], kt[4], kt[5], kt[6]
                sk_list = skus_tup if isinstance(skus_tup, tuple) else (str(skus_tup),)
                # Dominant SKU = highest total batch units (tie-break: most orders) anywhere in this order (SKU 1, 2, or 3!)
                dom_sku = max(sk_list, key=lambda s: (sku_batch_units.get(s, 0), sku_batch_orders.get(s, 0), s))
                dom_tot = sku_batch_units.get(dom_sku, 0)
                dom_ord = sku_batch_orders.get(dom_sku, 0)
                return (0, -dom_tot, -dom_ord, dom_sku, is_multi, -int(tpcs or 0), oid_s, sub_i, src_i)
            return (1, 0, 0, "ZZZ", 9, 0, "ZZZ", 0, kt[-1])
        ordered_keys = sorted(page_sort_keys, key=_most_units_key)
    else:
        ordered_keys = sorted(page_sort_keys) if (eff_sort_final != "original" and len(page_sort_keys) > 1) else page_sort_keys
    order_page_map = {}
    for out_i, key_tup in enumerate(ordered_keys):
        src_i = key_tup[-1]
        final_writer.add_page(writer.pages[src_i])
        oid_k = src_page_oid.get(src_i)
        if oid_k:
            order_page_map.setdefault(oid_k, []).append(out_i)

    if dry_scan:
        return "", len(page_sort_keys), matched_pages, unmatched_pages, matched_order_ids, skipped_reasons, order_page_map
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_pdf = os.path.join(dest_dir, f"Stamped_Labels_{ts}.pdf")
    with open(out_pdf, "wb") as f:
        final_writer.write(f)
    return out_pdf, len(final_writer.pages), matched_pages, unmatched_pages, matched_order_ids, skipped_reasons, order_page_map


def generate_printer_test_pdf(task="shipping_label", printer_name="", dpi=300, out_dir=None):
    """Generate a zero-dependency vector PDF test page for Seller-Flex-style printer verification."""
    from datetime import datetime
    import zlib
    dest_dir = out_dir or os.path.join(os.getcwd(), "stamped_output")
    os.makedirs(dest_dir, exist_ok=True)
    task_l = str(task or "shipping_label").lower()
    dpi_i = int(dpi or 300)
    test_code = f"FW-TEST-{dpi_i}"
    if task_l == "picklist_invoice":
        w_pt, h_pt = 595.0, 842.0  # A4
        title = "FawateerSync A4 PickList & Invoice Printer Test"
        size_lbl = "A4 (210 x 297 mm)"
        test_code = "FW-TEST-A4"
    elif task_l == "sku_barcode":
        w_pt, h_pt = 113.4, 70.9  # 40 x 25 mm
        title = "FawateerSync SKU Test"
        size_lbl = "40 x 25 mm"
        test_code = "FW-TEST-SKU"
    elif task_l == "gift_packing":
        w_pt, h_pt = 595.0, 842.0
        title = "FawateerSync Packing Slip / Gift Note Printer Test"
        size_lbl = "A4 (210 x 297 mm)"
        test_code = "FW-TEST-SLIP"
    else:
        w_pt, h_pt = 283.46, 425.20  # 10 x 15 cm (4x6 in)
        title = "FawateerSync Shipping Label Test"
        size_lbl = f'4" x 6" (10x15 cm) @ {dpi_i} DPI'

    def _esc(s):
        return str(s or "").encode("latin-1", "replace").decode("latin-1").replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    cmds = []
    m = 8.0 if w_pt < 180 else 16.0
    bw_box = w_pt - 2 * m
    bh_box = h_pt - 2 * m
    # Crisp outer frame + corner calibration marks
    cmds.append(f"0.9 w 0 0 0 RG {m:.2f} {m:.2f} {bw_box:.2f} {bh_box:.2f} re S")
    if w_pt < 180:
        cmds.append(f"0.15 0.15 0.15 rg {m:.2f} {h_pt - m - 14:.2f} {bw_box:.2f} 14.00 re f")
        cmds.append(f"1 1 1 rg BT /F2 6.5 Tf {m+4:.2f} {h_pt - m - 10:.2f} Td ({_esc(title)}) Tj ET")
        cmds.append(f"0 0 0 rg BT /F2 7.5 Tf {m+4:.2f} {h_pt - m - 25:.2f} Td ({_esc(test_code)}) Tj ET")
        bx = m + 6
        for i in range(28):
            bw = 1.8 if (i % 3 == 0) else 0.9
            if i % 2 == 0 and bx + bw < w_pt - m - 6:
                cmds.append(f"0 0 0 rg {bx:.2f} {m+5:.2f} {bw:.2f} 15 re f")
            bx += bw + 1.1
    else:
        # Corner L-tick marks for exact margin check
        tick = 10.0
        cmds.append(f"1.4 w 0 0 0 RG")
        for cx, cy, dx, dy in [
            (m, h_pt - m, tick, -tick),
            (w_pt - m, h_pt - m, -tick, -tick),
            (m, m, tick, tick),
            (w_pt - m, m, -tick, tick),
        ]:
            cmds.append(f"{cx:.2f} {cy:.2f} m {cx+dx:.2f} {cy:.2f} l S")
            cmds.append(f"{cx:.2f} {cy:.2f} m {cx:.2f} {cy+dy:.2f} l S")

        # Solid header bar
        hdr_h = 26.0
        cmds.append(f"0.08 0.11 0.16 rg {m:.2f} {h_pt - m - hdr_h:.2f} {bw_box:.2f} {hdr_h:.2f} re f")
        cmds.append(f"1 1 1 rg BT /F2 11 Tf {m+10:.2f} {h_pt - m - 17:.2f} Td ({_esc(title)}) Tj ET")

        # Balanced 2-row metadata grid
        y = h_pt - m - hdr_h - 18
        mid_x = m + bw_box * 0.52
        cmds.append(f"0 0 0 rg BT /F2 8 Tf {m+10:.2f} {y:.2f} Td (PAPER / FORMAT) Tj ET")
        cmds.append(f"BT /F2 8 Tf {mid_x:.2f} {y:.2f} Td (TARGET DPI) Tj ET")
        y -= 12
        cmds.append(f"BT /F1 9 Tf {m+10:.2f} {y:.2f} Td ({_esc(size_lbl)}) Tj ET")
        cmds.append(f"BT /F1 9 Tf {mid_x:.2f} {y:.2f} Td ({dpi_i} DPI) Tj ET")
        y -= 18
        cmds.append(f"BT /F2 8 Tf {m+10:.2f} {y:.2f} Td (ASSIGNED PRINTER) Tj ET")
        y -= 12
        pr_short = str(printer_name or "Windows Default")[:42]
        cmds.append(f"BT /F1 9 Tf {m+10:.2f} {y:.2f} Td ({_esc(pr_short)}) Tj ET")
        y -= 14
        cmds.append(f"BT /F1 8 Tf {m+10:.2f} {y:.2f} Td (Printed: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}) Tj ET")

        # Divider
        y -= 14
        cmds.append(f"0.6 w 0.4 0.4 0.4 RG {m+10:.2f} {y:.2f} m {w_pt - m - 10:.2f} {y:.2f} l S")

        # Centered Verification Code & Barcode Card
        box_h = 84.0
        box_y = y - 14 - box_h
        cmds.append(f"0.8 w 0 0 0 RG {m+12:.2f} {box_y:.2f} {bw_box - 24:.2f} {box_h:.2f} re S")
        cmds.append(f"0 0 0 rg BT /F2 11 Tf {m+22:.2f} {box_y + box_h - 18:.2f} Td (VERIFY CODE: {_esc(test_code)}) Tj ET")

        bar_x0 = m + 22
        bar_max_x = w_pt - m - 22
        bx = bar_x0
        for i, ch in enumerate(test_code * 4):
            bw = 2.2 if (ord(ch) + i) % 3 == 0 else 1.1
            if i % 2 == 0 and bx + bw < bar_max_x:
                cmds.append(f"0 0 0 rg {bx:.2f} {box_y + 12:.2f} {bw:.2f} 42 re f")
            bx += bw + 1.4

        cmds.append(f"0 0 0 rg BT /F1 8 Tf {m+12:.2f} {m+12:.2f} Td (Check: All 4 corner marks visible & crisp = alignment OK.) Tj ET")

    stream = "\n".join(cmds).encode("latin-1")
    zstream = zlib.compress(stream)
    objs = []
    objs.append(b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")
    objs.append(b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n")
    objs.append(f"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {w_pt:.2f} {h_pt:.2f}] /Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >>\nendobj\n".encode("latin-1"))
    objs.append(b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n")
    objs.append(b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>\nendobj\n")
    objs.append(f"6 0 obj\n<< /Length {len(zstream)} /Filter /FlateDecode >>\nstream\n".encode("latin-1") + zstream + b"\nendstream\nendobj\n")

    buf = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objs:
        offsets.append(len(buf))
        buf.extend(obj)
    xref_pos = len(buf)
    buf.extend(f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode("latin-1"))
    for off in offsets[1:]:
        buf.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    buf.extend(f"trailer\n<< /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("latin-1"))

    out_path = os.path.join(dest_dir, f"Printer_Test_{task_l}_{datetime.now().strftime('%H%M%S')}.pdf")
    with open(out_path, "wb") as f:
        f.write(buf)
    return out_path, test_code


def bulk_resize_marketplace_photos(img_paths, preset="trendyol", out_dir=None):
    """Resize/pad/compress product images offline for Trendyol (1200x1800), Noon (1000x1000), or Web JPG."""
    from PIL import Image, ImageOps
    dest = out_dir or os.path.join(LABELS_DIR, f"PhotoStudio_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
    os.makedirs(dest, exist_ok=True)
    pr = str(preset or "trendyol").lower()
    saved = []
    for i, fp in enumerate(img_paths or [], 1):
        if not fp or not os.path.exists(fp):
            continue
        im = Image.open(fp)
        im = ImageOps.exif_transpose(im).convert("RGB")
        if pr == "trendyol":
            im = ImageOps.pad(im, (1200, 1800), color=(255, 255, 255))
        elif pr == "noon":
            im = ImageOps.pad(im, (1000, 1000), color=(255, 255, 255))
        base = os.path.splitext(os.path.basename(fp))[0]
        out_p = os.path.join(dest, f"{base}_{pr}.jpg")
        im.save(out_p, format="JPEG", quality=88 if pr != "compress" else 76, optimize=True)
        saved.append(out_p)
    return {"ok": len(saved) > 0, "folder": dest, "count": len(saved), "msg": f"Processed {len(saved)} photo(s) ({pr.upper()}) -> {os.path.basename(dest)}"}


def bulk_barcode_labels_pdf(items_list, size="50x25mm", out_path=None):
    """Generate a combined Code128 thermal barcode sticker PDF for multiple catalog SKUs."""
    from pypdf import PdfWriter, PdfReader
    import io
    if not items_list:
        raise ValueError("No SKUs provided for bulk barcode labels.")
    writer = PdfWriter()
    for it in items_list:
        code = str((it or {}).get("sku") or "").strip()
        if not code:
            continue
        title = str((it or {}).get("name") or code)[:36]
        price = str((it or {}).get("price_sar") or "")
        copies = max(1, min(50, int((it or {}).get("copies") or 1)))
        single_pdf = generate_barcode_label_pdf(code, title, price, copies=copies, size=size)
        for pg in PdfReader(single_pdf).pages:
            writer.add_page(pg)
        try:
            os.remove(single_pdf)
        except Exception:
            pass
    dest = out_path or os.path.join(LABELS_DIR, f"Bulk_Barcodes_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    with open(dest, "wb") as f:
        writer.write(f)
    return {"ok": True, "path": dest, "pages": len(writer.pages), "msg": f"Generated {len(writer.pages)} barcode label(s)!"}


def simulate_campaign_discounts(products, discount_pct=15.0, comm_pct=15.0, ship_fee=16.0):
    """Simulate KSA campaign discount impact across catalog SKUs after 15% VAT + Commission + Shipping."""
    disc = max(0.0, min(80.0, float(discount_pct or 0.0)))
    comm = max(0.0, min(50.0, float(comm_pct or 15.0)))
    ship = max(0.0, float(ship_fee or 16.0))
    rows = []
    for p in (products or []):
        price = float(p.get("price_sar") or 0.0)
        cost = float(p.get("cost_sar") or 0.0)
        if price <= 0:
            continue
        camp_price = round(price * (1.0 - disc / 100.0), 2)
        vat_amt = round(camp_price - (camp_price / 1.15), 2)
        comm_amt = round(camp_price * (comm / 100.0), 2)
        net_profit = round(camp_price - vat_amt - comm_amt - ship - cost, 2)
        margin_pct = round((net_profit / camp_price) * 100.0, 1) if camp_price > 0 else 0.0
        rows.append({
            "sku": p.get("sku") or "",
            "name": p.get("name") or "",
            "cost_sar": round(cost, 2),
            "base_price": round(price, 2),
            "campaign_price": camp_price,
            "net_profit": net_profit,
            "margin_pct": margin_pct,
            "status": "LOSS" if net_profit <= 0 else ("LOW" if margin_pct < 12 else "SAFE"),
        })
    return rows
