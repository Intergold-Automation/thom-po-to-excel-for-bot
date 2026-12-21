import io
import os
import re
import zipfile
from copy import copy
from datetime import date, timedelta
from typing import Dict, List, Tuple, Any

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import pdfplumber


COMBINED_HEADERS = [
    "PO Number",
    "L",
    "Ref. frn",
    "Cust. ref",
    "Ean code",
    "Supplier label",
    "Qty ordered",
    "Price per unit",
    "Currency",
    "Version art.",
    "Total weight x qty",
    "Total metal weight 1 x qty",
    "Metal type 1",
]

from typing import Optional

HEADER_KEYS = [
    ("line_no", ["l"]),
    ("ref_frn", ["ref.", "ref"]),
    ("cust_ref", ["cust.", "cust"]),
    ("ean_code", ["ean"]),
    ("supplier_label", ["supplier"]),
    ("qty_ordered", ["qty"]),
    ("price_per_unit", ["price"]),
    ("currency", ["currency"]),
    ("version_art", ["version"]),
    ("total_weight", ["total"]),
    ("total_metal_weight", ["total"]),
    ("metal_type", ["metal"]),
]

STOP_KEYWORDS = [
    "récapitulatif",
    "recapitulatif",
    "number of lines",
    "comments linked",
    "purchase information",
    "general information",
    "supplier's remark",
    "remarques fournisseur",
    "ordering instructions",
    "delivery conditions",
    "company thom",
]


def _group_words_into_lines(words: List[Dict[str, Any]], y_tol: float = 3.0) -> List[List[Dict[str, Any]]]:
    """Groups pdfplumber words into visual horizontal lines sorted top-to-bottom, left-to-right."""
    if not words:
        return []
    sorted_words = sorted(words, key=lambda w: (round(w["top"], 1), w["x0"]))
    lines: List[List[Dict[str, Any]]] = []
    current_line = [sorted_words[0]]
    current_top = sorted_words[0]["top"]

    for w in sorted_words[1:]:
        if abs(w["top"] - current_top) <= y_tol:
            current_line.append(w)
        else:
            lines.append(sorted(current_line, key=lambda x: x["x0"]))
            current_line = [w]
            current_top = w["top"]

    lines.append(sorted(current_line, key=lambda x: x["x0"]))
    return lines


def _detect_table_columns(
    lines: List[List[Dict[str, Any]]],
) -> Tuple[Optional[int], List[Tuple[str, float, float]]]:
    """
    Finds the table header row and computes (col_name, x_start, x_end) boundaries.
    Handles optional columns like 'Version art.'.
    """
    header_line_idx = None
    for i, line in enumerate(lines):
        joined = " ".join(w["text"].lower() for w in line)
        if ("ref" in joined and "cust" in joined and "ean" in joined) or (
            "supplier" in joined and "label" in joined and "qty" in joined
        ):
            header_line_idx = i
            break

    if header_line_idx is None:
        return None, []

    # Collect header words across the header line and up to 2 wrapped sub-lines
    # (stop early if we hit the first numeric line item)
    header_words = list(lines[header_line_idx])
    last_header_idx = header_line_idx
    for offset in (1, 2):
        idx = header_line_idx + offset
        if idx >= len(lines):
            break
        first_txt = lines[idx][0]["text"].strip()
        if first_txt.isdigit() and int(first_txt) % 10 == 0:
            break
        line_text = " ".join(w["text"].lower() for w in lines[idx])
        if any(k in line_text for k in ["qty", "ordered", "unit", "weight", "metal", "type", "art.", "ref", "code", "label"]):
            header_words.extend(lines[idx])
            last_header_idx = idx
        else:
            break

    # Identify column anchors from the top header line first
    anchors: List[Tuple[str, float, float]] = []
    header_line_words = sorted(lines[header_line_idx], key=lambda w: w["x0"])

    used_indices = set()

    def _find_word(tokens: List[str], after_x: float = -1.0) -> Optional[Tuple[int, Dict[str, Any]]]:
        for idx, w in enumerate(header_line_words):
            if idx in used_indices:
                continue
            if w["x0"] <= after_x:
                continue
            if w["text"].strip().lower() in tokens:
                return idx, w
        return None

    # Special handling for 'L' (first column)
    for col_name, tokens in HEADER_KEYS:
        if col_name == "total_metal_weight":
            # Must appear strictly after 'total_weight'
            prev_x = next((a[1] for a in anchors if a[0] == "total_weight"), -1.0)
            match = _find_word(tokens, after_x=prev_x)
        else:
            match = _find_word(tokens)

        if match:
            w_idx, w = match
            used_indices.add(w_idx)
            anchors.append((col_name, w["x0"], w["x1"]))

    if not anchors:
        return None, []

    anchors.sort(key=lambda a: a[1])

    # Build continuous [x_start, x_end) intervals using midpoints between adjacent columns
    boundaries: List[Tuple[str, float, float]] = []
    for i, (name, x0, x1) in enumerate(anchors):
        if i == 0:
            left = 0.0
        else:
            prev_x0, prev_x1 = anchors[i - 1][1], anchors[i - 1][2]
            left = (prev_x1 + x0) / 2 if prev_x1 < x0 else (prev_x0 + x0) / 2

        if i == len(anchors) - 1:
            right = float("inf")
        else:
            next_x0 = anchors[i + 1][1]
            right = (x1 + next_x0) / 2 if x1 < next_x0 else (x0 + next_x0) / 2

        boundaries.append((name, left, right))

    return last_header_idx, boundaries


def _assign_line_to_columns(
    line: List[Dict[str, Any]],
    boundaries: List[Tuple[str, float, float]],
) -> Dict[str, str]:
    buckets: Dict[str, List[str]] = {name: [] for name, _, _ in boundaries}
    for w in line:
        x_mid = (w["x0"] + w["x1"]) / 2
        assigned = False
        for name, left, right in boundaries:
            if left <= x_mid < right:
                buckets[name].append(w["text"])
                assigned = True
                break
        if not assigned and boundaries:
            buckets[boundaries[-1][0]].append(w["text"])
    return {k: " ".join(v).strip() for k, v in buckets.items() if v}


def _split_weight_and_metal(row_dict: Dict[str, str]) -> Tuple[str, str]:
    """Separates merged 'Total metal weight 1 x qty' and 'Metal type 1' values if needed."""
    raw_mw = row_dict.get("total_metal_weight", "").strip()
    raw_mt = row_dict.get("metal_type", "").strip()

    if raw_mw and not raw_mt:
        parts = raw_mw.split()
        num_parts = [p for p in parts if re.match(r"^\d+([.,]\d+)?$", p)]
        txt_parts = [p for p in parts if not re.match(r"^\d+([.,]\d+)?$", p)]
        return " ".join(num_parts), " ".join(txt_parts)

    return raw_mw, raw_mt


def extract_order_rows_from_pdf(pdf_bytes: bytes, filename: str) -> Tuple[str, List[List[Any]], str]:
    """
    Parses all order line-item rows across all pages of a PO PDF using header-aware
    word coordinates, prepends PO Number, and returns (po_number, order_rows, supplier_remark).
    """
    raw_items: List[Dict[str, str]] = []

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        if not pdf.pages:
            raise ValueError(f"{filename}: PDF has no pages.")

        first_page_text = pdf.pages[0].extract_text() or ""
        last_page_text = pdf.pages[-1].extract_text() or ""

        po_number = extract_po_number(filename, first_page_text)
        supplier_remark = extract_supplier_remark(last_page_text)

        active_boundaries: List[Tuple[str, float, float]] = []
        current_item: Optional[Dict[str, str]] = None
        stop_parsing = False

        for page in pdf.pages:
            if stop_parsing:
                break

            words = page.extract_words(keep_blank_chars=False, use_text_flow=False) or []
            lines = _group_words_into_lines(words, y_tol=3.0)

            last_header_idx, page_boundaries = _detect_table_columns(lines)
            if page_boundaries:
                active_boundaries = page_boundaries
                start_idx = (last_header_idx or 0) + 1
            elif active_boundaries:
                start_idx = 0
            else:
                continue

            for line in lines[start_idx:]:
                line_text_lower = " ".join(w["text"].lower() for w in line)
                if any(stop_kw in line_text_lower for stop_kw in STOP_KEYWORDS):
                    stop_parsing = True
                    break

                # Skip page footers like "1/2"
                if re.fullmatch(r"\d+\s*/\s*\d+", line_text_lower.strip()):
                    continue

                cols = _assign_line_to_columns(line, active_boundaries)
                if not cols:
                    continue

                line_no = cols.get("line_no", "").strip()
                if line_no.isdigit():
                    if current_item is not None:
                        raw_items.append(current_item)
                    current_item = dict(cols)
                elif current_item is not None:
                    # Merge wrapped/continuation lines into the current order row
                    for col_name, text in cols.items():
                        if col_name == "line_no" or not text:
                            continue
                        if col_name in current_item and current_item[col_name]:
                            joiner = "\n" if col_name in ("ref_frn", "cust_ref", "ean_code") else " "
                            current_item[col_name] = f"{current_item[col_name]}{joiner}{text}"
                        else:
                            current_item[col_name] = text

        if current_item is not None:
            raw_items.append(current_item)

    order_rows: List[List[Any]] = []
    for item in raw_items:
        metal_wt, metal_type = _split_weight_and_metal(item)
        order_rows.append([
            po_number,
            _clean_cell_text(item.get("line_no", "")),
            _clean_cell_text(item.get("ref_frn", ""), join_lines_without_space=True),
            _clean_cell_text(item.get("cust_ref", ""), join_lines_without_space=True),
            _clean_cell_text(item.get("ean_code", ""), join_lines_without_space=True),
            _clean_cell_text(item.get("supplier_label", ""), join_lines_without_space=False),
            _clean_cell_text(item.get("qty_ordered", ""), join_lines_without_space=True),
            _clean_cell_text(item.get("price_per_unit", ""), join_lines_without_space=True),
            _clean_cell_text(item.get("currency", ""), join_lines_without_space=True),
            _clean_cell_text(item.get("version_art", ""), join_lines_without_space=True),
            _clean_cell_text(item.get("total_weight", ""), join_lines_without_space=True),
            _clean_cell_text(metal_wt, join_lines_without_space=True),
            _clean_cell_text(metal_type, join_lines_without_space=False),
        ])

    if not order_rows:
        raise ValueError(f"{filename}: No order line items could be extracted.")

    return po_number, order_rows, supplier_remark


def load_suffix_lookup(excel_file) -> Dict[str, Dict[str, Any]]:
    """
    Searches for the header row containing 'Suffix', 'Style No', and 'Dsg Size'
    and builds a lookup dictionary keyed by Suffix.
    """
    wb = openpyxl.load_workbook(excel_file, data_only=True)
    ws = wb.active

    header_row_idx = None
    col_map = {}

    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        normalized = [str(cell).strip().lower() if cell is not None else "" for cell in row]
        if "suffix" in normalized and "style no" in normalized and "dsg size" in normalized:
            header_row_idx = r_idx
            col_map = {
                "suffix": normalized.index("suffix"),
                "style_no": normalized.index("style no"),
                "dsg_size": normalized.index("dsg size"),
            }
            break

    if header_row_idx is None:
        raise ValueError(
            "Could not find the header row in the lookup file. "
            "Ensure columns 'Suffix', 'Style No', and 'Dsg Size' exist."
        )

    lookup: Dict[str, Dict[str, Any]] = {}
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        suffix_val = row[col_map["suffix"]] if col_map["suffix"] < len(row) else None
        if suffix_val is None or str(suffix_val).strip() == "":
            continue

        suffix_key = str(suffix_val).strip()
        style_val = row[col_map["style_no"]] if col_map["style_no"] < len(row) else None
        size_val = row[col_map["dsg_size"]] if col_map["dsg_size"] < len(row) else None

        # Keep first matching entry if suffix appears multiple times
        if suffix_key not in lookup:
            lookup[suffix_key] = {
                "style_no": str(style_val).strip() if style_val is not None else "",
                "dsg_size": size_val if (size_val is not None and str(size_val).strip() != "") else None,
            }

    return lookup


def extract_po_number(filename: str, first_page_text: str) -> str:
    """
    Extracts PO number from the PDF filename (e.g. '4201250303.pdf' or 'commandes_4201281035.pdf'),
    falling back to the header inside the PDF text.
    """
    base_name = os.path.splitext(os.path.basename(filename))[0]
    digits_in_name = re.search(r"(\d{6,})", base_name)
    if digits_in_name:
        return digits_in_name.group(1)

    header_match = re.search(r"(?:Orders|Commande)\s*n[°o]?\s*(\d+)", first_page_text, re.IGNORECASE)
    if header_match:
        return header_match.group(1)

    return base_name


def extract_supplier_remark(last_page_text: str) -> str:
    """
    Extracts the text directly below 'Supplier's remark' or 'Remarques fournisseur'
    on the final page of the PDF.
    """
    lines = [line.strip() for line in last_page_text.splitlines() if line.strip()]
    remark_lines = []
    capture = False

    for line in lines:
        lower_line = line.lower()
        if "supplier's remark" in lower_line or "remarques fournisseur" in lower_line:
            capture = True
            # Handle case where remark is on the same line after a colon
            after_colon = line.split(":", 1)[1].strip() if ":" in line else ""
            if after_colon:
                remark_lines.append(after_colon)
            continue

        if capture:
            if any(
                stop in lower_line
                for stop in ["ordering instructions", "instructions de commande", "delivery conditions", "conditions de livraison"]
            ):
                break
            remark_lines.append(line)

    return " ".join(remark_lines).strip()


def _clean_cell_text(value: Any, join_lines_without_space: bool = False) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if join_lines_without_space:
        return "".join(part.strip() for part in text.splitlines())
    return " ".join(part.strip() for part in text.splitlines())


def determine_order_type(style_no: str) -> str:
    """Returns 'XSP' if Style No starts with 'L-', otherwise 'SPO'."""
    if style_no and style_no.upper().startswith("L-"):
        return "XSP"
    return "SPO"


def determine_cust_cd(supplier_remark: str, style_no: str) -> Any:
    """
    Determines Cust Cd based on supplier remark keywords ('THOFR' or 'RETOVDE')
    and whether Style No starts with 'L-'.
    """
    remark_upper = (supplier_remark or "").upper()
    is_lab_prefix = bool(style_no and style_no.upper().startswith("L-"))

    if "THOFR" in remark_upper:
        return "910310" if is_lab_prefix else "10310"
    if "RETOVDE" in remark_upper:
        return "910321" if is_lab_prefix else "10321"
    return None


def _copy_cell_style(source_cell, target_cell):
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.fill = copy(source_cell.fill)
        target_cell.border = copy(source_cell.border)
        target_cell.alignment = copy(source_cell.alignment)
        target_cell.number_format = source_cell.number_format


def write_formatted_template_excel(
    template_path: str,
    formatted_rows: List[List[Any]],
) -> bytes:
    """
    Populates a copy of COM-10310.xlsx with pre-built formatted rows
    (used separately for lgd.xlsx and mined.xlsx).
    """
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active

    # Capture sample row styles from row 2 before clearing old template rows
    sample_styles = [ws.cell(2, c) for c in range(1, 10)]
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for idx, output_values in enumerate(formatted_rows, start=2):
        for col_idx, val in enumerate(output_values, start=1):
            cell = ws.cell(row=idx, column=col_idx, value=val)
            if col_idx <= len(sample_styles):
                _copy_cell_style(sample_styles[col_idx - 1], cell)

    output_buf = io.BytesIO()
    wb.save(output_buf)
    return output_buf.getvalue()


def create_combined_excel(all_rows: List[List[Any]]) -> bytes:
    """
    Creates the combined Excel workbook containing all extracted rows across all PDFs,
    with 'PO Number' as the first column.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Combined_Orders"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

    ws.append(COMBINED_HEADERS)
    for col_idx in range(1, len(COMBINED_HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in all_rows:
        ws.append(row)

    # Auto-fit column widths
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val_str = str(cell.value) if cell.value is not None else ""
            max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 42)

    output_buf = io.BytesIO()
    wb.save(output_buf)
    return output_buf.getvalue()


def process_orders_to_zip(
    uploaded_pdfs: List[Tuple[str, bytes]],
    lookup_file,
    template_path: str = "COM-10310.xlsx",
) -> Tuple[bytes, Dict[str, Any]]:
    """
    Main orchestrator:
    - Validates template & loads Suffix lookup table
    - Combines raw rows across all PDFs into Combined_Orders.xlsx
    - Splits formatted rows into lgd.xlsx (Design Cd starts with 'L-') and mined.xlsx (all others)
    - Bundles all 3 Excel files into a ZIP archive and returns (zip_bytes, report_summary)
    """
    if not os.path.exists(template_path):
        raise FileNotFoundError(
            f"Template file '{template_path}' was not found in the project directory."
        )

    lookup_dict = load_suffix_lookup(lookup_file)
    run_date = date.today()
    exp_del_str = (run_date + timedelta(days=16)).strftime("%d/%m/%y")
    prd_del_str = (run_date + timedelta(days=14)).strftime("%d/%m/%y")

    all_combined_rows: List[List[Any]] = []
    lgd_rows: List[List[Any]] = []
    mined_rows: List[List[Any]] = []
    errors: List[str] = []
    warnings: List[str] = []
    processed_summary: List[Dict[str, Any]] = []

    for filename, pdf_bytes in uploaded_pdfs:
        try:
            po_number, order_rows, supplier_remark = extract_order_rows_from_pdf(pdf_bytes, filename)
            all_combined_rows.extend(order_rows)

            unmatched_suffixes: List[str] = []
            po_lgd_count = 0
            po_mined_count = 0

            for row in order_rows:
                suffix = str(row[3]).strip()      # Cust. ref
                qty_raw = str(row[6]).strip()     # Qty ordered

                try:
                    ent_qty: Any = int(float(qty_raw.replace(",", ".")))
                except ValueError:
                    ent_qty = qty_raw

                match = lookup_dict.get(suffix)
                if match:
                    style_no = match["style_no"]
                    dsg_size = match["dsg_size"]
                else:
                    style_no = ""
                    dsg_size = None
                    if suffix not in unmatched_suffixes:
                        unmatched_suffixes.append(suffix)

                order_type = determine_order_type(style_no)
                cust_cd = determine_cust_cd(supplier_remark, style_no)

                output_values = [
                    order_type,                         # Order Type
                    cust_cd,                            # Cust Cd
                    po_number,                          # PO_ Number
                    exp_del_str,                        # Exp Del Date (DD/MM/YY)
                    prd_del_str,                        # Prd Del Date (DD/MM/YY)
                    style_no if style_no else None,     # Design Cd (blank if suffix not found)
                    suffix,                             # Suffix
                    dsg_size,                           # Size (blank if suffix not found or empty)
                    ent_qty,                            # Ent Qty
                ]

                if style_no.upper().startswith("L-"):
                    lgd_rows.append(output_values)
                    po_lgd_count += 1
                else:
                    mined_rows.append(output_values)
                    po_mined_count += 1

            if unmatched_suffixes:
                warnings.append(
                    f"PO {po_number} ({filename}): {len(unmatched_suffixes)} suffix(es) not found in lookup "
                    f"(Design Cd & Size left blank): {', '.join(unmatched_suffixes)}"
                )

            processed_summary.append(
                {
                    "PDF File": filename,
                    "PO Number": po_number,
                    "Rows Extracted": len(order_rows),
                    "LGD Rows": po_lgd_count,
                    "Mined Rows": po_mined_count,
                    "Supplier Remark": supplier_remark or "(Blank)",
                    "Unmatched Suffixes": len(unmatched_suffixes),
                }
            )
        except Exception as exc:
            errors.append(f"{filename}: {str(exc)}")

    if not all_combined_rows:
        raise ValueError("No valid order rows were extracted from any uploaded PDF.")

    combined_excel_bytes = create_combined_excel(all_combined_rows)
    lgd_excel_bytes = write_formatted_template_excel(template_path, lgd_rows)
    mined_excel_bytes = write_formatted_template_excel(template_path, mined_rows)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("Combined_Orders.xlsx", combined_excel_bytes)
        zf.writestr("lgd.xlsx", lgd_excel_bytes)
        zf.writestr("mined.xlsx", mined_excel_bytes)

    report_summary = {
        "total_pdfs": len(uploaded_pdfs),
        "successful_pdfs": len(processed_summary),
        "total_rows": len(all_combined_rows),
        "lgd_rows": len(lgd_rows),
        "mined_rows": len(mined_rows),
        "lookup_entries": len(lookup_dict),
        "details": processed_summary,
        "warnings": warnings,
        "errors": errors,
    }

    return zip_buf.getvalue(), report_summary