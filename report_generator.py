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


def _map_table_headers(header_row: List[Any]) -> Dict[str, int]:
    """Maps column positions dynamically from the PDF table's header row."""
    col_map: Dict[str, int] = {}
    for idx, cell in enumerate(header_row):
        norm = _clean_cell_text(cell).lower()
        if not norm:
            continue
        if norm == "l":
            col_map["line_no"] = idx
        elif "ref. frn" in norm:
            col_map["ref_frn"] = idx
        elif "cust. ref" in norm:
            col_map["cust_ref"] = idx
        elif "ean code" in norm:
            col_map["ean_code"] = idx
        elif "supplier label" in norm:
            col_map["supplier_label"] = idx
        elif "qty ordered" in norm:
            col_map["qty_ordered"] = idx
        elif "price per unit" in norm:
            col_map["price_per_unit"] = idx
        elif "currency" in norm:
            col_map["currency"] = idx
        elif "version art" in norm:
            col_map["version_art"] = idx
        elif "total metal weight" in norm:
            col_map["total_metal_weight"] = idx
        elif "total weight" in norm:
            col_map["total_weight"] = idx
        elif "metal type" in norm:
            col_map["metal_type"] = idx
    return col_map


def _get_col(row: List[Any], col_map: Dict[str, int], key: str, join_lines_without_space: bool = False) -> str:
    idx = col_map.get(key)
    if idx is None or idx >= len(row):
        return ""
    return _clean_cell_text(row[idx], join_lines_without_space=join_lines_without_space)


def extract_order_rows_from_pdf(pdf_bytes: bytes, filename: str) -> Tuple[str, List[List[Any]], str]:
    """
    Parses order rows using pdfplumber extract_tables() with dynamic header mapping
    so PDFs missing optional columns (like 'Version art.') still map cleanly.
    """
    order_rows: List[List[Any]] = []
    col_map: Dict[str, int] = {}

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        if not pdf.pages:
            raise ValueError(f"{filename}: PDF has no pages.")

        first_page_text = pdf.pages[0].extract_text() or ""
        last_page_text = pdf.pages[-1].extract_text() or ""

        po_number = extract_po_number(filename, first_page_text)
        supplier_remark = extract_supplier_remark(last_page_text)

        for page in pdf.pages:
            for table in page.extract_tables() or []:
                for row in table:
                    if not row:
                        continue

                    row_text = " ".join(_clean_cell_text(c).lower() for c in row if c)
                    # Detect and map the header row (reused across continuation pages)
                    if "ref. frn" in row_text and "cust. ref" in row_text:
                        col_map = _map_table_headers(row)
                        continue

                    if not col_map:
                        continue

                    line_no = _get_col(row, col_map, "line_no")
                    if not line_no.isdigit():
                        continue

                    order_rows.append([
                        po_number,
                        line_no,
                        _get_col(row, col_map, "ref_frn", join_lines_without_space=True),
                        _get_col(row, col_map, "cust_ref", join_lines_without_space=True),
                        _get_col(row, col_map, "ean_code", join_lines_without_space=True),
                        _get_col(row, col_map, "supplier_label", join_lines_without_space=False),
                        _get_col(row, col_map, "qty_ordered", join_lines_without_space=True),
                        _get_col(row, col_map, "price_per_unit", join_lines_without_space=True),
                        _get_col(row, col_map, "currency", join_lines_without_space=True),
                        _get_col(row, col_map, "version_art", join_lines_without_space=True),
                        _get_col(row, col_map, "total_weight", join_lines_without_space=True),
                        _get_col(row, col_map, "total_metal_weight", join_lines_without_space=True),
                        _get_col(row, col_map, "metal_type", join_lines_without_space=False),
                    ])

    if not order_rows:
        raise ValueError(f"{filename}: No order line items could be extracted.")

    return po_number, order_rows, supplier_remark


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

    if "THOFR" in remark_upper or "RETHOBE" in remark_upper:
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