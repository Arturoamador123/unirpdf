import csv
import io
import re
from typing import Any, List, Tuple

import openpyxl
from fastapi import HTTPException
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def _clean_ocr_number_spaces(s: str) -> str:
    """Removes stray OCR spaces inside numbers like '$ 1, 234. 50' -> '$1,234.50'."""
    s = re.sub(r"([$€£¥])\s+(?=\d)", r"\1", s)
    s = re.sub(r"(?<=\d)\s*([.,])\s*(?=\d)", r"\1", s)
    s = re.sub(r"-\s+(?=\d)", "-", s)
    return s


def parse_numeric_value(val: Any, force_text: bool = False) -> Tuple[Any, bool, int]:
    """
    Parses a cell value cleanly without corrupting commas, dots, or leading-zero codes.

    Returns:
        (parsed_value, is_currency, decimal_places)
        - parsed_value: int, float, or str
        - is_currency: True if the input had a currency marker ($, MXN, USD, etc.)
        - decimal_places: number of decimal digits in the original string (0 for ints/text)
    """
    if val is None:
        return "", False, 0
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if isinstance(val, int):
            return val, False, 0
        s_repr = f"{val:.10f}".rstrip("0").rstrip(".")
        decs = len(s_repr.split(".")[1]) if "." in s_repr else 0
        return val, False, decs

    s = str(val).strip()
    if not s:
        return "", False, 0

    if force_text:
        return s, False, 0

    # Protect codes with leading zeros (e.g. '00123', '05') unless it's '0' or '0.xx'
    if len(s) > 1 and s.startswith("0") and not s.startswith(("0.", "0,")):
        return s, False, 0

    # Protect dates, times, codes with slashes/multiple hyphens, or letters mixed with digits
    if "/" in s or ":" in s or re.search(r"[A-Za-z]", re.sub(r"\b(MXN|USD|EUR|MN)\b", "", s, flags=re.IGNORECASE)):
        return s, False, 0

    s_norm = _clean_ocr_number_spaces(s)
    # Strip trailing dash/hyphen often left by PDFs like '$631.00 -' or '$631.00-'
    s_norm = re.sub(r"\s*[-–—]+$", "", s_norm).strip()

    # Check currency symbol/prefix
    is_currency = bool(re.search(r"[$€£¥]|\b(MXN|USD|EUR|MN)\b", s_norm, re.IGNORECASE))

    # Accounting negative format: ($1,234.50) or (1,234.50)
    is_negative = False
    if s_norm.startswith("(") and s_norm.endswith(")"):
        is_negative = True
        s_norm = s_norm[1:-1].strip()

    # Strip currency symbols and currency codes
    clean = re.sub(r"[$€£¥]|\b(MXN|USD|EUR|MN)\b", "", s_norm, flags=re.IGNORECASE).strip()

    if not clean:
        return s, False, 0

    if clean.startswith("-"):
        is_negative = True
        clean = clean[1:].strip()
    elif clean.startswith("+"):
        clean = clean[1:].strip()

    # Must now contain only digits, dots, and commas (and at most one leading/trailing)
    if not re.fullmatch(r"\d[\d.,]*\d|\d", clean):
        return s, False, 0

    # Disambiguate thousands vs decimal separator
    has_dot = "." in clean
    has_comma = "," in clean

    if has_dot and has_comma:
        # Whichever appears last is the decimal separator
        last_dot = clean.rfind(".")
        last_comma = clean.rfind(",")
        if last_dot > last_comma:
            # US/MX format: 1,234.56
            num_str = clean.replace(",", "")
        else:
            # EU/LATAM format: 1.234,56
            num_str = clean.replace(".", "").replace(",", ".")
    elif has_comma and not has_dot:
        parts = clean.split(",")
        if len(parts) == 2 and len(parts[1]) != 3:
            # e.g. 123,45 or 12,5 -> decimal comma
            num_str = clean.replace(",", ".")
        elif all(len(p) == 3 for p in parts[1:]) and len(parts[0]) <= 3:
            # e.g. 1,234 or 12,345,678 -> thousands separator
            num_str = clean.replace(",", "")
        elif len(parts) == 2 and len(parts[1]) == 3 and is_currency:
            # Ambiguous like $1,234 -> thousands separator in MX/US currency
            num_str = clean.replace(",", "")
        else:
            return s, False, 0
    elif has_dot and not has_comma:
        parts = clean.split(".")
        if len(parts) > 2:
            # Multiple dots like 1.234.567 -> thousands separator (unless IP/version, which we avoid if >3 parts)
            if all(len(p) == 3 for p in parts[1:]) and len(parts[0]) <= 3:
                num_str = clean.replace(".", "")
            else:
                return s, False, 0
        else:
            num_str = clean
    else:
        num_str = clean

    if not re.fullmatch(r"\d+(\.\d+)?", num_str):
        return s, False, 0

    # Re-check leading zero after stripping (e.g. "00123")
    int_part = num_str.split(".")[0]
    if len(int_part) > 1 and int_part.startswith("0"):
        return s, False, 0

    try:
        if "." in num_str:
            dec_places = len(num_str.split(".")[1])
            val_num = float(num_str)
            if is_negative:
                val_num = -val_num
            return val_num, is_currency, dec_places
        else:
            val_num = int(num_str)
            if is_negative:
                val_num = -val_num
            return val_num, is_currency, 0
    except Exception:
        return s, False, 0


def get_number_format(is_currency: bool, dec_places: int, is_number: bool) -> str:
    """Returns an appropriate Excel number_format string preserving exact decimal precision."""
    if not is_number:
        return "@"
    if is_currency:
        if dec_places > 2:
            return "$#,##0." + ("0" * min(dec_places, 6))
        return "$#,##0.00"
    if dec_places > 0:
        if dec_places > 2:
            return "#,##0." + ("0" * min(dec_places, 6))
        return "#,##0.00"
    return "#,##0"


def generate_excel_openpyxl(pages_data: List[dict], output_path: str, mode: str = "all"):
    """
    Generates a clean, properly formatted Excel (.xlsx) file using openpyxl.
    mode: 'tables' (only detected tables) or 'all' (full document content + tables).
    """
    all_tables = []
    for p in pages_data:
        for t in p["tables"]:
            all_tables.append((p["page_num"], t["rows"]))

    if mode == "tables" and not all_tables:
        raise HTTPException(
            status_code=400,
            detail="No se detectaron tablas en el archivo seleccionado. Si deseas convertir todo el contenido, elige la opción 'Convertir todo el archivo'.",
        )

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    header_fill = PatternFill(start_color="4F46E5", end_color="4F46E5", fill_type="solid")
    alt_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="Calibri", size=10, color="0F172A")
    title_font = Font(name="Calibri", size=14, bold=True, color="1E293B")
    subtitle_font = Font(name="Calibri", size=11, bold=True, color="4F46E5")
    text_font = Font(name="Calibri", size=11, color="0F172A")
    bold_text_font = Font(name="Calibri", size=12, bold=True, color="0F172A")

    def write_table_to_sheet(ws, start_row: int, rows: List[List[str]], has_header: bool = True) -> Tuple[int, dict]:
        col_widths = {}
        code_cols = set()
        currency_cols = set()
        if has_header and rows:
            for c_idx, h_val in enumerate(rows[0]):
                h_up = re.sub(r"\s+", " ", str(h_val or "")).upper()
                if any(k in h_up for k in ("CPT", "CODIG", "CLAVE", "RFC", "FOLIO", "MATRICULA")):
                    code_cols.add(c_idx)
                if any(k in h_up for k in ("COSTO", "PRECIO", "IMPORTE", "MONTO", "IVA", "SUBTOTAL", "TOTAL", "TARIFA")):
                    currency_cols.add(c_idx)
        # Also mark any column as currency if at least one data cell contains '$'
        for r in (rows[1:] if has_header else rows):
            for c_idx, v in enumerate(r):
                if "$" in str(v or "") and c_idx not in code_cols:
                    currency_cols.add(c_idx)

        for r_idx, row in enumerate(rows):
            excel_row = start_row + r_idx
            is_header = has_header and (r_idx == 0)
            row_fill = header_fill if is_header else (alt_fill if r_idx % 2 == 1 else white_fill)

            for c_idx, raw_val in enumerate(row):
                excel_col = c_idx + 1
                cell = ws.cell(row=excel_row, column=excel_col)

                if is_header:
                    cell.value = str(raw_val or "").strip()
                    cell.font = header_font
                    cell.fill = row_fill
                    cell.border = cell_border
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    cell.number_format = "@"
                else:
                    parsed_val, is_curr, decs = parse_numeric_value(raw_val, force_text=(c_idx in code_cols))
                    is_num = isinstance(parsed_val, (int, float)) and not isinstance(parsed_val, bool)
                    if is_num and c_idx in currency_cols:
                        is_curr = True
                    cell.value = parsed_val
                    cell.font = cell_font
                    cell.fill = row_fill
                    cell.border = cell_border
                    cell.number_format = get_number_format(is_curr, decs, is_num)
                    cell.alignment = Alignment(
                        horizontal="right" if is_num else "left",
                        vertical="center",
                        wrap_text=True,
                    )

                str_len = len(str(raw_val or ""))
                col_widths[excel_col] = max(col_widths.get(excel_col, 12), min(55, str_len + 5))

        return start_row + len(rows), col_widths

    def apply_col_widths(ws, col_widths: dict):
        for col_idx, width in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

    def _norm_row(r: List[str]) -> List[str]:
        return [re.sub(r"\s+", " ", str(c or "")).strip().upper() for c in r]

    def _merge_consecutive_tables(tables_list: List[List[List[str]]]) -> List[List[List[str]]]:
        """Merges consecutive tables with the same column count into one continuous table."""
        merged: List[List[List[str]]] = []
        for rows in tables_list:
            if not rows:
                continue
            if merged and len(rows[0]) == len(merged[-1][0]):
                # Skip repeated header row if it matches the first row of the previous table
                start_i = 1 if len(rows) > 1 and _norm_row(rows[0]) == _norm_row(merged[-1][0]) else 0
                merged[-1].extend(rows[start_i:])
            else:
                merged.append(list(rows))
        return merged

    if mode == "tables":
        ws = wb.create_sheet(title="Tablas")
        merged_tables = _filter_and_merge_main_tables([rows for _, rows in all_tables])
        curr_row = 1
        max_col_widths = {}
        for t_idx, rows in enumerate(merged_tables):
            curr_row, col_w = write_table_to_sheet(ws, curr_row, rows)
            for col_idx, w_val in col_w.items():
                max_col_widths[col_idx] = max(max_col_widths.get(col_idx, 12), w_val)
            if t_idx < len(merged_tables) - 1:
                curr_row += 1
        apply_col_widths(ws, max_col_widths)
        ws.freeze_panes = "A2"
        if len(merged_tables) == 1 and merged_tables[0]:
            ws.auto_filter.ref = f"A1:{get_column_letter(len(merged_tables[0][0]))}{curr_row - 1}"
    else:
        ws = wb.create_sheet(title="Documento")
        curr_row = 1
        max_col_widths = {1: 45}

        # Flatten all pages into one continuous stream of elements
        stream = []
        for p in pages_data:
            elements = []
            for tb in p["text_blocks"]:
                elements.append({"type": "text", "y0": tb["bbox"][1], "data": tb})
            for tab in p["tables"]:
                elements.append({"type": "table", "y0": tab["bbox"][1], "data": tab})
            elements.sort(key=lambda el: el["y0"])

            if not elements and p["images"]:
                stream.append({"type": "image", "data": p["images"][0]["bytes"]})
            else:
                stream.extend(elements)

        # Split top sparse metadata rows (e.g. PROVEEDOR / CLIENTE) out of wide tables
        # so the table header starts at its real column headers
        expanded_stream = []
        for el in stream:
            if el["type"] == "table" and el["data"]["rows"]:
                raw_rows = list(el["data"]["rows"])
                ncols = max(len(r) for r in raw_rows)
                split_idx = 0
                if ncols >= 4 and len(raw_rows) >= 3:
                    for idx in range(min(4, len(raw_rows))):
                        filled = sum(1 for c in raw_rows[idx] if str(c or "").strip() != "")
                        if filled >= max(3, ncols // 2 + 1):
                            split_idx = idx
                            break
                if split_idx > 0:
                    meta_lines = []
                    for mr in raw_rows[:split_idx]:
                        non_empty = [str(c).strip() for c in mr if str(c or "").strip()]
                        if non_empty:
                            meta_lines.append(" : ".join(non_empty) if len(non_empty) > 1 else non_empty[0])
                    if meta_lines:
                        expanded_stream.append({
                            "type": "text",
                            "y0": el["y0"],
                            "data": {"text": "\n".join(meta_lines), "is_bold": True},
                        })
                    raw_rows = raw_rows[split_idx:]
                expanded_stream.append({"type": "table", "y0": el["y0"], "data": {"rows": raw_rows}})
            else:
                expanded_stream.append(el)

        # Merge consecutive tables across page boundaries (ignoring tiny page-number blocks)
        consolidated_stream = []
        for el in expanded_stream:
            if (
                el["type"] == "table"
                and consolidated_stream
                and consolidated_stream[-1]["type"] == "table"
                and el["data"]["rows"]
                and consolidated_stream[-1]["rows"]
                and len(el["data"]["rows"][0]) == len(consolidated_stream[-1]["rows"][0])
            ):
                prev_rows = consolidated_stream[-1]["rows"]
                new_rows = el["data"]["rows"]
                start_i = 1 if len(new_rows) > 1 and _norm_row(new_rows[0]) == _norm_row(prev_rows[0]) else 0
                prev_rows.extend(new_rows[start_i:])
            elif el["type"] == "table":
                consolidated_stream.append({"type": "table", "rows": list(el["data"]["rows"])})
            else:
                consolidated_stream.append(el)

        for el in consolidated_stream:
            if el["type"] == "image":
                img_stream = io.BytesIO(el["data"])
                img = OpenpyxlImage(img_stream)
                img.width = int(img.width * 0.5)
                img.height = int(img.height * 0.5)
                ws.add_image(img, f"A{curr_row}")
                curr_row += 20
            elif el["type"] == "text":
                tb = el["data"]
                fnt = bold_text_font if tb.get("is_bold") else text_font
                for line in tb["text"].split("\n"):
                    stripped = line.strip()
                    if stripped:
                        c = ws.cell(row=curr_row, column=1, value=stripped)
                        c.font = fnt
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                        max_col_widths[1] = max(max_col_widths.get(1, 30), min(85, len(stripped) + 5))
                        curr_row += 1
                curr_row += 1
            elif el["type"] == "table":
                rows = el["rows"]
                if rows:
                    has_hdr = not _row_looks_like_data(rows[0])
                    curr_row, col_w = write_table_to_sheet(ws, curr_row, rows, has_header=has_hdr)
                    for col_idx, w_val in col_w.items():
                        max_col_widths[col_idx] = max(max_col_widths.get(col_idx, 12), w_val)
                    curr_row += 1

        apply_col_widths(ws, max_col_widths)

    wb.save(output_path)


def _row_looks_like_data(row: List[str]) -> bool:
    """Returns True if row 0 looks like data (currency/numbers) rather than column headers."""
    if not row:
        return False
    currency_or_num = 0
    for cell in row:
        s = str(cell or "").strip()
        if re.search(r"^\$?\s*-?\d[\d.,]*$", s) or re.search(r"\$\s*\d", s):
            currency_or_num += 1
    return currency_or_num >= 1


def _clean_csv_cell(val: str) -> str:
    """Cleans currency spacing/trailing dashes ('$ 631.00 -' -> '$631.00') while preserving exact text."""
    s = re.sub(r"\s+", " ", str(val or "")).strip()
    if not s:
        return ""
    if "$" in s:
        s = re.sub(r"\$\s+(?=\d)", "$", s)
        s = re.sub(r"\s*[-–—]+$", "", s).strip()
    return s


def _strip_top_metadata_rows(rows: List[List[str]]) -> List[List[str]]:
    """
    Removes sparse metadata rows at the top of a table (e.g. 'PROVEEDOR | LAB...', 'CLIENTE | CNBV')
    so the table starts directly at its real header row.
    """
    if len(rows) < 3:
        return rows
    ncols = max(len(r) for r in rows)
    if ncols < 4:
        return rows
    for idx in range(min(4, len(rows))):
        filled = sum(1 for c in rows[idx] if str(c or "").strip() != "")
        # Real header row of main table fills >= half of the columns (e.g. >= 4 of 7)
        if filled >= max(3, ncols // 2 + 1):
            return rows[idx:]
    return rows


def _filter_and_merge_main_tables(tables_list: List[List[List[str]]]) -> List[List[List[str]]]:
    """
    Selects the main data table(s) (ignoring small 2-col signature/address noise when a wider
    main table exists), strips top metadata rows, and merges consecutive same-width tables.
    """
    non_empty = [t for t in tables_list if t and any(any(c.strip() for c in r) for r in t)]
    if not non_empty:
        return []

    max_cols = max(len(t[0]) for t in non_empty)
    if max_cols >= 4:
        # Discard narrow noise tables (e.g. 2-col signature/address blocks)
        non_empty = [t for t in non_empty if len(t[0]) >= max(3, max_cols - 1)]

    def _norm_r(r: List[str]) -> List[str]:
        return [re.sub(r"\s+", " ", str(c or "")).strip().upper() for c in r]

    merged: List[List[List[str]]] = []
    for rows in non_empty:
        if not rows:
            continue
        if not merged:
            cleaned_rows = _strip_top_metadata_rows(list(rows))
            merged.append(cleaned_rows)
        elif len(rows[0]) == len(merged[-1][0]):
            start_i = 1 if len(rows) > 1 and _norm_r(rows[0]) == _norm_r(merged[-1][0]) else 0
            merged[-1].extend(rows[start_i:])
        else:
            merged.append(_strip_top_metadata_rows(list(rows)))
    return merged


def generate_csv_from_pages(pages_data: List[dict], output_path: str):
    """
    Extracts the main table continuously into a clean UTF-8-SIG CSV file ready for Excel:
    - Ignores document noise, top metadata rows, and signature/address blocks.
    - Single-row headers (or Columna_1..N if no visible header).
    - Multi-page continuity without splitting rows.
    - Cleans trailing dashes/spaces in currency amounts and quotes cells containing commas.
    """
    all_tables = []
    for p in pages_data:
        for t in p.get("tables", []):
            if t.get("rows"):
                all_tables.append(t["rows"])

    merged = _filter_and_merge_main_tables(all_tables)
    if not merged:
        raise HTTPException(
            status_code=400,
            detail="No se detectaron tablas en el archivo seleccionado.",
        )

    with open(output_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, delimiter=",", quotechar='"', quoting=csv.QUOTE_MINIMAL)
        for t_idx, rows in enumerate(merged):
            if not rows:
                continue
            num_cols = max(len(r) for r in rows)
            if _row_looks_like_data(rows[0]):
                writer.writerow([f"Columna_{i + 1}" for i in range(num_cols)])
            for r in rows:
                padded = [_clean_csv_cell(c) for c in r] + [""] * (num_cols - len(r))
                writer.writerow(padded)
            if t_idx < len(merged) - 1:
                writer.writerow([])
