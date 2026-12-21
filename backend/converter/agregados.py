import base64
import json
import os
import re
import unicodedata
import urllib.request
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from fastapi import HTTPException
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .excel_utils import get_number_format, parse_numeric_value

KNOWN_CARTERAS = [
    "BANRURAL",
    "INDEP",
    "LYF",
    "CNBV",
    "BANCOMEXT",
    "PEMEX",
    "CFE",
    "IMSS",
    "ISSSTE",
    "NAFIN",
    "BANOBRAS",
    "SHCP",
    "SAT",
    "CFE",
    "FIRA",
    "SAE",
]


def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text or "")
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def _norm_header(text: str) -> str:
    s = _strip_accents(text).upper()
    s = re.sub(r"[^A-Z0-9\s/]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def extract_agregados_metadata(full_text: str, filename: str = "") -> Dict[str, str]:
    """Extracts optional oficio metadata from document text and filename; defaults to 'N/A'."""
    meta = {
        "proveedor": "N/A",
        "rfc": "N/A",
        "contacto": "N/A",
        "destinatario": "N/A",
        "fecha": "N/A",
        "asunto": "N/A",
        "cartera": "N/A",
    }

    text = full_text or ""

    # RFC (Mexican 12 or 13 char RFC)
    rfc_match = re.search(r"\b([A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3})\b", text.upper())
    if rfc_match:
        meta["rfc"] = rfc_match.group(1)

    # Fecha
    fecha_patterns = [
        r"(?:FECHA|CIUDAD DE MÉXICO|CDMX|MÉXICO,?\s*D\.?F\.?)[,:\s]+(\d{1,2}\s+de\s+[a-zA-Z]+\s+de\s+\d{4})",
        r"\b(\d{1,2}\s+de\s+(?:enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre)\s+de\s+\d{4})\b",
        r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})\b",
    ]
    for pat in fecha_patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m:
            meta["fecha"] = m.group(1).strip()
            break

    # Asunto
    asunto_m = re.search(r"(?:ASUNTO|REF\.?|REFERENCIA)\s*[:\-]\s*(.+)", text, re.IGNORECASE)
    if asunto_m:
        meta["asunto"] = asunto_m.group(1).strip()[:160]

    # Destinatario
    dest_m = re.search(
        r"(?:AT['’]?N|ATENCI[ÓO]N|DIRIGIDO A|DESTINATARIO)\s*[:\-]\s*(.+)",
        text,
        re.IGNORECASE,
    )
    if dest_m:
        meta["destinatario"] = dest_m.group(1).strip()[:120]

    # Proveedor / Hospital
    prov_m = re.search(
        r"(?:PROVEEDOR|HOSPITAL|CL[ÍI]NICA|RAZ[ÓO]N SOCIAL|LABORATORIO)\s*[:\-]\s*(.+)",
        text,
        re.IGNORECASE,
    )
    if prov_m:
        meta["proveedor"] = prov_m.group(1).strip()[:120]
    else:
        # Try first prominent uppercase line with Hospital/Clinica/Laboratorio/SA de CV
        for line in text.splitlines()[:15]:
            l_clean = line.strip()
            if re.search(r"\b(HOSPITAL|CL[ÍI]NICA|LABORATORIO|CENTRO M[ÉE]DICO|S\.A\.|S\.C\.)\b", l_clean, re.IGNORECASE):
                meta["proveedor"] = l_clean[:120]
                break

    # Contacto / Firma
    cont_m = re.search(
        r"(?:ATENTAMENTE|EJECUTIVO COMERCIAL|CONTACTO|FIRMA)\s*[:\-]?\s*\n?\s*([A-ZÁÉÍÓÚÑ][A-Za-zÁÉÍÓÚÑáéíóúñ.\s]{4,80})",
        text,
        re.IGNORECASE,
    )
    if cont_m:
        meta["contacto"] = re.sub(r"\s+", " ", cont_m.group(1)).strip()[:100]

    # Cartera / Cliente (body first, then filename)
    cartera_m = re.search(r"(?:CARTERA|CLIENTE|CONVENIO)\s*[:\-]\s*([A-Z0-9\s\-_]{2,40})", text, re.IGNORECASE)
    if cartera_m:
        meta["cartera"] = cartera_m.group(1).strip().splitlines()[0][:40]
    else:
        combined_search = f"{text.upper()} {filename.upper()}"
        for known in KNOWN_CARTERAS:
            if re.search(rf"\b{re.escape(known)}\b", combined_search) or known in filename.upper():
                meta["cartera"] = known
                break

    return meta


def _map_agregados_headers(header_row: List[str]) -> Optional[Dict[str, int]]:
    """
    Maps flexible column headers to canonical Agregados keys:
    cod_prov, desc_prov, cod_callmed, desc_callmed, costo_sin_iva, con_iva (optional).
    """
    normed = [_norm_header(h) for h in header_row]
    mapping: Dict[str, int] = {}

    for idx, h in enumerate(normed):
        if not h:
            continue
        if ("CALLMED" in h and ("COD" in h or "CLAVE" in h or "ID" in h)) or re.search(r"\bCPT\b", h):
            mapping.setdefault("cod_callmed", idx)
        elif "CALLMED" in h and ("DESC" in h or "NOMBRE" in h or "ESTUDIO" in h or "CONCEPTO" in h):
            mapping.setdefault("desc_callmed", idx)
        elif ("PROV" in h or "HOSP" in h or "LAB" in h) and ("COD" in h or "CLAVE" in h or "ID" in h):
            mapping.setdefault("cod_prov", idx)
        elif ("PROV" in h or "HOSP" in h or "LAB" in h) and ("DESC" in h or "NOMBRE" in h or "ESTUDIO" in h or "CONCEPTO" in h):
            mapping.setdefault("desc_prov", idx)
        elif "SIN IVA" in h or "S/IVA" in h or "ANTES DE IVA" in h or "SUBTOTAL" in h:
            mapping.setdefault("costo_sin_iva", idx)
        elif "CON IVA" in h or "C/IVA" in h or "IVA INCLUIDO" in h or "TOTAL" in h:
            mapping.setdefault("con_iva", idx)

    # Pair generic DESCRIPCION/DESCRPCION columns with the CODIGO/CPT column to their left
    desc_indices = [
        idx for idx, h in enumerate(normed)
        if idx not in mapping.values() and ("DESC" in h or "DESCR" in h or "ESTUDIO" in h or "CONCEPTO" in h) and "TIPO DE" not in h
    ]
    if "cod_callmed" in mapping and "desc_callmed" not in mapping:
        for d_idx in desc_indices:
            if d_idx > mapping["cod_callmed"] and ("cod_prov" not in mapping or mapping["cod_callmed"] > mapping["cod_prov"] or d_idx < mapping["cod_prov"]):
                mapping["desc_callmed"] = d_idx
                break
    if "cod_prov" in mapping and "desc_prov" not in mapping:
        for d_idx in desc_indices:
            if d_idx not in mapping.values() and d_idx > mapping["cod_prov"]:
                mapping["desc_prov"] = d_idx
                break

    # Secondary pass for generic headers when explicit 'PROVEEDOR'/'CALLMED' wasn't repeated
    if "cod_prov" not in mapping:
        for idx, h in enumerate(normed):
            if idx not in mapping.values() and ("COD" in h or "CLAVE" in h):
                mapping["cod_prov"] = idx
                break
    if "desc_prov" not in mapping:
        for idx, h in enumerate(normed):
            if idx not in mapping.values() and ("DESC" in h or "DESCR" in h or "ESTUDIO" in h or "CONCEPTO" in h or "SERVICIO" in h) and "TIPO DE" not in h:
                mapping["desc_prov"] = idx
                break
    if "cod_callmed" not in mapping:
        for idx, h in enumerate(normed):
            if idx not in mapping.values() and ("COD" in h or "CLAVE" in h or "CALLMED" in h):
                mapping["cod_callmed"] = idx
                break
    if "desc_callmed" not in mapping:
        for idx, h in enumerate(normed):
            if idx not in mapping.values() and ("DESC" in h or "DESCR" in h or "HOMOLOG" in h or "CALLMED" in h):
                mapping["desc_callmed"] = idx
                break
    if "costo_sin_iva" not in mapping:
        for idx, h in enumerate(normed):
            if idx not in mapping.values() and ("COSTO" in h or "PRECIO" in h or "IMPORTE" in h or "MONTO" in h or "TARIFA" in h):
                mapping["costo_sin_iva"] = idx
                break

    required = {"cod_prov", "desc_prov", "costo_sin_iva"}
    if required.issubset(mapping.keys()):
        return mapping

    # Positional fallback if table has 3, 4, 5 or 6 columns and looks like an Agregados table
    if len(header_row) in (3, 4, 5, 6):
        joined = " ".join(normed)
        if any(k in joined for k in ("CALLMED", "PROVEEDOR", "COSTO", "IVA", "CODIGO", "CLAVE", "SERVICIO", "SUB TOTAL")):
            if len(header_row) == 3:
                return {"cod_prov": 0, "desc_prov": 1, "costo_sin_iva": 2}
            if len(header_row) == 4:
                return {"cod_prov": 0, "desc_prov": 1, "costo_sin_iva": 2, "con_iva": 3}
            pos_map = {
                "cod_prov": 0,
                "desc_prov": 1,
                "cod_callmed": 2,
                "desc_callmed": 3,
                "costo_sin_iva": 4,
            }
            if len(header_row) == 6:
                pos_map["con_iva"] = 5
            return pos_map

    return None


def _split_stacked_codes(val: str) -> List[str]:
    """Splits stacked/grouped provider codes separated by newlines, semicolons, or slashes."""
    s = (val or "").strip()
    if not s:
        return [""]
    # First split by newline
    lines = [ln.strip() for ln in s.splitlines() if ln.strip()]
    if len(lines) > 1:
        return lines
    # Split by semicolon or pipe
    if ";" in s or "|" in s:
        parts = [p.strip() for p in re.split(r"[;|]", s) if p.strip()]
        if len(parts) > 1:
            return parts
    # Split by comma only if all parts look like short codes (no spaces inside)
    if "," in s:
        parts = [p.strip() for p in s.split(",") if p.strip()]
        if len(parts) > 1 and all(" " not in p and len(p) <= 25 for p in parts):
            return parts
    return [s]


def _check_ocr_uncertainty(row_dict: Dict[str, Any], from_ocr: bool) -> bool:
    """Flags rows that came from OCR and contain characters prone to misreading."""
    if not from_ocr:
        return False
    for key in ("cod_prov", "cod_callmed"):
        v = str(row_dict.get(key, ""))
        # Mixed letters/digits in short codes or ambiguous chars
        if re.search(r"[OISB]", v) and re.search(r"\d", v):
            return True
    for key in ("costo_sin_iva", "con_iva"):
        v = str(row_dict.get(key, ""))
        if v and not isinstance(row_dict.get(key), (int, float)):
            return True
    return False


def try_extract_agregados_with_vision(pages_data: List[dict], filename: str) -> Optional[Dict[str, Any]]:
    """
    Optional Gemini Vision extraction for scanned/blurry PDFs when GEMINI_API_KEY is set.
    Returns structured dict or None if unavailable/unconfigured.
    """
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        return None

    # Only use Vision if pages have page_png and little/no native text, or tables failed
    images_b64 = []
    for p in pages_data[:6]:  # limit pages per request
        if p.get("page_png"):
            images_b64.append(base64.b64encode(p["page_png"]).decode("ascii"))
    if not images_b64:
        return None

    prompt = (
        "Extrae la información de este oficio PDF de 'Agregados' (solicitud de alta de costos médicos) "
        "y devuelve ÚNICAMENTE un JSON válido con esta estructura:\n"
        "{\n"
        '  "metadata": {"proveedor": "", "rfc": "", "contacto": "", "destinatario": "", "fecha": "", "asunto": "", "cartera": ""},\n'
        '  "tiene_con_iva": true/false,\n'
        '  "filas": [\n'
        "    {\n"
        '      "codigo_proveedor": "texto",\n'
        '      "descripcion_proveedor": "texto",\n'
        '      "codigo_callmed": "texto",\n'
        '      "descripcion_callmed": "texto",\n'
        '      "costo_sin_iva": 0.0,\n'
        '      "con_iva": 0.0,\n'
        '      "baja_confianza": false,\n'
        '      "observacion_semantica": ""\n'
        "    }\n"
        "  ]\n"
        "}\n"
        "Reglas:\n"
        "- Si un metadato no existe usa 'N/A'.\n"
        "- Desagrupa celdas combinadas o múltiples códigos de proveedor en filas individuales replicando Callmed y costo.\n"
        "- No redondees decimales (conserva 2, 3 o más decimales exactos).\n"
        "- Marca baja_confianza=true si hay caracteres borrosos o ambiguos (0/O, 1/I, 5/S, 8/B).\n"
        "- En observacion_semantica anota brevemente solo si hay discrepancia evidente entre descripcion_proveedor y descripcion_callmed; si coinciden, deja ''.\n"
        f"- Nombre del archivo: {filename}"
    )

    parts: List[Dict[str, Any]] = [{"text": prompt}]
    for b64 in images_b64:
        parts.append({"inline_data": {"mime_type": "image/png", "data": b64}})

    payload = json.dumps({
        "contents": [{"parts": parts}],
        "generationConfig": {"response_mime_type": "application/json", "temperature": 0.1},
    }).encode("utf-8")

    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
    req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"}, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            body = json.loads(resp.read().decode("utf-8"))
        text_out = body["candidates"][0]["content"]["parts"][0]["text"]
        parsed = json.loads(text_out)
        if isinstance(parsed, dict) and parsed.get("filas"):
            return parsed
    except Exception as e:
        print(f"Vision API fallback triggered: {e}")
    return None


def extract_agregados_data(pages_data: List[dict], full_text: str, filename: str) -> Dict[str, Any]:
    """
    Extracts and normalizes Agregados metadata + ungrouped table rows from pages_data.
    Uses Vision API automatically for scanned/empty-table documents if GEMINI_API_KEY is configured.
    """
    has_any_tables = any(p.get("tables") for p in pages_data)
    all_ocr = all(p.get("from_ocr", False) for p in pages_data) if pages_data else False

    if (not has_any_tables or all_ocr) and os.environ.get("GEMINI_API_KEY"):
        vision_res = try_extract_agregados_with_vision(pages_data, filename)
        if vision_res:
            meta = vision_res.get("metadata", {})
            if meta.get("cartera", "N/A") in ("", "N/A"):
                meta["cartera"] = extract_agregados_metadata(full_text, filename)["cartera"]
            rows_out = []
            tiene_con_iva = bool(vision_res.get("tiene_con_iva", False))
            for f in vision_res.get("filas", []):
                c_sin, _, dec_sin = parse_numeric_value(f.get("costo_sin_iva"))
                c_con, _, dec_con = parse_numeric_value(f.get("con_iva")) if tiene_con_iva else ("", False, 0)
                rows_out.append({
                    "cod_prov": str(f.get("codigo_proveedor", "")).strip(),
                    "desc_prov": str(f.get("descripcion_proveedor", "")).strip(),
                    "cod_callmed": str(f.get("codigo_callmed", "")).strip(),
                    "desc_callmed": str(f.get("descripcion_callmed", "")).strip(),
                    "costo_sin_iva": c_sin,
                    "costo_sin_iva_decs": dec_sin,
                    "con_iva": c_con,
                    "con_iva_decs": dec_con,
                    "baja_confianza": bool(f.get("baja_confianza", False)),
                    "observacion_semantica": str(f.get("observacion_semantica", "")).strip(),
                })
            if rows_out:
                return {"metadata": meta, "tiene_con_iva": tiene_con_iva, "filas": rows_out}

    metadata = extract_agregados_metadata(full_text, filename)
    extracted_rows: List[Dict[str, Any]] = []
    tiene_con_iva = False
    last_mapping: Optional[Dict[str, int]] = None

    for p in pages_data:
        from_ocr = bool(p.get("from_ocr", False))
        for tab in p.get("tables", []):
            raw_rows = tab.get("rows", [])
            if not raw_rows:
                continue

            # Find header row within first 3 rows
            mapping = None
            data_start_idx = 0
            for r_i in range(min(3, len(raw_rows))):
                candidate = _map_agregados_headers(raw_rows[r_i])
                if candidate:
                    mapping = candidate
                    data_start_idx = r_i + 1
                    last_mapping = mapping
                    break

            if mapping is None and last_mapping is not None:
                # Continuation table on subsequent page without repeated header
                max_idx = max(last_mapping.values())
                if len(raw_rows[0]) > max_idx:
                    mapping = last_mapping
                    data_start_idx = 0

            if mapping is None:
                continue

            if "con_iva" in mapping:
                tiene_con_iva = True

            for row in raw_rows[data_start_idx:]:
                def _get(col_key: str) -> str:
                    idx = mapping.get(col_key)
                    if idx is not None and idx < len(row):
                        return str(row[idx] or "").strip()
                    return ""

                cod_prov_raw = _get("cod_prov")
                desc_prov_raw = _get("desc_prov")
                cod_callmed = _get("cod_callmed")
                desc_callmed = _get("desc_callmed")
                costo_raw = _get("costo_sin_iva")
                con_iva_raw = _get("con_iva")

                # Skip empty or repeated header rows
                if not any([cod_prov_raw, desc_prov_raw, cod_callmed, costo_raw]):
                    continue
                if _norm_header(cod_prov_raw) in ("CODIGO PROVEEDOR", "COD PROVEEDOR", "CLAVE PROVEEDOR"):
                    continue

                costo_val, _, costo_decs = parse_numeric_value(costo_raw)
                con_iva_val, _, con_iva_decs = parse_numeric_value(con_iva_raw) if "con_iva" in mapping else ("", False, 0)

                # Mandatory ungrouping for stacked provider codes
                prov_codes = _split_stacked_codes(cod_prov_raw)
                desc_lines = [ln.strip() for ln in desc_prov_raw.splitlines() if ln.strip()]

                for i_code, single_code in enumerate(prov_codes):
                    single_desc = desc_lines[i_code] if len(desc_lines) == len(prov_codes) else re.sub(r"\s+", " ", desc_prov_raw).strip()
                    item = {
                        "cod_prov": single_code,
                        "desc_prov": single_desc,
                        "cod_callmed": re.sub(r"\s+", " ", cod_callmed).strip(),
                        "desc_callmed": re.sub(r"\s+", " ", desc_callmed).strip(),
                        "costo_sin_iva": costo_val,
                        "costo_sin_iva_decs": costo_decs,
                        "con_iva": con_iva_val,
                        "con_iva_decs": con_iva_decs,
                        "baja_confianza": False,
                        "observacion_semantica": "",
                    }
                    item["baja_confianza"] = _check_ocr_uncertainty(item, from_ocr)
                    extracted_rows.append(item)

    if not extracted_rows:
        raise HTTPException(
            status_code=400,
            detail="No se detectaron tablas con estructura de Agregados (Código Proveedor, Descripción, Código Callmed, Costo). Prueba con 'Solo detectar tablas' o 'Todo el archivo'.",
        )

    return {
        "metadata": metadata,
        "tiene_con_iva": tiene_con_iva,
        "filas": extracted_rows,
    }


def build_agregados_filename(metadata: Dict[str, str]) -> str:
    """Builds AGREGADOS_[CARTERA]_[FECHA]_[PROVEEDOR].xlsx omitting [CARTERA] if N/A."""
    def _sanitize(val: str, fallback: str = "") -> str:
        s = (val or "").strip()
        if not s or s.upper() == "N/A":
            return fallback
        s = _strip_accents(s).upper()
        s = re.sub(r"[^A-Z0-9_-]+", "_", s).strip("_")
        return s[:35] or fallback

    parts = ["AGREGADOS"]
    cartera = _sanitize(metadata.get("cartera", ""))
    if cartera:
        parts.append(cartera)
    fecha = _sanitize(metadata.get("fecha", ""), "SIN_FECHA")
    parts.append(fecha)
    prov = _sanitize(metadata.get("proveedor", ""), "PROVEEDOR")
    parts.append(prov)
    return "_".join(parts) + ".xlsx"


def generate_agregados_excel(agregados_data: Dict[str, Any], output_path: str):
    """
    Generates the 2-sheet openpyxl workbook ('Agregados' and 'Resumen_y_Validacion')
    with exact formatting, formulas, and conditional validation rules.
    """
    metadata = agregados_data["metadata"]
    tiene_con_iva = bool(agregados_data["tiene_con_iva"])
    filas = agregados_data["filas"]

    wb = openpyxl.Workbook()

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    alt_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    low_conf_fill = PatternFill(start_color="FFF3CD", end_color="FFF3CD", fill_type="solid")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell_font = Font(name="Calibri", size=10, color="0F172A")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    title_font = Font(name="Calibri", size=13, bold=True, color="1F3864")

    # -----------------------------------------------------------------
    # SHEET 1: Agregados
    # -----------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "Agregados"

    headers_1 = [
        "CODIGO PROVEEDOR",
        "DESCRIPCION PROVEEDOR",
        "CODIGO CALLMED",
        "DESCRIPCION CALLMED",
        "COSTO SIN IVA",
    ]
    if tiene_con_iva:
        headers_1.append("CON IVA")

    for c_idx, h_text in enumerate(headers_1, start=1):
        cell = ws1.cell(row=1, column=c_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    col_widths_1 = {i + 1: len(h) + 6 for i, h in enumerate(headers_1)}

    for r_offset, item in enumerate(filas, start=2):
        is_low = bool(item.get("baja_confianza", False))
        row_fill = low_conf_fill if is_low else (alt_fill if r_offset % 2 == 1 else white_fill)

        # Text columns
        text_vals = [
            (1, item.get("cod_prov", "")),
            (2, item.get("desc_prov", "")),
            (3, item.get("cod_callmed", "")),
            (4, item.get("desc_callmed", "")),
        ]
        for c_idx, val in text_vals:
            c = ws1.cell(row=r_offset, column=c_idx, value=str(val or ""))
            c.font = cell_font
            c.fill = row_fill
            c.border = border
            c.number_format = "@"
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            col_widths_1[c_idx] = max(col_widths_1[c_idx], min(50, len(str(val or "")) + 4))

        # COSTO SIN IVA
        c_sin = ws1.cell(row=r_offset, column=5, value=item.get("costo_sin_iva", ""))
        c_sin.font = cell_font
        c_sin.fill = row_fill
        c_sin.border = border
        is_num_sin = isinstance(item.get("costo_sin_iva"), (int, float))
        c_sin.number_format = get_number_format(True, item.get("costo_sin_iva_decs", 2), is_num_sin)
        c_sin.alignment = Alignment(horizontal="right" if is_num_sin else "left", vertical="center")
        col_widths_1[5] = max(col_widths_1[5], 18)

        # CON IVA (optional)
        if tiene_con_iva:
            c_con = ws1.cell(row=r_offset, column=6, value=item.get("con_iva", ""))
            c_con.font = cell_font
            c_con.fill = row_fill
            c_con.border = border
            is_num_con = isinstance(item.get("con_iva"), (int, float))
            c_con.number_format = get_number_format(True, item.get("con_iva_decs", 2), is_num_con)
            c_con.alignment = Alignment(horizontal="right" if is_num_con else "left", vertical="center")
            col_widths_1[6] = max(col_widths_1[6], 18)

    ws1.freeze_panes = "A2"
    last_row_1 = max(2, len(filas) + 1)
    ws1.auto_filter.ref = f"A1:{get_column_letter(len(headers_1))}{last_row_1}"
    for c_idx, w in col_widths_1.items():
        ws1.column_dimensions[get_column_letter(c_idx)].width = w

    # -----------------------------------------------------------------
    # SHEET 2: Resumen_y_Validacion
    # -----------------------------------------------------------------
    ws2 = wb.create_sheet(title="Resumen_y_Validacion")

    ws2.cell(row=1, column=1, value="RESUMEN Y VALIDACIÓN DE AGREGADOS").font = title_font

    meta_rows = [
        ("Proveedor / Hospital:", metadata.get("proveedor", "N/A")),
        ("RFC:", metadata.get("rfc", "N/A")),
        ("Contacto / Firma:", metadata.get("contacto", "N/A")),
        ("Destinatario:", metadata.get("destinatario", "N/A")),
        ("Fecha del Oficio:", metadata.get("fecha", "N/A")),
        ("Asunto:", metadata.get("asunto", "N/A")),
        ("Cartera / Cliente:", metadata.get("cartera", "N/A")),
    ]

    for idx, (label, val) in enumerate(meta_rows, start=3):
        c_lbl = ws2.cell(row=idx, column=1, value=label)
        c_lbl.font = bold_font
        c_lbl.fill = alt_fill
        c_lbl.border = border
        c_val = ws2.cell(row=idx, column=2, value=val)
        c_val.font = cell_font
        c_val.border = border

    table_start_row = 12
    data_start_row = table_start_row + 1
    data_end_row = data_start_row + len(filas) - 1

    if tiene_con_iva:
        headers_2 = [
            "CODIGO PROVEEDOR",
            "CODIGO CALLMED",
            "COSTO SIN IVA (PDF)",
            "CON IVA (PDF)",
            "CON IVA CALCULADO (16%)",
            "DIFERENCIA IVA",
            "ALERTA / VALIDACIÓN",
            "OBSERVACIÓN SEMÁNTICA",
        ]
        alert_col_idx = 7
        obs_col_idx = 8
        sum_cols = [3, 4, 5, 6]
    else:
        headers_2 = [
            "CODIGO PROVEEDOR",
            "CODIGO CALLMED",
            "COSTO SIN IVA (PDF)",
            "IVA CALCULADO (16%)",
            "CON IVA CALCULADO (16%)",
            "ALERTA / VALIDACIÓN",
            "OBSERVACIÓN SEMÁNTICA",
        ]
        alert_col_idx = 6
        obs_col_idx = 7
        sum_cols = [3, 4, 5]

    alert_col_letter = get_column_letter(alert_col_idx)

    # KPI formulas in metadata block
    ws2.cell(row=3, column=4, value="Total de Registros:").font = bold_font
    c_tot_reg = ws2.cell(row=3, column=5, value=f"=COUNTA(A{data_start_row}:A{data_end_row})")
    c_tot_reg.font = bold_font
    c_tot_reg.number_format = "#,##0"

    ws2.cell(row=4, column=4, value="Total con Alerta:").font = bold_font
    c_tot_al = ws2.cell(
        row=4,
        column=5,
        value=f'=COUNTIF({alert_col_letter}{data_start_row}:{alert_col_letter}{data_end_row}, "<>OK")',
    )
    c_tot_al.font = bold_font
    c_tot_al.number_format = "#,##0"

    for c_idx, h_text in enumerate(headers_2, start=1):
        c = ws2.cell(row=table_start_row, column=c_idx, value=h_text)
        c.font = header_font
        c.fill = header_fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for i, item in enumerate(filas):
        r2 = data_start_row + i
        r1 = 2 + i
        row_fill = alt_fill if r2 % 2 == 1 else white_fill

        # Linked codes & costs from Sheet 1
        c_prov = ws2.cell(row=r2, column=1, value=f"=Agregados!A{r1}")
        c_prov.number_format = "@"
        c_call = ws2.cell(row=r2, column=2, value=f"=Agregados!C{r1}")
        c_call.number_format = "@"
        c_sin = ws2.cell(row=r2, column=3, value=f"=Agregados!E{r1}")
        c_sin.number_format = "$#,##0.00"

        if tiene_con_iva:
            c_con = ws2.cell(row=r2, column=4, value=f"=Agregados!F{r1}")
            c_con.number_format = "$#,##0.00"
            c_calc = ws2.cell(row=r2, column=5, value=f"=ROUND(C{r2}*1.16, 2)")
            c_calc.number_format = "$#,##0.00"
            c_diff = ws2.cell(row=r2, column=6, value=f"=ROUND(D{r2}-E{r2}, 2)")
            c_diff.number_format = "$#,##0.00"

            alert_formula = (
                f'=IF(COUNTIF($A${data_start_row}:$A${data_end_row}, A{r2})>1, "Revisar: Código proveedor duplicado", '
                f'IF(COUNTIF($B${data_start_row}:$B${data_end_row}, B{r2})>1, "Revisar: Código Callmed compartido/duplicado", '
                f'IF(A{r2}=B{r2}, "Revisar: Código Callmed igual a Proveedor", '
                f'IF(ABS(F{r2})>0.01, "Revisar: Diferencia IVA", "OK"))))'
            )
        else:
            c_iva = ws2.cell(row=r2, column=4, value=f"=ROUND(C{r2}*0.16, 2)")
            c_iva.number_format = "$#,##0.00"
            c_calc = ws2.cell(row=r2, column=5, value=f"=ROUND(C{r2}*1.16, 2)")
            c_calc.number_format = "$#,##0.00"

            alert_formula = (
                f'=IF(COUNTIF($A${data_start_row}:$A${data_end_row}, A{r2})>1, "Revisar: Código proveedor duplicado", '
                f'IF(COUNTIF($B${data_start_row}:$B${data_end_row}, B{r2})>1, "Revisar: Código Callmed compartido/duplicado", '
                f'IF(A{r2}=B{r2}, "Revisar: Código Callmed igual a Proveedor", "OK")))'
            )

        ws2.cell(row=r2, column=alert_col_idx, value=alert_formula)
        ws2.cell(row=r2, column=obs_col_idx, value=item.get("observacion_semantica", ""))

        for c_idx in range(1, len(headers_2) + 1):
            c = ws2.cell(row=r2, column=c_idx)
            c.font = cell_font
            c.fill = row_fill
            c.border = border
            c.alignment = Alignment(
                horizontal="right" if c_idx in sum_cols else "left",
                vertical="center",
                wrap_text=True,
            )

    # Totals row
    tot_row = data_end_row + 1
    c_tot_lbl = ws2.cell(row=tot_row, column=1, value="TOTALES")
    c_tot_lbl.font = bold_font
    c_tot_lbl.fill = total_fill
    c_tot_lbl.border = border
    ws2.cell(row=tot_row, column=2, value="").fill = total_fill
    ws2.cell(row=tot_row, column=2).border = border

    for c_idx in range(3, len(headers_2) + 1):
        col_let = get_column_letter(c_idx)
        c = ws2.cell(row=tot_row, column=c_idx)
        c.fill = total_fill
        c.border = border
        c.font = bold_font
        if c_idx in sum_cols:
            c.value = f"=SUM({col_let}{data_start_row}:{col_let}{data_end_row})"
            c.number_format = "$#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")

    # Conditional formatting on Alert column
    alert_range = f"{alert_col_letter}{data_start_row}:{alert_col_letter}{data_end_row}"
    ok_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    ok_font = Font(color="166534", bold=True)
    warn_fill = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
    warn_font = Font(color="854D0E", bold=True)

    ws2.conditional_formatting.add(
        alert_range,
        CellIsRule(operator="equal", formula=['"OK"'], fill=ok_fill, font=ok_font),
    )
    ws2.conditional_formatting.add(
        alert_range,
        FormulaRule(formula=[f'{alert_col_letter}{data_start_row}<>"OK"'], fill=warn_fill, font=warn_font),
    )

    ws2.freeze_panes = f"A{data_start_row}"
    ws2.auto_filter.ref = f"A{table_start_row}:{get_column_letter(len(headers_2))}{data_end_row}"

    col_widths_2 = {
        1: 22,
        2: 22,
        3: 20,
        4: 20,
        5: 24,
        6: 22 if tiene_con_iva else 36,
        7: 36 if tiene_con_iva else 38,
        8: 38,
    }
    for c_idx in range(1, len(headers_2) + 1):
        ws2.column_dimensions[get_column_letter(c_idx)].width = col_widths_2.get(c_idx, 22)

    wb.save(output_path)
