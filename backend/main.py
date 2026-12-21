from fastapi import FastAPI, File, UploadFile, Form, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response, FileResponse
from fastapi.background import BackgroundTasks
import fitz  # PyMuPDF
import io
import json
import os
import re
import sys
import tempfile
import base64
import traceback
import subprocess
import zipfile
import numpy as np
from PIL import Image, ImageEnhance, ImageOps

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

try:
    import pdfplumber
except Exception:
    pdfplumber = None

import docx
from docx import Document as DocxDocument
from docx.shared import Inches as DocxInches, Pt as DocxPt, RGBColor as DocxRGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from pptx import Presentation
from pptx.util import Inches as PptxInches, Pt as PptxPt
from pptx.dml.color import RGBColor as PptxRGBColor

from converter import (
    analyze_source_file,
    build_agregados_filename,
    extract_agregados_data,
    generate_agregados_excel,
    generate_csv_from_pages,
    generate_excel_openpyxl,
)

# Aumentar lÃ­mite de campo form para python-multipart (permite imÃ¡genes grandes en base64)
try:
    import multipart.multipart as _mp
    _mp.MAX_FORM_MEMORY_SIZE = 100 * 1024 * 1024   # 100 MB
except Exception:
    pass

try:
    from starlette.formparsers import MultiPartParser
    MultiPartParser.max_file_size = 100 * 1024 * 1024  # 100 MB
except Exception:
    pass

app = FastAPI(title="PDF & Image Admin Converter API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition"],
)

IMAGE_EXTENSIONS = {"png", "jpg", "jpeg", "webp", "bmp", "tiff", "tif"}

# --- Servir el frontend desde el mismo backend (un solo servicio en la nube) ---
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STATIC_FILES = {
    "index.html": "text/html",
    "script.js": "application/javascript",
    "style.css": "text/css",
    "config.js": "application/javascript",
}


@app.get("/health")
def health():
    try:
        import rapidocr_onnxruntime  # noqa: F401
        ocr_engine = "rapidocr"
    except Exception as e:
        ocr_engine = f"fallback ({e})"
    return {"status": "ok", "ocr": ocr_engine}


@app.get("/")
def read_root():
    index_path = os.path.join(BASE_DIR, "index.html")
    if os.path.exists(index_path):
        return FileResponse(index_path, media_type="text/html")
    return {"status": "ok"}


@app.get("/{filename}")
def serve_static(filename: str):
    if filename in STATIC_FILES:
        path = os.path.join(BASE_DIR, filename)
        if os.path.exists(path):
            return FileResponse(path, media_type=STATIC_FILES[filename])
    raise HTTPException(status_code=404, detail="No encontrado")


# =====================================================================
# 1. EDITOR DE PDF ENDPOINT
# =====================================================================
@app.post("/api/pdf/edit")
async def edit_pdf(request: Request):
    try:
        form = await request.form(max_files=100, max_fields=100)
        file_upload = form.get("file")
        actions_str = form.get("actions", "[]")
        if file_upload is None:
            raise HTTPException(status_code=400, detail="No se recibiÃ³ el archivo PDF.")
        pdf_bytes = await file_upload.read()
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        action_list = json.loads(actions_str)

        for action in action_list:
            page_num = action.get("page", 1) - 1
            if page_num < 0 or page_num >= len(doc):
                continue

            page = doc[page_num]
            action_type = action.get("type")

            if action_type == "text":
                text = action.get("text", "")
                x = action.get("x", 0)
                y = action.get("y", 0)
                size = action.get("size", 12)
                color_hex = action.get("color", "#000000")
                is_bold = action.get("bold", False)

                try:
                    color_hex = color_hex.lstrip("#")
                    r = int(color_hex[0:2], 16) / 255.0
                    g = int(color_hex[2:4], 16) / 255.0
                    b = int(color_hex[4:6], 16) / 255.0
                    color_tuple = (r, g, b)
                except Exception:
                    color_tuple = (0, 0, 0)

                base_font = action.get("font", "helv")
                if is_bold:
                    if base_font == "helv":
                        fontname = "hebo"
                    elif base_font == "ti-ro":
                        fontname = "tibo"
                    elif base_font == "cour":
                        fontname = "cobo"
                    else:
                        fontname = "hebo"
                else:
                    fontname = base_font

                point = fitz.Point(x, y)
                page.insert_text(point, text, fontsize=size, color=color_tuple, fontname=fontname)

            elif action_type == "image":
                src = action.get("src", "")
                if src.startswith("data:image"):
                    try:
                        base64_data = src.split(",")[1]
                        image_bytes = base64.b64decode(base64_data)

                        x = action.get("x", 0)
                        y = action.get("y", 0)
                        w = action.get("width", 100)
                        h = action.get("height", 100)

                        rect = fitz.Rect(x, y, x + w, y + h)
                        page.insert_image(rect, stream=image_bytes)
                    except Exception as e:
                        print(f"Error inserting image: {e}")

            elif action_type == "watermark":
                text = action.get("text", "CONFIDENTIAL")
                rect = page.rect
                page.insert_text(
                    fitz.Point(rect.width / 4, rect.height / 2),
                    text,
                    fontsize=50,
                    color=(0.5, 0.5, 0.5),
                    rotate=45,
                    fill_opacity=0.3,
                )

        pdf_bytes_out = doc.tobytes(garbage=4, deflate=True)
        doc.close()
        return Response(
            content=pdf_bytes_out,
            media_type="application/pdf",
            headers={"Content-Disposition": 'attachment; filename="PdfEditado.pdf"'},
        )

    except HTTPException:
        raise
    except Exception as e:
        tb = traceback.format_exc()
        print(f"\n=== ERROR EN /api/pdf/edit ===\n{tb}\n=============================")
        raise HTTPException(status_code=500, detail=str(e))


# =====================================================================

# =====================================================================
# 4. GENERATORS FOR EXCEL (.XLSX), WORD (.DOCX), POWERPOINT (.PPTX)
# =====================================================================
def generate_excel(pages_data, output_path: str, mode: str = "all"):
    """Delegates Excel generation to openpyxl-based generator with exact numeric/currency formatting."""
    generate_excel_openpyxl(pages_data, output_path, mode=mode)


def set_docx_cell_background(cell, fill_hex: str):
    """Sets background color of a python-docx table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def add_table_to_docx(doc: DocxDocument, rows):
    """Adds a formatted editable table to a Word document."""
    if not rows or not rows[0]:
        return
    num_rows = len(rows)
    num_cols = len(rows[0])
    table = doc.add_table(rows=num_rows, cols=num_cols)
    table.style = "Table Grid"

    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            if c_idx >= num_cols:
                continue
            cell = table.cell(r_idx, c_idx)
            cell.text = str(val or "")
            if r_idx == 0:
                set_docx_cell_background(cell, "4F46E5")
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
                        run.font.color.rgb = DocxRGBColor(255, 255, 255)
                        run.font.size = DocxPt(10)
            else:
                if r_idx % 2 == 1:
                    set_docx_cell_background(cell, "F8FAFC")
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = DocxPt(10)


def generate_word(pages_data, output_path: str, mode: str = "all"):
    """
    Generates a Word (.docx) file from analyzed pages_data.
    mode: 'tables' (only detected tables) or 'all' (full document content + tables + images).
    """
    all_tables = []
    for p in pages_data:
        for t in p["tables"]:
            all_tables.append((p["page_num"], t["rows"]))

    if mode == "tables" and not all_tables:
        raise HTTPException(
            status_code=400,
            detail="No se detectaron tablas en el archivo seleccionado. Si deseas convertir todo el contenido, elige la opciÃ³n 'Convertir todo el archivo'.",
        )

    doc = DocxDocument()

    if mode == "tables":
        heading = doc.add_heading("Tablas Detectadas", level=1)
        for idx, (page_num, rows) in enumerate(all_tables):
            sub = doc.add_heading(f"Tabla {idx + 1} (PÃ¡gina {page_num})", level=2)
            add_table_to_docx(doc, rows)
            doc.add_paragraph("")
    else:
        for p_idx, p in enumerate(pages_data):
            if p_idx > 0:
                doc.add_page_break()

            elements = []
            for tb in p["text_blocks"]:
                elements.append({"type": "text", "y0": tb["bbox"][1], "data": tb})
            for tab in p["tables"]:
                elements.append({"type": "table", "y0": tab["bbox"][1], "data": tab})
            for img in p["images"]:
                elements.append({"type": "image", "y0": img["bbox"][1], "data": img})

            elements.sort(key=lambda el: el["y0"])

            if not elements:
                # Fallback: embed full page image if no text/tables/images were extracted
                img_stream = io.BytesIO(p["page_png"])
                doc.add_picture(img_stream, width=DocxInches(6.0))
                continue

            for el in elements:
                if el["type"] == "text":
                    tb = el["data"]
                    para = doc.add_paragraph()
                    run = para.add_run(tb["text"])
                    run.bold = bool(tb.get("is_bold"))
                    sz = float(tb.get("font_size", 11.0))
                    run.font.size = DocxPt(max(9.0, min(22.0, sz)))
                elif el["type"] == "table":
                    add_table_to_docx(doc, el["data"]["rows"])
                    doc.add_paragraph("")
                elif el["type"] == "image":
                    try:
                        img_stream = io.BytesIO(el["data"]["bytes"])
                        doc.add_picture(img_stream, width=DocxInches(4.5))
                    except Exception as e:
                        print(f"Could not insert image into Word: {e}")

    doc.save(output_path)


def add_editable_table_slide(prs: Presentation, title_text: str, rows):
    """Adds a slide with a native editable PowerPoint table."""
    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # Title box
    title_box = slide.shapes.add_textbox(PptxInches(0.6), PptxInches(0.4), PptxInches(12.0), PptxInches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.size = PptxPt(20)
    p.font.bold = True
    p.font.color.rgb = PptxRGBColor(30, 41, 59)

    num_rows = len(rows)
    num_cols = len(rows[0]) if rows else 1

    table_w = PptxInches(12.1)
    table_h = PptxInches(min(5.8, max(1.5, num_rows * 0.42)))
    graphic_frame = slide.shapes.add_table(
        num_rows, num_cols, PptxInches(0.6), PptxInches(1.2), table_w, table_h
    )
    table = graphic_frame.table

    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            if c_idx >= num_cols:
                continue
            cell = table.cell(r_idx, c_idx)
            cell.text = str(val or "")
            if r_idx == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = PptxRGBColor(79, 70, 229)
                for para in cell.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.bold = True
                        run.font.size = PptxPt(11)
                        run.font.color.rgb = PptxRGBColor(255, 255, 255)
            else:
                cell.fill.solid()
                if r_idx % 2 == 1:
                    cell.fill.fore_color.rgb = PptxRGBColor(248, 250, 252)
                else:
                    cell.fill.fore_color.rgb = PptxRGBColor(255, 255, 255)
                for para in cell.text_frame.paragraphs:
                    for run in para.runs:
                        run.font.size = PptxPt(10)
                        run.font.color.rgb = PptxRGBColor(15, 23, 42)


def generate_pptx(input_path: str, ext: str, pages_data, output_path: str, mode: str = "all"):
    """
    Generates a PowerPoint (.pptx) presentation.
    mode: 'tables' (creates slides with native editable PowerPoint tables for each detected table)
          'all' (converts entire file into slides, preserving visual layout and auto-splitting vertical dual-slide PDFs, plus editable table slides if tables exist).
    """
    all_tables = []
    for p in pages_data:
        for t in p["tables"]:
            all_tables.append((p["page_num"], t["rows"]))

    if mode == "tables" and not all_tables:
        raise HTTPException(
            status_code=400,
            detail="No se detectaron tablas en el archivo seleccionado. Si deseas convertir todo el contenido, elige la opciÃ³n 'Convertir todo el archivo'.",
        )

    prs = Presentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)
    blank_slide_layout = prs.slide_layouts[6]

    if mode == "tables":
        # Chunk large tables into max 14 rows per slide (including header)
        MAX_ROWS_PER_SLIDE = 14
        for idx, (page_num, rows) in enumerate(all_tables):
            header = rows[0]
            data_rows = rows[1:]
            if len(rows) <= MAX_ROWS_PER_SLIDE or not data_rows:
                add_editable_table_slide(prs, f"Tabla {idx + 1} (PÃ¡gina {page_num})", rows)
            else:
                for chunk_idx in range(0, len(data_rows), MAX_ROWS_PER_SLIDE - 1):
                    chunk = [header] + data_rows[chunk_idx:chunk_idx + MAX_ROWS_PER_SLIDE - 1]
                    part_num = (chunk_idx // (MAX_ROWS_PER_SLIDE - 1)) + 1
                    add_editable_table_slide(
                        prs,
                        f"Tabla {idx + 1} - Parte {part_num} (PÃ¡gina {page_num})",
                        chunk,
                    )
        prs.save(output_path)
        return

    # Mode == "all": Full document to PowerPoint
    if ext == "pdf":
        doc = fitz.open(input_path)
        for page_num in range(len(doc)):
            page = doc[page_num]
            w = page.rect.width
            h = page.rect.height

            # HeurÃ­stica de divisiÃ³n: Si es Vertical (Portrait), asumimos 2 diapositivas por hoja (mitad superior e inferior)
            if h > w and (h / w) > 1.1:
                rect1 = fitz.Rect(0, 0, w, h / 2)
                rect2 = fitz.Rect(0, h / 2, w, h)
                for rect in [rect1, rect2]:
                    pix = page.get_pixmap(clip=rect, dpi=150)
                    img_stream = io.BytesIO(pix.tobytes("png"))
                    slide = prs.slides.add_slide(blank_slide_layout)
                    slide.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
            else:
                pix = page.get_pixmap(dpi=150)
                img_stream = io.BytesIO(pix.tobytes("png"))
                slide = prs.slides.add_slide(blank_slide_layout)
                slide.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)
        doc.close()
    else:
        # Image input -> Add image slide maintaining aspect ratio centered on slide
        for p in pages_data:
            slide = prs.slides.add_slide(blank_slide_layout)
            img_stream = io.BytesIO(p["page_png"])
            slide.shapes.add_picture(img_stream, 0, 0, width=prs.slide_width, height=prs.slide_height)

    # Also append editable table slides at the end if tables were detected in the file
    if all_tables:
        MAX_ROWS_PER_SLIDE = 14
        for idx, (page_num, rows) in enumerate(all_tables):
            header = rows[0]
            data_rows = rows[1:]
            if len(rows) <= MAX_ROWS_PER_SLIDE or not data_rows:
                add_editable_table_slide(prs, f"Tabla Editable {idx + 1} (PÃ¡gina {page_num})", rows)
            else:
                for chunk_idx in range(0, len(data_rows), MAX_ROWS_PER_SLIDE - 1):
                    chunk = [header] + data_rows[chunk_idx:chunk_idx + MAX_ROWS_PER_SLIDE - 1]
                    part_num = (chunk_idx // (MAX_ROWS_PER_SLIDE - 1)) + 1
                    add_editable_table_slide(
                        prs,
                        f"Tabla Editable {idx + 1} - Parte {part_num} (PÃ¡gina {page_num})",
                        chunk,
                    )

    prs.save(output_path)


def image_to_pdf(input_path: str, output_path: str):
    """Converts an image file into a single-page PDF."""
    with Image.open(input_path) as im:
        im_rgb = im.convert("RGB")
        im_rgb.save(output_path, "PDF", resolution=150.0)


def office_to_pdf(input_path: str, output_path: str, ext: str):
    """Converts DOCX or PPTX to PDF using COM if available, or PyMuPDF fallback."""
    abs_in = os.path.abspath(input_path)
    abs_out = os.path.abspath(output_path)
    try:
        import comtypes.client
        comtypes.CoInitialize()
        if ext == "pptx":
            powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
            try:
                deck = powerpoint.Presentations.Open(abs_in, WithWindow=False)
                deck.SaveAs(abs_out, 32)  # 32 = ppSaveAsPDF
                deck.Close()
            finally:
                powerpoint.Quit()
            return
        elif ext == "docx":
            word = comtypes.client.CreateObject("Word.Application")
            word.Visible = False
            try:
                doc = word.Documents.Open(abs_in)
                doc.SaveAs(abs_out, FileFormat=17)  # 17 = wdFormatPDF
                doc.Close()
            finally:
                word.Quit()
            return
    except Exception as e:
        print(f"Office COM fallback triggered ({e}), generating PDF via Python...")

    # Fallback if MS Office is not installed
    pdf_doc = fitz.open()
    if ext == "docx":
        d = DocxDocument(input_path)
        page = pdf_doc.new_page()
        y = 50
        for para in d.paragraphs:
            txt = para.text.strip()
            if not txt:
                continue
            if y > page.rect.height - 60:
                page = pdf_doc.new_page()
                y = 50
            page.insert_text(fitz.Point(50, y), txt[:110], fontsize=11)
            y += 18
    elif ext == "pptx":
        prs = Presentation(input_path)
        for slide in prs.slides:
            page = pdf_doc.new_page(width=842, height=595)
            y = 60
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for p in shape.text_frame.paragraphs:
                        txt = p.text.strip()
                        if txt:
                            page.insert_text(fitz.Point(50, y), txt[:110], fontsize=12)
                            y += 20
    if len(pdf_doc) == 0:
        pdf_doc.new_page()
    pdf_doc.save(output_path)
    pdf_doc.close()


def cleanup_files(paths):
    for p in paths:
        if p and os.path.exists(p):
            try:
                os.remove(p)
            except Exception:
                pass


# =====================================================================
# 5. CONVERTER ENDPOINT (/api/convert)
# =====================================================================
@app.post("/api/convert")
async def convert_file(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    target_format: str = Form(...),
    conversion_mode: str = Form("all"),  # "all" (todo el archivo), "tables" (solo tablas), or "agregados"
    ai_api_key: str = Form(""),
):
    if not file.filename or "." not in file.filename:
        raise HTTPException(status_code=400, detail="El archivo no tiene una extensiÃ³n vÃ¡lida.")

    ext = file.filename.rsplit(".", 1)[-1].lower()
    target_format = target_format.lower().strip()
    mode = conversion_mode.lower().strip()
    if mode not in ("all", "tables", "agregados"):
        mode = "all"

    fd_in, in_path = tempfile.mkstemp(suffix=f".{ext}")
    with os.fdopen(fd_in, "wb") as f:
        f.write(await file.read())

    fd_out, out_path = tempfile.mkstemp(suffix=f".{target_format}")
    os.close(fd_out)

    MEDIA_TYPES = {
        "pdf": "application/pdf",
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "csv": "text/csv; charset=utf-8",
    }

    download_filename = f"convertido.{target_format}"

    try:
        if ext == "pdf" or ext in IMAGE_EXTENSIONS:
            if target_format in ("xlsx", "csv", "docx", "pptx"):
                pages_data = analyze_source_file(in_path, ext, vision_api_key=ai_api_key)
                if target_format == "xlsx":
                    if mode == "agregados":
                        full_text = "\n".join(p.get("raw_text", "") for p in pages_data)
                        agregados_data = extract_agregados_data(pages_data, full_text, file.filename)
                        generate_agregados_excel(agregados_data, out_path)
                        download_filename = build_agregados_filename(agregados_data["metadata"])
                    else:
                        generate_excel(pages_data, out_path, mode=mode)
                elif target_format == "csv":
                    generate_csv_from_pages(pages_data, out_path)
                elif target_format == "docx":
                    generate_word(pages_data, out_path, mode="tables" if mode == "agregados" else mode)
                elif target_format == "pptx":
                    generate_pptx(in_path, ext, pages_data, out_path, mode="tables" if mode == "agregados" else mode)
            elif ext in IMAGE_EXTENSIONS and target_format == "pdf":
                image_to_pdf(in_path, out_path)
            else:
                raise HTTPException(status_code=400, detail=f"Conversión de .{ext} a .{target_format} no soportada.")

        elif ext in ("docx", "pptx") and target_format == "pdf":
            office_to_pdf(in_path, out_path, ext)

        else:
            raise HTTPException(status_code=400, detail=f"Conversión de .{ext} a .{target_format} no soportada.")

        media_type = MEDIA_TYPES.get(target_format, "application/octet-stream")
        background_tasks.add_task(cleanup_files, [in_path, out_path])
        return FileResponse(out_path, media_type=media_type, filename=download_filename)

    except HTTPException:
        cleanup_files([in_path, out_path])
        raise
    except Exception as e:
        tb = traceback.format_exc()
        print(f"\n=== ERROR EN /api/convert ===\n{tb}\n=============================")
        cleanup_files([in_path, out_path])
        raise HTTPException(status_code=500, detail=str(e))


# =====================================================================
# 6. PDF SPLITTER ENDPOINT (/api/split-pdf)
# =====================================================================
@app.post("/api/split-pdf")
async def split_pdf_endpoint(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(...),
    split_mode: str = Form("fixed"),  # "fixed" or "ranges"
    interval: int = Form(1),
    ranges_json: str = Form("[]"),
):
    if not file.filename or not file.filename.lower().endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Selecciona un archivo PDF válido.")

    fd_in, in_path = tempfile.mkstemp(suffix=".pdf")
    with os.fdopen(fd_in, "wb") as f:
        f.write(await file.read())

    temp_outputs = [in_path]
    base_name = re.sub(r"[^A-Za-z0-9._-]+", "_", file.filename.rsplit(".", 1)[0]).strip("_") or "documento"

    try:
        src_doc = fitz.open(in_path)
        total_pages = len(src_doc)
        if total_pages == 0:
            src_doc.close()
            raise HTTPException(status_code=400, detail="El PDF no contiene páginas.")

        parsed_ranges = []
        mode = split_mode.lower().strip()
        if mode == "fixed":
            step = max(1, int(interval))
            for start in range(1, total_pages + 1, step):
                end = min(total_pages, start + step - 1)
                parsed_ranges.append((start, end))
        elif mode == "ranges":
            try:
                raw_list = json.loads(ranges_json)
            except Exception:
                raise HTTPException(status_code=400, detail="Formato de rangos inválido.")
            if not isinstance(raw_list, list) or not raw_list:
                raise HTTPException(status_code=400, detail="Agrega al menos un rango de páginas válido.")
            for item in raw_list:
                if not isinstance(item, (list, tuple)) or len(item) != 2:
                    raise HTTPException(status_code=400, detail="Cada rango debe tener página inicial y final.")
                s_p, e_p = int(item[0]), int(item[1])
                if s_p < 1 or e_p > total_pages or s_p > e_p:
                    raise HTTPException(
                        status_code=400,
                        detail=f"Rango inválido ({s_p}-{e_p}). El PDF tiene {total_pages} páginas.",
                    )
                parsed_ranges.append((s_p, e_p))
        else:
            src_doc.close()
            raise HTTPException(status_code=400, detail="Modo de división no válido.")

        if len(parsed_ranges) == 1:
            s_p, e_p = parsed_ranges[0]
            fd_out, out_pdf = tempfile.mkstemp(suffix=".pdf")
            os.close(fd_out)
            temp_outputs.append(out_pdf)
            out_doc = fitz.open()
            out_doc.insert_pdf(src_doc, from_page=s_p - 1, to_page=e_p - 1)
            out_doc.save(out_pdf)
            out_doc.close()
            src_doc.close()
            dl_name = f"{base_name}_pags_{s_p}-{e_p}.pdf"
            background_tasks.add_task(cleanup_files, temp_outputs)
            return FileResponse(out_pdf, media_type="application/pdf", filename=dl_name)

        fd_zip, out_zip = tempfile.mkstemp(suffix=".zip")
        os.close(fd_zip)
        temp_outputs.append(out_zip)

        with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for idx, (s_p, e_p) in enumerate(parsed_ranges, start=1):
                out_doc = fitz.open()
                out_doc.insert_pdf(src_doc, from_page=s_p - 1, to_page=e_p - 1)
                pdf_bytes = out_doc.tobytes()
                out_doc.close()
                part_name = f"{idx:02d}_{base_name}_pags_{s_p}-{e_p}.pdf" if s_p != e_p else f"{idx:02d}_{base_name}_pag_{s_p}.pdf"
                zf.writestr(part_name, pdf_bytes)

        src_doc.close()
        background_tasks.add_task(cleanup_files, temp_outputs)
        return FileResponse(out_zip, media_type="application/zip", filename=f"{base_name}_dividido.zip")

    except HTTPException:
        cleanup_files(temp_outputs)
        raise
    except Exception as e:
        cleanup_files(temp_outputs)
        raise HTTPException(status_code=500, detail=str(e))
