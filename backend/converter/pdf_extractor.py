import base64
import gc
import io
import json
import os
import re
import subprocess
import tempfile
import urllib.request
import fitz  # PyMuPDF
import numpy as np
from PIL import Image, ImageEnhance, ImageOps

try:
    import pdfplumber
except Exception:
    pdfplumber = None

IMAGE_EXTENSIONS = {"png", "jpg", "jpeg", "webp", "bmp", "tiff", "tif"}


def cleanup_files(paths):
    for p in paths:
        try:
            if p and os.path.exists(p):
                os.remove(p)
        except Exception:
            pass


# 2. OCR (Windows nativo o Tesseract en Linux/nube) & IMAGE TABLE DETECTION
# =====================================================================
def preprocess_image_for_ocr(im: Image.Image) -> Image.Image:
    """
    Removes light-gray/pastel watermarks and stamps while preserving both black and
    colored (e.g. blue) text/numbers by thresholding on the minimum RGB channel.
    """
    rgb = np.array(im.convert("RGB"), dtype=np.float32)
    min_ch = np.min(rgb, axis=2)
    med = float(np.median(min_ch))
    if med > 140.0:
        thresh = min(208.0, med * 0.86)
        cleaned = np.where(min_ch > thresh, 255.0, np.clip((min_ch / thresh) * 185.0, 0.0, 255.0))
        return Image.fromarray(cleaned.astype(np.uint8)).convert("RGB")
    gray = ImageOps.grayscale(im)
    contrasted = ImageOps.autocontrast(gray, cutoff=0.5)
    return contrasted.convert("RGB")


def run_tesseract_ocr(image_path: str):
    """
    OCR con Tesseract (para servidores Linux/nube). Requiere el paquete `pytesseract`
    y el programa `tesseract-ocr` (con idioma español `tesseract-ocr-spa`) instalados.
    Devuelve lista de tuplas (x0, y0, x1, y1, texto).
    """
    try:
        import pytesseract
    except Exception:
        print("pytesseract no está instalado; OCR no disponible en este servidor.")
        return []
    try:
        with Image.open(image_path) as im:
            orig_w, orig_h = im.size
            scale = 1.5 if orig_w < 2000 else 1.0
            proc = preprocess_image_for_ocr(im)
            if scale > 1.0:
                proc = proc.resize((int(orig_w * scale), int(orig_h * scale)), Image.Resampling.LANCZOS)
            try:
                langs = pytesseract.get_languages(config="")
            except Exception:
                langs = []
            lang = "spa+eng" if "spa" in langs else "eng"
            data = pytesseract.image_to_data(proc, lang=lang, output_type=pytesseract.Output.DICT)
        words = []
        for i, txt in enumerate(data.get("text", [])):
            txt = (txt or "").strip()
            try:
                conf = float(data["conf"][i])
            except Exception:
                conf = -1
            if not txt or conf < 0:
                continue
            x, y, w, h = data["left"][i], data["top"][i], data["width"][i], data["height"][i]
            words.append((float(x) / scale, float(y) / scale, float(x + w) / scale, float(y + h) / scale, txt))
        return words
    except Exception as e:
        print(f"Error en run_tesseract_ocr: {e}")
        return []


_RAPID_OCR_ENGINE = None
_RAPID_OCR_TRIED = False


def _is_low_ram_container() -> bool:
    """Detects Render Free or <= 600 MB cgroup container limits to avoid ONNX OOM/timeouts."""
    if os.name == "nt":
        return False
    if os.environ.get("RENDER"):
        return True
    for path in ("/sys/fs/cgroup/memory.max", "/sys/fs/cgroup/memory/memory.limit_in_bytes"):
        try:
            with open(path, "r") as f:
                val = f.read().strip()
            if val.isdigit():
                limit_mb = int(val) / (1024 * 1024)
                if 0 < limit_mb <= 600:
                    return True
        except Exception:
            pass
    return False


def _get_rapidocr_engine():
    global _RAPID_OCR_ENGINE, _RAPID_OCR_TRIED
    if not _RAPID_OCR_TRIED:
        _RAPID_OCR_TRIED = True
        if _is_low_ram_container():
            print("Low-RAM container detected (<=600MB); using lightweight Tesseract + watermark cleaner.")
            _RAPID_OCR_ENGINE = None
            return None
        try:
            from rapidocr_onnxruntime import RapidOCR as _RapidOCR
            _RAPID_OCR_ENGINE = _RapidOCR(
                use_angle_cls=False,
                intra_op_num_threads=1,
                inter_op_num_threads=1,
            )
        except Exception as e:
            print(f"RapidOCR init warning: {e}")
            _RAPID_OCR_ENGINE = None
    return _RAPID_OCR_ENGINE


def run_rapidocr(image_path: str):
    """
    Open-source neural OCR (PaddleOCR via ONNX Runtime) — works offline with zero API keys.
    Returns list of word/segment tuples (x0, y0, x1, y1, text).
    """
    engine = _get_rapidocr_engine()
    if engine is None:
        return []
    try:
        res, _ = engine(image_path)
        if not res:
            return []
        words_out = []
        for box, text, _score in res:
            txt = str(text or "").strip()
            if not txt:
                continue
            xs = [p[0] for p in box]
            ys = [p[1] for p in box]
            bx0, by0, bx1, by1 = float(min(xs)), float(min(ys)), float(max(xs)), float(max(ys))
            tokens = txt.split()
            if len(tokens) <= 1:
                m_concat = re.match(r"^([A-Z]{4,}\d{3,})([A-Z]{4,}.*)$", txt)
                if m_concat:
                    p1, p2 = m_concat.group(1), m_concat.group(2)
                    split_x = bx0 + (bx1 - bx0) * (len(p1) / max(1, len(txt)))
                    words_out.append((bx0, by0, split_x, by1, p1))
                    words_out.append((split_x + 2.0, by0, bx1, by1, p2))
                else:
                    words_out.append((bx0, by0, bx1, by1, txt))
            else:
                total_chars = sum(len(t) for t in tokens) + (len(tokens) - 1)
                span_w = max(1.0, bx1 - bx0)
                cur_x = bx0
                for tok in tokens:
                    tok_w = span_w * (len(tok) / max(1, total_chars))
                    words_out.append((cur_x, by0, cur_x + tok_w, by1, tok))
                    cur_x += tok_w + (span_w / max(1, total_chars))
        return words_out
    except Exception as e:
        print(f"Error en run_rapidocr: {e}")
        return []


def run_ocr(image_path: str):
    """Elige el motor OCR: RapidOCR neuronal abierto primero, con respaldo a Windows OCR o Tesseract."""
    words = run_rapidocr(image_path)
    if words:
        return words
    if os.name == "nt":
        words = run_windows_ocr(image_path)
        if words:
            return words
    return run_tesseract_ocr(image_path)


def run_windows_ocr(image_path: str):
    """
    Runs Windows built-in OcrEngine (Windows.Media.Ocr) on an image file.
    Returns a list of word tuples: (x0, y0, x1, y1, text) in the original image's coordinate space.
    """
    try:
        with Image.open(image_path) as im:
            orig_w, orig_h = im.size
            scale = 1.5 if orig_w < 2000 else 1.0
            proc = preprocess_image_for_ocr(im)
            if scale > 1.0:
                new_size = (int(orig_w * scale), int(orig_h * scale))
                proc = proc.resize(new_size, Image.Resampling.LANCZOS)
            fd_tmp, ocr_img_path = tempfile.mkstemp(suffix=".png")
            os.close(fd_tmp)
            proc.save(ocr_img_path, "PNG")
    except Exception as e:
        print(f"Error preparing image for OCR: {e}")
        return []

    ps_script_content = r"""
param([string]$ImagePath)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
try {
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.IRandomAccessStream, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Foundation, ContentType = WindowsRuntime]
    $null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType = WindowsRuntime]

    $asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
    })[0]

    function Await($WinRtTask, $ResultType) {
        $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
        $netTask = $asTask.Invoke($null, @($WinRtTask))
        $netTask.Wait(-1) | Out-Null
        return $netTask.Result
    }

    $fs = [System.IO.File]::OpenRead($ImagePath)
    $stream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($fs)
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
    if ($null -eq $engine) {
        $langs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages
        if ($langs.Count -gt 0) {
            $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langs[0])
        }
    }
    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    $words = @()
    foreach ($line in $result.Lines) {
        foreach ($w in $line.Words) {
            $words += @{
                t = $w.Text
                x = [double]$w.BoundingRect.X
                y = [double]$w.BoundingRect.Y
                w = [double]$w.BoundingRect.Width
                h = [double]$w.BoundingRect.Height
            }
        }
    }
    $stream.Dispose()
    $fs.Dispose()
    ConvertTo-Json -InputObject @($words) -Depth 4 -Compress
} catch {
    Write-Output "[]"
}
"""
    fd_ps, ps_path = tempfile.mkstemp(suffix=".ps1")
    with os.fdopen(fd_ps, "w", encoding="utf-8") as f:
        f.write(ps_script_content)

    words_out = []
    try:
        res = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_path, "-ImagePath", os.path.abspath(ocr_img_path)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=30,
        )
        stdout = (res.stdout or "").strip()
        if stdout:
            idx = stdout.find("[")
            if idx != -1:
                stdout = stdout[idx:]
            parsed = json.loads(stdout)
            if isinstance(parsed, dict):
                parsed = [parsed]
            for item in parsed:
                t = str(item.get("t", "")).strip()
                if not t:
                    continue
                x0 = float(item.get("x", 0)) / scale
                y0 = float(item.get("y", 0)) / scale
                w = float(item.get("w", 0)) / scale
                h = float(item.get("h", 0)) / scale
                words_out.append((x0, y0, x0 + w, y0 + h, t))
    except Exception as e:
        print(f"Error in run_windows_ocr: {e}")
    finally:
        cleanup_files([ps_path])
        if ocr_img_path != image_path:
            cleanup_files([ocr_img_path])

    return words_out


def _smart_join_cell_lines(val: str, is_header: bool = False, is_description_col: bool = False) -> str:
    """
    Joins multi-line text inside a table cell:
    - Preserves spaces between words in description columns.
    - Joins mid-word/mid-code wraps without adding bogus spaces (e.g. 'CNLAB\\n0997' -> 'CNLAB0997',
      'LABORAT\\nORIO' -> 'LABORATORIO', 'PROVEEDO\\nR' -> 'PROVEEDOR').
    """
    if val is None:
        return ""
    s = str(val).strip()
    if not s:
        return ""
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in s.splitlines() if ln.strip()]
    if not lines:
        return ""
    if len(lines) == 1:
        return lines[0]

    result = lines[0]
    for nxt in lines[1:]:
        if result.endswith("-"):
            result += nxt
        elif is_header:
            if len(nxt) <= 4 and re.fullmatch(r"[A-Za-zÁÉÍÓÚÑáéíóúñ0-9]+", nxt):
                result += nxt
            else:
                result += " " + nxt
        elif is_description_col:
            result += " " + nxt
        else:
            # Non-description data cell (codes, service category, amounts):
            # if both lines are single tokens (no spaces), it's a wrapped word/code
            if " " not in result.split("\n")[-1] and " " not in nxt:
                result += nxt
            else:
                result += " " + nxt
    return re.sub(r"\s+", " ", result).strip()


def clean_table_rows(rows):
    """Cleans a 2D table array, normalizing strings and stripping completely empty rows/columns."""
    if not rows:
        return []
    max_cols = max((len(r) for r in rows), default=0)
    if max_cols == 0:
        return []

    # Detect description columns from the first few rows (headers)
    desc_cols = set()
    for r in rows[:3]:
        for c_idx, cell_val in enumerate(r):
            h_up = re.sub(r"\s+", " ", str(cell_val or "")).upper()
            if any(k in h_up for k in ("DESC", "ESTUDIO", "CONCEPTO", "DETALLE", "OBSERVA", "NOMBRE")) and "TIPO DE" not in h_up:
                desc_cols.add(c_idx)

    cleaned = []
    for r_idx, r in enumerate(rows):
        norm_row = []
        for c_idx in range(max_cols):
            val = r[c_idx] if c_idx < len(r) else ""
            val_up = str(val or "").upper()
            looks_like_hdr = r_idx == 0 or (
                r_idx <= 3 and any(k in val_up for k in ("CODIGO", "CODIG", "PROVEED", "CALLMED", "CALLM", "PRECIO", "COSTO", "TIPO DE"))
            )
            norm_val = _smart_join_cell_lines(
                val,
                is_header=looks_like_hdr,
                is_description_col=(c_idx in desc_cols),
            )
            norm_row.append(norm_val)
        if any(cell != "" for cell in norm_row):
            cleaned.append(norm_row)

    if not cleaned:
        return []

    # Remove completely empty columns
    non_empty_cols = [
        c_idx for c_idx in range(max_cols)
        if any(row[c_idx] != "" for row in cleaned)
    ]
    if not non_empty_cols:
        return []

    final_rows = [
        [row[c_idx] for c_idx in non_empty_cols]
        for row in cleaned
    ]

    # Collapse phantom sparse columns caused by merged header/metadata rows or split description/currency words
    if len(final_rows) >= 3 and len(final_rows[0]) >= 3:
        changed = True
        while changed and len(final_rows[0]) >= 3:
            changed = False
            ncols = len(final_rows[0])
            nrows = len(final_rows)
            for c in range(ncols - 1):
                col_a = [r[c] for r in final_rows]
                col_b = [r[c + 1] for r in final_rows]
                non_a = sum(1 for v in col_a if v != "")
                non_b = sum(1 for v in col_b if v != "")
                overlap = sum(1 for a, b in zip(col_a, col_b) if a != "" and b != "")
                # Case 1: zero-overlap sparse column
                if overlap == 0 and (non_a <= max(2, nrows * 0.25) or non_b <= max(2, nrows * 0.25)):
                    merged_rows = []
                    for r in final_rows:
                        merged_val = (r[c] + " " + r[c + 1]).strip() if (r[c] and r[c + 1]) else (r[c] or r[c + 1])
                        merged_rows.append(r[:c] + [merged_val] + r[c + 2:])
                    final_rows = merged_rows
                    changed = True
                    break
                # Case 2: empty-header split column inside a description (e.g. col_b header is '' and data is sparse)
                if col_b[0] == "" and sum(1 for v in col_b[1:] if v != "") <= max(2, (nrows - 1) * 0.65) and col_a[0] != "":
                    merged_rows = []
                    for r in final_rows:
                        merged_val = (r[c] + " " + r[c + 1]).strip() if (r[c] and r[c + 1]) else (r[c] or r[c + 1])
                        merged_rows.append(r[:c] + [merged_val] + r[c + 2:])
                    final_rows = merged_rows
                    changed = True
                    break
                # Case 3: split header words over an empty data column (either side empty in data rows)
                data_a = sum(1 for v in col_a[1:] if v != "")
                data_b = sum(1 for v in col_b[1:] if v != "")
                if (data_a == 0 and data_b > 0) or (data_b == 0 and data_a > 0):
                    merged_rows = []
                    for r in final_rows:
                        merged_val = (r[c] + " " + r[c + 1]).strip() if (r[c] and r[c + 1]) else (r[c] or r[c + 1])
                        merged_rows.append(r[:c] + [merged_val] + r[c + 2:])
                    final_rows = merged_rows
                    changed = True
                    break
                # Case 4: standalone currency symbol column ('$') next to numeric amount column
                if data_a > 0 and data_b > 0 and all(v in ("", "$", "€", "£") for v in col_a[1:]):
                    merged_rows = []
                    for r_i, r in enumerate(final_rows):
                        sep = "" if (r_i > 0 and r[c] in ("$", "€", "£")) else " "
                        merged_val = (r[c] + sep + r[c + 1]).strip() if (r[c] and r[c + 1]) else (r[c] or r[c + 1])
                        merged_rows.append(r[:c] + [merged_val] + r[c + 2:])
                    final_rows = merged_rows
                    changed = True
                    break

    return final_rows


def cluster_1d_positions(positions, tolerance=6.0):
    """Clusters sorted 1D coordinates that are within `tolerance` of each other."""
    if not positions:
        return []
    positions = sorted(positions)
    clusters = [[positions[0]]]
    for pos in positions[1:]:
        if pos - clusters[-1][-1] <= tolerance:
            clusters[-1].append(pos)
        else:
            clusters.append([pos])
    return [sum(c) / len(c) for c in clusters]


def detect_grid_tables_in_image(image_path: str, ocr_words):
    """
    Detects tables with visible horizontal/vertical grid lines in an image using numpy,
    and populates their cells using OCR word coordinates.
    """
    try:
        with Image.open(image_path) as im:
            gray = np.array(im.convert("L"), dtype=np.float32)
    except Exception:
        return []

    h, w = gray.shape
    if h < 40 or w < 40:
        return []

    # Detect lines (both dark lines on light background and light lines on dark background)
    median_bg = np.median(gray)
    if median_bg > 127:
        binary = gray < (median_bg - 16)
    else:
        binary = gray > (median_bg + 16)

    # Find horizontal line candidates: rows where a significant segment of pixels is active
    min_h_len = max(int(w * 0.15), 50)
    min_v_len = max(int(h * 0.08), 35)

    # Check horizontal continuity using sliding window / run length approximation
    h_line_ys = []
    h_spans = []
    for y in range(h):
        row = binary[y]
        if np.sum(row) < min_h_len:
            continue
        # Find longest contiguous run (allowing up to 2px gap)
        padded = np.convolve(row.astype(int), np.ones(3, dtype=int), mode="same") > 0
        diffs = np.diff(np.concatenate(([0], padded.astype(int), [0])))
        starts = np.where(diffs == 1)[0]
        ends = np.where(diffs == -1)[0]
        for s, e in zip(starts, ends):
            span_len = e - s
            if span_len >= min_h_len:
                # Ignore full-page decorative outer borders at top/bottom edges
                if (y < h * 0.04 or y > h * 0.96) and span_len > w * 0.85:
                    continue
                h_line_ys.append(y)
                h_spans.append((s, e))
                break

    v_line_xs = []
    v_spans = []
    for x in range(w):
        col = binary[:, x]
        if np.sum(col) < min_v_len:
            continue
        padded = np.convolve(col.astype(int), np.ones(3, dtype=int), mode="same") > 0
        diffs = np.diff(np.concatenate(([0], padded.astype(int), [0])))
        starts = np.where(diffs == 1)[0]
        ends = np.where(diffs == -1)[0]
        for s, e in zip(starts, ends):
            span_len = e - s
            if span_len >= min_v_len:
                # Ignore full-page decorative outer borders on left/right edges
                if (x < w * 0.05 or x > w * 0.95) and span_len > h * 0.75:
                    continue
                v_line_xs.append(x)
                v_spans.append((s, e))
                break

    y_grid = cluster_1d_positions(h_line_ys, tolerance=max(4.0, h * 0.008))
    x_grid = cluster_1d_positions(v_line_xs, tolerance=max(4.0, w * 0.008))

    if len(y_grid) < 3 or len(x_grid) < 3:
        return []

    # Filter out any residual outer-frame vertical lines that span > 80% of page height
    inner_v_spans = [(vs, ve) for (vs, ve) in v_spans if (ve - vs) < h * 0.80]
    if len(inner_v_spans) >= 2:
        v_spans_for_bridge = inner_v_spans
    else:
        v_spans_for_bridge = v_spans

    # Split y_grid into separate vertical table groups if vertical lines do not bridge adjacent y_grid levels
    y_groups = [[y_grid[0]]]
    for idx in range(len(y_grid) - 1):
        y_top = y_grid[idx]
        y_bot = y_grid[idx + 1]
        mid_y = (y_top + y_bot) / 2.0
        # Check if at least 2 vertical line spans cover mid_y
        bridging_v = sum(1 for (vs, ve) in v_spans_for_bridge if (vs - 5) <= mid_y <= (ve + 5))
        if bridging_v >= 2:
            y_groups[-1].append(y_bot)
        else:
            y_groups.append([y_bot])

    detected_tables = []
    for yg in y_groups:
        if len(yg) < 3:
            continue
        num_rows = len(yg) - 1
        num_cols = len(x_grid) - 1
        if num_rows < 2 or num_cols < 2:
            continue
        # If any grid row spans >20% of page height, horizontal row dividers were likely missing;
        # skip grid mode so extract_tables_from_words can split rows accurately by OCR coordinates.
        if any((yg[r + 1] - yg[r]) > h * 0.20 for r in range(num_rows)):
            continue

        grid_bbox = (x_grid[0], yg[0], x_grid[-1], yg[-1])
        cells = [[[] for _ in range(num_cols)] for _ in range(num_rows)]

        for wx0, wy0, wx1, wy1, text in ocr_words:
            cx = (wx0 + wx1) / 2.0
            cy = (wy0 + wy1) / 2.0
            if not (grid_bbox[0] - 5 <= cx <= grid_bbox[2] + 5 and grid_bbox[1] - 5 <= cy <= grid_bbox[3] + 5):
                continue
            r_idx = None
            for r in range(num_rows):
                if yg[r] - 3 <= cy <= yg[r + 1] + 3:
                    r_idx = r
                    break
            c_idx = None
            for c in range(num_cols):
                if x_grid[c] - 3 <= cx <= x_grid[c + 1] + 3:
                    c_idx = c
                    break
            if r_idx is not None and c_idx is not None:
                cells[r_idx][c_idx].append((wy0, wx0, text))

        table_rows = []
        for r in range(num_rows):
            row_strings = []
            for c in range(num_cols):
                cell_words = sorted(cells[r][c], key=lambda item: (round(item[0] / 6.0), item[1]))
                row_strings.append(" ".join(w_item[2] for w_item in cell_words))
            table_rows.append(row_strings)

        cleaned = clean_table_rows(table_rows)
        if len(cleaned) >= 2 and len(cleaned[0]) >= 2:
            detected_tables.append({"bbox": grid_bbox, "rows": cleaned})

    return detected_tables


def extract_tables_from_words(words, page_width: float, page_height: float, exclude_bboxes=None):
    """
    Detects tables (including borderless tables) from word bounding boxes:
    words: list of (x0, y0, x1, y1, text)
    Returns list of {"bbox": (x0, y0, x1, y1), "rows": [[...], ...]}.
    """
    if not words:
        return []

    exclude_bboxes = exclude_bboxes or []

    def is_excluded(wx0, wy0, wx1, wy1):
        cx = (wx0 + wx1) / 2.0
        cy = (wy0 + wy1) / 2.0
        for bx0, by0, bx1, by1 in exclude_bboxes:
            if bx0 - 2 <= cx <= bx1 + 2 and by0 - 2 <= cy <= by1 + 2:
                return True
        return False

    filtered = [w for w in words if not is_excluded(w[0], w[1], w[2], w[3]) and str(w[4]).strip()]
    if len(filtered) < 4:
        return []

    heights = [max(2.0, w[3] - w[1]) for w in filtered]
    median_h = float(np.median(heights)) if heights else 10.0
    row_tol = max(3.5, median_h * 0.55)

    # 1. Group words into visual lines by vertical center
    sorted_by_y = sorted(filtered, key=lambda w: ((w[1] + w[3]) / 2.0, w[0]))
    visual_lines = []
    for w in sorted_by_y:
        cy = (w[1] + w[3]) / 2.0
        if not visual_lines:
            visual_lines.append({"cy": cy, "words": [w]})
        else:
            if abs(cy - visual_lines[-1]["cy"]) <= row_tol:
                visual_lines[-1]["words"].append(w)
                # Update running average cy
                all_cys = [( item[1] + item[3] ) / 2.0 for item in visual_lines[-1]["words"]]
                visual_lines[-1]["cy"] = sum(all_cys) / len(all_cys)
            else:
                visual_lines.append({"cy": cy, "words": [w]})

    # 2. Within each visual line, merge adjacent words that belong to the same cell/phrase
    # Use a balanced gap threshold so prose phrases stay together while separate columns stay apart
    cell_gap_threshold = max(median_h * 1.1, 8.0)
    line_segments = []
    for vline in visual_lines:
        lwords = sorted(vline["words"], key=lambda w: w[0])
        segs = []
        for w in lwords:
            wx0, wy0, wx1, wy1, wt = w[0], w[1], w[2], w[3], str(w[4]).strip()
            if not segs:
                segs.append({"x0": wx0, "y0": wy0, "x1": wx1, "y1": wy1, "text": wt})
            else:
                gap = wx0 - segs[-1]["x1"]
                is_currency_pair = (
                    segs[-1]["text"] in ("$", "€", "£")
                    and bool(re.match(r"^-?\d[\d.,]*$", wt))
                    and gap <= page_width * 0.12
                )
                if gap <= cell_gap_threshold or is_currency_pair:
                    segs[-1]["x1"] = max(segs[-1]["x1"], wx1)
                    segs[-1]["y0"] = min(segs[-1]["y0"], wy0)
                    segs[-1]["y1"] = max(segs[-1]["y1"], wy1)
                    segs[-1]["text"] += ("" if segs[-1]["text"] in ("$", "€", "£") else " ") + wt
                else:
                    segs.append({"x0": wx0, "y0": wy0, "x1": wx1, "y1": wy1, "text": wt})
        line_segments.append({
            "y0": min(s["y0"] for s in segs),
            "y1": max(s["y1"] for s in segs),
            "cy": vline["cy"],
            "segments": segs,
            "is_continuation": False,
        })

    # 3. Identify contiguous groups of lines that have >= 2 columns,
    #    allowing wrapped single-column continuation lines close to the previous row
    table_candidates = []
    curr_group = []
    for lseg in line_segments:
        is_multi = len(lseg["segments"]) >= 2
        if is_multi:
            if curr_group:
                prev_y1 = curr_group[-1]["y1"]
                if (lseg["y0"] - prev_y1) > median_h * 4.5:
                    if sum(1 for g in curr_group if not g["is_continuation"]) >= 2:
                        table_candidates.append(curr_group)
                    curr_group = [lseg]
                else:
                    curr_group.append(lseg)
            else:
                curr_group = [lseg]
        else:
            # Check if this single-segment line is a wrapped continuation of the previous row
            if curr_group and (lseg["y0"] - curr_group[-1]["y1"]) <= median_h * 1.8:
                seg_w = lseg["segments"][0]["x1"] - lseg["segments"][0]["x0"]
                if seg_w < page_width * 0.65:
                    lseg["is_continuation"] = True
                    curr_group.append(lseg)
                    continue
            if sum(1 for g in curr_group if not g["is_continuation"]) >= 2:
                table_candidates.append(curr_group)
            curr_group = []

    if sum(1 for g in curr_group if not g["is_continuation"]) >= 2:
        table_candidates.append(curr_group)

    def _compute_column_bands(group):
        """Projects segment [x0, x1] intervals to find vertical column bands separated by gutters."""
        intervals = sorted(
            [(s["x0"], s["x1"]) for line in group for s in line["segments"]],
            key=lambda iv: iv[0],
        )
        if not intervals:
            return []
        bands = [list(intervals[0])]
        gutter_tol = max(cell_gap_threshold * 0.6, 4.0)
        for x0, x1 in intervals[1:]:
            if x0 <= bands[-1][1] + gutter_tol:
                bands[-1][1] = max(bands[-1][1], x1)
            else:
                bands.append([x0, x1])
        return [(b[0], b[1]) for b in bands]

    def _assign_segment_to_band(seg, bands):
        cx = (seg["x0"] + seg["x1"]) / 2.0
        # Prefer band containing segment center or overlapping most
        best_c = None
        best_overlap = -1.0
        for c_idx, (bx0, bx1) in enumerate(bands):
            overlap = min(seg["x1"], bx1) - max(seg["x0"], bx0)
            if overlap > best_overlap:
                best_overlap = overlap
                best_c = c_idx
        if best_overlap > 0 and best_c is not None:
            return best_c
        return min(range(len(bands)), key=lambda c: abs(cx - (bands[c][0] + bands[c][1]) / 2.0))

    detected_tables = []
    for group in table_candidates:
        col_bands = _compute_column_bands(group)
        if len(col_bands) < 2:
            continue

        num_cols = len(col_bands)

        # Check if the table body has vertically centered multi-line records anchored by a price/code column
        if len(group) >= 4 and num_cols >= 3:
            raw_line_cells = []
            for line in group:
                rc = [""] * num_cols
                for seg in line["segments"]:
                    best_c = _assign_segment_to_band(seg, col_bands)
                    rc[best_c] = (rc[best_c] + " " + seg["text"]).strip()
                raw_line_cells.append((line["cy"], rc))

            body_lines = raw_line_cells[1:]
            anchor_col = None
            for c_idx in (0, num_cols - 1):
                vals = [rc[c_idx].strip() for _, rc in body_lines]
                non_empty = [v for v in vals if v]
                if len(non_empty) >= 2 and len(non_empty) < len(body_lines) and all(len(v) <= 20 for v in non_empty):
                    anchor_col = c_idx
                    break
            if anchor_col is None:
                for c_idx in range(num_cols):
                    vals = [rc[c_idx].strip() for _, rc in body_lines]
                    non_empty = [v for v in vals if v]
                    if len(non_empty) >= 2 and any("$" in v for v in non_empty) and len(non_empty) < len(body_lines):
                        anchor_col = c_idx
                        break

            if anchor_col is not None:
                anchors = [
                    {"cy": cy, "cells": [""] * num_cols}
                    for cy, rc in body_lines
                    if rc[anchor_col].strip()
                ]
                if len(anchors) >= 2:
                    for cy, rc in body_lines:
                        best_a = min(range(len(anchors)), key=lambda a: abs(cy - anchors[a]["cy"]))
                        for c_idx in range(num_cols):
                            txt = rc[c_idx].strip()
                            if txt:
                                if anchors[best_a]["cells"][c_idx]:
                                    anchors[best_a]["cells"][c_idx] += "\n" + txt
                                else:
                                    anchors[best_a]["cells"][c_idx] = txt
                    rows_matrix = [raw_line_cells[0][1]] + [a["cells"] for a in anchors]
                    cleaned = clean_table_rows(rows_matrix)
                    if len(cleaned) >= 2 and len(cleaned[0]) >= 2:
                        tx0 = min(s["x0"] for line in group for s in line["segments"])
                        ty0 = min(line["y0"] for line in group)
                        tx1 = max(s["x1"] for line in group for s in line["segments"])
                        ty1 = max(line["y1"] for line in group)
                        detected_tables.append({
                            "bbox": (tx0, ty0, tx1, ty1),
                            "rows": cleaned,
                        })
                    continue

        rows_matrix = []
        row_cys = []
        for line in group:
            if line["is_continuation"] and rows_matrix:
                # Never merge a data continuation line upward into row 0 if row 0 is a header
                if len(rows_matrix) == 1 and any(
                    k in " ".join(rows_matrix[0]).upper()
                    for k in ("CODIGO", "CLAVE", "DESCRIP", "NOMBRE", "COSTO", "PRECIO", "IVA", "TOTAL", "SERVICIO")
                ):
                    row_cells = [""] * num_cols
                    for seg in line["segments"]:
                        best_c = _assign_segment_to_band(seg, col_bands)
                        row_cells[best_c] = (row_cells[best_c] + " " + seg["text"]).strip()
                    rows_matrix.append(row_cells)
                    row_cys.append(line["cy"])
                    continue

                for seg in line["segments"]:
                    best_c = _assign_segment_to_band(seg, col_bands)
                    if rows_matrix[-1][best_c]:
                        rows_matrix[-1][best_c] += "\n" + seg["text"]
                    else:
                        rows_matrix[-1][best_c] = seg["text"]
                continue

            row_cells = [""] * num_cols
            for seg in line["segments"]:
                best_c = _assign_segment_to_band(seg, col_bands)
                if row_cells[best_c]:
                    row_cells[best_c] += " " + seg["text"]
                else:
                    row_cells[best_c] = seg["text"]
            rows_matrix.append(row_cells)
            row_cys.append(line["cy"])

        # Re-group vertically centered multi-line records using an anchor column (e.g. price '$' or code)
        if len(rows_matrix) >= 4 and num_cols >= 3:
            body_rows = rows_matrix[1:]
            body_cys = row_cys[1:]
            # Find an anchor column (prefers '$' price column, else first column with >= 2 short tokens and some empty rows)
            anchor_col = None
            for c_idx in range(num_cols):
                vals = [r[c_idx].strip() for r in body_rows]
                non_empty = [v for v in vals if v]
                if len(non_empty) >= 2 and any("$" in v for v in non_empty) and len(non_empty) < len(body_rows):
                    anchor_col = c_idx
                    break
            if anchor_col is None:
                for c_idx in (0, num_cols - 1):
                    vals = [r[c_idx].strip() for r in body_rows]
                    non_empty = [v for v in vals if v]
                    if len(non_empty) >= 2 and len(non_empty) < len(body_rows) and all(len(v) <= 20 for v in non_empty):
                        anchor_col = c_idx
                        break

            if anchor_col is not None:
                anchors = [
                    {"cy": body_cys[idx], "cells": [""] * num_cols}
                    for idx, r in enumerate(body_rows)
                    if r[anchor_col].strip()
                ]
                if len(anchors) >= 2:
                    for idx, r in enumerate(body_rows):
                        cy = body_cys[idx]
                        best_a = min(range(len(anchors)), key=lambda a: abs(cy - anchors[a]["cy"]))
                        for c_idx in range(num_cols):
                            txt = r[c_idx].strip()
                            if txt:
                                if anchors[best_a]["cells"][c_idx]:
                                    anchors[best_a]["cells"][c_idx] += "\n" + txt
                                else:
                                    anchors[best_a]["cells"][c_idx] = txt
                    rows_matrix = [rows_matrix[0]] + [a["cells"] for a in anchors]

        cleaned = clean_table_rows(rows_matrix)
        # Consolidate orphan partial rows (e.g. 'CNLAB'+'LABORAT' above and '0740'+'ORIO' below a main row)
        if len(cleaned) >= 2 and len(cleaned[0]) >= 4:
            ncols = len(cleaned[0])
            consolidated = []
            i = 0
            while i < len(cleaned):
                row = cleaned[i]
                filled = [c for c in range(ncols) if row[c] != ""]
                is_sparse = len(filled) <= max(2, ncols // 3)
                if is_sparse and i + 1 < len(cleaned):
                    nxt = cleaned[i + 1]
                    nxt_filled = [c for c in range(ncols) if nxt[c] != ""]
                    # If sparse row fits into empty slots of next main row, merge down
                    if len(nxt_filled) > len(filled) and all(nxt[c] == "" for c in filled):
                        merged_r = [
                            (row[c] + "\n" + nxt[c]).strip() if (row[c] and nxt[c]) else (row[c] or nxt[c])
                            for c in range(ncols)
                        ]
                        cleaned[i + 1] = merged_r
                        i += 1
                        continue
                if is_sparse and consolidated:
                    prev = consolidated[-1]
                    prev_filled = [c for c in range(ncols) if prev[c] != ""]
                    # Merge up into previous row if sparse row continues wrapped cells of prev row
                    if len(prev_filled) >= len(filled):
                        consolidated[-1] = [
                            _smart_join_cell_lines(
                                (prev[c] + "\n" + row[c]).strip() if (prev[c] and row[c]) else (prev[c] or row[c]),
                                is_header=False,
                                is_description_col=False,
                            )
                            for c in range(ncols)
                        ]
                        i += 1
                        continue
                consolidated.append(row)
                i += 1
            cleaned = clean_table_rows(consolidated)

        if len(cleaned) >= 2 and len(cleaned[0]) >= 2:
            tx0 = min(s["x0"] for line in group for s in line["segments"])
            ty0 = min(line["y0"] for line in group)
            tx1 = max(s["x1"] for line in group for s in line["segments"])
            ty1 = max(line["y1"] for line in group)
            detected_tables.append({
                "bbox": (tx0, ty0, tx1, ty1),
                "rows": cleaned,
            })

    return detected_tables


def words_to_text_blocks(words, exclude_bboxes=None):
    """
    Groups words (outside of exclude_bboxes) into logical lines/paragraphs for full-file conversion.
    """
    exclude_bboxes = exclude_bboxes or []

    def is_in_table(wx0, wy0, wx1, wy1):
        cx = (wx0 + wx1) / 2.0
        cy = (wy0 + wy1) / 2.0
        for bx0, by0, bx1, by1 in exclude_bboxes:
            if bx0 - 3 <= cx <= bx1 + 3 and by0 - 3 <= cy <= by1 + 3:
                return True
        return False

    rem = [w for w in words if not is_in_table(w[0], w[1], w[2], w[3]) and str(w[4]).strip()]
    if not rem:
        return []

    heights = [max(2.0, w[3] - w[1]) for w in rem]
    median_h = float(np.median(heights)) if heights else 11.0
    row_tol = max(3.5, median_h * 0.55)

    sorted_w = sorted(rem, key=lambda w: ((w[1] + w[3]) / 2.0, w[0]))
    lines = []
    for w in sorted_w:
        cy = (w[1] + w[3]) / 2.0
        if not lines or abs(cy - lines[-1]["cy"]) > row_tol:
            lines.append({"cy": cy, "words": [w]})
        else:
            lines[-1]["words"].append(w)
            cys = [(item[1] + item[3]) / 2.0 for item in lines[-1]["words"]]
            lines[-1]["cy"] = sum(cys) / len(cys)

    blocks = []
    for line in lines:
        lwords = sorted(line["words"], key=lambda w: w[0])
        text = " ".join(str(w[4]).strip() for w in lwords)
        x0 = min(w[0] for w in lwords)
        y0 = min(w[1] for w in lwords)
        x1 = max(w[2] for w in lwords)
        y1 = max(w[3] for w in lwords)
        avg_h = sum((w[3] - w[1]) for w in lwords) / len(lwords)
        blocks.append({
            "bbox": (x0, y0, x1, y1),
            "text": text,
            "font_size": max(9.0, min(24.0, avg_h * 0.85)),
            "is_bold": avg_h > (median_h * 1.25),
        })
    return blocks


# =====================================================================
# 3. UNIFIED DOCUMENT ANALYZER (PDF & IMAGES)
# =====================================================================
def try_extract_tables_with_vision(page_png: bytes, width: float, height: float, api_key: str = ""):
    """
    Uses Gemini Flash or OpenAI Vision (when an API key is provided) to extract tables
    from scanned/watermarked pages with high accuracy. Returns list of table dicts or None.
    """
    key = (api_key or "").strip() or os.environ.get("GEMINI_API_KEY", "").strip() or os.environ.get("OPENAI_API_KEY", "").strip()
    if not key:
        return None

    b64 = base64.b64encode(page_png).decode("ascii")
    prompt = (
        "Extrae ÚNICAMENTE la(s) tabla(s) principal(es) de datos de esta imagen en formato JSON estricto:\n"
        '{"tables": [{"rows": [["col1", "col2", ...], ["val1", "val2", ...]]}], "raw_text": "texto completo legible"}\n'
        "Reglas estrictas:\n"
        "1. Ignora marcas de agua, sellos diagonales, firmas, direcciones y párrafos fuera de la tabla.\n"
        "2. La fila 0 de cada tabla debe ser el encabezado exacto en una sola fila (ej. CPT, DESCRIPCION, TIPO DE SERVICIO, CODIGO DE PROVEEDOR, DESCRIPCION PROVEEDOR, COSTO SIN IVA).\n"
        "3. Lee con máxima precisión códigos alfanuméricos (ej. DPGRANGB0365, 25341) y precios con sus decimales exactos (ej. $732.76, $744.83, $841.38). Nunca omitas el punto decimal.\n"
        "4. Une descripciones multilínea con un espacio y palabras/códigos partidos sin espacio."
    )

    try:
        if key.startswith("sk-"):
            payload = json.dumps({
                "model": "gpt-4o-mini",
                "response_format": {"type": "json_object"},
                "temperature": 0.1,
                "messages": [{
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64}"}},
                    ],
                }],
            }).encode("utf-8")
            req = urllib.request.Request(
                "https://api.openai.com/v1/chat/completions",
                data=payload,
                headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=45) as resp:
                body = json.loads(resp.read().decode("utf-8"))
            parsed = json.loads(body["choices"][0]["message"]["content"])
        else:
            payload = json.dumps({
                "contents": [{"parts": [
                    {"text": prompt},
                    {"inline_data": {"mime_type": "image/png", "data": b64}},
                ]}],
                "generationConfig": {"response_mime_type": "application/json", "temperature": 0.1},
            }).encode("utf-8")
            url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={key}"
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=45) as resp:
                body = json.loads(resp.read().decode("utf-8"))
            text_out = body["candidates"][0]["content"]["parts"][0]["text"]
            parsed = json.loads(text_out)

        out_tables = []
        for t in parsed.get("tables", []):
            rows = clean_table_rows(t.get("rows", []))
            if len(rows) >= 2 and len(rows[0]) >= 2:
                out_tables.append({"bbox": (0.0, 0.0, float(width), float(height)), "rows": rows})
        if out_tables:
            return out_tables, str(parsed.get("raw_text", ""))
    except Exception as e:
        print(f"Vision table extraction fallback: {e}")
    return None


def analyze_source_file(input_path: str, ext: str, vision_api_key: str = ""):
    """
    Analyzes either a PDF or an Image file and returns a list of page dictionaries:
    [
        {
            "page_num": int,
            "width": float,
            "height": float,
            "tables": [{"bbox": (x0, y0, x1, y1), "rows": [[...]]}],
            "text_blocks": [{"bbox": (x0, y0, x1, y1), "text": str, "font_size": float, "is_bold": bool}],
            "images": [{"bbox": (x0, y0, x1, y1), "bytes": bytes}],
            "page_png": bytes,
        }
    ]
    """
    pages_data = []

    if ext in IMAGE_EXTENSIONS:
        with Image.open(input_path) as im:
            im_rgb = im.convert("RGB")
            w, h = im_rgb.size
            buf = io.BytesIO()
            im_rgb.save(buf, format="PNG")
            page_png = buf.getvalue()

        vision_res = try_extract_tables_with_vision(page_png, float(w), float(h), vision_api_key)
        if vision_res:
            tables, raw_text = vision_res
            text_blocks = [{"bbox": (0.0, 0.0, float(w), 20.0), "text": raw_text, "font_size": 11.0, "is_bold": False}] if raw_text else []
            embedded_images = []
        else:
            ocr_words = run_ocr(input_path)
            tables = detect_grid_tables_in_image(input_path, ocr_words)
            existing_bboxes = [t["bbox"] for t in tables]
            aligned_tables = extract_tables_from_words(ocr_words, w, h, exclude_bboxes=existing_bboxes)
            tables.extend(aligned_tables)
            tables.sort(key=lambda t: t["bbox"][1])

            all_table_bboxes = [t["bbox"] for t in tables]
            text_blocks = words_to_text_blocks(ocr_words, exclude_bboxes=all_table_bboxes)

            embedded_images = []
            if not text_blocks and not tables:
                embedded_images.append({"bbox": (0, 0, w, h), "bytes": page_png})

        pages_data.append({
            "page_num": 1,
            "width": float(w),
            "height": float(h),
            "tables": tables,
            "text_blocks": text_blocks,
            "images": embedded_images,
            "page_png": page_png,
            "from_ocr": True,
            "raw_text": "\n".join(tb["text"] for tb in text_blocks),
        })
        return pages_data

    # PDF Processing (open with pdfplumber if available for higher-accuracy native tables)
    plumber_doc = None
    if pdfplumber is not None:
        try:
            plumber_doc = pdfplumber.open(input_path)
        except Exception as e:
            print(f"pdfplumber open warning: {e}")

    doc = fitz.open(input_path)
    try:
        for page_idx in range(len(doc)):
            page = doc[page_idx]
            pw = float(page.rect.width)
            ph = float(page.rect.height)

            render_dpi = 150 if os.name != "nt" else 220
            pix = page.get_pixmap(dpi=render_dpi)
            page_png = pix.tobytes("png")
            pix_w, pix_h = pix.width, pix.height
            del pix

            tables = []
            # 1. Try pdfplumber first for accurate cell boundaries on native PDFs
            if plumber_doc is not None and page_idx < len(plumber_doc.pages):
                try:
                    p_page = plumber_doc.pages[page_idx]
                    p_tables = p_page.find_tables()
                    for p_tab in p_tables:
                        cleaned = clean_table_rows(p_tab.extract())
                        if len(cleaned) >= 2 and len(cleaned[0]) >= 2:
                            tables.append({
                                "bbox": tuple(p_tab.bbox),
                                "rows": cleaned,
                            })
                except Exception as e:
                    print(f"pdfplumber find_tables error on page {page_idx + 1}: {e}")

            # 2. Fallback to PyMuPDF native table detection if pdfplumber found none
            if not tables:
                try:
                    found_tabs = page.find_tables(strategy="lines")
                    for tab in found_tabs.tables:
                        cleaned = clean_table_rows(tab.extract())
                        if len(cleaned) >= 2 and len(cleaned[0]) >= 2:
                            tables.append({
                                "bbox": tuple(tab.bbox),
                                "rows": cleaned,
                            })
                except Exception as e:
                    print(f"PyMuPDF find_tables error on page {page_idx + 1}: {e}")

            raw_words = page.get_text("words")  # (x0, y0, x1, y1, "word", block_no, line_no, word_no)
            words = [(w[0], w[1], w[2], w[3], w[4]) for w in raw_words]
            from_ocr = False
            raw_text = page.get_text("text") or ""

            if words:
                # Also detect borderless/text-aligned tables outside already-detected bordered tables
                existing_bboxes = [t["bbox"] for t in tables]
                aligned_tables = extract_tables_from_words(words, pw, ph, exclude_bboxes=existing_bboxes)
                tables.extend(aligned_tables)
                tables.sort(key=lambda t: t["bbox"][1])

                all_table_bboxes = [t["bbox"] for t in tables]
                # Extract text blocks outside tables using PyMuPDF dict blocks for accurate font sizes
                text_blocks = []
                page_dict = page.get_text("dict")
                for blk in page_dict.get("blocks", []):
                    if blk.get("type") == 0:  # text block
                        bx0, by0, bx1, by1 = blk.get("bbox", (0, 0, 0, 0))
                        # Check if block is inside a detected table
                        cx = (bx0 + bx1) / 2.0
                        cy = (by0 + by1) / 2.0
                        in_tab = any(
                            tx0 - 4 <= cx <= tx1 + 4 and ty0 - 4 <= cy <= ty1 + 4
                            for (tx0, ty0, tx1, ty1) in all_table_bboxes
                        )
                        if in_tab:
                            continue

                        lines_str = []
                        max_size = 11.0
                        is_bold = False
                        for line in blk.get("lines", []):
                            spans_text = []
                            for span in line.get("spans", []):
                                st = span.get("text", "").strip()
                                if st:
                                    spans_text.append(st)
                                    sz = float(span.get("size", 11.0))
                                    if sz > max_size:
                                        max_size = sz
                                    font_flags = int(span.get("flags", 0))
                                    font_name = span.get("font", "").lower()
                                    if (font_flags & 16) or "bold" in font_name or "-bo" in font_name:
                                        is_bold = True
                            if spans_text:
                                lines_str.append(" ".join(spans_text))
                        full_text = "\n".join(lines_str).strip()
                        if full_text:
                            text_blocks.append({
                                "bbox": (bx0, by0, bx1, by1),
                                "text": full_text,
                                "font_size": max_size,
                                "is_bold": is_bold,
                            })
            else:
                # Scanned PDF page (no embedded text) -> Try AI Vision first if API key is provided, else local OCR
                from_ocr = True
                vision_res = try_extract_tables_with_vision(page_png, pw, ph, vision_api_key)
                if vision_res:
                    tables, raw_text = vision_res
                    text_blocks = [{"bbox": (0.0, 0.0, pw, 20.0), "text": raw_text, "font_size": 11.0, "is_bold": False}] if raw_text else []
                else:
                    fd_scan, scan_png_path = tempfile.mkstemp(suffix=".png")
                    with os.fdopen(fd_scan, "wb") as f_scan:
                        f_scan.write(page_png)
                    try:
                        ocr_words = run_ocr(scan_png_path)
                        grid_tabs = detect_grid_tables_in_image(scan_png_path, ocr_words)
                        tables.extend(grid_tabs)
                        existing_bboxes = [t["bbox"] for t in tables]
                        aligned_tabs = extract_tables_from_words(ocr_words, pix_w, pix_h, exclude_bboxes=existing_bboxes)
                        tables.extend(aligned_tabs)
                        tables.sort(key=lambda t: t["bbox"][1])
                        all_table_bboxes = [t["bbox"] for t in tables]
                        text_blocks = words_to_text_blocks(ocr_words, exclude_bboxes=all_table_bboxes)
                        raw_text = "\n".join(tb["text"] for tb in text_blocks)
                    finally:
                        cleanup_files([scan_png_path])
                        gc.collect()

            # Extract embedded images from PDF page
            embedded_images = []
            try:
                for img_info in page.get_images(full=True):
                    xref = img_info[0]
                    rects = page.get_image_rects(xref)
                    base_img = doc.extract_image(xref)
                    if base_img and base_img.get("image"):
                        img_bytes = base_img["image"]
                        # Convert to PNG via PIL to ensure compatibility with Word/Excel/PPTX
                        with Image.open(io.BytesIO(img_bytes)) as pil_im:
                            out_b = io.BytesIO()
                            pil_im.convert("RGB").save(out_b, format="PNG")
                            png_bytes = out_b.getvalue()
                        bbox = tuple(rects[0]) if rects else (0.0, 0.0, 200.0, 150.0)
                        embedded_images.append({"bbox": bbox, "bytes": png_bytes})
            except Exception as e:
                print(f"Warning extracting images on page {page_idx + 1}: {e}")

            pages_data.append({
                "page_num": page_idx + 1,
                "width": pw,
                "height": ph,
                "tables": tables,
                "text_blocks": text_blocks,
                "images": embedded_images,
                "page_png": page_png,
                "from_ocr": from_ocr,
                "raw_text": raw_text,
            })
    finally:
        doc.close()
        if plumber_doc is not None:
            try:
                plumber_doc.close()
            except Exception:
                pass
    return pages_data

