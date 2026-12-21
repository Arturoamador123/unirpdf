"""
Unified PDF/Image -> Excel (.xlsx), CSV (.csv), and Agregados Médicos converter package.
"""

from .agregados import (
    build_agregados_filename,
    extract_agregados_data,
    generate_agregados_excel,
)
from .excel_utils import (
    generate_csv_from_pages,
    generate_excel_openpyxl,
    get_number_format,
    parse_numeric_value,
)
from .pdf_extractor import (
    IMAGE_EXTENSIONS,
    analyze_source_file,
    clean_table_rows,
    detect_grid_tables_in_image,
    extract_tables_from_words,
    preprocess_image_for_ocr,
    run_ocr,
)

__all__ = [
    "IMAGE_EXTENSIONS",
    "analyze_source_file",
    "build_agregados_filename",
    "clean_table_rows",
    "detect_grid_tables_in_image",
    "extract_agregados_data",
    "extract_tables_from_words",
    "generate_agregados_excel",
    "generate_csv_from_pages",
    "generate_excel_openpyxl",
    "get_number_format",
    "parse_numeric_value",
    "preprocess_image_for_ocr",
    "run_ocr",
]
