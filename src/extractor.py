from __future__ import annotations

from pathlib import Path
from typing import Any

import fitz

from .parsers import detect_supplier, parse_lines_to_rows


def _extract_native_text(pdf_path: Path) -> list[str]:
    pages: list[str] = []
    with fitz.open(pdf_path) as document:
        for page in document:
            pages.append(page.get_text("text") or "")
    return pages


def _extract_ocr_text(pdf_path: Path) -> list[list[str]]:
    try:
        import easyocr
        import numpy as np
    except ImportError as exc:
        raise RuntimeError(
            "OCRに必要なeasyocrがインストールされていません。"
        ) from exc

    reader = easyocr.Reader(["ja", "en"], gpu=False)
    page_lines: list[list[str]] = []

    with fitz.open(pdf_path) as document:
        for page in document:
            pixmap = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
            image = np.frombuffer(pixmap.samples, dtype=np.uint8)
            image = image.reshape(pixmap.height, pixmap.width, pixmap.n)

            results = reader.readtext(image, detail=1, paragraph=False)
            ordered = sorted(
                results,
                key=lambda item: (
                    min(point[1] for point in item[0]),
                    min(point[0] for point in item[0]),
                ),
            )
            page_lines.append([text.strip() for _, text, _ in ordered if text.strip()])

    return page_lines


def extract_pdf_rows(
    pdf_path: Path,
    year: int,
    month: int,
    use_ocr: bool,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    rows: list[dict[str, Any]] = []
    audit: list[dict[str, Any]] = []

    native_pages = _extract_native_text(pdf_path)
    total_text = sum(len(page.strip()) for page in native_pages)

    if total_text >= 50:
        for page_no, text in enumerate(native_pages, start=1):
            lines = [line.strip() for line in text.splitlines() if line.strip()]
            supplier = detect_supplier(text, pdf_path.name)
            parsed = parse_lines_to_rows(
                lines=lines,
                supplier=supplier,
                year=year,
                month=month,
                source=pdf_path.name,
                page_no=page_no,
            )
            rows.extend(parsed)
            audit.append({
                "抽出元": pdf_path.name,
                "ページ": page_no,
                "抽出方式": "PDFテキスト",
                "仕入先": supplier,
                "抽出件数": len(parsed),
                "状態": "OK" if parsed else "要確認",
            })
        return rows, audit

    if not use_ocr:
        audit.append({
            "抽出元": pdf_path.name,
            "ページ": None,
            "抽出方式": "未実行",
            "仕入先": detect_supplier("", pdf_path.name),
            "抽出件数": 0,
            "状態": "画像PDFのためOCRが必要",
        })
        return rows, audit

    ocr_pages = _extract_ocr_text(pdf_path)

    for page_no, lines in enumerate(ocr_pages, start=1):
        joined = "\n".join(lines)
        supplier = detect_supplier(joined, pdf_path.name)
        parsed = parse_lines_to_rows(
            lines=lines,
            supplier=supplier,
            year=year,
            month=month,
            source=pdf_path.name,
            page_no=page_no,
        )
        rows.extend(parsed)
        audit.append({
            "抽出元": pdf_path.name,
            "ページ": page_no,
            "抽出方式": "EasyOCR",
            "仕入先": supplier,
            "抽出件数": len(parsed),
            "状態": "OK" if parsed else "要確認",
        })

    return rows, audit
