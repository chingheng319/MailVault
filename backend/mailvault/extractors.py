"""Extract searchable plain text from common office/PDF/text attachments."""

from __future__ import annotations

import io
from pathlib import Path

MAX_EXTRACT_BYTES = 25 * 1024 * 1024  # 25 MB safety cap per attachment
MAX_EXTRACTED_CHARS = 200_000         # Cap indexed text per attachment


def _truncate(text: str) -> str:
    cleaned = "\n".join(line.strip() for line in text.splitlines() if line.strip())
    if len(cleaned) > MAX_EXTRACTED_CHARS:
        return cleaned[:MAX_EXTRACTED_CHARS]
    return cleaned


def extract_text_from_attachment(filename: str, data: bytes, content_type: str = "") -> str:
    """Best-effort text extraction for PDF, DOCX, XLSX, PPTX, and plain text files."""
    if not data or len(data) > MAX_EXTRACT_BYTES:
        return ""

    ext = Path(filename).suffix.lower()

    try:
        if ext in {".txt", ".csv", ".tsv", ".md", ".log", ".json", ".xml", ".yaml", ".yml", ".ini"} or (
            content_type.startswith("text/") and ext not in {".html", ".htm"}
        ):
            for enc in ("utf-8", "cp950", "big5", "latin-1"):
                try:
                    return _truncate(data.decode(enc))
                except UnicodeDecodeError:
                    continue
            return _truncate(data.decode("utf-8", errors="replace"))

        if ext == ".pdf":
            from pypdf import PdfReader

            reader = PdfReader(io.BytesIO(data))
            chunks: list[str] = []
            for page in reader.pages[:100]:
                txt = page.extract_text() or ""
                if txt:
                    chunks.append(txt)
            return _truncate("\n".join(chunks))

        if ext == ".docx":
            from docx import Document

            doc = Document(io.BytesIO(data))
            chunks = [p.text for p in doc.paragraphs if p.text]
            for table in doc.tables:
                for row in table.rows:
                    row_txt = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                    if row_txt:
                        chunks.append(row_txt)
            return _truncate("\n".join(chunks))

        if ext == ".xlsx":
            from openpyxl import load_workbook

            wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
            chunks = []
            try:
                for sheet in wb.worksheets[:20]:
                    chunks.append(f"[Sheet: {sheet.title}]")
                    for idx, row in enumerate(sheet.iter_rows(values_only=True)):
                        if idx >= 1000:
                            break
                        vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
                        if vals:
                            chunks.append(" ".join(vals))
            finally:
                wb.close()
            return _truncate("\n".join(chunks))

        if ext == ".pptx":
            from pptx import Presentation

            prs = Presentation(io.BytesIO(data))
            chunks = []
            for slide in prs.slides[:150]:
                for shape in slide.shapes:
                    if shape.has_text_frame and shape.text_frame.text:
                        chunks.append(shape.text_frame.text)
                    if shape.has_table:
                        for row in shape.table.rows:
                            vals = [c.text.strip() for c in row.cells if c.text.strip()]
                            if vals:
                                chunks.append(" | ".join(vals))
            return _truncate("\n".join(chunks))
    except Exception:
        # Never fail archiving because of a malformed/encrypted attachment
        return ""

    return ""
