"""Convert downloaded documents (Word / Excel / PDF) to Markdown (.md)."""
from __future__ import annotations

import csv
import os
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

WORD_EXT = {".doc", ".docx", ".docm", ".rtf", ".odt"}
EXCEL_EXT = {".xls", ".xlsx", ".xlsm", ".csv", ".ods"}
PDF_EXT = {".pdf"}
CONVERTIBLE_EXT = WORD_EXT | EXCEL_EXT | PDF_EXT


def category_of(filename: str) -> str:
    ext = Path(filename).suffix.lower()
    if ext in WORD_EXT:
        return "Word"
    if ext in EXCEL_EXT:
        return "Excel"
    if ext in PDF_EXT:
        return "PDF"
    return "Khác"


# ----------------------------------------------------------------- helpers
def _md_escape_cell(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        text = value.strftime("%d/%m/%Y %H:%M") if (value.hour or value.minute) else value.strftime("%d/%m/%Y")
    elif isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value)
    return text.replace("|", "\\|").replace("\r", "").replace("\n", "<br>").strip()


def rows_to_md_table(rows: List[List]) -> str:
    rows = [list(r) for r in rows]
    # Trim fully empty rows / trailing empty columns
    rows = [r for r in rows if any(_md_escape_cell(c) for c in r)]
    if not rows:
        return "_(Bảng trống)_\n"
    width = max(len(r) for r in rows)
    while width > 0 and not any(len(r) >= width and _md_escape_cell(r[width - 1]) for r in rows):
        width -= 1
    if width == 0:
        return "_(Bảng trống)_\n"
    norm = [[_md_escape_cell(r[i]) if i < len(r) else "" for i in range(width)] for r in rows]
    header = norm[0]
    if not any(header):
        header = [f"Cột {i + 1}" for i in range(width)]
    lines = ["| " + " | ".join(header) + " |", "|" + "|".join(["---"] * width) + "|"]
    for r in norm[1:]:
        lines.append("| " + " | ".join(r) + " |")
    return "\n".join(lines) + "\n"


# ----------------------------------------------------------------- Word
def _docx_to_md(path: Path) -> str:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = Document(str(path))
    out: List[str] = []
    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            para = Paragraph(child, doc)
            text = _paragraph_md(para)
            style = (para.style.name if para.style is not None else "") or ""
            low = style.lower()
            if not text.strip():
                out.append("")
                continue
            if low.startswith("heading") or low.startswith("tiêu đề"):
                level = "".join(ch for ch in style if ch.isdigit()) or "1"
                out.append("#" * min(6, int(level)) + " " + para.text.strip())
            elif low == "title":
                out.append("# " + para.text.strip())
            elif "list" in low:
                out.append("- " + text.strip())
            else:
                out.append(text)
            out.append("")
        elif tag == "tbl":
            table = Table(child, doc)
            rows = []
            for row in table.rows:
                cells = []
                prev = None
                for cell in row.cells:
                    # merged cells repeat the same object; keep text once
                    if prev is not None and cell._tc is prev:
                        cells.append("")
                        continue
                    prev = cell._tc
                    cells.append("\n".join(p.text for p in cell.paragraphs).strip())
                rows.append(cells)
            out.append(rows_to_md_table(rows))
    # collapse multiple blank lines
    text = "\n".join(out)
    while "\n\n\n" in text:
        text = text.replace("\n\n\n", "\n\n")
    return text.strip() + "\n"


def _paragraph_md(para) -> str:
    parts = []
    for run in para.runs:
        t = run.text
        if not t:
            continue
        if run.bold and run.italic and t.strip():
            t = f"***{t.strip()}*** "
        elif run.bold and t.strip():
            t = f"**{t.strip()}** "
        elif run.italic and t.strip():
            t = f"*{t.strip()}* "
        parts.append(t)
    text = "".join(parts).strip()
    return text or para.text


# ----------------------------------------------------------------- Excel
def _xlsx_to_md(path: Path) -> str:
    import openpyxl

    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    out = []
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        out.append(f"## Sheet: {ws.title}\n")
        out.append(rows_to_md_table(rows))
    wb.close()
    return "\n".join(out)


def _csv_to_md(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp1258", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    rows = list(csv.reader(text.splitlines(), dialect))
    return rows_to_md_table(rows)


# ----------------------------------------------------------------- PDF
def _pdf_to_md(path: Path) -> str:
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    out = []
    empty_pages = 0
    for idx, page in enumerate(reader.pages, start=1):
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        text = "\n".join(line.rstrip() for line in text.splitlines())
        out.append(f"## Trang {idx}\n")
        if text.strip():
            out.append(text.strip() + "\n")
        else:
            empty_pages += 1
            out.append("_(Trang không có lớp chữ - có thể là bản scan/ảnh)_\n")
    if reader.pages and empty_pages == len(reader.pages):
        out.insert(0, "> [!WARNING]\n> PDF này là bản scan (ảnh), không trích được chữ. Cần OCR để lấy nội dung.\n")
    return "\n".join(out)


# ----------------------------------------------------------------- Legacy via MS Office COM
def _office_convert(path: Path, kind: str) -> Path:
    """Convert .doc/.rtf/.odt -> .docx or .xls/.ods -> .xlsx using installed MS Office."""
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError("Cần cài Microsoft Office (và pywin32) để đọc file .doc/.xls cũ") from exc

    tmp_dir = Path(tempfile.mkdtemp(prefix="tvb_"))
    pythoncom.CoInitialize()
    try:
        if kind == "word":
            target = tmp_dir / (path.stem + ".docx")
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            try:
                doc = app.Documents.Open(str(path.resolve()), ReadOnly=True, ConfirmConversions=False)
                doc.SaveAs2(str(target), FileFormat=16)
                doc.Close(False)
            finally:
                app.Quit()
        else:
            target = tmp_dir / (path.stem + ".xlsx")
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            try:
                wb = app.Workbooks.Open(str(path.resolve()), ReadOnly=True)
                wb.SaveAs(str(target), FileFormat=51)
                wb.Close(False)
            finally:
                app.Quit()
    finally:
        pythoncom.CoUninitialize()
    if not target.exists():
        raise RuntimeError("Office không chuyển đổi được file")
    return target


# ----------------------------------------------------------------- public API
def file_to_markdown_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext in (".docx", ".docm"):
        return _docx_to_md(path)
    if ext in (".xlsx", ".xlsm"):
        return _xlsx_to_md(path)
    if ext == ".csv":
        return _csv_to_md(path)
    if ext == ".pdf":
        return _pdf_to_md(path)
    if ext in (".doc", ".rtf", ".odt"):
        tmp = _office_convert(path, "word")
        try:
            return _docx_to_md(tmp)
        finally:
            shutil.rmtree(tmp.parent, ignore_errors=True)
    if ext in (".xls", ".ods"):
        tmp = _office_convert(path, "excel")
        try:
            return _xlsx_to_md(tmp)
        finally:
            shutil.rmtree(tmp.parent, ignore_errors=True)
    raise ValueError(f"Không hỗ trợ chuyển '{ext}' sang Markdown")


def convert_to_markdown(src: Path, md_path: Path, meta: Optional[Dict[str, str]] = None) -> Path:
    """Convert src file to Markdown and write md_path (with a small metadata header)."""
    body = file_to_markdown_text(src)
    meta = dict(meta or {})
    meta.setdefault("Tệp gốc", src.name)
    meta.setdefault("Ngày chuyển", datetime.now().strftime("%d/%m/%Y %H:%M"))
    header = ["---"]
    for k, v in meta.items():
        if v:
            safe = str(v).replace('"', "'")
            header.append(f'{k}: "{safe}"')
    header.append("---\n")
    title = f"# {src.stem}\n"
    md_path.parent.mkdir(parents=True, exist_ok=True)
    md_path.write_text("\n".join(header) + "\n" + title + "\n" + body, encoding="utf-8")
    return md_path
