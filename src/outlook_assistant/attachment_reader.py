from __future__ import annotations

import csv
from html.parser import HTMLParser
import io
from pathlib import Path
import re
from typing import Any, Callable
import uuid
import xml.etree.ElementTree as ET
import zipfile

SUPPORTED_DOC_EXTS = {
    ".pdf",
    ".xlsx",
    ".xlsm",
    ".xls",
    ".docx",
    ".pptx",
    ".txt",
    ".csv",
    ".md",
    ".xml",
    ".eml",
    ".msg",
}
MAX_EXTRACT_SIZE_BYTES = 15 * 1024 * 1024

_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".ico", ".webp", ".svg"}
_RASTER_PREVIEW_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"}
_GENERIC_SIG_NAME_RE = re.compile(
    r"^(?:image\d+|img_\d+|logo.*|icon.*|banner.*|footer.*|outlook.*|signature.*)$",
    re.IGNORECASE,
)


def is_inline_signature_noise(filename: str, size_bytes: int, content_id: str | None = None) -> bool:
    """Detect small inline signature logos/icons while keeping real documents and large screenshots."""
    p = Path(filename or "")
    ext = p.suffix.lower()
    if ext not in _IMAGE_EXTS:
        return False

    if 0 < size_bytes <= 15360:
        return True

    cid = (content_id or "").strip()
    if cid and _GENERIC_SIG_NAME_RE.match(p.stem) and (size_bytes == 0 or size_bytes <= 40960):
        return True

    if _GENERIC_SIG_NAME_RE.match(p.stem) and 0 < size_bytes <= 20480:
        return True

    return False


def extract_text_from_file(file_path: Path, max_chars: int = 10000) -> str:
    """Extract plain text from supported office/document files (.pdf, .xlsx, .xls, .docx, .pptx, .xml, .txt, .csv, .eml, .msg)."""
    path = Path(file_path)
    if not path.is_file():
        return ""
    try:
        size = path.stat().st_size
    except OSError:
        return ""
    if size <= 0 or size > MAX_EXTRACT_SIZE_BYTES:
        return ""

    ext = path.suffix.lower()
    try:
        if ext == ".pdf":
            text = _extract_pdf(path, max_chars)
        elif ext in {".xlsx", ".xlsm", ".xls"}:
            text = _extract_spreadsheet_text(path, max_chars)
        elif ext == ".docx":
            text = _extract_docx(path, max_chars)
        elif ext == ".pptx":
            text = _extract_pptx(path, max_chars)
        elif ext == ".xml":
            text = _extract_xml(path, max_chars)
        elif ext in {".eml", ".msg"}:
            text = _extract_attached_mail(path, max_chars)
        elif ext in {".txt", ".csv", ".md"}:
            text = _extract_plain(path, max_chars)
        else:
            return ""
    except Exception:
        return ""

    cleaned = re.sub(r"\n{3,}", "\n\n", text).strip()
    return cleaned[:max_chars]


def extract_with_temp_cleanup(
    temp_dir: Path,
    filename: str,
    loader_fn: Callable[[Path], None],
    max_chars: int = 10000,
) -> str:
    """Save attachment via loader_fn to temp_dir, extract text, and guarantee immediate deletion."""
    ext = Path(filename or "file.bin").suffix.lower()
    if ext not in SUPPORTED_DOC_EXTS:
        return ""

    temp_dir.mkdir(parents=True, exist_ok=True)
    safe_suffix = re.sub(r"[^a-zA-Z0-9._\-]", "_", Path(filename).name)[:60]
    tmp_path = temp_dir / f"tmp_{uuid.uuid4().hex}_{safe_suffix}"
    try:
        loader_fn(tmp_path)
        if not tmp_path.is_file():
            return ""
        return extract_text_from_file(tmp_path, max_chars=max_chars)
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass


def _extract_pdf(path: Path, max_chars: int) -> str:
    from pypdf import PdfReader

    chunks: list[str] = []
    total = 0
    with path.open("rb") as fh:
        reader = PdfReader(fh)
        if reader.is_encrypted:
            try:
                reader.decrypt("")
            except Exception:
                return ""
        for idx, page in enumerate(reader.pages[:15]):
            page_txt = (page.extract_text() or "").strip()
            if page_txt:
                piece = f"[Page {idx + 1}] {page_txt}"
                chunks.append(piece)
                total += len(piece)
                if total >= max_chars:
                    break
    return "\n".join(chunks)


class _HtmlTableExtractor(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.rows: list[list[str]] = []
        self._in_cell = False
        self._cur_cell: list[str] = []
        self._cur_row: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t == "tr":
            self._cur_row = []
        elif t in ("td", "th"):
            self._in_cell = True
            self._cur_cell = []
        elif t == "br" and self._in_cell:
            self._cur_cell.append(" ")

    def handle_data(self, data: str) -> None:
        if self._in_cell:
            self._cur_cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("td", "th") and self._in_cell:
            self._in_cell = False
            self._cur_row.append(re.sub(r"\s+", " ", "".join(self._cur_cell)).strip())
        elif t == "tr":
            if any(c for c in self._cur_row):
                self.rows.append(self._cur_row)
            self._cur_row = []


def extract_spreadsheet_preview(
    path: Path,
    max_sheets: int = 8,
    max_rows: int = 120,
    max_cols: int = 24,
) -> list[dict[str, Any]]:
    """Parse .xlsx, .xlsm, BIFF8 .xls, HTML/XML ERP .xls, or .csv into structured sheet tables."""
    head = path.read_bytes()[:512]
    ext = path.suffix.lower()

    if head.startswith(b"PK\x03\x04"):
        import openpyxl

        sheets: list[dict[str, Any]] = []
        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        try:
            for sname in wb.sheetnames[:max_sheets]:
                ws = wb[sname]
                rows_out: list[list[str]] = []
                for row in ws.iter_rows(values_only=True):
                    vals = ["" if c is None else str(c).strip() for c in list(row)[:max_cols]]
                    while vals and not vals[-1]:
                        vals.pop()
                    if any(vals):
                        rows_out.append(vals)
                    if len(rows_out) >= max_rows:
                        break
                if rows_out:
                    sheets.append({"name": sname, "rows": rows_out})
        finally:
            wb.close()
        return sheets

    if head.startswith(b"\xd0\xcf\x11\xe0"):
        import xlrd

        sheets = []
        wb_xls = xlrd.open_workbook(str(path), on_demand=True)
        try:
            for sname in wb_xls.sheet_names()[:max_sheets]:
                sh = wb_xls.sheet_by_name(sname)
                rows_out = []
                for r_idx in range(min(sh.nrows, max_rows * 2)):
                    vals = []
                    for c_idx in range(min(sh.ncols, max_cols)):
                        ctype = sh.cell_type(r_idx, c_idx)
                        cval = sh.cell_value(r_idx, c_idx)
                        if ctype == xlrd.XL_CELL_EMPTY or cval is None:
                            vals.append("")
                        elif ctype == xlrd.XL_CELL_DATE:
                            try:
                                dt = xlrd.xldate_as_datetime(cval, wb_xls.datemode)
                                vals.append(dt.strftime("%Y-%m-%d %H:%M") if (dt.hour or dt.minute) else dt.strftime("%Y-%m-%d"))
                            except Exception:
                                vals.append(str(cval))
                        elif ctype == xlrd.XL_CELL_NUMBER and isinstance(cval, float) and cval.is_integer():
                            vals.append(str(int(cval)))
                        else:
                            vals.append(str(cval).strip())
                    while vals and not vals[-1]:
                        vals.pop()
                    if any(vals):
                        rows_out.append(vals)
                    if len(rows_out) >= max_rows:
                        break
                if rows_out:
                    sheets.append({"name": sname, "rows": rows_out})
        finally:
            wb_xls.release_resources()
        return sheets

    raw_txt = _extract_plain(path, max_chars=250000)
    low_head = raw_txt[:2000].lower()
    if "<table" in low_head or "<tr" in low_head:
        hp = _HtmlTableExtractor()
        hp.feed(raw_txt)
        if hp.rows:
            return [{"name": path.stem[:31] or "Sheet1", "rows": [r[:max_cols] for r in hp.rows[:max_rows]]}]

    if "<workbook" in low_head or "<row" in low_head:
        try:
            root = ET.fromstring(raw_txt.encode("utf-8", errors="ignore"))
            rows_xml: list[list[str]] = []
            for r_el in root.iter():
                if r_el.tag.endswith("Row"):
                    cells = [
                        re.sub(r"\s+", " ", "".join(c_el.itertext())).strip()
                        for c_el in list(r_el)[:max_cols]
                        if c_el.tag.endswith("Cell")
                    ]
                    if any(cells):
                        rows_xml.append(cells)
                    if len(rows_xml) >= max_rows:
                        break
            if rows_xml:
                return [{"name": path.stem[:31] or "Sheet1", "rows": rows_xml}]
        except Exception:
            pass

    if ext in {".csv", ".xls", ".txt"}:
        sample = raw_txt[:4096]
        delim = "\t" if sample.count("\t") > sample.count(",") else (";" if sample.count(";") > sample.count(",") else ",")
        reader = csv.reader(io.StringIO(raw_txt), delimiter=delim)
        rows_csv: list[list[str]] = []
        for r in reader:
            vals = [c.strip() for c in r[:max_cols]]
            if any(vals):
                rows_csv.append(vals)
            if len(rows_csv) >= max_rows:
                break
        if rows_csv:
            return [{"name": path.stem[:31] or "CSV", "rows": rows_csv}]

    return []


def _extract_spreadsheet_text(path: Path, max_chars: int) -> str:
    sheets = extract_spreadsheet_preview(path, max_sheets=6, max_rows=90, max_cols=20)
    chunks: list[str] = []
    total = 0
    for sh in sheets:
        lines = [f"[Sheet: {sh['name']}]"]
        for r in sh["rows"]:
            non_empty = [c for c in r if c]
            if not non_empty:
                continue
            line = " | ".join(non_empty)
            lines.append(line)
            total += len(line)
            if total >= max_chars:
                break
        if len(lines) > 1:
            chunks.append("\n".join(lines))
        if total >= max_chars:
            break
    return "\n\n".join(chunks)


def _extract_pptx(path: Path, max_chars: int) -> str:
    chunks: list[str] = []
    total = 0
    with zipfile.ZipFile(path, "r") as zf:
        slide_names = sorted(
            [n for n in zf.namelist()[:250] if re.match(r"^ppt/slides/slide\d+\.xml$", n, re.IGNORECASE)],
            key=lambda s: int(re.search(r"(\d+)", s).group(1)),  # type: ignore[union-attr]
        )
        for idx, sname in enumerate(slide_names[:30]):
            info = zf.getinfo(sname)
            if info.file_size > 3 * 1024 * 1024:
                continue
            root = ET.fromstring(zf.read(sname))
            paras: list[str] = []
            for p_el in root.iter():
                if p_el.tag.endswith("}p") or p_el.tag == "p":
                    runs = [t_el.text.strip() for t_el in p_el.iter() if (t_el.tag.endswith("}t") or t_el.tag == "t") and t_el.text and t_el.text.strip()]
                    if runs:
                        paras.append(" ".join(runs))
            if paras:
                piece = f"[Slide {idx + 1}] " + "\n".join(paras)
                chunks.append(piece)
                total += len(piece)
                if total >= max_chars:
                    break
    return "\n\n".join(chunks)


def _extract_xml(path: Path, max_chars: int) -> str:
    raw = _extract_plain(path, max_chars=max_chars * 4)
    try:
        root = ET.fromstring(raw.encode("utf-8", errors="ignore"))
        lines: list[str] = []
        total = 0
        for el in root.iter():
            txt = (el.text or "").strip()
            if txt:
                tag = el.tag.rsplit("}", 1)[-1]
                piece = f"{tag}: {txt}"
                lines.append(piece)
                total += len(piece)
                if total >= max_chars:
                    break
        if lines:
            return "\n".join(lines)[:max_chars]
    except Exception:
        pass
    stripped = re.sub(r"<[^>]+>", " ", raw)
    return re.sub(r"\s+", " ", stripped).strip()[:max_chars]


def _extract_attached_mail(path: Path, max_chars: int) -> str:
    from outlook_assistant.connectors.file_importer import parse_eml_bytes, parse_msg_file

    ext = path.suffix.lower()
    if ext == ".eml":
        d = parse_eml_bytes(path.read_bytes(), message_uid="att-eml")
    else:
        d = parse_msg_file(path, message_uid="att-msg")
    parts = [
        f"Subject: {d.header.subject}",
        f"From: {d.header.sender_name} <{d.header.sender_email}>",
        d.body_text or d.header.preview_text or "",
    ]
    return "\n".join(p for p in parts if p)[:max_chars]


def build_attachment_preview_payload(file_path: Path, filename: str, raw_url: str) -> dict[str, Any]:
    ext = Path(filename or file_path.name).suffix.lower()
    if ext in {".xlsx", ".xlsm", ".xls", ".csv"}:
        sheets = extract_spreadsheet_preview(file_path, max_sheets=8, max_rows=150, max_cols=24)
        if sheets:
            return {
                "ok": True,
                "preview_kind": "spreadsheet",
                "filename": filename,
                "sheets": sheets,
                "raw_url": raw_url,
            }
    if ext == ".pdf":
        return {
            "ok": True,
            "preview_kind": "pdf",
            "filename": filename,
            "text": extract_text_from_file(file_path, max_chars=25000),
            "raw_url": raw_url,
        }
    if ext in _RASTER_PREVIEW_EXTS:
        return {
            "ok": True,
            "preview_kind": "image",
            "filename": filename,
            "raw_url": raw_url,
        }
    if ext in SUPPORTED_DOC_EXTS:
        return {
            "ok": True,
            "preview_kind": "text",
            "filename": filename,
            "text": extract_text_from_file(file_path, max_chars=30000),
            "raw_url": raw_url,
        }
    if ext == ".zip":
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                listing = [f"Danh sách tệp bên trong {filename} ({len(zf.infolist())} tệp):"]
                for info in zf.infolist()[:150]:
                    kb = round(info.file_size / 1024, 1)
                    listing.append(f"  • {info.filename} ({kb} KB)")
                return {
                    "ok": True,
                    "preview_kind": "text",
                    "filename": filename,
                    "text": "\n".join(listing),
                    "raw_url": raw_url,
                }
        except Exception:
            pass
    return {
        "ok": True,
        "preview_kind": "unsupported",
        "filename": filename,
        "text": "",
        "raw_url": raw_url,
    }


def _extract_docx(path: Path, max_chars: int) -> str:
    import docx

    doc = docx.Document(str(path))
    chunks: list[str] = []
    total = 0
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if t:
            chunks.append(t)
            total += len(t)
            if total >= max_chars:
                return "\n".join(chunks)
    for tbl in doc.tables[:10]:
        for row in tbl.rows[:50]:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells if c.text and c.text.strip()]
            if cells:
                line = " | ".join(dict.fromkeys(cells))
                chunks.append(line)
                total += len(line)
                if total >= max_chars:
                    return "\n".join(chunks)
    return "\n".join(chunks)


def _extract_plain(path: Path, max_chars: int) -> str:
    raw = path.read_bytes()[: max_chars * 4]
    for enc in ("utf-8-sig", "utf-8", "cp1258", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)[:max_chars]
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="ignore")[:max_chars]
