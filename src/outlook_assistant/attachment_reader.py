from __future__ import annotations

from pathlib import Path
import re
from typing import Callable
import uuid

SUPPORTED_DOC_EXTS = {".pdf", ".xlsx", ".xlsm", ".docx", ".txt", ".csv", ".md"}
MAX_EXTRACT_SIZE_BYTES = 15 * 1024 * 1024

_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".ico", ".webp", ".svg"}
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
    """Extract plain text from supported office/document files (.pdf, .xlsx, .docx, .txt, .csv)."""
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
        elif ext in {".xlsx", ".xlsm"}:
            text = _extract_xlsx(path, max_chars)
        elif ext == ".docx":
            text = _extract_docx(path, max_chars)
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


def _extract_xlsx(path: Path, max_chars: int) -> str:
    import openpyxl

    chunks: list[str] = []
    total = 0
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    try:
        for sheet_name in wb.sheetnames[:6]:
            ws = wb[sheet_name]
            rows_out: list[str] = [f"[Sheet: {sheet_name}]"]
            non_empty = 0
            for row in ws.iter_rows(values_only=True):
                cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
                if not cells:
                    continue
                line = " | ".join(cells[:20])
                rows_out.append(line)
                non_empty += 1
                total += len(line)
                if non_empty >= 80 or total >= max_chars:
                    break
            if len(rows_out) > 1:
                chunks.append("\n".join(rows_out))
            if total >= max_chars:
                break
    finally:
        wb.close()
    return "\n\n".join(chunks)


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
