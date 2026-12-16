"""Text helpers: compact email bodies and extract text from attachments."""

from __future__ import annotations

import csv
import io
import re
import zipfile
from pathlib import Path

from .languages import EXTRA_FROM_LABELS, EXTRA_HEADER_LABELS, LANGUAGES


# Lines that start a quoted earlier message in a reply/forward, in every language pack (see languages.py).
def _alt(words) -> str:
    return "|".join(re.escape(w) for w in words)


_PACKS = list(LANGUAGES.values())
_ORIGINAL_MSG = re.compile(rf"^\s*-{{2,}}\s*({_alt(m for p in _PACKS for m in p.reply_markers)})", re.I)
_ON_WROTE = re.compile(r"^\s*On .{5,200} wrote:\s*$", re.I)
_HEADER_FROM = re.compile(
    rf"^\s*\*?({_alt([w for p in _PACKS for w in p.from_labels] + EXTRA_FROM_LABELS)})\s*:\*?\s+\S", re.I)
_HEADER_NEXT = re.compile(
    rf"^\s*\*?({_alt([w for p in _PACKS for w in p.header_labels] + EXTRA_HEADER_LABELS)})\s*:", re.I)


def clean_body(body: str, strip_quoted: bool = True) -> tuple[str, bool]:
    """Normalise whitespace and (optionally) cut quoted history.

    Returns (text, quoted_was_removed).
    """
    text = (body or "").replace("\r\n", "\n").replace("\r", "\n").replace(" ", " ")
    lines = text.split("\n")
    removed = False
    if strip_quoted:
        cut = None
        for i, line in enumerate(lines):
            if _ORIGINAL_MSG.match(line) or _ON_WROTE.match(line):
                cut = i
                break
            if _HEADER_FROM.match(line) and any(_HEADER_NEXT.match(nxt) for nxt in lines[i + 1 : i + 5]):
                cut = i
                break
        if cut is not None and cut > 0:
            lines = lines[:cut]
            removed = True
        kept = [ln for ln in lines if not ln.lstrip().startswith(">")]
        removed = removed or len(kept) != len(lines)
        lines = kept
    out = "\n".join(ln.rstrip() for ln in lines)
    out = re.sub(r"\n{3,}", "\n\n", out).strip()
    return out, removed


def truncate(text: str, max_chars: int) -> tuple[str, bool]:
    if max_chars and len(text) > max_chars:
        return text[:max_chars] + "\n[... truncated ...]", True
    return text, False


def extract_text(path: Path) -> str:
    """Best-effort text extraction for common order documents."""
    ext = path.suffix.lower()
    if ext == ".pdf":
        from pypdf import PdfReader

        reader = PdfReader(str(path))
        return "\n\n".join((page.extract_text() or "") for page in reader.pages).strip()
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        wb = load_workbook(str(path), read_only=True, data_only=True)
        parts = []
        for ws in wb.worksheets:
            parts.append(f"## Sheet: {ws.title}")
            for row in ws.iter_rows(values_only=True):
                if any(v is not None and str(v).strip() for v in row):
                    parts.append("\t".join("" if v is None else str(v) for v in row))
        wb.close()
        return "\n".join(parts)
    if ext == ".docx":
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8", "replace")
        xml = re.sub(r"</w:p>", "\n", xml)
        xml = re.sub(r"<w:tab/>", "\t", xml)
        return re.sub(r"<[^>]+>", "", xml).strip()
    if ext == ".csv":
        raw = _read_text(path)
        dialect = csv.Sniffer().sniff(raw[:2048]) if raw else csv.excel
        return "\n".join("\t".join(r) for r in csv.reader(io.StringIO(raw), dialect))
    if ext in (".txt", ".text", ".xml", ".json", ".html", ".htm", ".eml"):
        raw = _read_text(path)
        if ext in (".html", ".htm"):
            raw = re.sub(r"(?is)<(script|style).*?</\1>", "", raw)
            raw = re.sub(r"<[^>]+>", " ", raw)
            raw = re.sub(r"[ \t]+", " ", raw)
        return raw.strip()
    raise ValueError(f"Cannot extract text from '{ext}' files (supported: pdf, xlsx, docx, csv, txt, html, xml, json)")


def _read_text(path: Path) -> str:
    data = path.read_bytes()
    for enc in ("utf-8-sig", "cp1257", "cp1252"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", "replace")
