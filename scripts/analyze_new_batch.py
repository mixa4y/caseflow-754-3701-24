from __future__ import annotations

import hashlib
import html
import json
import re
import zipfile
from datetime import datetime
from io import BytesIO
from pathlib import Path

from pypdf import PdfReader


ROOT = Path(r"D:\754_3701_24_ЕСУД_2026-07-19")
INBOX = ROOT / "00_INBOX" / "2_754_207_25" / "01_ВІД_СУДУ"
REVIEW = ROOT / "tmp" / "pdfs" / f"batch_0002_review_{datetime.now():%Y%m%d_%H%M%S}"


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest().upper()


def safe_target(base: Path, name: str) -> Path:
    normalized = name.replace("/", "\\")
    parts = [part for part in normalized.split("\\") if part not in ("", ".", "..")]
    target = base.joinpath(*parts)
    resolved_base = base.resolve()
    resolved_target = target.resolve()
    if resolved_base != resolved_target and resolved_base not in resolved_target.parents:
        raise ValueError(f"Unsafe ZIP entry: {name}")
    return target


def decode_html(data: bytes) -> str:
    for encoding in ("utf-8-sig", "utf-8", "windows-1251", "cp866"):
        try:
            raw = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raw = data.decode("utf-8", errors="replace")
    raw = re.sub(r"(?is)<script.*?</script>|<style.*?</style>", " ", raw)
    text = re.sub(r"(?s)<[^>]+>", " ", raw)
    text = html.unescape(text)
    return re.sub(r"\s+", " ", text).strip()


def pdf_summary(data: bytes) -> dict:
    reader = PdfReader(BytesIO(data), strict=False)
    chunks: list[str] = []
    for page in reader.pages[:8]:
        try:
            chunks.append(page.extract_text() or "")
        except Exception as exc:  # noqa: BLE001
            chunks.append(f"[TEXT_EXTRACTION_ERROR: {exc}]")
    text = re.sub(r"\s+", " ", " ".join(chunks)).strip()
    return {
        "pages": len(reader.pages),
        "text_chars": len(text),
        "text": text[:12000],
        "metadata": {str(k): str(v) for k, v in (reader.metadata or {}).items()},
    }


def inspect_zip(zip_path: Path) -> dict:
    archive_dir = REVIEW / zip_path.stem
    archive_dir.mkdir(parents=True, exist_ok=True)
    record = {"zip": zip_path.name, "path": str(zip_path), "entries": []}
    with zipfile.ZipFile(zip_path) as archive:
        for info in archive.infolist():
            if info.is_dir():
                continue
            data = archive.read(info)
            target = safe_target(archive_dir, info.filename)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(data)
            suffix = target.suffix.lower()
            item = {
                "name": info.filename,
                "size": len(data),
                "sha256": digest(data),
                "extracted_path": str(target),
            }
            if suffix in (".html", ".htm"):
                text = decode_html(data)
                item["html_text_chars"] = len(text)
                item["html_text"] = text[:12000]
            elif suffix == ".pdf":
                try:
                    item["pdf"] = pdf_summary(data)
                except Exception as exc:  # noqa: BLE001
                    item["pdf_error"] = str(exc)
            elif suffix == ".zip":
                nested_dir = target.with_suffix("")
                nested_dir.mkdir(parents=True, exist_ok=True)
                nested = []
                try:
                    with zipfile.ZipFile(BytesIO(data)) as nested_zip:
                        for nested_info in nested_zip.infolist():
                            if nested_info.is_dir():
                                continue
                            nested_data = nested_zip.read(nested_info)
                            nested_target = safe_target(nested_dir, nested_info.filename)
                            nested_target.parent.mkdir(parents=True, exist_ok=True)
                            nested_target.write_bytes(nested_data)
                            nested_item = {
                                "name": nested_info.filename,
                                "size": len(nested_data),
                                "sha256": digest(nested_data),
                                "extracted_path": str(nested_target),
                            }
                            if nested_target.suffix.lower() == ".pdf":
                                try:
                                    nested_item["pdf"] = pdf_summary(nested_data)
                                except Exception as exc:  # noqa: BLE001
                                    nested_item["pdf_error"] = str(exc)
                            nested.append(nested_item)
                except Exception as exc:  # noqa: BLE001
                    item["nested_zip_error"] = str(exc)
                item["nested_entries"] = nested
            record["entries"].append(item)
    return record


def main() -> None:
    REVIEW.mkdir(parents=True, exist_ok=True)
    zips = sorted(INBOX.glob("*.zip"))
    if len(zips) != 4:
        raise RuntimeError(f"Expected 4 ZIP files, found {len(zips)}")
    report = {"review_dir": str(REVIEW), "archives": [inspect_zip(path) for path in zips]}
    report_path = REVIEW / "analysis.json"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    compact = {
        "review_dir": str(REVIEW),
        "report": str(report_path),
        "archives": [
            {
                "zip": archive["zip"],
                "entries": len(archive["entries"]),
                "key_entries": [
                    {
                        "name": item["name"],
                        "size": item["size"],
                        "pages": item.get("pdf", {}).get("pages"),
                        "text_chars": item.get("pdf", {}).get("text_chars", item.get("html_text_chars")),
                        "preview": item.get("pdf", {}).get("text", item.get("html_text", ""))[:1200],
                        "nested_count": len(item.get("nested_entries", [])),
                    }
                    for item in archive["entries"]
                    if item["name"].lower().endswith((".pdf", ".html", ".zip"))
                ],
            }
            for archive in report["archives"]
        ],
    }
    print(json.dumps(compact, ensure_ascii=True, indent=2))


if __name__ == "__main__":
    main()
