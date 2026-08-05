from __future__ import annotations

import hashlib
import json
import re
from html import unescape
from pathlib import Path

from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "22-ц_824_9925_2026"
OUTPUT = ROOT / "tmp" / "processing_queue" / "22-ц_824_9925_2026" / "text_analysis.json"


def digest(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def text_of(path: Path) -> str:
    try:
        if path.suffix.lower() == ".pdf":
            reader = PdfReader(str(path))
            text = "\n".join((page.extract_text() or "") for page in reader.pages[:12])
        elif path.suffix.lower() in {".html", ".htm"}:
            raw = path.read_text(encoding="utf-8", errors="replace")
            raw = re.sub(r"<script\b[^>]*>.*?</script>", " ", raw, flags=re.I | re.S)
            raw = re.sub(r"<style\b[^>]*>.*?</style>", " ", raw, flags=re.I | re.S)
            text = unescape(re.sub(r"<[^>]+>", " ", raw))
        else:
            return ""
        return re.sub(r"\s+", " ", text).strip()
    except Exception as exc:
        return f"[EXTRACT_ERROR: {exc}]"


def main() -> None:
    records = []
    for path in sorted(INBOX.rglob("*")):
        if not path.is_file() or path.suffix.lower() not in {".pdf", ".html", ".htm"}:
            continue
        rel = path.relative_to(INBOX)
        lower = str(rel).lower()
        is_card = "картка" in lower
        is_protocol_kep = "протокол_перевірки" in lower
        is_dnzs = path.name.lower().startswith("dnzs_")
        is_direct_main = "додаткові_файли" not in lower and not is_protocol_kep and not is_dnzs
        if not (is_card or is_direct_main):
            continue
        text = text_of(path)
        records.append({
            "relative": str(rel),
            "name": path.name,
            "sha256": digest(path),
            "size": path.stat().st_size,
            "is_card": is_card,
            "text": text[:8000],
        })
    OUTPUT.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"records": len(records), "output": str(OUTPUT.relative_to(ROOT))}, ensure_ascii=False))


if __name__ == "__main__":
    main()
