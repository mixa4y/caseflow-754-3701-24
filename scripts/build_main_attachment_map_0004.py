from __future__ import annotations

import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "6_754_253_25"
OUTPUT = ROOT / "tmp" / "processing_queue" / "6_754_253_25_unpacked_20260721" / "main_attachment_map.json"


DOCS = [
    {
        "doc_id": "DOC_0032",
        "title": "Клопотання про видачу електронного виконавчого листа",
        "expected_attachments": 5,
        "sources": [
            ("01_ВІД_СУДУ", "2603_1-2603-3EED6840-9215-11F0-A0BF-E04FD6AAF357.html_повний", "Клопотання про видачу електронного виконавчого листа у справі №754 3701 24.pdf"),
            ("02_МОЇ_ДОКУМЕНТИ", "y2025_2-2-1887ac70-8f6c-11f0-a82f-8f1a04e6d3d7.pdf_повний", "20250910_Клопотання про видачу електронного виконавчого листа.pdf"),
        ],
    },
    {
        "doc_id": "DOC_0033",
        "title": "Заява про відстрочку виконання рішення",
        "expected_attachments": 0,
        "sources": [("01_ВІД_СУДУ", "2603_1-2603-4A838E30-79C1-11F0-80EF-101D891979ED.html_повний", "Заява.pdf")],
    },
    {
        "doc_id": "DOC_0034",
        "title": "Ухвала про відстрочення виконання рішення",
        "expected_attachments": 1,
        "sources": [("01_ВІД_СУДУ", "2603_1-2603-6F4128D0-AF6E-11F0-80A7-D0B160C64E02.html_повний", "Ухвала.html")],
    },
    {
        "doc_id": "DOC_0035",
        "title": "Виконавчий лист про стягнення 484,48 грн судового збору",
        "expected_attachments": 0,
        "sources": [("01_ВІД_СУДУ", "2603_1-2603-738C1770-125F-11F1-9093-AC55D7A233E4.html_повний", "Виконавчі листи (для автоматизованої подачі в АСВП).html")],
    },
    {
        "doc_id": "DOC_0036",
        "title": "Заява про уточнення банківських реквізитів стягувача",
        "expected_attachments": 4,
        "sources": [
            ("01_ВІД_СУДУ", "2603_1-2603-7C3AE360-87E5-11F0-B0C1-D1DB745F886A.html_повний", "Заява.pdf"),
            ("02_МОЇ_ДОКУМЕНТИ", "y2025_2-2-5e90eb10-87c8-11f0-980a-b7295894bd37.pdf_повний", "Заява.pdf"),
        ],
    },
    {
        "doc_id": "DOC_0037",
        "title": "Внесення дати слухання 21.10.2025 о 15:00",
        "expected_attachments": 0,
        "sources": [("01_ВІД_СУДУ", "2603_1-2603-8B057B00-8F3B-11F0-9031-5186AA1755E3.html_повний", "Внесення дат слухання.html")],
    },
    {
        "doc_id": "DOC_0038",
        "title": "Заперечення на заяву про відстрочку виконання рішення",
        "expected_attachments": 8,
        "sources": [
            ("01_ВІД_СУДУ", "2603_1-2603-9E1C2A50-87E2-11F0-808A-AB476171B0FD.html_повний", "Заперечення на клопотання.pdf"),
            ("02_МОЇ_ДОКУМЕНТИ", "y2025_2-2-3b9d6da0-87c7-11f0-bee5-a9a868462c80.pdf_повний", "Заперечення на клопотання.pdf"),
        ],
    },
    {
        "doc_id": "DOC_0039",
        "title": "Передача справи раніше визначеному складу суду",
        "expected_attachments": 0,
        "sources": [("01_ВІД_СУДУ", "2603_1-2603-C6CC70E0-784C-11F0-B0E8-8A085C3F7154.html_повний", "Фіксація передачі судової справи раніше визначеному складу суду.html")],
    },
    {
        "doc_id": "DOC_0040",
        "title": "Додаткові пояснення щодо відстрочення виконання рішення",
        "expected_attachments": 1,
        "sources": [
            ("01_ВІД_СУДУ", "2603_1-2603-D44AF080-8EF8-11F0-B042-82DDA2C1691E.html_повний", "Додаткові пояснення у справі.pdf"),
            ("02_МОЇ_ДОКУМЕНТИ", "y2025_2-2-9917c0c0-8ede-11f0-83f7-0da5502bcc6e.pdf_повний", "Додаткові пояснення у справі.pdf"),
        ],
    },
    {
        "doc_id": "DOC_0041",
        "title": "Внесення дати слухання 02.09.2025 о 09:45",
        "expected_attachments": 0,
        "sources": [("01_ВІД_СУДУ", "2603_1-2603-F7906C40-7905-11F0-B097-CFE0A16E98A5.html_повний", "Внесення дат слухання.html")],
    },
    {
        "doc_id": "DOC_0042",
        "title": "Клопотання про надання матеріалів справи для ознайомлення",
        "expected_attachments": 6,
        "sources": [("02_МОЇ_ДОКУМЕНТИ", "y2025_2-2-c8a8c4a0-7891-11f0-a268-e3f2788c28a4.pdf_повний", "Клопотання про надання матеріалів для ознайомлення.pdf")],
    },
    {
        "doc_id": "DOC_0043",
        "title": "Заява про визнання виконавчого документа таким, що не підлягає виконанню",
        "expected_attachments": 8,
        "sources": [("02_МОЇ_ДОКУМЕНТИ", "y2026_2-2-19c2c5b0-135c-11f1-a909-2f25f9883007.pdf_повний", "Заява про визнання виконавчого документу таким, що не підлягає виконанню.pdf")],
    },
]


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def is_technology(relative: Path) -> bool:
    name = relative.name.lower()
    full = str(relative).lower()
    return (
        name.endswith(".p7s")
        or "додаткові_файли" in full
        or name == "реєстраційна картка вхідного документу.html"
    )


def main() -> int:
    result = {"schema_version": 1, "proceeding": "6/754/253/25", "documents": [], "ambiguities": []}
    for doc in DOCS:
        main_files = []
        attachments_by_hash = {}
        technology_by_hash = {}
        all_source_files = []
        expected_main_hashes = set()

        for stream, folder_name, main_name in doc["sources"]:
            folder = INBOX / stream / folder_name
            if not folder.is_dir():
                result["ambiguities"].append({"doc_id": doc["doc_id"], "reason": "Відсутня папка пакета", "source": str(folder.relative_to(ROOT))})
                continue
            main_matches = [path for path in folder.rglob(main_name) if path.is_file()]
            if len(main_matches) != 1:
                result["ambiguities"].append({
                    "doc_id": doc["doc_id"],
                    "reason": "Не знайдено єдиний очікуваний основний файл",
                    "folder": str(folder.relative_to(ROOT)),
                    "name": main_name,
                    "matches": [str(path.relative_to(ROOT)) for path in main_matches],
                })
                expected_main = None
            else:
                expected_main = main_matches[0]
                digest = sha256(expected_main)
                expected_main_hashes.add(digest)
                main_files.append({"source": str(expected_main.relative_to(ROOT)), "name": main_name, "sha256": digest})

            for path in sorted(item for item in folder.rglob("*") if item.is_file()):
                relative = path.relative_to(folder)
                digest = sha256(path)
                record = {"source": str(path.relative_to(ROOT)), "name": path.name, "sha256": digest}
                all_source_files.append(record)
                if expected_main is not None and path == expected_main:
                    continue
                if digest in expected_main_hashes:
                    continue
                if is_technology(relative):
                    technology_by_hash.setdefault(digest, record)
                else:
                    attachments_by_hash.setdefault(digest, record)

        if len(expected_main_hashes) != 1:
            result["ambiguities"].append({
                "doc_id": doc["doc_id"],
                "reason": "Кандидати на основний документ мають різний вміст" if expected_main_hashes else "Основний документ не визначено",
                "candidates": main_files,
            })

        if len(attachments_by_hash) != doc["expected_attachments"]:
            result["ambiguities"].append({
                "doc_id": doc["doc_id"],
                "reason": "Кількість унікальних додатків не збігається з карткою",
                "expected": doc["expected_attachments"],
                "found": len(attachments_by_hash),
                "attachments": list(attachments_by_hash.values()),
            })

        result["documents"].append({
            "doc_id": doc["doc_id"],
            "title": doc["title"],
            "main": main_files,
            "main_unique_hashes": len(expected_main_hashes),
            "attachments": list(attachments_by_hash.values()),
            "attachments_expected": doc["expected_attachments"],
            "technology_files": list(technology_by_hash.values()),
            "physical_source_files": len(all_source_files),
        })

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "output": str(OUTPUT.relative_to(ROOT)),
        "documents": len(result["documents"]),
        "ambiguities": len(result["ambiguities"]),
        "attachments": sum(len(item["attachments"]) for item in result["documents"]),
        "technology_files": sum(len(item["technology_files"]) for item in result["documents"]),
    }, ensure_ascii=False))
    if result["ambiguities"]:
        print(json.dumps(result["ambiguities"], ensure_ascii=False, indent=2))
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
