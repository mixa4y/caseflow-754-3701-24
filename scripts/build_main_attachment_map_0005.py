from __future__ import annotations

import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "22-ц_824_9360_2025"
COURT = INBOX / "01_ВІД_СУДУ"
MINE = INBOX / "02_МОЇ_ДОКУМЕНТИ"
OUTPUT = ROOT / "tmp" / "processing_queue" / "22-ц_824_9360_2025" / "main_attachment_map.json"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def record(path: Path, source_role: str) -> dict:
    return {
        "source": str(path.relative_to(ROOT)),
        "name": path.name,
        "sha256": sha256(path),
        "size": path.stat().st_size,
        "source_role": source_role,
    }


def package(marker: str) -> Path:
    matches = [path for path in COURT.iterdir() if path.is_dir() and marker in path.name]
    if len(matches) != 1:
        raise RuntimeError(f"Package {marker}: found {len(matches)}")
    return matches[0]


def package_main(folder: Path, extension: str) -> Path:
    matches = [
        path for path in folder.rglob(f"*{extension}")
        if path.is_file() and "ДОДАТКОВІ_ФАЙЛИ" not in path.parts
    ]
    if len(matches) != 1:
        raise RuntimeError(f"Main in {folder.name}: found {len(matches)}")
    return matches[0]


def package_technology(folder: Path) -> list[Path]:
    main_candidates = {
        path for path in folder.rglob("*")
        if path.is_file() and "ДОДАТКОВІ_ФАЙЛИ" not in path.parts and path.suffix.lower() in {".pdf", ".html"}
    }
    return sorted(path for path in folder.rglob("*") if path.is_file() and path not in main_candidates)


def main() -> None:
    p44, p45, p47, p48 = package("8c888597"), package("051fe000"), package("916733ba"), package("2e75c181")
    mine_folders = [path for path in MINE.iterdir() if path.is_dir()]
    if len(mine_folders) != 1:
        raise RuntimeError("Expected one user package")
    mine = mine_folders[0]
    application = mine / "Заява про видачу виконавчого документу.pdf"
    external_postanova = next((ROOT / "02_РОЗПАКОВАНО" / "2_754_207_25").rglob("2025-06-17_Постанова_апеляція_рішення_про_відшкодування_збитків.pdf"))

    docs = [
        ("DOC_0044", "2025-03-18", "Протокол автоматизованого розподілу справи", "ТЕХНОЛОГІЧНИЙ", package_main(p44, ".pdf"), [], package_technology(p44) + [COURT / "Реєстрація справи. Вперше.pdf"]),
        ("DOC_0045", "2025-03-19", "Ухвала про витребування матеріалів справи", "ПРОЦЕСУАЛЬНИЙ", package_main(p45, ".html"), [], package_technology(p45) + [COURT / "Витребування матеріалів судової справи.pdf"]),
        ("DOC_0046", "2025-03-25", "Надходження матеріалів справи з суду першої інстанції", "ТЕХНОЛОГІЧНИЙ", COURT / ". Надійшлиматеріали.pdf", [], []),
        ("DOC_0047", "2025-04-01", "Ухвала про відкриття апеляційного провадження", "ПРОЦЕСУАЛЬНИЙ", package_main(p47, ".html"), [], package_technology(p47)),
        ("DOC_0048", "2025-04-01", "Ухвала про призначення апеляційної скарги до розгляду", "ПРОЦЕСУАЛЬНИЙ", package_main(p48, ".html"), [], package_technology(p48)),
        ("DOC_0049", "2025-04-29", "Перенесення судового засідання в апеляційній інстанції", "ТЕХНОЛОГІЧНИЙ", COURT / "Судовий розгляд в апеляційній інстанції. Засідання перенесено.pdf", [], []),
        ("DOC_0050", "2025-06-17", "Постанова Київського апеляційного суду", "ПРОЦЕСУАЛЬНИЙ", external_postanova, [], [COURT / "Електронний суд.pdf"]),
        ("DOC_0051", "2026-02-01", "Заява про видачу виконавчого документа", "ПРОЦЕСУАЛЬНИЙ", application,
         sorted(path for path in mine.iterdir() if path.is_file() and path != application),
         sorted(path for path in mine.rglob("*") if path.is_file() and ("ДОДАТКОВІ_ФАЙЛИ" in path.parts or path.suffix.lower() == ".p7s"))),
    ]

    result = {"schema_version": 1, "proceeding": "22-ц/824/9360/2025", "documents": [], "ambiguities": []}
    seen_main_hashes: dict[str, str] = {}
    for doc_id, date, title, classification, main_path, attachments, technology in docs:
        if not main_path.is_file():
            result["ambiguities"].append({"doc_id": doc_id, "reason": "Основний файл відсутній"})
            continue
        main_record = record(main_path, "ОСНОВНИЙ")
        if main_record["sha256"] in seen_main_hashes:
            result["ambiguities"].append({"doc_id": doc_id, "reason": "Основний файл дублює інший основний документ", "other": seen_main_hashes[main_record["sha256"]]})
        seen_main_hashes[main_record["sha256"]] = doc_id
        result["documents"].append({
            "doc_id": doc_id,
            "date": date,
            "title": title,
            "classification": classification,
            "main": main_record,
            "attachments": [record(path, "ДОДАТОК") for path in attachments],
            "technology_files": [record(path, "ТЕХНОЛОГІЧНИЙ") for path in technology],
            "main_reused_from": "DOC_0006" if doc_id == "DOC_0050" else None,
        })

    app = next(item for item in result["documents"] if item["doc_id"] == "DOC_0051")
    if len(app["attachments"]) != 7:
        result["ambiguities"].append({"doc_id": "DOC_0051", "reason": "Кількість додатків не збігається з карткою", "expected": 7, "found": len(app["attachments"])})
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "documents": len(result["documents"]),
        "attachments": sum(len(item["attachments"]) for item in result["documents"]),
        "technology_files": sum(len(item["technology_files"]) for item in result["documents"]),
        "ambiguities": len(result["ambiguities"]),
    }, ensure_ascii=False))
    if result["ambiguities"]:
        print(json.dumps(result["ambiguities"], ensure_ascii=False, indent=2))
        raise SystemExit(2)


if __name__ == "__main__":
    main()
