from __future__ import annotations

import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "6_754_150_26"
COURT = INBOX / "01_ВІД_СУДУ"
MINE = INBOX / "02_МОЇ_ДОКУМЕНТИ"
OUTPUT = ROOT / "tmp" / "processing_queue" / "6_754_150_26" / "main_attachment_map.json"


def digest(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def record(path: Path) -> dict:
    return {
        "source": str(path.relative_to(ROOT)),
        "name": path.name,
        "sha256": digest(path),
        "size": path.stat().st_size,
    }


def package(root: Path, marker: str) -> Path:
    found = [p for p in root.iterdir() if p.is_dir() and marker.lower() in p.name.lower()]
    if len(found) != 1:
        raise RuntimeError(f"Пакет {marker}: знайдено {len(found)}")
    return found[0]


def exact(folder: Path, name: str) -> Path:
    found = [p for p in folder.rglob("*") if p.is_file() and p.name == name]
    if len(found) != 1:
        raise RuntimeError(f"{folder.name}: {name}: знайдено {len(found)}")
    return found[0]


def remaining(folder: Path, used: set[Path]) -> list[Path]:
    return sorted(p for p in folder.rglob("*") if p.is_file() and p not in used)


def add(result: dict, doc_id: str, title: str, main: Path, technology: list[Path], flow: str) -> None:
    result["documents"].append({
        "doc_id": doc_id,
        "title": title,
        "main": [record(main)],
        "attachments": [],
        "attachments_expected": 0,
        "technology_files": [record(p) for p in technology],
        "primary_proceeding": "6/754/150/26",
        "cabinet_proceeding": "6/754/150/26",
        "flow": flow,
    })


def supplemental(doc_id: str, folder: Path, duplicate_names: list[str], note: str) -> dict:
    card = exact(folder, "Реєстраційна картка вхідного документу.html")
    card_sig = exact(folder, "Реєстраційна картка вхідного документу.html.p7s")
    duplicates = [exact(folder, name) for name in duplicate_names]
    return {
        "doc_id": doc_id,
        "technology_files": [record(card), record(card_sig)],
        "duplicate_materials": [record(p) for p in duplicates],
        "note": note,
    }


def main() -> None:
    transfer = package(COURT, "ED10B110")
    ruling = package(COURT, "472C36A0")
    remote_registered = package(COURT, "92241AE0")
    materials_registered = package(COURT, "9618B520")
    debtor_registered = package(COURT, "F9EC2780")
    materials_user = package(MINE, "09358b60")

    result = {
        "schema_version": 1,
        "proceeding": "6/754/150/26",
        "documents": [],
        "supplemental": [],
        "ambiguities": [],
    }

    transfer_main = exact(transfer, "Фіксація передачі судової справи раніше визначеному складу суду.html")
    add(result, "DOC_0077", "Передача справи раніше визначеному складу суду", transfer_main, remaining(transfer, {transfer_main}), "Від суду")

    ruling_main = exact(ruling, "Ухвала.html")
    add(result, "DOC_0078", "Ухвала про часткове задоволення заяви боржника про розстрочку", ruling_main, remaining(ruling, {ruling_main}), "Від суду")

    materials_main = exact(materials_user, "Заява про надання матеріалів справи для ознайомлення.pdf")
    add(result, "DOC_0079", "Заява про надання матеріалів справи для ознайомлення", materials_main, remaining(materials_user, {materials_main}), "Мій документ")

    result["supplemental"].append(supplemental(
        "DOC_0070", debtor_registered,
        ["754.3701.24.pdf", "754.3701.24.pdf.p7s"],
        "Післяреєстраційна картка в належному провадженні 6/754/150/26; основний файл тотожний DOC_0070. Картка стала видимою 10.06.2026.",
    ))
    result["supplemental"].append(supplemental(
        "DOC_0076", remote_registered,
        [
            "Заява про дистанціне ознайомлення з матеріами справи.pdf",
            "Заява про дистанціне ознайомлення з матеріами справи.pdf.p7s",
            "Форма 5.pdf", "Форма 5.pdf.p7s",
            "Витяг з наказу .pdf", "Витяг з наказу .pdf.p7s",
            "Електронний суд.pdf", "Електронний суд.pdf.p7s",
            "Квитанція про надсилання стороні ТКАЧУК ІРИНА СЕРГІЇВНА 3419715423.pdf",
            "Квитанція про надсилання стороні ТКАЧУК ІРИНА СЕРГІЇВНА 3419715423.pdf.p7s",
        ],
        "Післяреєстраційна картка у первинному провадженні 6/754/150/26; основний файл і чотири додатки тотожні вже облікованому комплекту DOC_0076.",
    ))
    result["supplemental"].append(supplemental(
        "DOC_0079", materials_registered,
        [
            "Заява про надання матеріалів справи для ознайомлення.pdf",
            "Заява про надання матеріалів справи для ознайомлення.pdf.p7s",
        ],
        "Післяреєстраційна картка DOC_0079. Основний документ у картці суду відображено як вкладення, але окремим додатком користувача він не є.",
    ))

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "documents": len(result["documents"]),
        "supplemental": len(result["supplemental"]),
        "ambiguities": len(result["ambiguities"]),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
