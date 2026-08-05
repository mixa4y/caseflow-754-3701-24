from __future__ import annotations

import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "6_754_166_26"
COURT = INBOX / "01_ВІД_СУДУ"
MINE = INBOX / "02_МОЇ_ДОКУМЕНТИ"
OUTPUT = ROOT / "tmp" / "processing_queue" / "6_754_166_26" / "main_attachment_map.json"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def rec(path: Path) -> dict:
    return {"source": str(path.relative_to(ROOT)), "name": path.name, "sha256": sha256(path), "size": path.stat().st_size}


def package(root: Path, marker: str) -> Path:
    matches = [path for path in root.iterdir() if path.is_dir() and marker.lower() in path.name.lower()]
    if len(matches) != 1:
        raise RuntimeError(f"Пакет {marker}: знайдено {len(matches)}")
    return matches[0]


def exact(folder: Path, name: str) -> Path:
    matches = [path for path in folder.rglob("*") if path.is_file() and path.name == name]
    if len(matches) != 1:
        raise RuntimeError(f"{folder.name}: {name}: знайдено {len(matches)}")
    return matches[0]


def remaining(folder: Path, used: set[Path]) -> list[Path]:
    return sorted(path for path in folder.rglob("*") if path.is_file() and path not in used)


def add(result: dict, doc_id: str, title: str, main: Path, attachments: list[Path], technology: list[Path], expected: int, primary: str, cabinet: str) -> None:
    if len(attachments) != expected:
        result["ambiguities"].append({"doc_id": doc_id, "reason": "Кількість додатків", "expected": expected, "found": len(attachments)})
    result["documents"].append({
        "doc_id": doc_id, "title": title, "main": [rec(main)],
        "attachments": [rec(path) for path in attachments],
        "attachments_expected": expected,
        "technology_files": [rec(path) for path in technology],
        "primary_proceeding": primary, "cabinet_proceeding": cabinet,
    })


def main() -> None:
    registered = package(COURT, "1741EB80")
    hearing = package(COURT, "4AE54570")
    transfer = package(COURT, "52520CA0")
    summons_claimant = package(COURT, "56A08190")
    summons_dsa = package(COURT, "6311A030")
    ruling = package(COURT, "997A8C90")
    remote = package(MINE, "16583f60")

    result = {"schema_version": 1, "proceeding": "6/754/166/26", "documents": [], "supplemental": [], "ambiguities": []}

    debtor = exact(registered, "754.3701.24.pdf")
    add(result, "DOC_0070", "Заява боржника про розстрочку виконання рішення", debtor, [], [], 0, "2/754/207/25", "6/754/166/26")

    registration = exact(registered, "Реєстраційна картка вхідного документу.html")
    registration_signature = exact(registered, "Реєстраційна картка вхідного документу.html.p7s")
    duplicate_names = {
        "Заява про визнання виконавчого документу таким, що не підлягає виконанню.pdf",
        "Виконавчий лист.pdf", "Військовий квиток.pdf", "Картка Документу постанова Апеляційного суду від 29.01.2026.pdf",
        "Квитанція про надсилання стороні ДЕРЖАВНА СУДОВА АДМІНІСТРАЦІЯ УКРАЇНИ 26255795.pdf",
        "Квитанція_2026-02-17 1256.pdf", "Клопотання про звільнення від судового збору.pdf",
        "реквізити на сайті апеляційного суду.pdf", "Форма 5.pdf",
    }
    duplicates = [exact(registered, name) for name in duplicate_names]
    result["supplemental"].append({
        "doc_id": "DOC_0043",
        "technology_files": [rec(registration), rec(registration_signature)],
        "duplicate_materials": [rec(path) for path in duplicates],
        "inserted_separate_document": rec(debtor),
        "note": "Після реєстрації судовий пакет зберіг 8 первинних додатків DOC_0043 та додав окрему заяву боржника DOC_0070, якої немає у картці руху заяви користувача.",
    })

    transfer_main = exact(transfer, "Фіксація передачі судової справи раніше визначеному складу суду.html")
    add(result, "DOC_0071", "Передача справи раніше визначеному складу суду", transfer_main, [], remaining(transfer, {transfer_main}), 0, "6/754/166/26", "6/754/166/26")

    ruling_main = exact(ruling, "Ухвала.html")
    add(result, "DOC_0072", "Ухвала про залишення заяви без розгляду та її повернення", ruling_main, [], remaining(ruling, {ruling_main}), 0, "6/754/166/26", "6/754/166/26")

    hearing_main = exact(hearing, "Внесення дат слухання.html")
    add(result, "DOC_0073", "Внесення дати слухання 19.03.2026 о 10:20", hearing_main, [], remaining(hearing, {hearing_main}), 0, "6/754/166/26", "6/754/166/26")

    summons_claimant_main = exact(summons_claimant, "Судова повістка про виклик в суд.html")
    add(result, "DOC_0074", "Судова повістка заявнику на 19.03.2026", summons_claimant_main, [], remaining(summons_claimant, {summons_claimant_main}), 0, "6/754/166/26", "6/754/166/26")

    summons_dsa_main = exact(summons_dsa, "Судова повістка про виклик в суд.html")
    add(result, "DOC_0075", "Судова повістка Державній судовій адміністрації України на 19.03.2026", summons_dsa_main, [], remaining(summons_dsa, {summons_dsa_main}), 0, "6/754/166/26", "6/754/166/26")

    remote_main = exact(remote, "Заява про дистанціне ознайомлення з матеріами справи.pdf")
    remote_attachments = [
        exact(remote, "Форма 5.pdf"), exact(remote, "Витяг з наказу .pdf"), exact(remote, "Електронний суд.pdf"),
        exact(remote, "Квитанція про надсилання стороні ТКАЧУК ІРИНА СЕРГІЇВНА 3419715423.pdf"),
    ]
    used = {remote_main, *remote_attachments}
    add(result, "DOC_0076", "Заява про дистанційне ознайомлення з матеріалами справи", remote_main, remote_attachments, remaining(remote, used), 4, "6/754/150/26", "6/754/166/26")

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    report = {
        "documents": len(result["documents"]),
        "attachments": sum(len(item["attachments"]) for item in result["documents"]),
        "technology_files": sum(len(item["technology_files"]) for item in result["documents"]),
        "supplemental": len(result["supplemental"]),
        "ambiguities": len(result["ambiguities"]),
    }
    print(json.dumps(report, ensure_ascii=False))
    if result["ambiguities"]:
        raise SystemExit(2)


if __name__ == "__main__":
    main()
