from __future__ import annotations

import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "22-ц_824_4576_2026"
COURT = INBOX / "01_ВІД_СУДУ"
MINE = INBOX / "02_МОЇ_ДОКУМЕНТИ"
OUTPUT = ROOT / "tmp" / "processing_queue" / "22-ц_824_4576_2026" / "main_attachment_map.json"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def record(path: Path) -> dict:
    return {
        "source": str(path.relative_to(ROOT)),
        "name": path.name,
        "sha256": sha256(path),
        "size": path.stat().st_size,
    }


def package(root: Path, marker: str) -> Path:
    matches = [path for path in root.iterdir() if path.is_dir() and marker in path.name]
    if len(matches) != 1:
        raise RuntimeError(f"Пакет {marker}: знайдено {len(matches)}")
    return matches[0]


def exact(folder: Path, name: str) -> Path:
    matches = [path for path in folder.rglob("*") if path.is_file() and path.name == name]
    if len(matches) != 1:
        raise RuntimeError(f"{folder.name}: файл {name!r}, знайдено {len(matches)}")
    return matches[0]


def one(folder: Path, predicate) -> Path:
    matches = [path for path in folder.rglob("*") if path.is_file() and predicate(path)]
    if len(matches) != 1:
        raise RuntimeError(f"{folder.name}: неоднозначний вибір ({len(matches)})")
    return matches[0]


def remaining(folder: Path, used: set[Path]) -> list[Path]:
    return sorted(path for path in folder.rglob("*") if path.is_file() and path not in used)


def add(result: dict, doc_id: str, title: str, main: list[Path], attachments: list[Path], technology: list[Path], expected: int) -> None:
    if len(attachments) != expected:
        result["ambiguities"].append({
            "doc_id": doc_id,
            "reason": "Кількість додатків не збігається з карткою",
            "expected": expected,
            "found": len(attachments),
        })
    missing = [str(path) for path in main + attachments + technology if not path.is_file()]
    if missing:
        result["ambiguities"].append({"doc_id": doc_id, "reason": "Відсутні файли", "paths": missing})
    result["documents"].append({
        "doc_id": doc_id,
        "title": title,
        "main": [record(path) for path in main],
        "attachments": [record(path) for path in attachments],
        "attachments_expected": expected,
        "technology_files": [record(path) for path in technology],
    })


def main() -> None:
    p_open_notice_1 = package(COURT, "215ea835")
    p_post_notice_1 = package(COURT, "4946ab65")
    p_post_html = package(COURT, "33ce8bd7")
    p_open_html = package(COURT, "7fbf3692")
    p_leave_notice = package(COURT, "a19927ad")
    p_leave_html = package(COURT, "a3ed1764")
    p_post_notice_2 = package(COURT, "b3f5d54b")
    p_distribution = package(COURT, "ccfbbbed")
    p_schedule_html = package(COURT, "db3a2c6d")
    p_open_notice_2 = package(COURT, "db660f8c")
    p_appeal = package(MINE, "270d89c0")
    p_cure = package(MINE, "4ec011b0")
    p_end_rep = package(MINE, "bd51af70")

    html_main = lambda folder: one(folder, lambda p: p.suffix.lower() == ".html" and not p.name.lower().startswith("dnzs_"))
    dod = lambda folder: sorted(path for path in folder.rglob("ДОДАТКОВІ_ФАЙЛИ/*") if path.is_file())

    result = {"schema_version": 1, "proceeding": "22-ц/824/4576/2026", "documents": [], "ambiguities": []}

    appeal_main = exact(p_appeal, "Апеляційна скарга.pdf")
    appeal_attachments = sorted(path for path in p_appeal.iterdir() if path.is_file() and path != appeal_main)
    add(result, "DOC_0052", "Апеляційна скарга на ухвалу про відстрочення виконання рішення", [appeal_main], appeal_attachments, dod(p_appeal), 12)

    add(result, "DOC_0053", "Реєстрація апеляційної справи", [COURT / "Картка руху Реєстрація справи. Вперше.pdf"], [], [], 0)
    add(result, "DOC_0054", "Подання апеляції позивачем", [COURT / "Подання апеляції. позивача Ткачука Михайла.pdf"], [], [], 0)

    distribution_main = exact(p_distribution, "Протокол автоматичного розподілу справи.pdf")
    add(result, "DOC_0055", "Протокол автоматизованого розподілу справи", [distribution_main], [], remaining(p_distribution, {distribution_main}), 0)
    add(result, "DOC_0056", "Витребування справи з суду першої інстанції", [COURT / "Витребувано справу. Витребувано.pdf"], [], [], 0)
    add(result, "DOC_0057", "Надходження матеріалів справи з суду першої інстанції", [COURT / "Надійшли матеріали судового провадження..pdf"], [], [], 0)

    leave_html = html_main(p_leave_html)
    add(result, "DOC_0058", "Ухвала про залишення апеляційної скарги без руху", [leave_html], [], remaining(p_leave_html, {leave_html}) + [COURT / "Досудова підготовка. Ухвала досудової підготовки по цивільній справі.pdf"], 0)

    leave_notice = one(p_leave_notice, lambda p: p.suffix.lower() == ".pdf" and str(p.relative_to(p_leave_notice)).startswith("Надсилання ухвали"))
    leave_ruling = exact(p_leave_notice, "19280 Ткачук без руху, докази направлення.pdf")
    add(result, "DOC_0059", "Надсилання ухвали про залишення апеляційної скарги без руху", [leave_notice], [leave_ruling], remaining(p_leave_notice, {leave_notice, leave_ruling}), 1)

    cure_main = exact(p_cure, "Заява про усунення недоліків в апеляційній скарзі.pdf")
    cure_attachments = sorted(path for path in p_cure.iterdir() if path.is_file() and path != cure_main)
    add(result, "DOC_0060", "Заява про усунення недоліків апеляційної скарги", [cure_main], cure_attachments, dod(p_cure), 4)

    open_html = html_main(p_open_html)
    add(result, "DOC_0061", "Ухвала про відкриття апеляційного провадження", [open_html], [], remaining(p_open_html, {open_html}) + [COURT / "Ухвала Про відкриття апеляційного провадженн.pdf"], 0)

    schedule_html = html_main(p_schedule_html)
    add(result, "DOC_0062", "Ухвала про призначення апеляційної скарги до розгляду", [schedule_html], [], remaining(p_schedule_html, {schedule_html}) + [COURT / "Судовий розгляд в апеляційній інстанції. Ухвала про розгляд.pdf"], 0)

    open_notice_1 = one(p_open_notice_1, lambda p: p.suffix.lower() == ".pdf" and str(p.relative_to(p_open_notice_1)).startswith("Судова повістка"))
    open_ruling_1 = exact(p_open_notice_1, "19280 Ткачук на ухвалу, відкриття, поновлення, відстрочення сплати.pdf")
    open_notice_2 = one(p_open_notice_2, lambda p: p.suffix.lower() == ".pdf" and str(p.relative_to(p_open_notice_2)).startswith("Судова повістка"))
    open_ruling_2 = exact(p_open_notice_2, "19280 Ткачук на ухвалу, відкриття, поновлення, відстрочення сплати.pdf")
    add(result, "DOC_0063", "Надсилання ухвали про відкриття апеляційного провадження", [open_notice_1, open_notice_2], [open_ruling_1], remaining(p_open_notice_1, {open_notice_1, open_ruling_1}) + remaining(p_open_notice_2, {open_notice_2, open_ruling_2}) + [open_ruling_2], 1)

    end_rep_main = exact(p_end_rep, "Заява про припинення повноважень представника.pdf")
    end_rep_attachments = sorted(path for path in p_end_rep.iterdir() if path.is_file() and path != end_rep_main)
    add(result, "DOC_0064", "Заява про припинення повноважень представника", [end_rep_main], end_rep_attachments, dod(p_end_rep), 1)
    add(result, "DOC_0065", "Призначення судового засідання на 29.01.2026", [COURT / "Призначено засідання 29.01.2026.pdf"], [], [], 0)
    add(result, "DOC_0066", "Завершення розгляду за відсутності учасників", [COURT / "Розгляд справи завершено за відсутності учасників справи.pdf"], [], [], 0)

    post_pdf_1 = exact(p_post_notice_1, "відстрочення виконання рішення_ Ткачук_задоволено _ПТ БЗ.pdf")
    post_pdf_2 = exact(p_post_notice_2, "відстрочення виконання рішення_ Ткачук_задоволено _ПТ БЗ.pdf")
    post_html = html_main(p_post_html)
    add(result, "DOC_0067", "Постанова Київського апеляційного суду", [post_pdf_1, post_pdf_2], [], remaining(p_post_html, set()) + [COURT / "залишено судове рішення без змін, а скаргу без задоволенн.pdf"], 0)

    post_notice_1 = one(p_post_notice_1, lambda p: p.suffix.lower() == ".pdf" and str(p.relative_to(p_post_notice_1)).startswith("Надсилання постанови"))
    post_notice_2 = one(p_post_notice_2, lambda p: p.suffix.lower() == ".pdf" and str(p.relative_to(p_post_notice_2)).startswith("Надсилання постанови"))
    add(result, "DOC_0068", "Надсилання постанови апеляційного суду", [post_notice_1, post_notice_2], [post_pdf_1], remaining(p_post_notice_1, {post_notice_1, post_pdf_1}) + remaining(p_post_notice_2, {post_notice_2, post_pdf_2}) + [post_pdf_2], 1)

    add(result, "DOC_0069", "Передача справи до канцелярії", [COURT / "Передача справи. Передача до канцелярії.pdf"], [], [COURT / "Закінчення провадження. Закінчення провадження.pdf"], 0)

    main_hashes: dict[str, str] = {}
    for document in result["documents"]:
        primary = document["main"][0]["sha256"]
        if primary in main_hashes:
            result["ambiguities"].append({"doc_id": document["doc_id"], "reason": "Основний файл дублює інший логічний документ", "other": main_hashes[primary]})
        main_hashes[primary] = document["doc_id"]

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    report = {
        "documents": len(result["documents"]),
        "attachments": sum(len(item["attachments"]) for item in result["documents"]),
        "technology_files": sum(len(item["technology_files"]) for item in result["documents"]),
        "ambiguities": len(result["ambiguities"]),
    }
    print(json.dumps(report, ensure_ascii=False))
    if result["ambiguities"]:
        print(json.dumps(result["ambiguities"], ensure_ascii=False, indent=2))
        raise SystemExit(2)


if __name__ == "__main__":
    main()
