from __future__ import annotations

import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "22-ц_824_9925_2026"
OUT = ROOT / "tmp" / "processing_queue" / "22-ц_824_9925_2026" / "main_attachment_map.json"


def rec(path: Path) -> dict:
    h = hashlib.sha256(path.read_bytes()).hexdigest().upper()
    return {"source": str(path.relative_to(ROOT)), "name": path.name, "sha256": h, "size": path.stat().st_size}


def files(folder: Path) -> list[Path]:
    return sorted((p for p in folder.rglob("*") if p.is_file()), key=lambda p: str(p).casefold())


def make(doc_id: str, title: str, folder: Path, main: Path, attachments: list[Path], expected: int,
         primary: str = "22-ц/824/9925/2026", cabinet: str = "22-ц/824/9925/2026",
         extra_tech: list[Path] | None = None) -> dict:
    used = {main.resolve(), *(p.resolve() for p in attachments)}
    tech = [p for p in files(folder) if p.resolve() not in used]
    tech.extend(extra_tech or [])
    seen = set()
    tech = [p for p in tech if not (str(p.resolve()).casefold() in seen or seen.add(str(p.resolve()).casefold()))]
    return {"doc_id": doc_id, "title": title, "main": [rec(main)], "attachments": [rec(p) for p in attachments],
            "attachments_expected": expected, "technology_files": [rec(p) for p in tech],
            "primary_proceeding": primary, "cabinet_proceeding": cabinet}


def direct_payload(folder: Path, main: Path) -> list[Path]:
    return [p for p in folder.iterdir() if p.is_file() and p != main and not p.name.lower().endswith(".p7s")]


def primary_html(folder: Path) -> Path:
    candidates = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".html" and not p.name.lower().startswith("dnzs_")]
    if len(candidates) == 1:
        return candidates[0]
    pdfs = [p for p in folder.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"]
    if len(pdfs) == 1:
        return pdfs[0]
    raise RuntimeError(f"Неоднозначний основний файл у {folder.name}: {[p.name for p in candidates + pdfs]}")


def main() -> None:
    court = INBOX / "01_ВІД_СУДУ"
    mine = INBOX / "02_МОЇ_ДОКУМЕНТИ"
    docs = []

    f100 = mine / "Апеляційна скарга у справ пров 150"
    m100 = f100 / "Апеляційна скарга у справ пров 150.pdf"
    docs.append(make("DOC_0100", "Апеляційна скарга на ухвалу від 19.03.2026 про розстрочення", f100, m100,
        direct_payload(f100, m100), 10, "6/754/150/26", "22-ц/824/9925/2026",
        [court / "Картка руху подання апеляції.pdf", court / "Картка руху реєстрації вперше.pdf", court / "Картка руху надходження матералів справи.pdf"]))

    f101 = court / "4824_1-4824-663ea5f4-932c-4db0-a5b5-78cb52434ace.pdf_повний"
    docs.append(make("DOC_0101", "Протокол автоматизованого розподілу справи", f101, f101 / "Протокол автоматичного розподілу справи.pdf", [], 0))

    f102 = court / "4824_1-4824-67f7bfad-ca8d-4833-b435-4cf9c4f095fd.html_повний"
    docs.append(make("DOC_0102", "Ухвала про залишення апеляційної скарги без руху", f102, primary_html(f102), [], 0,
        extra_tech=[court / "Картка руху Стадія відкриття провадження.pdf"]))

    f103 = court / "4824_1-4824-9475f884-9386-43b4-98ba-9ff56dd1ce87.pdf_повний"
    m103 = f103 / "Надсилання ухвали суду про залишення апеляційної скарги без руху №754_3701_24_138137_2026 від 26.06.2026.pdf"
    if not m103.exists():
        m103 = f103 / "Ухвала без руху.pdf"
    a103 = next(p for p in f103.iterdir() if p.is_file() and p.suffix.lower() == ".pdf" and "9925" in p.name)
    docs.append(make("DOC_0103", "Супровідний лист про надсилання ухвали без руху", f103, m103, [a103], 1))

    f104 = mine / "Заява про уточнення актуального статусу апеляційного провадження, долучення додаткових письмових пояснень і доказів"
    m104 = f104 / "Заява про уточнення актуального статусу апеляційного провадження, долучення додаткових письмових пояснень і доказів.pdf"
    docs.append(make("DOC_0104", "Заява про статус апеляційного провадження та додаткові докази", f104, m104,
        direct_payload(f104, m104), 19))

    f105 = mine / "Клопотання про долучення доказів"
    m105 = f105 / "Клопотання про долучення доказів.pdf"
    docs.append(make("DOC_0105", "Клопотання про долучення доказу направлення", f105, m105, direct_payload(f105, m105), 1))

    f106 = mine / "Заява про усунення недоліків апеляційної скарги"
    m106 = f106 / "Заява про усунення недоліків апеляційної скарги.pdf"
    docs.append(make("DOC_0106", "Заява про усунення недоліків апеляційної скарги", f106, m106, direct_payload(f106, m106), 1))

    f107 = court / "4824_1-4824-4a554108-e5b3-4725-be5e-58d1e871872c.pdf_повний"
    docs.append(make("DOC_0107", "Протокол передачі справи раніше визначеному складу", f107, f107 / "Протокол автоматичного розподілу справи.pdf", [], 0))

    court_specs = [
        ("DOC_0108", "Ухвала про відкриття провадження за скаргою на розстрочення", court / "Ухвала Про відкриття апеляційного провадження 150"),
        ("DOC_0109", "Ухвала про призначення розгляду скарги на розстрочення", court / "Ухвала про призначення справи до розгляду пр 150"),
        ("DOC_0110", "Ухвала про відкриття провадження за скаргою щодо виконавчих листів", court / "Ухвала Про відкриття апеляційного провадження 141"),
        ("DOC_0111", "Ухвала про призначення розгляду скарги щодо виконавчих листів", court / "Ухвала про призначення справи до розгляду пр 141"),
    ]
    for doc_id, title, folder in court_specs:
        extra = [court / "Картка руху Стадія відкриття провадження. Ухвала стадії відкриття апеляційного провадження пр.141.pdf"] if doc_id == "DOC_0110" else []
        docs.append(make(doc_id, title, folder, primary_html(folder), [], 0, extra_tech=extra))

    f112 = mine / "ЗАЯВА про долучення актуальних банківських реквізитів стягувача, доказів"
    m112 = next(p for p in f112.iterdir() if p.is_file() and p.suffix.lower() == ".pdf" and p.name.startswith("ЗАЯВА  про долучення"))
    docs.append(make("DOC_0112", "Заява про банківські реквізити, межі скарг і судові витрати", f112, m112,
        direct_payload(f112, m112), 9))

    supplemental = [{"doc_id": "DOC_0097", "technology_files": [rec(court / "Картка руху Подання апеляції. позивача Ткачука Михайла Васильовича пров. 141.pdf"), rec(court / "Картка руху Надходження Апел скарги пров 141.pdf")],
                     "note": "Післяреєстраційні картки апеляційної скарги DOC_0097 у фактичному провадженні 22-ц/824/9925/2026."}]
    ambiguities = []
    for doc in docs:
        if len(doc["main"]) != 1:
            ambiguities.append({"doc_id": doc["doc_id"], "reason": "Кількість основних файлів не дорівнює одному"})
    result = {"schema_version": 1, "proceeding": "22-ц/824/9925/2026", "documents": docs,
              "supplemental_existing": supplemental, "ambiguities": ambiguities}
    OUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"documents": len(docs), "attachments": sum(len(d["attachments"]) for d in docs),
                      "expected": sum(d["attachments_expected"] for d in docs), "supplemental": len(supplemental),
                      "ambiguities": len(ambiguities)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
