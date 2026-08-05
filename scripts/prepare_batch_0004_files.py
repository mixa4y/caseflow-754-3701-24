from __future__ import annotations

import hashlib
import json
import mimetypes
import re
import shutil
import subprocess
from datetime import datetime
from pathlib import Path

from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "6_754_253_25"
MAP_FILE = ROOT / "tmp" / "processing_queue" / "6_754_253_25_unpacked_20260721" / "main_attachment_map.json"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0004_PREPARED"
PREPARED_DOCS = PREPARED / "documents"
PREPARED_RAW = PREPARED / "raw_archives"
PREPARED_EVIDENCE = PREPARED / "evidence"
MANIFEST = PREPARED / "BATCH_0004_manifest_draft.json"
FINAL_DOC_ROOT = ROOT / "02_РОЗПАКОВАНО" / "6_754_253_25"
FINAL_RAW_ROOT = ROOT / "01_ОПРАЦЬОВАНО" / "6_754_253_25" / "ДЖЕРЕЛЬНІ_ПАКЕТИ"
CHROME = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")
TODAY = datetime(2026, 7, 21)


DOC_META = {
    "DOC_0032": {
        "date": "2025-09-12", "incoming": "2025-09-12T09:06:00", "number": "46237/25-Вх",
        "title": "Клопотання про видачу електронного виконавчого листа",
        "short": "видача_електронного_виконавчого_листа", "flow": "Мій документ", "type": "Клопотання",
        "summary": "Стягувач просить видати електронний виконавчий лист за рішенням у справі № 754/3701/24. До клопотання долучено п’ять файлів, зокрема попередню заяву, довідку про законну силу, проєкт договору, фіксацію відмови та квитанцію судового збору.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Зіставити з фактично виданими виконавчими документами та станом їх пред’явлення.",
    },
    "DOC_0033": {
        "date": "2025-07-21", "incoming": "2025-07-28T00:00:00", "number": "37689/25-Вх",
        "title": "Заява про відстрочку виконання рішення", "short": "заява_боржника_про_відстрочку",
        "flow": "Від суду", "type": "Заява",
        "summary": "Боржник Довгий Б.С. подав заяву про відстрочку виконання рішення у справі № 754/3701/24. Основний PDF є сканованим; назву та предмет підтверджує реєстраційна картка суду.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Зіставити доводи заяви з ухвалою DOC_0034 та запереченнями DOC_0038.",
    },
    "DOC_0034": {
        "date": "2025-10-21", "incoming": "2025-10-21T00:00:00", "number": "131170064",
        "title": "Ухвала про відстрочення виконання рішення", "short": "відстрочення_до_31_01_2026",
        "flow": "Від суду", "type": "Ухвала",
        "summary": "Суд задовольнив заяву Довгого Б.С. і відстрочив виконання рішення щодо 109 067,50 грн шкоди, 2 411,35 грн судового збору та 7 000,00 грн правничої допомоги до 31.01.2026. Строк виконання визначено з 01.02.2026; ухвала набрала законної сили 29.01.2026.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Враховувати завершення відстрочки та контролювати подальше виконання основного рішення.",
    },
    "DOC_0035": {
        "date": "2026-02-25", "incoming": "2026-02-25T00:00:00", "number": "б/н",
        "title": "Виконавчий лист про стягнення 484,48 грн судового збору", "short": "судовий_збір_за_апеляцію",
        "flow": "Від суду", "type": "Виконавчий документ",
        "summary": "Виконавчим листом постановлено стягнути з Ткачука М.В. на користь держави 484,48 грн судового збору за подання апеляційної скарги. Лист видано 25.02.2026, строк пред’явлення зазначено до 30.04.2026.",
        "classification": "Процесуальний", "verification": "not_verifiable",
        "next_action": "Перевірити результат розгляду DOC_0043 і стан виконавчого листа після добровільної сплати.",
    },
    "DOC_0036": {
        "date": "2025-09-02", "incoming": "2025-09-02T10:14:00", "number": "44085/25-Вх",
        "title": "Заява про уточнення банківських реквізитів стягувача", "short": "нові_банківські_реквізити",
        "flow": "Мій документ", "type": "Заява",
        "summary": "Стягувач уточнив банківські реквізити для зарахування присуджених коштів і просив використовувати новий рахунок. Долучено чотири файли; один банківський PDF технічно пошкоджений і потребує ручної перевірки.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Перевірити, чи нові реквізити враховані у виконавчих документах і матеріалах виконання.",
    },
    "DOC_0037": {
        "date": "2025-09-11", "incoming": "2025-09-11T00:00:00", "number": "б/н",
        "title": "Внесення дати слухання 21.10.2025 о 15:00", "short": "призначення_слухання_21_10_2025",
        "flow": "Від суду", "type": "Інше",
        "summary": "Технологічним документом зафіксовано призначення розгляду на 21.10.2025 о 15:00 у залі № 20.",
        "classification": "Технологічний", "verification": "match",
        "next_action": "Зіставити з ухвалою DOC_0034, постановленою за результатом розгляду.",
    },
    "DOC_0038": {
        "date": "2025-09-02", "incoming": "2025-09-02T09:53:00", "number": "44070/25-Вх",
        "title": "Заперечення на заяву про відстрочку виконання рішення", "short": "заперечення_проти_відстрочки",
        "flow": "Мій документ", "type": "Заперечення",
        "summary": "Стягувач просив відмовити у відстроченні, перевірити автентичність підпису боржника та долучити листування й хронологію як докази. До заперечень додано вісім файлів; усі вони залишаються додатками цього звернення.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Зіставити аргументи з мотивами ухвали DOC_0034.",
    },
    "DOC_0039": {
        "date": "2025-08-13", "incoming": "2025-08-13T13:48:39", "number": "б/н",
        "title": "Передача справи раніше визначеному складу суду", "short": "передача_судді_Бабко",
        "flow": "Від суду", "type": "Інше",
        "summary": "Зафіксовано передачу провадження про відстрочку раніше визначеному складу суду; головуючою визначено суддю Бабко В.В.",
        "classification": "Технологічний", "verification": "match",
        "next_action": "Зберігати як доказ автоматизованого визначення складу суду.",
    },
    "DOC_0040": {
        "date": "2025-09-11", "incoming": "2025-09-11T11:35:00", "number": "46032/25-Вх",
        "title": "Додаткові пояснення щодо відстрочення виконання рішення", "short": "пояснення_стягувача_щодо_відстрочки",
        "flow": "Мій документ", "type": "Пояснення",
        "summary": "Стягувач повторно заперечив проти відстрочки, просив видати електронний виконавчий лист та зафіксував готовність до мирового врегулювання трьома платежами. Додатком є проєкт договору про порядок виплат.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Зіставити з ухвалою DOC_0034 та подальшими заявами про виконавчий лист.",
    },
    "DOC_0041": {
        "date": "2025-08-14", "incoming": "2025-08-14T00:00:00", "number": "б/н",
        "title": "Внесення дати слухання 02.09.2025 о 09:45", "short": "призначення_слухання_02_09_2025",
        "flow": "Від суду", "type": "Інше",
        "summary": "Технологічним документом зафіксовано призначення розгляду на 02.09.2025 о 09:45 у залі № 20.",
        "classification": "Технологічний", "verification": "match",
        "next_action": "Зіставити з поданими 02.09.2025 запереченнями та заявою про реквізити.",
    },
    "DOC_0042": {
        "date": "2025-08-14", "incoming": "2025-08-14T11:13:00", "number": "40938/25-Вх",
        "title": "Клопотання про надання матеріалів справи для ознайомлення", "short": "доступ_до_матеріалів_про_відстрочку",
        "flow": "Мій документ", "type": "Клопотання",
        "summary": "Стягувач просив додати користувачів до електронної справи, долучити матеріали заяви боржника про відстрочку та надати дистанційний доступ до них. Долучено шість файлів; у тексті є внутрішня розбіжність у зазначенні РНОКПП заявника, яку слід перевірити за оригіналом.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Перевірити, чи доступ був фактично наданий і чи виправлено ідентифікаційні дані.",
    },
    "DOC_0043": {
        "date": "2026-02-26", "incoming": "2026-03-03T09:35:00", "number": "11373/26-Вх",
        "title": "Заява про визнання виконавчого документа таким, що не підлягає виконанню", "short": "добровільна_сплата_484_48_грн",
        "flow": "Мій документ", "type": "Заява",
        "summary": "Заявник просив визнати виконавчий лист на 484,48 грн таким, що не підлягає виконанню, оскільки збір сплачено 17.02.2026 до видачі листа, і до розгляду зупинити або заборонити його виконання. Первинне провадження в документі — 6/754/253/25; суд фактично створив 6/754/166/26.",
        "classification": "Процесуальний", "verification": "cross_proceeding",
        "next_action": "Перевірити ухвалу та фактичний результат у провадженні 6/754/166/26, а також стан виконавчого листа.",
    },
}


def rel(path: Path) -> str:
    return str(path.relative_to(ROOT)).replace("/", "\\")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def sanitize(value: str, limit: int = 86) -> str:
    value = value.replace("№", "")
    value = re.sub(r"[/\\()']", "_", value)
    value = re.sub(r"[<>:\"|?*]", "_", value)
    value = re.sub(r"[\s,;]+", "_", value)
    value = re.sub(r"_+", "_", value).strip("_. ")
    return value[:limit].rstrip("_. ") or "файл"


def compound_suffix(path: Path) -> str:
    return ".p7s" if path.name.lower().endswith(".p7s") else path.suffix.lower()


def mime_for(path: Path) -> str:
    if path.name.lower().endswith(".p7s"):
        return "application/pkcs7-signature"
    return mimetypes.guess_type(path.name)[0] or "application/octet-stream"


def unique_target(folder: Path, stem: str, suffix: str) -> Path:
    candidate = folder / f"{stem}{suffix}"
    counter = 2
    while candidate.exists():
        candidate = folder / f"{stem}_{counter}{suffix}"
        counter += 1
    return candidate


def validate_pdf(path: Path) -> tuple[str, str]:
    try:
        reader = PdfReader(str(path))
        if not reader.pages:
            return "Потребує перевірки", "PDF не містить сторінок."
        return "Відкривається", ""
    except Exception as exc:
        return "Потребує перевірки", f"PDF не пройшов технічну перевірку: {exc}"


def convert_html(source: Path, target: Path, profile_root: Path) -> None:
    token = hashlib.sha256(str(target).encode("utf-8")).hexdigest()[:20]
    profile = profile_root / token
    profile.mkdir(parents=True, exist_ok=True)
    short_output_root = PREPARED / "pdf_out"
    short_output_root.mkdir(exist_ok=True)
    short_target = short_output_root / f"{token}.pdf"
    command = [
        str(CHROME), "--headless=new", "--disable-gpu", "--no-sandbox",
        "--disable-dev-shm-usage", "--no-first-run", "--no-default-browser-check",
        f"--user-data-dir={profile}", "--print-to-pdf-no-header",
        f"--print-to-pdf={short_target}", source.resolve().as_uri(),
    ]
    result = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
    if result.returncode != 0 or not short_target.exists():
        raise RuntimeError(f"Не вдалося перетворити HTML у PDF: {source.name}: {(result.stderr or result.stdout)[-600:]}")
    shutil.move(str(short_target), str(target))
    status, note = validate_pdf(target)
    if status != "Відкривається":
        raise RuntimeError(f"Створений PDF пошкоджений: {target.name}: {note}")


def tech_role(source: Path, doc_flow: str) -> tuple[str, str]:
    lower = source.name.lower()
    full = rel(source).lower()
    if "картка_руху" in lower:
        if "02_мої_документи" in full:
            return "КАРТКА_РУХУ", "Картка_до_реєстрації"
        if doc_flow == "Мій документ":
            return "КАРТКА_РУХУ", "Картка_після_реєстрації"
        return "КАРТКА_РУХУ", "Картка_руху_судового_документа"
    if lower == "реєстраційна картка вхідного документу.html":
        return "КАРТКА_РУХУ", "Картка_реєстрації_вхідного_документа"
    if "протокол_перевірки_кеп" in lower:
        return "ПРОТОКОЛ_КЕП", "Протокол_КЕП"
    if lower.endswith(".p7s"):
        return "ПІДПИС", "Підпис"
    return "ІНШЕ", "Технологічний_файл"


def build_record(doc_id: str | None, source: Path, target: Path, planned: Path, component: str, role: str, note: str, generated: bool = False) -> dict:
    status, pdf_note = ("Відкривається", "")
    if target.suffix.lower() == ".pdf":
        status, pdf_note = validate_pdf(target)
    return {
        "doc_id": doc_id, "component": component, "role": role,
        "original_name": f"ЗГЕНЕРОВАНО З {source.name}" if generated else source.name,
        "normalized_name": target.name, "prepared_relative": rel(target), "planned_relative": rel(planned),
        "extension": compound_suffix(target), "mime": mime_for(target), "size": target.stat().st_size,
        "sha256": sha256(target), "open_status": status, "note": " ".join(filter(None, [note, pdf_note])),
        "generated": generated,
    }


def reset_prepared() -> None:
    if PREPARED.exists():
        resolved = PREPARED.resolve()
        allowed = (ROOT / "tmp" / "finalize").resolve()
        if allowed not in resolved.parents or resolved.name != "BATCH_0004_PREPARED":
            raise RuntimeError(f"Небезпечний шлях очищення: {resolved}")
        shutil.rmtree(PREPARED)
    PREPARED_DOCS.mkdir(parents=True)
    PREPARED_RAW.mkdir(parents=True)
    PREPARED_EVIDENCE.mkdir(parents=True)


def main() -> int:
    if not CHROME.exists():
        raise FileNotFoundError(CHROME)
    mapping = json.loads(MAP_FILE.read_text(encoding="utf-8"))
    if mapping.get("ambiguities"):
        raise RuntimeError("Карта містить неоднозначності; підготовку зупинено")
    reset_prepared()
    profile_root = PREPARED / "chrome_profiles"
    profile_root.mkdir()
    files = []
    documents = []
    source_folder_to_doc = {}

    for mapped in mapping["documents"]:
        doc_id = mapped["doc_id"]
        meta = DOC_META[doc_id]
        base = f"{meta['date']}_{sanitize(meta['title'], 44)}_{sanitize(meta['short'], 34)}"
        folder_name = f"{doc_id}__{meta['date']}__{sanitize(meta['title'], 60)}"
        prepared_folder = PREPARED_DOCS / folder_name
        planned_folder = FINAL_DOC_ROOT / folder_name
        prepared_folder.mkdir()
        main_sources = [ROOT / item["source"] for item in mapped["main"]]
        for source in main_sources:
            parts = source.relative_to(INBOX).parts
            source_folder_to_doc[(parts[0], parts[1])] = doc_id
        main_source = main_sources[0]
        suffix = compound_suffix(main_source)
        main_target = prepared_folder / f"{base}{suffix}"
        shutil.copy2(main_source, main_target)
        main_component = "ІНШЕ" if suffix == ".html" else "ОСНОВНИЙ"
        main_role = "ОРИГІНАЛ_HTML_ОСНОВНОГО" if suffix == ".html" else "ОСНОВНИЙ"
        main_note = "Оригінальний HTML основного документа; робочим основним файлом є створений PDF." if suffix == ".html" else "Основний документ комплекту."
        main_record = build_record(doc_id, main_source, main_target, planned_folder / main_target.name, main_component, main_role, main_note)
        main_record["duplicate_source_names"] = sorted({item["name"] for item in mapped["main"]})
        files.append(main_record)
        main_working = main_record["planned_relative"]
        if suffix == ".html":
            pdf_target = prepared_folder / f"{base}.pdf"
            convert_html(main_target, pdf_target, profile_root)
            pdf_record = build_record(doc_id, main_target, pdf_target, planned_folder / pdf_target.name, "ОСНОВНИЙ", "ОСНОВНИЙ", "Робоча PDF-копія основного HTML.", True)
            files.append(pdf_record)
            main_working = pdf_record["planned_relative"]

        for number, item in enumerate(mapped["attachments"], start=1):
            source = ROOT / item["source"]
            suffix = compound_suffix(source)
            leaf = sanitize(source.stem, 36)
            target = unique_target(prepared_folder, f"{base}__Додаток_{number:02d}__{leaf}", suffix)
            shutil.copy2(source, target)
            attachment_component = "ІНШЕ" if suffix == ".html" else "ДОДАТОК"
            attachment_role = f"ОРИГІНАЛ_HTML_ДОДАТКА_{number:02d}" if suffix == ".html" else f"ДОДАТОК_{number:02d}"
            attachment_note = "Оригінальний HTML додатка; робочим додатком є створений PDF." if suffix == ".html" else "Додаток до основного документа; окремої процесуальної події не створює."
            record = build_record(doc_id, source, target, planned_folder / target.name, attachment_component, attachment_role, attachment_note)
            files.append(record)
            if suffix == ".html":
                pdf_target = unique_target(prepared_folder, target.stem, ".pdf")
                convert_html(target, pdf_target, profile_root)
                files.append(build_record(doc_id, target, pdf_target, planned_folder / pdf_target.name, "ДОДАТОК", f"ДОДАТОК_{number:02d}", "Робоча PDF-копія HTML-додатка; окремої події не створює.", True))

        role_counts = {}
        for item in mapped["technology_files"]:
            source = ROOT / item["source"]
            component, role = tech_role(source, meta["flow"])
            role_counts[role] = role_counts.get(role, 0) + 1
            suffix = compound_suffix(source)
            leaf = sanitize(source.name.removesuffix(".p7s"), 34)
            stem = f"{base}__{role}"
            if component == "ПІДПИС" or role_counts[role] > 1:
                stem += f"_{role_counts[role]:02d}__{leaf}"
            target = unique_target(prepared_folder, stem, suffix)
            shutil.copy2(source, target)
            note = "Технологічний файл комплекту."
            if role == "Картка_до_реєстрації":
                note = "Окрема картка руху до реєстрації судом."
            elif role in {"Картка_після_реєстрації", "Картка_руху_судового_документа"}:
                note = "Окрема картка руху після реєстрації або створення судом."
            files.append(build_record(doc_id, source, target, planned_folder / target.name, component, role, note))
            if suffix == ".html":
                pdf_target = unique_target(prepared_folder, target.stem, ".pdf")
                convert_html(target, pdf_target, profile_root)
                files.append(build_record(doc_id, target, pdf_target, planned_folder / pdf_target.name, component, role, f"Робоча PDF-копія HTML. {note}", True))

        documents.append({
            "doc_id": doc_id, **meta, "expected_attachments": mapped["attachments_expected"],
            "actual_attachments": len(mapped["attachments"]), "prepared_folder": rel(prepared_folder),
            "planned_folder": rel(planned_folder), "main_working_relative": main_working,
        })

    raw_items = []
    archive_files = []
    for stream in ("01_ВІД_СУДУ", "02_МОЇ_ДОКУМЕНТИ"):
        stream_root = INBOX / stream
        for item in sorted(stream_root.iterdir()):
            if item.is_file():
                doc_id = None
                normalized_archive_name = item.name
                if item.suffix.lower() in {".zip", ".rar"}:
                    folder_name = item.name[: -len(item.suffix)]
                    doc_id = source_folder_to_doc.get((stream, folder_name))
                    if doc_id:
                        normalized_archive_name = f"{DOC_META[doc_id]['date']}_{sanitize(DOC_META[doc_id]['title'], 58)}__Джерельний_архів{item.suffix.lower()}"
                target = FINAL_RAW_ROOT / stream / normalized_archive_name
                raw = {"source_relative": rel(item), "planned_relative": rel(target), "kind": "file", "sha256": sha256(item), "size": item.stat().st_size}
                raw_items.append(raw)
                if item.suffix.lower() in {".zip", ".rar"}:
                    archive_files.append({
                        "doc_id": doc_id, "component": "ІНШЕ", "role": "ДЖЕРЕЛЬНИЙ_АРХІВ",
                        "original_name": item.name, "normalized_name": normalized_archive_name,
                        "planned_relative": rel(target), "extension": item.suffix.lower(), "mime": mime_for(item),
                        "size": item.stat().st_size, "sha256": sha256(item), "open_status": "Відкривається",
                        "note": "Повний джерельний архів пакета.",
                    })
            else:
                target = FINAL_RAW_ROOT / stream / item.name
                members = []
                tree = hashlib.sha256()
                for child in sorted(path for path in item.rglob("*") if path.is_file()):
                    digest = sha256(child)
                    member_rel = str(child.relative_to(item)).replace("/", "\\")
                    members.append({"relative": member_rel, "sha256": digest, "size": child.stat().st_size})
                    tree.update(member_rel.encode("utf-8")); tree.update(digest.encode("ascii"))
                raw_items.append({"source_relative": rel(item), "planned_relative": rel(target), "kind": "directory", "tree_sha256": tree.hexdigest().upper(), "members": members})

    evidence = []
    for source in sorted(INBOX.glob("*.png")):
        name = sanitize(source.stem, 100) + source.suffix.lower()
        target = PREPARED_EVIDENCE / name
        shutil.copy2(source, target)
        planned = ROOT / "01_ОПРАЦЬОВАНО" / "6_754_253_25" / "00_ДОКАЗИ" / name
        evidence.append(build_record(None, source, target, planned, "ІНШЕ", "СКРІНШОТ_ЗВІРКИ", "Скріншот кабінету для звірки; не є окремим логічним документом."))

    manifest = {
        "schema_version": 1, "batch_id": "BATCH_0004", "proceeding": "6/754/253/25",
        "prepared_at": datetime.now().isoformat(timespec="seconds"), "documents": documents,
        "files": files, "archive_files": archive_files, "raw_items": raw_items, "evidence": evidence,
    }
    MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    shutil.rmtree(profile_root)
    short_output_root = PREPARED / "pdf_out"
    if short_output_root.exists():
        shutil.rmtree(short_output_root)
    print(json.dumps({
        "manifest": rel(MANIFEST), "documents": len(documents), "files": len(files),
        "attachments": sum(item["actual_attachments"] for item in documents),
        "generated_pdfs": sum(1 for item in files if item.get("generated")),
        "needs_review": [item["normalized_name"] for item in files if item["open_status"] != "Відкривається"],
        "archives": len(archive_files), "raw_items": len(raw_items), "evidence": len(evidence),
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
