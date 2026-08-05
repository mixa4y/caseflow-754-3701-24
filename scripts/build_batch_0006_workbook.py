from __future__ import annotations

import importlib.util
import json
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0006_PREPARED"
MANIFEST = PREPARED / "BATCH_0006_manifest_draft.json"
OUTPUT = PREPARED / "register_candidate.xlsx"
PROCEEDING = "22-ц/824/4576/2026"
COURT = "Київський апеляційний суд"
TODAY = datetime(2026, 7, 22)


EVENTS = [
    ("2025-11-17T00:54:00","Мій документ","Стягувач","Підписання КЕП","DOC_0052","Підписано апеляційну скаргу","Опрацьовано",None,"Картка до реєстрації."),
    ("2025-11-17T00:55:00","Мій документ","Стягувач","Подання документа","DOC_0052","Апеляційну скаргу з 12 додатками надіслано до суду","Опрацьовано",None,"Основний документ і додатки розділені."),
    ("2025-11-17T12:54:00","Мій документ","ЄСІТС","Надходження документа","DOC_0052","Апеляційну скаргу доставлено до Київського апеляційного суду","Опрацьовано",None,"Дореєстраційний етап."),
    ("2025-11-17T14:45:00","Мій документ",COURT,"Реєстрація","DOC_0052","Апеляційну скаргу зареєстровано судом","Виконано",None,"Післяреєстраційний етап."),
    ("2025-11-17T14:46:00","Внутрішня дія",COURT,"Реєстрація справи","DOC_0053","Створено апеляційне провадження 22-ц/824/4576/2026","Виконано",None,"Технологічна картка."),
    ("2025-11-17T14:47:00","Внутрішня дія",COURT,"Фіксація подання апеляції","DOC_0054","В АСДС зафіксовано подання апеляції позивачем","Виконано",None,"Пов’язано з DOC_0052."),
    ("2025-11-17T14:48:00","Внутрішня дія",COURT,"Автоматизований розподіл","DOC_0055","Автоматизованим розподілом визначено склад суду","Виконано",None,"Технологічний протокол."),
    ("2025-11-18T00:00:00","Внутрішня дія",COURT,"Витребування справи","DOC_0056","Витребувано матеріали справи із суду першої інстанції","Виконано",None,"Технологічна картка руху."),
    ("2025-12-02T00:00:00","Від суду",COURT,"Надходження матеріалів","DOC_0057","Матеріали справи надійшли із суду першої інстанції за вх. №153249","Виконано",None,"Виконання витребування."),
    ("2025-12-04T00:00:00","Від суду",COURT,"Ухвала / рішення","DOC_0058","Апеляційну скаргу залишено без руху; надано п’ять днів для подання доказів надсилання копій","Виконано",datetime(2025,12,9),"Строк обчислюється від отримання копії; фактично недоліки усунуто."),
    ("2025-12-04T17:45:00","Від суду",COURT,"Надсилання документа","DOC_0059","Надіслано повідомлення з ухвалою про залишення скарги без руху","Виконано",None,"Ухвала є додатком до повідомлення."),
    ("2025-12-04T18:00:00","Від суду","ЄСІТС","Доставка документа","DOC_0059","Повідомлення про ухвалу доставлено до електронного кабінету","Виконано",None,"Час підтверджено карткою руху."),
    ("2025-12-08T19:51:00","Мій документ","Стягувач","Подання документа","DOC_0060","Подано заяву про усунення недоліків із чотирма поштовими доказами","Опрацьовано",None,"Недоліки усунуто у наданий строк."),
    ("2025-12-09T08:34:00","Мій документ","ЄСІТС","Надходження документа","DOC_0060","Заяву про усунення недоліків доставлено до суду","Опрацьовано",None,"Дореєстраційний етап."),
    ("2025-12-09T09:40:00","Мій документ",COURT,"Реєстрація","DOC_0060","Заяву про усунення недоліків зареєстровано судом","Виконано",None,"Післяреєстраційний етап."),
    ("2025-12-15T00:00:00","Від суду",COURT,"Ухвала / рішення","DOC_0061","Поновлено строк оскарження, відстрочено 484,48 грн судового збору та відкрито апеляційне провадження","Виконано",None,"Ухвала оскарженню не підлягає."),
    ("2025-12-15T00:01:00","Від суду",COURT,"Призначення розгляду","DOC_0062","Апеляційну скаргу призначено на 29.01.2026 о 13:45, зал №1102","Виконано",datetime(2026,1,29,13,45),"Засідання згодом відбулося."),
    ("2025-12-16T15:25:00","Від суду",COURT,"Надсилання документа","DOC_0063","Ухвалу про відкриття провадження надіслано учасникам","Виконано",None,"Один додаток — підписаний текст ухвали."),
    ("2025-12-16T15:50:00","Від суду","ЄСІТС","Доставка документа","DOC_0063","Повідомлення про ухвалу доставлено до кабінету стягувача","Виконано",None,"Дві копії пакета для різних адресатів об’єднані."),
    ("2025-12-17T09:13:00","Від суду","АСДС / ЄСІТС","Надходження документа","DOC_0061","Інформацію про ухвалу відкриття доставлено до Електронного суду","Виконано",None,"Картка руху судового документа."),
    ("2025-12-17T09:14:00","Від суду","АСДС / ЄСІТС","Надходження документа","DOC_0062","Інформацію про ухвалу призначення доставлено до Електронного суду","Виконано",None,"Картка руху судового документа."),
    ("2025-12-17T09:15:00","Від суду",COURT,"Внесення дати слухання","DOC_0065","Зафіксовано засідання 29.01.2026 о 13:45 у залі №1102","Виконано",datetime(2026,1,29,13,45),"Дата документа в картці відповідає даті засідання, доставка — 17.12.2025."),
    ("2026-01-28T23:38:00","Мій документ","Стягувач","Надсилання стороні","DOC_0064","Заяву про припинення повноважень надіслано представнику","Опрацьовано",None,"Є квитанція доставки."),
    ("2026-01-28T23:40:00","Мій документ","Стягувач","Подання документа","DOC_0064","Подано заяву про припинення повноважень представника","Опрацьовано",None,"Картка до реєстрації."),
    ("2026-01-29T08:36:00","Мій документ","ЄСІТС","Надходження документа","DOC_0064","Заяву доставлено до Київського апеляційного суду","Опрацьовано",None,"Дореєстраційний етап."),
    ("2026-01-29T10:11:00","Мій документ",COURT,"Реєстрація","DOC_0064","Заяву про припинення повноважень представника зареєстровано","Виконано",None,"Післяреєстраційний етап."),
    ("2026-01-29T13:45:00","Від суду",COURT,"Судове засідання","DOC_0066","Апеляційний розгляд завершено за відсутності учасників справи","Виконано",None,"Технологічна картка руху."),
    ("2026-01-29T13:46:00","Від суду",COURT,"Постанова","DOC_0067","Апеляційну скаргу залишено без задоволення, ухвалу від 21.10.2025 — без змін; стягнуто 484,48 грн судового збору","Виконано",None,"Постанова набрала законної сили в день ухвалення."),
    ("2026-02-03T00:00:00","Від суду",COURT,"Складення повного тексту","DOC_0067","Складено повний текст постанови від 29.01.2026","Виконано",None,"Дата повного тексту не підміняє дату постанови."),
    ("2026-02-04T11:10:00","Від суду",COURT,"Надсилання документа","DOC_0068","Постанову від 29.01.2026 надіслано учасникам справи","Виконано",None,"Постанова є додатком до супровідного документа."),
    ("2026-02-04T11:50:00","Від суду","ЄСІТС","Доставка документа","DOC_0068","Повідомлення з постановою доставлено до електронного кабінету","Виконано",None,"Дві копії пакета об’єднані."),
    ("2026-02-05T00:00:00","Внутрішня дія",COURT,"Передача справи","DOC_0069","Справу передано до канцелярії після завершення апеляційного розгляду","Виконано",None,"Файл із назвою про закінчення містить ту саму картку передачі."),
]


def helpers():
    spec = importlib.util.spec_from_file_location("batch4_builder", ROOT / "scripts" / "build_batch_0004_workbook.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def main() -> None:
    h = helpers()
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    if manifest.get("batch_id") != "BATCH_0006" or len(manifest.get("documents", [])) != 18:
        raise RuntimeError("Неповний маніфест BATCH_0006")
    wb = load_workbook(LIVE, data_only=False)

    batches = wb["Партії"]
    row = h.last_populated_row(batches) + 1
    h.copy_row_style(batches, 2, row, 10)
    values = ["BATCH_0006", PROCEEDING, "Від суду + Мої документи", 13, TODAY, 18, 18, "Опрацьовано", TODAY,
              "18 логічних документів; 20 додатків; процесуальні й технологічні документи розділено. Дублікати пакетів надсилання об’єднано, HTML/DOCX мають робочі PDF-копії."]
    for col, value in enumerate(values, 1): batches.cell(row, col).value = value
    batches.tables["BatchesTable"].ref = f"A1:J{row}"

    docs = wb["Документи"]
    start_doc = h.last_populated_row(docs) + 1
    if start_doc != 53:
        raise RuntimeError(f"Очікував рядок 53, отримано {start_doc}")
    for offset, item in enumerate(manifest["documents"]):
        row = start_doc + offset
        h.copy_row_style(docs, 2, row, 26)
        notes = [
            f"Основний документ відокремлено від {item['actual_attachments']} додатків.",
            "Картки руху, протоколи КЕП і підписи обліковані як технологічні файли комплекту.",
            f"Статус звірки: {item['verification']}.",
        ]
        if item["doc_id"] in {"DOC_0063", "DOC_0068"}:
            notes.append("Ідентичні пакети доставки різним адресатам об’єднані в один логічний документ.")
        if item["doc_id"] == "DOC_0067":
            notes.append("Дата постанови — 29.01.2026; повний текст складено 03.02.2026.")
        vals = [
            item["doc_id"], None, item["number"], datetime.fromisoformat(item["date"]), datetime.fromisoformat(item["incoming"]),
            PROCEEDING, COURT, item["flow"], item["title"], item["type"], item["summary"], "BATCH_0006", "Є",
            item["expected_attachments"], item["actual_attachments"], "Є", "Є", "Є", None, item["next_action"],
            item["planned_folder"], None, None, " ".join(notes), item["classification"], item["verification"],
        ]
        for col, value in enumerate(vals, 1): docs.cell(row, col).value = value
        docs.cell(row, 19).value = h.document_formula(docs, row)
    doc_last = start_doc + 17
    docs.tables["DocumentsTable"].ref = f"A1:Z{doc_last}"

    timeline = wb["Хронологія"]
    start_event = h.last_populated_row(timeline) + 1
    next_event = h.max_numeric_id(timeline, "EVT_") + 1
    folders = {item["doc_id"]: item["planned_folder"] for item in manifest["documents"]}
    actions = {item["doc_id"]: item["next_action"] for item in manifest["documents"]}
    for offset, event in enumerate(EVENTS):
        row = start_event + offset
        h.copy_row_style(timeline, 2, row, 14)
        when, direction, actor, event_type, doc_id, description, status, deadline, note = event
        vals = [f"EVT_{next_event + offset:04d}", datetime.fromisoformat(when), PROCEEDING, direction, actor, event_type,
                doc_id, description, status, actions[doc_id], deadline, "BATCH_0006", folders[doc_id], note]
        for col, value in enumerate(vals, 1): timeline.cell(row, col).value = value
    event_last = start_event + len(EVENTS) - 1
    timeline.tables["TimelineTable"].ref = f"A1:N{event_last}"
    h.sort_timeline(timeline)

    files_ws = wb["Файли"]
    start_file = h.last_populated_row(files_ws) + 1
    next_file = h.max_numeric_id(files_ws, "FILE_") + 1
    raw_source = {(item["planned_relative"], item["sha256"]): item["source_relative"] for item in manifest["raw_items"] if item["kind"] == "file"}
    items = [{**item, "physical_relative": item["prepared_relative"]} for item in manifest["files"]]
    items += [{**item, "physical_relative": raw_source[(item["planned_relative"], item["sha256"])]} for item in manifest["archive_files"]]
    items += [{**item, "physical_relative": item["prepared_relative"]} for item in manifest["evidence"]]
    existing_hash = {}
    for r in range(2, start_file):
        if files_ws.cell(r, 1).value and files_ws.cell(r, 12).value:
            existing_hash.setdefault(str(files_ws.cell(r, 12).value).upper(), str(files_ws.cell(r, 1).value))
    component_counts = {}
    for offset, item in enumerate(items):
        row = start_file + offset
        h.copy_row_style(files_ws, 2, row, 21)
        physical = ROOT / item["physical_relative"]
        if not physical.is_file() or physical.stat().st_size != item["size"]:
            raise RuntimeError(f"Відсутній підготовлений файл: {item['normalized_name']}")
        digest = str(item["sha256"]).upper()
        duplicate = existing_hash.get(digest)
        key = (item.get("doc_id") or "CASE", item["component"])
        component_counts[key] = component_counts.get(key, 0) + 1
        notes = [item.get("note", ""), f"Роль: {item.get('role', '')}."]
        if duplicate: notes.append(f"Повний дублікат {duplicate}.")
        planned = ROOT / item["planned_relative"]
        vals = [f"FILE_{next_file + offset:04d}", item.get("doc_id"), item["component"], component_counts[key], item["original_name"],
                item["normalized_name"], item["planned_relative"], str(planned), item["extension"], item["mime"], item["size"], digest,
                "Так" if duplicate else "Ні", item.get("open_status", "Відкривається"), TODAY, TODAY, None, None, "BATCH_0006", PROCEEDING,
                " ".join(filter(None, notes))]
        for col, value in enumerate(vals, 1): files_ws.cell(row, col).value = value
        existing_hash.setdefault(digest, vals[0])
    file_last = start_file + len(items) - 1
    files_ws.tables["FilesTable"].ref = f"A1:U{file_last}"

    proceedings = wb["Провадження"]
    target_row = None
    for r in range(2, proceedings.max_row + 1):
        if proceedings.cell(r, 2).value == PROCEEDING:
            target_row = r
            break
    if target_row is None:
        target_row = h.last_populated_row(proceedings) + 1
        h.copy_row_style(proceedings, 2, target_row, 13)
        proceedings.cell(target_row, 1).value = f"PR_{target_row-1:03d}"
        proceedings.cell(target_row, 2).value = PROCEEDING
        proceedings.cell(target_row, 3).value = "754/3701/24"
    proceedings.cell(target_row, 4).value = COURT
    proceedings.cell(target_row, 5).value = "Опрацьовано"
    proceedings.cell(target_row, 6).value = "Від суду + Мої документи"
    proceedings.cell(target_row, 13).value = "BATCH_0006: 18 логічних документів; апеляційну скаргу залишено без задоволення, стягнуто 484,48 грн судового збору."
    proceedings.tables["ProceedingsTable"].ref = f"A1:M{h.last_populated_row(proceedings)}"

    if wb.calculation is None: wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(OUTPUT)
    wb.close()

    check = load_workbook(OUTPUT, data_only=False, read_only=False)
    ids = [check["Документи"].cell(r, 1).value for r in range(2, doc_last + 1)]
    dates = [check["Хронологія"].cell(r, 2).value for r in range(2, check["Хронологія"].max_row + 1) if check["Хронологія"].cell(r, 1).value]
    if set(ids) != {f"DOC_{n:04d}" for n in range(1, 70)} or dates != sorted(dates):
        raise RuntimeError("Контроль DOC_ID або хронології не пройдено")
    check.close()
    print(json.dumps({"documents_added":18,"events_added":len(EVENTS),"files_added":len(items),"document_last_row":doc_last,"event_last_row":event_last,"file_last_row":file_last}, ensure_ascii=False))


if __name__ == "__main__":
    main()
