from __future__ import annotations

import importlib.util
import json
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0007_PREPARED"
MANIFEST = PREPARED / "BATCH_0007_manifest_draft.json"
OUTPUT = PREPARED / "register_candidate.xlsx"
CABINET_PROCEEDING = "6/754/166/26"
COURT = "Деснянський районний суд міста Києва"
TODAY = datetime(2026, 7, 22)


EVENTS = [
    ("2026-02-12T00:00:00","2/754/207/25","Від суду","Боржник","Подання документа","DOC_0070","Боржник склав заяву про розстрочку виконання рішення на суму 118 478,85 грн","Потребує перевірки",None,"Окремий документ; не входить до восьми додатків DOC_0043."),
    ("2026-03-03T09:35:00",CABINET_PROCEEDING,"Внутрішня дія",COURT,"Зміна складу пакета після реєстрації","DOC_0043","Після реєстрації DOC_0043 судовий пакет зберіг 8 первинних додатків і додатково містив окрему заяву боржника DOC_0070","Потребує перевірки",None,"Первинна картка користувача не містить DOC_0070; післяреєстраційна картка АСДС не показує перелік додатків."),
    ("2026-03-03T12:13:02",CABINET_PROCEEDING,"Внутрішня дія",COURT,"Передача раніше визначеному складу","DOC_0071","Провадження передано судді Бабко В.В.","Виконано",None,"Автоматизований протокол."),
    ("2026-03-03T12:14:00",CABINET_PROCEEDING,"Від суду",COURT,"Ухвала / рішення","DOC_0072","Заяву DOC_0043 залишено без розгляду та повернуто заявнику","Виконано",datetime(2026,3,18),"В ухвалі зазначено 15-денний строк апеляційного оскарження."),
    ("2026-03-03T12:15:00",CABINET_PROCEEDING,"Внутрішня дія",COURT,"Внесення дати слухання","DOC_0073","Призначено судовий розгляд на 19.03.2026 о 10:20, зал №20","Виконано",datetime(2026,3,19,10,20),"Того самого дня постановлено ухвалу про повернення заяви; обидві події збережено окремо."),
    ("2026-03-03T12:16:00",CABINET_PROCEEDING,"Від суду",COURT,"Судова повістка","DOC_0074","Ткачука М.В. викликано як заявника на 19.03.2026 о 10:20","Виконано",datetime(2026,3,19,10,20),"Повістка заявнику."),
    ("2026-03-03T12:17:00",CABINET_PROCEEDING,"Від суду",COURT,"Судова повістка","DOC_0075","Державну судову адміністрацію України викликано як відповідача на 19.03.2026 о 10:20","Виконано",datetime(2026,3,19,10,20),"Повістка іншій стороні."),
    ("2026-03-04T02:35:00",CABINET_PROCEEDING,"Від суду","АСДС / ЄСІТС","Надходження документа","DOC_0071","Протокол передачі доставлено до Електронного суду","Виконано",None,"Картка руху судового документа."),
    ("2026-03-04T08:30:00",CABINET_PROCEEDING,"Від суду","АСДС / ЄСІТС","Надходження документа","DOC_0072","Ухвалу доставлено до Електронного суду","Виконано",None,"Картка руху судового документа."),
    ("2026-03-04T11:00:00",CABINET_PROCEEDING,"Від суду","АСДС / ЄСІТС","Надходження документа","DOC_0073","Інформацію про дату слухання доставлено до Електронного суду","Виконано",None,"Картка руху судового документа."),
    ("2026-03-04T11:01:00",CABINET_PROCEEDING,"Від суду","АСДС / ЄСІТС","Надходження документа","DOC_0074","Повістку заявнику доставлено до Електронного суду","Виконано",None,"Картка руху судового документа."),
    ("2026-03-04T11:02:00",CABINET_PROCEEDING,"Від суду","АСДС / ЄСІТС","Надходження документа","DOC_0075","Повістку ДСА України доставлено до Електронного суду","Виконано",None,"Картка руху судового документа."),
    ("2026-05-27T13:44:00","6/754/150/26","Мій документ","Стягувач","Надсилання стороні","DOC_0076","Заяву про дистанційне ознайомлення надіслано представнику Ткачук І.С.","Опрацьовано",None,"Квитанція є четвертим додатком."),
    ("2026-05-27T13:45:00","6/754/150/26","Мій документ","Стягувач","Підписання КЕП","DOC_0076","Підписано заяву про дистанційне ознайомлення з матеріалами","Опрацьовано",None,"Первинне провадження в тексті — 6/754/150/26."),
    ("2026-05-27T16:57:00","6/754/150/26","Мій документ","Стягувач","Подання документа","DOC_0076","Заяву з чотирма додатками надіслано до суду","Опрацьовано",None,"Основний документ і додатки розділені."),
    ("2026-05-27T17:02:00","6/754/150/26","Мій документ","ЄСІТС","Надходження документа","DOC_0076","Заяву доставлено до Деснянського районного суду","Опрацьовано",None,"Дореєстраційний етап."),
    ("2026-05-27T17:55:00",CABINET_PROCEEDING,"Мій документ",COURT,"Реєстрація","DOC_0076","Суд зареєстрував заяву у кабінеті провадження 6/754/166/26","Потребує перевірки",None,"Cross-proceeding: первинне 6/754/150/26, фактичне 6/754/166/26."),
    ("2026-05-28T08:21:00",CABINET_PROCEEDING,"Внутрішня дія",COURT,"Зміна стану","DOC_0076","Картка заяви набула стану «Вторинний. Зареєстровано в АСДС»","Потребує перевірки",None,"Післяреєстраційний етап."),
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
    if manifest.get("batch_id") != "BATCH_0007" or len(manifest.get("documents", [])) != 7:
        raise RuntimeError("Неповний маніфест BATCH_0007")
    wb = load_workbook(LIVE, data_only=False)

    batches = wb["Партії"]
    row = h.last_populated_row(batches) + 1
    h.copy_row_style(batches, 2, row, 10)
    values = ["BATCH_0007", CABINET_PROCEEDING, "Від суду + Мої документи", 7, TODAY, 7, 7, "Опрацьовано", TODAY,
              "7 нових логічних документів; 4 додатки; післяреєстраційна картка DOC_0043 додана окремо. Виявлено появу заяви боржника DOC_0070 у судовому пакеті після реєстрації."]
    for col, value in enumerate(values, 1): batches.cell(row, col).value = value
    batches.tables["BatchesTable"].ref = f"A1:J{row}"

    docs = wb["Документи"]
    start_doc = h.last_populated_row(docs) + 1
    if start_doc != 71:
        raise RuntimeError(f"Очікував рядок 71, отримано {start_doc}")
    for offset, item in enumerate(manifest["documents"]):
        row = start_doc + offset
        h.copy_row_style(docs, 2, row, 26)
        primary = item.get("primary_proceeding") or CABINET_PROCEEDING
        cabinet = item.get("cabinet_proceeding") or CABINET_PROCEEDING
        notes = [f"Основний документ відокремлено від {item['actual_attachments']} додатків.", f"Статус звірки: {item['verification']}."]
        if primary != cabinet:
            notes.append(f"Primary proceeding: {primary}; cabinet proceeding: {cabinet}.")
        if item["doc_id"] == "DOC_0070":
            notes.append("Файл відсутній у первинній картці DOC_0043 та з’явився лише у післяреєстраційному судовому пакеті.")
        vals = [item["doc_id"], None, item["number"], datetime.fromisoformat(item["date"]), datetime.fromisoformat(item["incoming"]),
                primary, COURT, item["flow"], item["title"], item["type"], item["summary"], "BATCH_0007", "Є",
                item["expected_attachments"], item["actual_attachments"], "Є", "Є", "Є", None, item["next_action"], item["planned_folder"],
                None, None, " ".join(notes), item["classification"], item["verification"]]
        for col, value in enumerate(vals, 1): docs.cell(row, col).value = value
        docs.cell(row, 19).value = h.document_formula(docs, row)
    doc_last = start_doc + 6
    docs.tables["DocumentsTable"].ref = f"A1:Z{doc_last}"

    doc43_row = next(row for row in range(2, doc_last + 1) if docs.cell(row, 1).value == "DOC_0043")
    old_note = str(docs.cell(doc43_row, 24).value or "")
    docs.cell(doc43_row, 24).value = old_note + " Порівняння карток: первинна картка користувача містить 8 додатків; післяреєстраційна картка АСДС не показує їх перелік; у судовому пакеті додатково з’явився окремий DOC_0070."
    docs.cell(doc43_row, 20).value = "Зіставити з ухвалою DOC_0072 та окремо контролювати появу DOC_0070 у післяреєстраційному пакеті."

    timeline = wb["Хронологія"]
    start_event = h.last_populated_row(timeline) + 1
    next_event = h.max_numeric_id(timeline, "EVT_") + 1
    folders = {item["doc_id"]: item["planned_folder"] for item in manifest["documents"]}
    folders["DOC_0043"] = docs.cell(doc43_row, 21).value
    actions = {item["doc_id"]: item["next_action"] for item in manifest["documents"]}
    actions["DOC_0043"] = docs.cell(doc43_row, 20).value
    for offset, event in enumerate(EVENTS):
        row = start_event + offset
        h.copy_row_style(timeline, 2, row, 14)
        when, proceeding, direction, actor, event_type, doc_id, description, status, deadline, note = event
        vals = [f"EVT_{next_event+offset:04d}", datetime.fromisoformat(when), proceeding, direction, actor, event_type, doc_id, description,
                status, actions[doc_id], deadline, "BATCH_0007", folders[doc_id], note]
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
        vals = [f"FILE_{next_file+offset:04d}", item.get("doc_id"), item["component"], component_counts[key], item["original_name"], item["normalized_name"],
                item["planned_relative"], str(ROOT/item["planned_relative"]), item["extension"], item["mime"], item["size"], digest,
                "Так" if duplicate else "Ні", item.get("open_status", "Відкривається"), TODAY, TODAY, None, None, "BATCH_0007", CABINET_PROCEEDING,
                " ".join(filter(None, notes))]
        for col, value in enumerate(vals, 1): files_ws.cell(row, col).value = value
        existing_hash.setdefault(digest, vals[0])
    file_last = start_file + len(items) - 1
    files_ws.tables["FilesTable"].ref = f"A1:U{file_last}"

    proceedings = wb["Провадження"]
    target_row = None
    for r in range(2, proceedings.max_row + 1):
        if proceedings.cell(r, 2).value == CABINET_PROCEEDING:
            target_row = r; break
    if target_row is None:
        target_row = h.last_populated_row(proceedings) + 1
        h.copy_row_style(proceedings, 2, target_row, 13)
        proceedings.cell(target_row, 1).value = f"PR_{target_row-1:03d}"
        proceedings.cell(target_row, 2).value = CABINET_PROCEEDING
        proceedings.cell(target_row, 3).value = "754/3701/24"
    proceedings.cell(target_row, 4).value = COURT
    proceedings.cell(target_row, 5).value = "Опрацьовано"
    proceedings.cell(target_row, 6).value = "Від суду + Мої документи"
    proceedings.cell(target_row, 13).value = "BATCH_0007: 7 нових документів; підтверджено зміну складу пакета DOC_0043 після реєстрації та два cross-proceeding зв’язки."
    proceedings.tables["ProceedingsTable"].ref = f"A1:M{h.last_populated_row(proceedings)}"

    if wb.calculation is None: wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"; wb.calculation.fullCalcOnLoad = True; wb.calculation.forceFullCalc = True
    wb.save(OUTPUT); wb.close()

    check = load_workbook(OUTPUT, data_only=False)
    ids = [check["Документи"].cell(r, 1).value for r in range(2, doc_last + 1)]
    dates = [check["Хронологія"].cell(r, 2).value for r in range(2, check["Хронологія"].max_row + 1) if check["Хронологія"].cell(r, 1).value]
    if set(ids) != {f"DOC_{n:04d}" for n in range(1, 77)} or dates != sorted(dates):
        raise RuntimeError("Контроль DOC_ID або хронології не пройдено")
    check.close()
    print(json.dumps({"documents_added":7,"events_added":len(EVENTS),"files_added":len(items),"document_last_row":doc_last,"event_last_row":event_last,"file_last_row":file_last}, ensure_ascii=False))


if __name__ == "__main__":
    main()
