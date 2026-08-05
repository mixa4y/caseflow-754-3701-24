from __future__ import annotations

import importlib.util
import json
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0010_PREPARED"
MANIFEST = PREPARED / "BATCH_0010_manifest_draft.json"
OUTPUT = PREPARED / "register_candidate.xlsx"
PROCEEDING = "22-ц/824/9925/2026"
COURT = "Київський апеляційний суд"
TODAY = datetime(2026, 7, 22)


def ev(when, direction, actor, kind, doc_id, description, status="Опрацьовано", deadline=None, note=""):
    return (when, PROCEEDING, direction, actor, kind, doc_id, description, status, deadline, note)


EVENTS = [
    ev("2026-03-30T17:17:00", "Мій документ", "Стягувач", "Підписання КЕП", "DOC_0100", "Підписано апеляційну скаргу на ухвалу від 19.03.2026"),
    ev("2026-03-30T17:19:00", "Мій документ", "Стягувач", "Подання апеляційної скарги", "DOC_0100", "Апеляційну скаргу на розстрочення надіслано до Київського апеляційного суду"),
    ev("2026-03-30T17:32:00", "Мій документ", COURT, "Реєстрація", "DOC_0100", "Скаргу зареєстровано; створено провадження 22-ц/824/9925/2026", "Потребує контролю", note="Первинне провадження документа — 6/754/150/26."),
    ev("2026-03-30T00:00:00", "Внутрішня дія", COURT, "Автоматизований розподіл", "DOC_0101", "Справу розподілено колегії Кафідової О.В., Оніщука М.І. і Шебуєвої В.А."),
    ev("2026-03-31T08:29:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0101", "Протокол первинного автоматизованого розподілу передано до кабінету"),
    ev("2026-03-31T08:40:00", "Від суду", "Електронний суд", "Доставка документа", "DOC_0101", "Протокол розподілу доставлено стягувачу"),
    ev("2026-06-23T00:00:00", "Внутрішня дія", COURT, "Надходження матеріалів", "DOC_0100", "До апеляційного суду надійшли матеріали судового провадження за вхідним 78839"),
    ev("2026-06-24T13:17:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0104", "Подано заяву про стан апеляції та додаткові докази", note="Картка містить 19 позицій додатків, але два найменування повторено; фізично наявно 17 різних файлів."),
    ev("2026-06-24T14:40:00", "Мій документ", COURT, "Реєстрація", "DOC_0104", "Заяву про стан апеляції та докази зареєстровано"),
    ev("2026-06-24T17:23:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0105", "Подано окремий доказ направлення попередніх пояснень іншому учаснику"),
    ev("2026-06-25T09:20:00", "Мій документ", COURT, "Реєстрація", "DOC_0105", "Клопотання про долучення доказу направлення зареєстровано"),
    ev("2026-06-25T00:00:00", "Від суду", COURT, "Ухвала", "DOC_0102", "Відмовлено у відстроченні збору; скаргу залишено без руху, надано п’ять днів для сплати 532,48 грн", "Виконано", note="Недоліки усунуто DOC_0106."),
    ev("2026-06-26T03:41:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0102", "Ухвалу без руху передано до електронного кабінету"),
    ev("2026-06-26T10:50:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0106", "Подано заяву про усунення недоліків із квитанцією судового збору"),
    ev("2026-06-26T11:10:00", "Мій документ", COURT, "Реєстрація", "DOC_0106", "Заяву про усунення недоліків зареєстровано", "Виконано"),
    ev("2026-06-26T21:35:00", "Від суду", "Електронний суд", "Надходження листа", "DOC_0103", "Надійшов супровідний лист із ухвалою без руху як додатком"),
    ev("2026-06-26T21:50:00", "Від суду", "Електронний суд", "Доставка документа", "DOC_0103", "Лист та додану ухвалу доставлено стягувачу"),
    ev("2026-06-30T00:00:00", "Мій документ", "Стягувач", "Подання апеляційної скарги", "DOC_0097", "Подано другу самостійну апеляційну скаргу — на ухвалу від 15.06.2026", "Потребує контролю", note="Основний документ обліковано в BATCH_0009; тут додані післяреєстраційні картки."),
    ev("2026-07-01T00:00:00", "Внутрішня дія", COURT, "Надходження другої скарги", "DOC_0097", "Другу скаргу прийнято в межах тієї самої справи за вхідним 82995"),
    ev("2026-07-01T00:00:01", "Внутрішня дія", COURT, "Передача раніше визначеному складу", "DOC_0107", "Скаргу щодо виконавчих листів передано раніше визначеній колегії"),
    ev("2026-07-02T03:35:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0107", "Протокол передачі другої скарги передано до кабінету"),
    ev("2026-07-02T05:12:00", "Від суду", "Електронний суд", "Доставка документа", "DOC_0107", "Протокол передачі доставлено стягувачу"),
    ev("2026-07-02T15:12:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0112", "Подано актуальні реквізити, уточнення меж двох скарг і заяву про судові витрати"),
    ev("2026-07-02T15:31:00", "Мій документ", COURT, "Реєстрація", "DOC_0112", "Заяву про реквізити, межі скарг і витрати зареєстровано"),
    ev("2026-07-03T00:00:00", "Від суду", COURT, "Відкриття провадження", "DOC_0108", "Відкрито провадження за скаргою на ухвалу від 19.03.2026"),
    ev("2026-07-03T00:00:01", "Від суду", COURT, "Призначення розгляду", "DOC_0109", "Скаргу на розстрочення призначено на 03.09.2026 о 10:30", "Потребує контролю", datetime(2026, 9, 3, 10, 30)),
    ev("2026-07-03T00:00:02", "Від суду", COURT, "Відкриття провадження", "DOC_0110", "Відкрито провадження за скаргою на ухвалу від 15.06.2026"),
    ev("2026-07-03T00:00:03", "Від суду", COURT, "Призначення розгляду", "DOC_0111", "Скаргу щодо виконавчих листів призначено на 10.09.2026 о 10:00", "Потребує контролю", datetime(2026, 9, 10, 10, 0)),
    ev("2026-07-04T05:13:00", "Від суду", "Електронний суд", "Надходження чотирьох ухвал", "DOC_0108", "До кабінету одночасно передано ухвали про відкриття та призначення обох апеляційних розглядів"),
    ev("2026-09-03T10:30:00", "Заплановано", COURT, "Судове засідання", "DOC_0109", "Запланований розгляд скарги на ухвалу про розстрочення", "Заплановано", datetime(2026, 9, 3, 10, 30)),
    ev("2026-09-10T10:00:00", "Заплановано", COURT, "Судове засідання", "DOC_0111", "Запланований розгляд скарги щодо помилок у виконавчих листах", "Заплановано", datetime(2026, 9, 10, 10, 0)),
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
    if manifest.get("batch_id") != "BATCH_0010" or len(manifest.get("documents", [])) != 13:
        raise RuntimeError("Неповний маніфест BATCH_0010")
    wb = load_workbook(LIVE, data_only=False)

    batches = wb["Партії"]
    row = h.last_populated_row(batches) + 1
    h.copy_row_style(batches, 2, row, 10)
    values = ["BATCH_0010", PROCEEDING, "Від суду + Мої документи", 160, TODAY, 13, 13, "Опрацьовано", TODAY,
              "13 нових документів; 39 фізичних додатків; дві самостійні скарги під одним номером; додано картки DOC_0097 без дублювання скарги."]
    for c, value in enumerate(values, 1): batches.cell(row, c).value = value
    batches.tables["BatchesTable"].ref = f"A1:J{row}"

    docs = wb["Документи"]
    start_doc = h.last_populated_row(docs) + 1
    if start_doc != 101: raise RuntimeError(f"Очікував рядок 101, отримано {start_doc}")
    for offset, item in enumerate(manifest["documents"]):
        row = start_doc + offset
        h.copy_row_style(docs, 2, row, 26)
        notes = f"Основний документ відокремлено від {item['actual_attachments']} фізичних додатків; у картці заявлено {item['expected_attachments']}. Статус: {item['verification']}."
        if item["doc_id"] == "DOC_0104": notes += " Картка перелічує 19 позицій, але два найменування повторені; у пакеті є 17 різних файлів-додатків."
        if item["doc_id"] == "DOC_0103": notes += " Основним є супровідний лист; ухвала від 25.06.2026 є його додатком і окремо облікована як DOC_0102."
        vals = [item["doc_id"], None, item["number"], datetime.fromisoformat(item["date"]), datetime.fromisoformat(item["incoming"]),
                item["primary_proceeding"], COURT, item["flow"], item["title"], item["type"], item["summary"], "BATCH_0010", "Є",
                item["expected_attachments"], item["actual_attachments"], "Є", "Є", "Є", None, item["next_action"], item["planned_folder"],
                None, item.get("cabinet_proceeding"), notes, item["classification"], item["verification"]]
        for c, value in enumerate(vals, 1): docs.cell(row, c).value = value
        docs.cell(row, 19).value = h.document_formula(docs, row)
    doc_last = start_doc + len(manifest["documents"]) - 1
    docs.tables["DocumentsTable"].ref = f"A1:Z{doc_last}"
    doc_rows = {docs.cell(r, 1).value: r for r in range(2, doc_last + 1)}
    r97 = doc_rows["DOC_0097"]
    docs.cell(r97, 24).value = str(docs.cell(r97, 24).value or "") + " У BATCH_0010 додано дві післяреєстраційні картки: подання від 30.06.2026 та надходження за вхідним 82995 у спільному апеляційному провадженні."

    timeline = wb["Хронологія"]
    start_event = h.last_populated_row(timeline) + 1
    next_event = h.max_numeric_id(timeline, "EVT_") + 1
    folders = {x["doc_id"]: x["planned_folder"] for x in manifest["documents"]}
    actions = {x["doc_id"]: x["next_action"] for x in manifest["documents"]}
    folders["DOC_0097"] = docs.cell(r97, 21).value
    actions["DOC_0097"] = docs.cell(r97, 20).value
    for offset, item in enumerate(EVENTS):
        row = start_event + offset
        h.copy_row_style(timeline, 2, row, 14)
        when, proceeding, direction, actor, kind, doc_id, description, status, deadline, note = item
        vals = [f"EVT_{next_event + offset:04d}", datetime.fromisoformat(when), proceeding, direction, actor, kind, doc_id, description,
                status, actions[doc_id], deadline, "BATCH_0010", folders[doc_id], note]
        for c, value in enumerate(vals, 1): timeline.cell(row, c).value = value
    event_last = start_event + len(EVENTS) - 1
    timeline.tables["TimelineTable"].ref = f"A1:N{event_last}"
    h.sort_timeline(timeline)

    files_ws = wb["Файли"]
    start_file = h.last_populated_row(files_ws) + 1
    next_file = h.max_numeric_id(files_ws, "FILE_") + 1
    raw_source = {(x["planned_relative"], x["sha256"]): x["source_relative"] for x in manifest["raw_items"] if x["kind"] == "file"}
    items = [{**x, "physical_relative": x["prepared_relative"]} for x in manifest["files"]]
    items += [{**x, "physical_relative": raw_source[(x["planned_relative"], x["sha256"])]} for x in manifest["archive_files"]]
    items += [{**x, "physical_relative": x["prepared_relative"]} for x in manifest["evidence"]]
    existing_hash = {}
    for r in range(2, start_file):
        if files_ws.cell(r, 1).value and files_ws.cell(r, 12).value: existing_hash.setdefault(str(files_ws.cell(r, 12).value).upper(), str(files_ws.cell(r, 1).value))
    counts = {}
    for offset, item in enumerate(items):
        row = start_file + offset
        h.copy_row_style(files_ws, 2, row, 21)
        physical = ROOT / item["physical_relative"]
        if not physical.is_file() or physical.stat().st_size != item["size"]: raise RuntimeError(f"Відсутній файл: {item['normalized_name']}")
        digest = str(item["sha256"]).upper(); duplicate = existing_hash.get(digest)
        key = (item.get("doc_id") or "CASE", item["component"]); counts[key] = counts.get(key, 0) + 1
        notes = [item.get("note", ""), f"Роль: {item.get('role', '')}."]
        if duplicate: notes.append(f"Повний дублікат {duplicate}.")
        vals = [f"FILE_{next_file + offset:04d}", item.get("doc_id"), item["component"], counts[key], item["original_name"], item["normalized_name"],
                item["planned_relative"], str(ROOT / item["planned_relative"]), item["extension"], item["mime"], item["size"], digest,
                "Так" if duplicate else "Ні", item.get("open_status", "Відкривається"), TODAY, TODAY, None, None, "BATCH_0010", PROCEEDING, " ".join(filter(None, notes))]
        for c, value in enumerate(vals, 1): files_ws.cell(row, c).value = value
        existing_hash.setdefault(digest, vals[0])
    file_last = start_file + len(items) - 1
    files_ws.tables["FilesTable"].ref = f"A1:U{file_last}"

    proceedings = wb["Провадження"]
    target = next((r for r in range(2, proceedings.max_row + 1) if proceedings.cell(r, 2).value == PROCEEDING), None)
    if target is None:
        target = h.last_populated_row(proceedings) + 1; h.copy_row_style(proceedings, 2, target, 13)
        proceedings.cell(target, 1).value = f"PR_{target-1:03d}"; proceedings.cell(target, 2).value = PROCEEDING; proceedings.cell(target, 3).value = "754/3701/24"
    proceedings.cell(target, 4).value = COURT; proceedings.cell(target, 5).value = "Опрацьовано"; proceedings.cell(target, 6).value = "Від суду + Мої документи"
    proceedings.cell(target, 13).value = "BATCH_0010: дві самостійні апеляційні скарги під одним номером; слухання 03.09.2026 10:30 і 10.09.2026 10:00."
    proceedings.tables["ProceedingsTable"].ref = f"A1:M{h.last_populated_row(proceedings)}"

    if wb.calculation is None: wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"; wb.calculation.fullCalcOnLoad = True; wb.calculation.forceFullCalc = True
    wb.save(OUTPUT); wb.close()
    check = load_workbook(OUTPUT, data_only=False)
    ids = [check["Документи"].cell(r, 1).value for r in range(2, doc_last + 1)]
    dates = [check["Хронологія"].cell(r, 2).value for r in range(2, check["Хронологія"].max_row + 1) if check["Хронологія"].cell(r, 1).value]
    if set(ids) != {f"DOC_{n:04d}" for n in range(1, 113)} or dates != sorted(dates): raise RuntimeError("Контроль DOC_ID або хронології не пройдено")
    check.close()
    print(json.dumps({"documents_added": 13, "events_added": len(EVENTS), "files_added": len(items), "document_last_row": doc_last, "event_last_row": event_last, "file_last_row": file_last}, ensure_ascii=False))


if __name__ == "__main__": main()
