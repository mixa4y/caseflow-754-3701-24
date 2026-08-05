from __future__ import annotations

import importlib.util
import json
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0009_PREPARED"
MANIFEST = PREPARED / "BATCH_0009_manifest_draft.json"
OUTPUT = PREPARED / "register_candidate.xlsx"
PROCEEDING = "2-во/754/141/26"
COURT = "Деснянський районний суд міста Києва"
TODAY = datetime(2026, 7, 22)


def event(when, direction, actor, kind, doc_id, description, status="Опрацьовано", note=""):
    return (when, PROCEEDING, direction, actor, kind, doc_id, description, status, None, note)


EVENTS = [
    event("2026-05-13T00:00:00", "Мій документ", "Стягувач", "Складання документа", "DOC_0080", "Складено заяву про виправлення помилок у трьох виконавчих листах", note="У самій заяві первинно зазначено провадження 2/754/207/25."),
    event("2026-05-18T10:49:54", "Мій документ", COURT, "Реєстрація / створення провадження", "DOC_0080", "Заява стала підставою для створення провадження 2-во/754/141/26", "Потребує перевірки", note="Первинний комплект із заявлених 13 додатків у локальному пакеті відсутній; основний файл відновлено з копії у пізнішому пакеті."),
    event("2026-05-18T15:54:00", "Внутрішня дія", COURT, "Передача раніше визначеному складу", "DOC_0081", "Матеріали передано раніше визначеному складу суду, судді Бабко В.В."),
    event("2026-05-27T00:00:00", "Внутрішня дія", COURT, "Призначення слухання", "DOC_0082", "Розгляд призначено на 15.06.2026 о 10:40, зал №20"),
    event("2026-05-28T02:07:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0082", "Картку про дату слухання передано до електронного кабінету"),
    event("2026-05-28T02:07:00", "Від суду", "Електронний суд", "Доставка повістки", "DOC_0083", "Доставлено повістку заявнику Ткачуку М.В. на 15.06.2026"),
    event("2026-05-28T02:07:01", "Від суду", "Електронний суд", "Доставка повістки", "DOC_0084", "Доставлено повістку представнику позивача Диваку В.В."),
    event("2026-05-28T02:07:02", "Від суду", "Електронний суд", "Доставка повістки", "DOC_0086", "Доставлено повістку представнику відповідача Сидоренку В.В."),
    event("2026-05-28T02:07:03", "Від суду", "Електронний суд", "Доставка повістки", "DOC_0087", "Доставлено повістку свідку Герлику О.О."),
    event("2026-05-28T06:57:00", "Від суду", "Електронний суд", "Доставка повістки", "DOC_0085", "Доставлено повістку відповідачу Довгому Б.С."),
    event("2026-05-28T09:58:00", "Мій документ", COURT, "Реєстрація", "DOC_0088", "Заяву про неможливість особистої участі зареєстровано за 32819/26-Вх", note="П'ять додатків відокремлено від основного документа."),
    event("2026-06-03T00:00:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0089", "Подано клопотання про участь у засіданні через відеоконференцію", note="Два додатки відокремлено від основного документа."),
    event("2026-06-04T15:42:00", "Мій документ", COURT, "Реєстрація", "DOC_0089", "Клопотання про відеоконференцію зареєстровано за 34674/26-Вх"),
    event("2026-06-11T00:00:00", "Від суду", COURT, "Ухвала", "DOC_0090", "Клопотання про відеоконференцію задоволено; участь дозволено поза приміщенням суду"),
    event("2026-06-11T23:55:00", "Внутрішня дія", COURT, "Створення електронного файла", "DOC_0090", "Електронний файл ухвали про відеоконференцію підготовлено в АСДС"),
    event("2026-06-12T00:04:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0090", "Ухвалу про відеоконференцію передано до електронного кабінету"),
    event("2026-06-15T10:40:00", "Внутрішня дія", COURT, "Судове засідання", "DOC_0092", "Проведено судове засідання з використанням підсистеми ВКЗ"),
    event("2026-06-15T00:00:00", "Від суду", COURT, "Ухвала", "DOC_0091", "Заяву про виправлення описок задоволено частково; визначено виправлення для трьох виконавчих листів", "Потребує контролю", note="В ухвалі кілька разів зазначено 19.03.2025 замість 19.03.2026."),
    event("2026-06-18T01:37:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0091", "Інформацію про ухвалу від 15.06.2026 передано до електронного кабінету"),
    event("2026-06-18T05:14:00", "Внутрішня дія", COURT, "Створення електронного файла", "DOC_0091", "Підготовлено електронний файл ухвали від 15.06.2026"),
    event("2026-06-18T05:40:00", "Від суду", "Електронний суд", "Доставка документа", "DOC_0091", "Ухвалу доставлено до кабінету стягувача"),
    event("2026-06-19T00:00:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0093", "Подано заяву про електронну копію технічного запису засідання", note="Шість додатків відокремлено; три DOCX збережено разом із PDF-копіями."),
    event("2026-06-19T15:00:00", "Мій документ", COURT, "Реєстрація", "DOC_0093", "Заяву про копію технічного запису зареєстровано за 38797/26-Вх"),
    event("2026-06-22T00:00:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0094", "Подано зауваження до технічного запису та протоколу засідання", note="Вісім доказових додатків відокремлено від заяви."),
    event("2026-06-22T00:00:01", "Внутрішня дія", COURT, "Передача матеріалів", "DOC_0098", "Матеріали справи направлено до Київського апеляційного суду", "Потребує контролю", note="Дата наведена в листі судді від 02.07.2026."),
    event("2026-06-24T00:00:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0095", "Подано заяву про доступ до технічного запису через систему ВКЗ", note="Три додатки відокремлено від основного документа."),
    event("2026-06-24T17:12:00", "Мій документ", COURT, "Реєстрація", "DOC_0094", "Зауваження зареєстровано за 39841/26-Вх"),
    event("2026-06-25T08:07:00", "Мій документ", "Електронний суд", "Помилка реєстрації", "DOC_0095", "Дореєстраційна картка зафіксувала помилку реєстрації", "Потребує перевірки", note="Це перша картка руху документа; вона не замінює наступну судову картку."),
    event("2026-06-25T00:00:00", "Мій документ", COURT, "Реєстрація", "DOC_0095", "Після помилки заяву зареєстровано за 39875/26-Вх", note="Друга, післяреєстраційна картка з тим самим основним документом і трьома додатками."),
    event("2026-06-25T16:23:00", "Від суду", "Електронний суд", "Надходження протоколу", "DOC_0092", "Надійшов протокол ВКЗ із одним додатком — відеозаписом MP4"),
    event("2026-06-30T00:00:00", "Від суду", COURT, "Лист", "DOC_0096", "Секретар повідомила, що після звірки протокол відповідає технічному запису", "Потребує перевірки", note="Не ототожнювати з процесуальним розглядом зауважень суддею."),
    event("2026-06-30T00:00:01", "Мій документ", "Стягувач", "Подання апеляційної скарги", "DOC_0097", "Подано апеляційну скаргу на ухвалу від 15.06.2026", "Потребує контролю", note="Двадцять додатків відокремлено; фактичне провадження в кабінеті — 22-ц/824/9925/2026."),
    event("2026-07-01T09:40:00", "Мій документ", "Електронний суд", "Реєстрація апеляційної скарги", "DOC_0097", "Апеляційну скаргу зареєстровано в електронній системі", "Потребує контролю"),
    event("2026-07-01T13:50:00", "Внутрішня дія", COURT, "Створення електронного файла", "DOC_0096", "Підготовлено електронний файл листа секретаря"),
    event("2026-07-01T13:58:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0096", "Лист секретаря передано до електронного кабінету"),
    event("2026-07-02T12:46:00", "Мій документ", COURT, "Реєстрація", "DOC_0099", "Заяву про уточнення банківських реквізитів зареєстровано за 41724/26-Вх", note="Три додатки відокремлено від основного документа."),
    event("2026-07-02T17:01:00", "Внутрішня дія", COURT, "Створення електронного файла", "DOC_0098", "Підготовлено лист судді щодо відкладення розгляду зауважень"),
    event("2026-07-02T18:57:00", "Від суду", "Електронний суд", "Надходження документа", "DOC_0098", "Суддя повідомила, що зауваження розглянуть після повернення справи з апеляційного суду", "Потребує контролю", note="Відрізняється від попереднього листа секретаря DOC_0096."),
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
    if manifest.get("batch_id") != "BATCH_0009" or len(manifest.get("documents", [])) != 20:
        raise RuntimeError("Неповний маніфест BATCH_0009")
    wb = load_workbook(LIVE, data_only=False)

    batches = wb["Партії"]
    row = h.last_populated_row(batches) + 1
    h.copy_row_style(batches, 2, row, 10)
    vals = ["BATCH_0009", PROCEEDING, "Від суду + Мої документи", 332, TODAY, 20, 20, "Опрацьовано", TODAY,
            "20 логічних документів; 48 додатків; 6 пар карток до/після реєстрації; DOC_0080 і DOC_0097 мають міжпровадженські зв'язки."]
    for c, value in enumerate(vals, 1):
        batches.cell(row, c).value = value
    batches.tables["BatchesTable"].ref = f"A1:J{row}"

    docs = wb["Документи"]
    start_doc = h.last_populated_row(docs) + 1
    if start_doc != 81:
        raise RuntimeError(f"Очікував рядок 81, отримано {start_doc}")
    for offset, item in enumerate(manifest["documents"]):
        row = start_doc + offset
        h.copy_row_style(docs, 2, row, 26)
        notes = f"Основний документ відокремлено від {item['actual_attachments']} додатків. Статус звірки: {item['verification']}."
        if item["doc_id"] == "DOC_0080":
            notes += " Первинний документ адресовано до 2/754/207/25, але суд створив 2-во/754/141/26. У картці заявлено 13 додатків, яких у первинному локальному пакеті немає; основний файл відновлено з копії-додатка пізнішої заяви."
        if item["doc_id"] == "DOC_0095":
            notes += " Збережено дві різні картки: дореєстраційну зі станом помилки та післяреєстраційну судову; це не два основні документи."
        if item["doc_id"] == "DOC_0097":
            notes += " Первинний зв'язок — 2-во/754/141/26; фактичне апеляційне провадження — 22-ц/824/9925/2026."
        vals = [
            item["doc_id"], None, item["number"], datetime.fromisoformat(item["date"]), datetime.fromisoformat(item["incoming"]),
            item["primary_proceeding"], COURT, item["flow"], item["title"], item["type"], item["summary"], "BATCH_0009", "Є",
            item["expected_attachments"], item["actual_attachments"], "Є", "Є", "Є", None, item["next_action"], item["planned_folder"],
            None, item.get("cabinet_proceeding"), notes, item["classification"], item["verification"],
        ]
        for c, value in enumerate(vals, 1):
            docs.cell(row, c).value = value
        docs.cell(row, 19).value = h.document_formula(docs, row)
    doc_last = start_doc + len(manifest["documents"]) - 1
    docs.tables["DocumentsTable"].ref = f"A1:Z{doc_last}"

    timeline = wb["Хронологія"]
    start_event = h.last_populated_row(timeline) + 1
    next_event = h.max_numeric_id(timeline, "EVT_") + 1
    folders = {item["doc_id"]: item["planned_folder"] for item in manifest["documents"]}
    actions = {item["doc_id"]: item["next_action"] for item in manifest["documents"]}
    for offset, item in enumerate(EVENTS):
        row = start_event + offset
        h.copy_row_style(timeline, 2, row, 14)
        when, proceeding, direction, actor, kind, doc_id, description, status, deadline, note = item
        vals = [f"EVT_{next_event + offset:04d}", datetime.fromisoformat(when), proceeding, direction, actor, kind, doc_id,
                description, status, actions[doc_id], deadline, "BATCH_0009", folders[doc_id], note]
        for c, value in enumerate(vals, 1):
            timeline.cell(row, c).value = value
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
        if duplicate:
            notes.append(f"Повний дублікат {duplicate}.")
        vals = [
            f"FILE_{next_file + offset:04d}", item.get("doc_id"), item["component"], component_counts[key], item["original_name"], item["normalized_name"],
            item["planned_relative"], str(ROOT / item["planned_relative"]), item["extension"], item["mime"], item["size"], digest,
            "Так" if duplicate else "Ні", item.get("open_status", "Відкривається"), TODAY, TODAY, None, None, "BATCH_0009", PROCEEDING,
            " ".join(filter(None, notes)),
        ]
        for c, value in enumerate(vals, 1):
            files_ws.cell(row, c).value = value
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
        proceedings.cell(target_row, 1).value = f"PR_{target_row - 1:03d}"
        proceedings.cell(target_row, 2).value = PROCEEDING
        proceedings.cell(target_row, 3).value = "754/3701/24"
    proceedings.cell(target_row, 4).value = COURT
    proceedings.cell(target_row, 5).value = "Опрацьовано"
    proceedings.cell(target_row, 6).value = "Від суду + Мої документи"
    proceedings.cell(target_row, 13).value = "BATCH_0009: 20 документів, 48 додатків; дві картки DOC_0095; cross_proceeding DOC_0080 і DOC_0097; контролювати апеляцію та розгляд зауважень."
    proceedings.tables["ProceedingsTable"].ref = f"A1:M{h.last_populated_row(proceedings)}"

    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(OUTPUT)
    wb.close()

    check = load_workbook(OUTPUT, data_only=False)
    ids = [check["Документи"].cell(r, 1).value for r in range(2, doc_last + 1)]
    dates = [check["Хронологія"].cell(r, 2).value for r in range(2, check["Хронологія"].max_row + 1) if check["Хронологія"].cell(r, 1).value]
    if set(ids) != {f"DOC_{n:04d}" for n in range(1, 100)} or dates != sorted(dates):
        raise RuntimeError("Контроль DOC_ID або хронології не пройдено")
    check.close()
    print(json.dumps({"documents_added": 20, "events_added": len(EVENTS), "files_added": len(items),
                      "document_last_row": doc_last, "event_last_row": event_last, "file_last_row": file_last}, ensure_ascii=False))


if __name__ == "__main__":
    main()
