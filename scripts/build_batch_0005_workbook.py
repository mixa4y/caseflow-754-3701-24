from __future__ import annotations

import importlib.util
import json
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0005_PREPARED"
MANIFEST = PREPARED / "BATCH_0005_manifest_draft.json"
OUTPUT = PREPARED / "register_candidate.xlsx"
PROCEEDING = "22-ц/824/9360/2025"
COURT = "Київський апеляційний суд"
TODAY = datetime(2026, 7, 22)


EVENTS = [
    ("2025-03-18T00:00:00", "Внутрішня дія", COURT, "Автоматизований розподіл", "DOC_0044", "Визначено склад колегії суддів апеляційної інстанції", "Опрацьовано", None, "Первинний автоматизований розподіл."),
    ("2025-03-19T04:26:00", "Від суду", "АСДС / ЄСІТС", "Надходження документа", "DOC_0044", "Протокол розподілу доставлено до Електронного суду", "Опрацьовано", None, "Підтверджено карткою руху."),
    ("2025-03-19T00:00:00", "Від суду", COURT, "Ухвала / рішення", "DOC_0045", "Витребувано матеріали справи із суду першої інстанції", "Виконано", None, "Окремо збережено дві картки руху документа."),
    ("2025-03-20T04:12:00", "Від суду", "АСДС / ЄСІТС", "Надходження документа", "DOC_0045", "Ухвалу про витребування матеріалів доставлено до Електронного суду", "Виконано", None, "Картка до та після реєстрації збережені окремо."),
    ("2025-03-25T00:00:00", "Від суду", COURT, "Надходження матеріалів", "DOC_0046", "Матеріали справи надійшли з Деснянського районного суду", "Виконано", None, "Вхідний номер 37681."),
    ("2025-04-01T00:00:00", "Від суду", COURT, "Ухвала / рішення", "DOC_0047", "Відкрито апеляційне провадження", "Виконано", None, "Апеляційний перегляд рішення від 31.01.2025."),
    ("2025-04-01T00:01:00", "Від суду", COURT, "Призначення розгляду", "DOC_0048", "Апеляційну скаргу призначено до розгляду на 29.05.2025 о 12:45", "Виконано", datetime(2025, 5, 29, 12, 45), "Судове засідання згодом перенесено."),
    ("2025-04-29T00:00:00", "Внутрішня дія", COURT, "Перенесення засідання", "DOC_0049", "Судове засідання в апеляційній інстанції перенесено", "Опрацьовано", None, "Технологічна картка руху."),
    ("2025-06-17T00:00:00", "Від суду", COURT, "Постанова", "DOC_0050", "Рішення суду першої інстанції залишено без змін, апеляційну скаргу — без задоволення", "Виконано", None, "Основний файл повторно використано з додатка до DOC_0006."),
    ("2025-06-23T16:33:47", "Від суду", COURT, "Підписання КЕП", "DOC_0050", "Постанову підписано КЕП судді Приходька К.П.", "Виконано", None, "Дата підписання не підміняє дату постанови 17.06.2025."),
    ("2026-02-01T22:04:00", "Мій документ", "Стягувач", "Підписання КЕП", "DOC_0051", "Підписано заяву про видачу виконавчого документа", "Опрацьовано", None, "Картка до реєстрації."),
    ("2026-02-01T22:05:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0051", "Заяву з сімома додатками надіслано до суду", "Опрацьовано", None, "Основний документ і додатки розділені."),
    ("2026-02-02T08:33:00", "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0051", "Заяву доставлено до Київського апеляційного суду", "Опрацьовано", None, "Дореєстраційний етап."),
    ("2026-02-02T14:20:00", "Мій документ", COURT, "Реєстрація", "DOC_0051", "Заяву зареєстровано судом", "Потребує перевірки", None, "Післяреєстраційний етап; необхідно перевірити результат розгляду."),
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
    if manifest.get("batch_id") != "BATCH_0005" or len(manifest.get("documents", [])) != 8:
        raise RuntimeError("Неповний маніфест BATCH_0005")
    wb = load_workbook(LIVE, data_only=False)

    batches = wb["Партії"]
    row = h.last_populated_row(batches) + 1
    h.copy_row_style(batches, 2, row, 10)
    values = ["BATCH_0005", PROCEEDING, "Від суду + Мої документи", 5, TODAY, 8, 8, "Опрацьовано", TODAY,
              "8 логічних документів, 7 додатків, окремі технологічні файли та 5 джерельних архівів. Постанову від 17.06.2025 повторно використано з DOC_0006 за SHA-256."]
    for col, value in enumerate(values, 1): batches.cell(row, col).value = value
    batches.tables["BatchesTable"].ref = f"A1:J{row}"

    docs = wb["Документи"]
    start_doc = h.last_populated_row(docs) + 1
    if start_doc != 45:
        raise RuntimeError(f"Очікував рядок 45, отримано {start_doc}")
    for offset, item in enumerate(manifest["documents"]):
        row = start_doc + offset
        h.copy_row_style(docs, 2, row, 26)
        notes = [
            f"Основний документ відокремлено від {item['actual_attachments']} додатків.",
            "Картки руху, протоколи КЕП і підписи обліковані як технологічні файли комплекту.",
            f"Статус звірки: {item['verification']}.",
        ]
        if item["doc_id"] == "DOC_0050":
            notes.append("Той самий файл раніше збережено як додаток до DOC_0006; тут він є основним документом апеляційного провадження.")
        vals = [
            item["doc_id"], None, item["number"], datetime.fromisoformat(item["date"]), datetime.fromisoformat(item["incoming"]),
            PROCEEDING, COURT, item["flow"], item["title"], item["type"], item["summary"], "BATCH_0005", "Є",
            item["expected_attachments"], item["actual_attachments"], "Є", "Є", "Є", None, item["next_action"],
            item["planned_folder"], None, None, " ".join(notes), item["classification"], item["verification"],
        ]
        for col, value in enumerate(vals, 1): docs.cell(row, col).value = value
        docs.cell(row, 19).value = h.document_formula(docs, row)
    doc_last = start_doc + 7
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
                doc_id, description, status, actions[doc_id], deadline, "BATCH_0005", folders[doc_id], note]
        for col, value in enumerate(vals, 1): timeline.cell(row, col).value = value
    event_last = start_event + len(EVENTS) - 1
    timeline.tables["TimelineTable"].ref = f"A1:N{event_last}"
    h.sort_timeline(timeline)

    files_ws = wb["Файли"]
    start_file = h.last_populated_row(files_ws) + 1
    next_file = h.max_numeric_id(files_ws, "FILE_") + 1
    raw_source = {item["planned_relative"]: item["source_relative"] for item in manifest["raw_items"] if item["kind"] == "file"}
    items = [{**item, "physical_relative": item["prepared_relative"]} for item in manifest["files"]]
    items += [{**item, "physical_relative": raw_source[item["planned_relative"]]} for item in manifest["archive_files"]]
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
                "Так" if duplicate else "Ні", item.get("open_status", "Відкривається"), TODAY, TODAY, None, None, "BATCH_0005", PROCEEDING,
                " ".join(filter(None, notes))]
        for col, value in enumerate(vals, 1): files_ws.cell(row, col).value = value
        existing_hash.setdefault(digest, vals[0])
    file_last = start_file + len(items) - 1
    files_ws.tables["FilesTable"].ref = f"A1:U{file_last}"

    proceedings = wb["Провадження"]
    target_row = None
    for r in range(2, proceedings.max_row + 1):
        if proceedings.cell(r, 2).value == PROCEEDING:
            target_row = r; break
    if target_row is None:
        target_row = h.last_populated_row(proceedings) + 1
        h.copy_row_style(proceedings, 2, target_row, 13)
        proceedings.cell(target_row, 1).value = f"PR_{target_row-1:03d}"
        proceedings.cell(target_row, 2).value = PROCEEDING
        proceedings.cell(target_row, 3).value = "754/3701/24"
    proceedings.cell(target_row, 4).value = COURT
    proceedings.cell(target_row, 5).value = "Опрацьовано"
    proceedings.cell(target_row, 6).value = "Від суду + Мої документи"
    proceedings.cell(target_row, 13).value = "BATCH_0005: 8 логічних документів; постанова 17.06.2025 пов’язана з DOC_0006."
    proceedings.tables["ProceedingsTable"].ref = f"A1:M{h.last_populated_row(proceedings)}"

    if wb.calculation is None: wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"; wb.calculation.fullCalcOnLoad = True; wb.calculation.forceFullCalc = True
    wb.save(OUTPUT); wb.close()

    check = load_workbook(OUTPUT, data_only=False)
    ids = [check["Документи"].cell(r, 1).value for r in range(2, doc_last + 1)]
    dates = [check["Хронологія"].cell(r, 2).value for r in range(2, event_last + 1) if check["Хронологія"].cell(r, 1).value]
    if set(ids) != {f"DOC_{n:04d}" for n in range(1, 52)} or dates != sorted(dates):
        raise RuntimeError("Контроль DOC_ID або хронології не пройдено")
    check.close()
    print(json.dumps({"documents_added": 8, "events_added": len(EVENTS), "files_added": len(items),
                      "document_last_row": doc_last, "event_last_row": event_last, "file_last_row": file_last}, ensure_ascii=False))


if __name__ == "__main__":
    main()
