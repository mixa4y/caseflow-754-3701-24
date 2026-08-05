from __future__ import annotations

import importlib.util
import json
import shutil
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "22-ц_824_9925_2026"
MAP_FILE = ROOT / "tmp" / "processing_queue" / "22-ц_824_9925_2026" / "main_attachment_map.json"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0010_PREPARED"


def meta(date, incoming, number, title, short, flow, type_, summary, classification, verification, next_action,
         primary="22-ц/824/9925/2026", cabinet="22-ц/824/9925/2026"):
    return {"date": date, "incoming": incoming, "number": number, "title": title, "short": short, "flow": flow,
            "type": type_, "summary": summary, "classification": classification, "verification": verification,
            "next_action": next_action, "primary_proceeding": primary, "cabinet_proceeding": cabinet}


DOC_META = {
    "DOC_0100": meta("2026-03-30", "2026-03-30T17:32:00", "20260330-1", "Апеляційна скарга на ухвалу від 19.03.2026 про розстрочення", "скасування_розстрочення", "Мій документ", "Апеляційна скарга", "Стягувач оскаржив розстрочення 118 478,85 грн на 12 місяців і просив скасувати ухвалу від 19.03.2026; до скарги додано десять файлів.", "Процесуальний", "cross_proceeding", "Контролювати розгляд 03.09.2026 о 10:30 та підготувати позицію щодо платежів, строків і фактичного виконання.", "6/754/150/26"),
    "DOC_0101": meta("2026-03-30", "2026-03-31T08:29:00", "б/н", "Протокол автоматизованого розподілу апеляційної справи", "колегія_Кафідова_Оніщук_Шебуєва", "Від суду", "Протокол", "Апеляційне провадження розподілено судді-доповідачу Кафідовій О.В. та суддям Оніщуку М.І. і Шебуєвій В.А.", "Технологічний", "match", "Зберігати як доказ первинного визначення складу колегії."),
    "DOC_0102": meta("2026-06-25", "2026-06-26T03:41:00", "б/н", "Ухвала про залишення апеляційної скарги без руху", "судовий_збір_532_48", "Від суду", "Ухвала", "Суд відмовив у відстроченні судового збору, залишив скаргу на ухвалу від 19.03.2026 без руху та надав п’ять днів для сплати 532,48 грн.", "Процесуальний", "match", "Вимогу виконано DOC_0106; зберігати строк вручення та доказ своєчасної сплати."),
    "DOC_0103": meta("2026-06-26", "2026-06-26T21:35:00", "754/3701/24/138137/2026", "Супровідний лист про надсилання ухвали без руху", "доставка_ухвали_без_руху", "Від суду", "Лист", "Суд надіслав для виконання ухвалу від 25.06.2026 про залишення апеляційної скарги без руху; сама ухвала зазначена єдиним додатком.", "Технологічний", "match", "Використовувати для підтвердження моменту доставки та обчислення п’ятиденного строку."),
    "DOC_0104": meta("2026-06-24", "2026-06-24T14:40:00", "20260624/1КАС", "Заява про статус апеляційного провадження та додаткові докази", "статус_апеляції_і_докази", "Мій документ", "Заява", "Стягувач просив уточнити стан апеляції на розстрочення та долучив матеріали щодо виконавчих листів, засідання 15.06.2026 і пов’язаних звернень.", "Процесуальний", "match", "Перевірити, які з доданих доказів суд фактично врахував у кожній із двох самостійних апеляцій.",),
    "DOC_0105": meta("2026-06-24", "2026-06-25T09:20:00", "б/н", "Клопотання про долучення доказу направлення", "усунення_технічного_недоліку", "Мій документ", "Клопотання", "Стягувач окремо подав доказ направлення раніше поданих пояснень іншому учаснику; додано один файл.", "Процесуальний", "match", "Зберігати разом із DOC_0104 як підтвердження усунення технічного недоліку."),
    "DOC_0106": meta("2026-06-26", "2026-06-26T11:10:00", "20260626/1", "Заява про усунення недоліків апеляційної скарги", "сплата_судового_збору", "Мій документ", "Заява", "На виконання ухвали без руху стягувач подав квитанцію про сплату судового збору й просив визнати недоліки усунутими.", "Процесуальний", "match", "Зіставити з ухвалою про відкриття DOC_0108; строк фактично дотримано."),
    "DOC_0107": meta("2026-07-01", "2026-07-02T03:35:00", "82995", "Протокол передачі апеляційної скарги раніше визначеному складу", "друга_скарга_тій_самій_колегії", "Від суду", "Протокол", "Апеляційну скаргу на ухвалу від 15.06.2026 передано раніше визначеній у справі колегії Кафідової О.В., Оніщука М.І. і Шебуєвої В.А.", "Технологічний", "match", "Зберігати як доказ приєднання другої самостійної скарги до того самого номера апеляційного провадження."),
    "DOC_0108": meta("2026-07-03", "2026-07-04T05:13:00", "б/н", "Ухвала про відкриття провадження за скаргою на розстрочення", "відкрито_апеляцію_150", "Від суду", "Ухвала", "Суд відкрив апеляційне провадження за скаргою на ухвалу від 19.03.2026 щодо розстрочення виконання рішення.", "Процесуальний", "match", "Готуватися до розгляду 03.09.2026 о 10:30 за DOC_0109."),
    "DOC_0109": meta("2026-07-03", "2026-07-04T05:13:00", "б/н", "Ухвала про призначення розгляду скарги на розстрочення", "засідання_03_09_2026_10_30", "Від суду", "Ухвала", "Скаргу на ухвалу від 19.03.2026 призначено до розгляду 03.09.2026 о 10:30 у Київському апеляційному суді.", "Процесуальний", "match", "Підготувати матеріали та участь у засіданні 03.09.2026 о 10:30."),
    "DOC_0110": meta("2026-07-03", "2026-07-04T05:13:00", "б/н", "Ухвала про відкриття провадження за скаргою щодо виконавчих листів", "відкрито_апеляцію_141", "Від суду", "Ухвала", "Суд відкрив провадження за скаргою на ухвалу від 15.06.2026 щодо виправлення помилок у виконавчих листах.", "Процесуальний", "match", "Готуватися до окремого розгляду 10.09.2026 о 10:00 за DOC_0111."),
    "DOC_0111": meta("2026-07-03", "2026-07-04T05:13:00", "б/н", "Ухвала про призначення розгляду скарги щодо виконавчих листів", "засідання_10_09_2026_10_00", "Від суду", "Ухвала", "Скаргу на ухвалу від 15.06.2026 призначено до розгляду 10.09.2026 о 10:00 у Київському апеляційному суді.", "Процесуальний", "match", "Підготувати матрицю помилок виконавчих листів і участь у засіданні 10.09.2026 о 10:00."),
    "DOC_0112": meta("2026-07-02", "2026-07-02T15:31:00", "20260702/2", "Заява про банківські реквізити, межі скарг і судові витрати", "реквізити_і_дві_скарги", "Мій документ", "Заява", "Стягувач подав актуальні банківські реквізити, докази направлення, уточнив самостійні межі двох апеляційних скарг і заявив судові витрати; додано дев’ять файлів.", "Процесуальний", "match", "Перевірити врахування реквізитів і судових витрат окремо в кожному апеляційному розгляді."),
}


def load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def main() -> None:
    mapping = json.loads(MAP_FILE.read_text(encoding="utf-8"))
    base = load_module("batch4_prep", ROOT / "scripts" / "prepare_batch_0004_files.py")
    base.INBOX = INBOX
    base.MAP_FILE = MAP_FILE
    base.PREPARED = PREPARED
    base.PREPARED_DOCS = PREPARED / "documents"
    base.PREPARED_RAW = PREPARED / "raw_archives"
    base.PREPARED_EVIDENCE = PREPARED / "evidence"
    base.MANIFEST = PREPARED / "BATCH_0010_manifest_draft.json"
    base.FINAL_DOC_ROOT = ROOT / "02_РОЗПАКОВАНО" / "22-ц_824_9925_2026"
    base.FINAL_RAW_ROOT = ROOT / "01_ОПРАЦЬОВАНО" / "22-ц_824_9925_2026" / "ДЖЕРЕЛЬНІ_ПАКЕТИ"
    base.DOC_META = DOC_META

    def reset_prepared() -> None:
        if PREPARED.exists():
            resolved = PREPARED.resolve()
            allowed = (ROOT / "tmp" / "finalize").resolve()
            if allowed not in resolved.parents or resolved.name != "BATCH_0010_PREPARED":
                raise RuntimeError(f"Небезпечний шлях очищення: {resolved}")
            shutil.rmtree(PREPARED)
        base.PREPARED_DOCS.mkdir(parents=True)
        base.PREPARED_RAW.mkdir(parents=True)
        base.PREPARED_EVIDENCE.mkdir(parents=True)

    base.reset_prepared = reset_prepared
    base.main()
    manifest = json.loads(base.MANIFEST.read_text(encoding="utf-8"))
    manifest["batch_id"] = "BATCH_0010"
    manifest["proceeding"] = "22-ц/824/9925/2026"

    # PDF-копії DOCX-додатків із збереженням оригіналів.
    b9 = load_module("batch9_prep", ROOT / "scripts" / "prepare_batch_0009_files.py")
    profile = PREPARED / "supplemental_chrome_profile"
    profile.mkdir()
    generated = []
    for item in list(manifest["files"]):
        if item["extension"] != ".docx" or item["component"] != "ДОДАТОК":
            continue
        source = ROOT / item["prepared_relative"]
        html_target = source.with_suffix(".html")
        pdf_target = source.with_suffix(".pdf")
        b9.docx_to_html(source, html_target)
        base.convert_html(html_target, pdf_target, profile)
        planned = (ROOT / item["planned_relative"]).with_suffix(".pdf")
        generated.append(base.build_record(item["doc_id"], source, pdf_target, planned, "ДОДАТОК", item["role"], "Робоча PDF-копія DOCX-додатка.", True))
        html_target.unlink()
    manifest["files"].extend(generated)

    # Дві післяреєстраційні картки вже облікованої DOC_0097.
    doc97 = json.loads((ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0009_manifest.json").read_text(encoding="utf-8"))
    folder97 = ROOT / next(x["planned_folder"] for x in doc97["documents"] if x["doc_id"] == "DOC_0097")
    supplement_root = PREPARED / "supplemental_existing"
    supplement_root.mkdir()
    supplements = []
    for idx, item in enumerate(mapping["supplemental_existing"][0]["technology_files"], 1):
        source = ROOT / item["source"]
        name = f"2026-07-01_DOC_0097__Картка_після_реєстрації_апеляції_{idx:02d}.pdf"
        target = supplement_root / name
        shutil.copy2(source, target)
        record = base.build_record("DOC_0097", source, target, folder97 / name, "КАРТКА_РУХУ", "Картка_після_реєстрації", mapping["supplemental_existing"][0]["note"])
        manifest["files"].append(record)
        supplements.append(record)
    manifest["supplemental_files_existing"] = supplements

    markers = {"1071F210":"DOC_0100", "330A7470":"DOC_0106", "62E69B80":"DOC_0104", "A2B7EAD0":"DOC_0105", "CEAC3CD0":"DOC_0112",
               "663EA5F4":"DOC_0101", "4A554108":"DOC_0107", "67F7BFAD":"DOC_0102", "9475F884":"DOC_0103",
               "44DFD78D":"DOC_0108", "ABE07DF6":"DOC_0109", "5FE77278":"DOC_0110", "FC667881":"DOC_0111"}
    for archive in manifest["archive_files"]:
        for marker, doc_id in markers.items():
            if marker in archive["original_name"].upper():
                archive["doc_id"] = doc_id
                break
    # Коректний шлях доказів саме цього провадження.
    for item in manifest["evidence"]:
        item["planned_relative"] = str((ROOT / "01_ОПРАЦЬОВАНО" / "22-ц_824_9925_2026" / "00_ДОКАЗИ" / item["normalized_name"]).relative_to(ROOT))
    base.MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    if profile.exists():
        shutil.rmtree(profile)
    print(json.dumps({"documents": len(manifest["documents"]), "attachments": sum(x["actual_attachments"] for x in manifest["documents"]),
                      "files": len(manifest["files"]), "archives": len(manifest["archive_files"]), "raw_items": len(manifest["raw_items"]),
                      "evidence": len(manifest["evidence"]), "docx_pdfs": len(generated)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
