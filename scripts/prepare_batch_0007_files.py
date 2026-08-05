from __future__ import annotations

import importlib.util
import json
import shutil
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "6_754_166_26"
MAP_FILE = ROOT / "tmp" / "processing_queue" / "6_754_166_26" / "main_attachment_map.json"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0007_PREPARED"


DOC_META = {
    "DOC_0070": {"date":"2026-02-12","incoming":"2026-03-03T09:35:00","number":"12_02-1","title":"Заява боржника про розстрочку виконання рішення","short":"розстрочка_118478_85_грн","flow":"Від суду","type":"Заява","summary":"Боржник Довгий Б.С. просив розстрочити виконання рішення про стягнення загалом 118 478,85 грн, посилаючись на матеріальний стан і зайнятість. Цього файла немає серед восьми додатків у картці заяви стягувача; він з’явився лише в судовому пакеті після реєстрації.","classification":"Процесуальний","verification":"cross_proceeding","next_action":"Пов’язати з провадженням 6/754/150/26 та ухвалою від 19.03.2026; зберігати факт появи у пакеті DOC_0043 як окрему доказову обставину.","primary_proceeding":"2/754/207/25","cabinet_proceeding":"6/754/166/26"},
    "DOC_0071": {"date":"2026-03-03","incoming":"2026-03-04T02:35:00","number":"б/н","title":"Передача справи раніше визначеному складу суду","short":"передача_судді_Бабко","flow":"Від суду","type":"Протокол","summary":"Провадження 6/754/166/26 передано раніше визначеному складу суду; головуючою визначено суддю Бабко В.В.","classification":"Технологічний","verification":"match","next_action":"Зберігати як доказ визначення складу суду.","primary_proceeding":"6/754/166/26","cabinet_proceeding":"6/754/166/26"},
    "DOC_0072": {"date":"2026-03-03","incoming":"2026-03-04T08:30:00","number":"б/н","title":"Ухвала про залишення заяви без розгляду та її повернення","short":"повернення_заяви_DOC_0043","flow":"Від суду","type":"Ухвала","summary":"Суд залишив без розгляду та повернув заяву Ткачука М.В. про визнання виконавчого документа таким, що не підлягає виконанню, пославшись на відсутність належної сторони та доказів надсилання копій усім учасникам. Роз’яснено право повторного звернення; зазначено 15-денний строк апеляційного оскарження.","classification":"Процесуальний","verification":"match","next_action":"Пов’язати з подальшим апеляційним оскарженням цієї ухвали.","primary_proceeding":"6/754/166/26","cabinet_proceeding":"6/754/166/26"},
    "DOC_0073": {"date":"2026-03-03","incoming":"2026-03-04T11:00:00","number":"б/н","title":"Внесення дати слухання 19.03.2026 о 10:20","short":"засідання_19_03_2026_10_20","flow":"Від суду","type":"Картка руху","summary":"Технологічним документом внесено дату судового розгляду 19.03.2026 о 10:20 у залі №20.","classification":"Технологічний","verification":"match","next_action":"Зіставити з двома судовими повістками та фактичним процесуальним результатом.","primary_proceeding":"6/754/166/26","cabinet_proceeding":"6/754/166/26"},
    "DOC_0074": {"date":"2026-03-03","incoming":"2026-03-04T11:00:00","number":"б/н","title":"Судова повістка заявнику на 19.03.2026","short":"виклик_Ткачука_10_20","flow":"Від суду","type":"Судова повістка","summary":"Ткачука М.В. викликано як заявника до Деснянського районного суду на 19.03.2026 о 10:20, зал №20.","classification":"Процесуальний","verification":"match","next_action":"Зберігати як підтвердження виклику заявника.","primary_proceeding":"6/754/166/26","cabinet_proceeding":"6/754/166/26"},
    "DOC_0075": {"date":"2026-03-03","incoming":"2026-03-04T11:00:00","number":"б/н","title":"Судова повістка Державній судовій адміністрації України на 19.03.2026","short":"виклик_ДСА_10_20","flow":"Від суду","type":"Судова повістка","summary":"Державну судову адміністрацію України викликано як відповідача до Деснянського районного суду на 19.03.2026 о 10:20, зал №20.","classification":"Процесуальний","verification":"match","next_action":"Зберігати як підтвердження виклику зазначеної судом іншої сторони.","primary_proceeding":"6/754/166/26","cabinet_proceeding":"6/754/166/26"},
    "DOC_0076": {"date":"2026-05-27","incoming":"2026-05-27T17:55:00","number":"20260527_1","title":"Заява про дистанційне ознайомлення з матеріалами справи","short":"доступ_до_матеріалів_розстрочки","flow":"Мій документ","type":"Заява","summary":"Стягувач просив надати дистанційний доступ і електронні копії матеріалів заяви боржника про розстрочку, доказів її надсилання та актуалізувати стан провадження. У самій заяві первинно зазначено 6/754/150/26, але суд зареєстрував її у кабінеті 6/754/166/26; додано чотири файли.","classification":"Процесуальний","verification":"cross_proceeding","next_action":"Перевірити фактичну відповідь суду та доступ до матеріалів у первинному провадженні 6/754/150/26.","primary_proceeding":"6/754/150/26","cabinet_proceeding":"6/754/166/26"},
}


def load_base():
    spec = importlib.util.spec_from_file_location("batch4_prep", ROOT / "scripts" / "prepare_batch_0004_files.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def main() -> None:
    mapping = json.loads(MAP_FILE.read_text(encoding="utf-8"))
    base = load_base()
    base.INBOX = INBOX
    base.MAP_FILE = MAP_FILE
    base.PREPARED = PREPARED
    base.PREPARED_DOCS = PREPARED / "documents"
    base.PREPARED_RAW = PREPARED / "raw_archives"
    base.PREPARED_EVIDENCE = PREPARED / "evidence"
    base.MANIFEST = PREPARED / "BATCH_0007_manifest_draft.json"
    base.FINAL_DOC_ROOT = ROOT / "02_РОЗПАКОВАНО" / "6_754_166_26"
    base.FINAL_RAW_ROOT = ROOT / "01_ОПРАЦЬОВАНО" / "6_754_166_26" / "ДЖЕРЕЛЬНІ_ПАКЕТИ"
    base.DOC_META = DOC_META

    def reset_prepared():
        if PREPARED.exists():
            shutil.rmtree(PREPARED)
        base.PREPARED_DOCS.mkdir(parents=True)
        base.PREPARED_RAW.mkdir(parents=True)
        base.PREPARED_EVIDENCE.mkdir(parents=True)

    base.reset_prepared = reset_prepared
    base.main()

    manifest = json.loads(base.MANIFEST.read_text(encoding="utf-8"))
    manifest["batch_id"] = "BATCH_0007"
    manifest["proceeding"] = "6/754/166/26"
    manifest["relationship_findings"] = mapping["supplemental"]
    for evidence in manifest["evidence"]:
        evidence["planned_relative"] = str((ROOT / "01_ОПРАЦЬОВАНО" / "6_754_166_26" / "00_ДОКАЗИ" / evidence["normalized_name"]).relative_to(ROOT))

    committed4 = json.loads((ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0004_manifest.json").read_text(encoding="utf-8"))
    doc43_folder = ROOT / next(item["planned_folder"] for item in committed4["documents"] if item["doc_id"] == "DOC_0043")
    supplemental_root = PREPARED / "supplemental_DOC_0043"
    supplemental_root.mkdir()
    profile = PREPARED / "supplemental_chrome_profile"
    profile.mkdir()
    supplemental_files = []
    supplemental = mapping["supplemental"][0]
    for index, item in enumerate(supplemental["technology_files"], 1):
        source = ROOT / item["source"]
        suffix = ".p7s" if source.name.lower().endswith(".p7s") else source.suffix.lower()
        role = "Картка_після_реєстрації_АСДС" if suffix == ".html" else "Підпис_картки_після_реєстрації"
        target = supplemental_root / f"2026-03-03_DOC_0043__{role}{suffix}"
        shutil.copy2(source, target)
        component = "ІНШЕ" if suffix == ".html" else "ПІДПИС"
        supplemental_files.append(base.build_record("DOC_0043", source, target, doc43_folder / target.name, component, role, "Післяреєстраційна картка АСДС; зіставлена з карткою руху заяви користувача."))
        if suffix == ".html":
            pdf_target = target.with_suffix(".pdf")
            base.convert_html(target, pdf_target, profile)
            supplemental_files.append(base.build_record("DOC_0043", target, pdf_target, doc43_folder / pdf_target.name, "ІНШЕ", role, "Робоча PDF-копія післяреєстраційної картки АСДС.", True))
    manifest["supplemental_files"] = supplemental_files
    manifest["files"].extend(supplemental_files)

    for archive in manifest["archive_files"]:
        if "1741EB80" in archive["original_name"].upper():
            archive["doc_id"] = "DOC_0043"
            archive["note"] = "Післяреєстраційний судовий пакет DOC_0043; містить окремо доданий документ DOC_0070, відсутній у первинній картці користувача."
    base.MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    if profile.exists(): shutil.rmtree(profile)
    print(json.dumps({"documents":len(manifest["documents"]),"attachments":sum(x["actual_attachments"] for x in manifest["documents"]),"files":len(manifest["files"]),"supplemental_files":len(supplemental_files),"archives":len(manifest["archive_files"]),"evidence":len(manifest["evidence"])}, ensure_ascii=False))


if __name__ == "__main__":
    main()
