from __future__ import annotations

import importlib.util
import json
import shutil
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "6_754_150_26"
MAP_FILE = ROOT / "tmp" / "processing_queue" / "6_754_150_26" / "main_attachment_map.json"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0008_PREPARED"


DOC_META = {
    "DOC_0077": {
        "date": "2026-02-25", "incoming": "2026-02-26T10:23:00", "number": "б/н",
        "title": "Передача справи раніше визначеному складу суду", "short": "передача_судді_Бабко",
        "flow": "Від суду", "type": "Протокол",
        "summary": "Провадження 6/754/150/26 щодо розстрочки виконання рішення передано раніше визначеному складу суду; головуючою визначено суддю Бабко В.В.",
        "classification": "Технологічний", "verification": "match",
        "next_action": "Зберігати як доказ автоматизованого визначення складу суду.",
        "primary_proceeding": "6/754/150/26", "cabinet_proceeding": "6/754/150/26",
    },
    "DOC_0078": {
        "date": "2026-03-19", "incoming": "2026-03-20T15:27:00", "number": "б/н",
        "title": "Ухвала про часткове задоволення заяви боржника про розстрочку", "short": "12_платежів_по_9873_24_грн",
        "flow": "Від суду", "type": "Ухвала",
        "summary": "Суд частково задовольнив заяву Довгого Б.С. та розстрочив виконання рішення на загальну суму 118 478,85 грн на 12 рівних щомісячних платежів по 9 873,24 грн, зі сплатою до 25 числа кожного місяця.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Контролювати набрання ухвалою законної сили, графік і фактичне надходження кожного з 12 платежів.",
        "primary_proceeding": "6/754/150/26", "cabinet_proceeding": "6/754/150/26",
    },
    "DOC_0079": {
        "date": "2026-03-26", "incoming": "2026-03-26T10:24:00", "number": "16887/26-Вх",
        "title": "Заява про надання матеріалів справи для ознайомлення", "short": "доступ_до_матеріалів_розстрочки",
        "flow": "Мій документ", "type": "Заява",
        "summary": "Стягувач просив надати матеріали провадження 6/754/150/26 для дистанційного ознайомлення. Заяву підписано і подано 26.03.2026; користувацька картка не містить додатків.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Перевірити, чи суд фактично відкрив доступ до матеріалів та чи надав повний комплект документів.",
        "primary_proceeding": "6/754/150/26", "cabinet_proceeding": "6/754/150/26",
    },
}


def load_base():
    spec = importlib.util.spec_from_file_location("batch4_prep", ROOT / "scripts" / "prepare_batch_0004_files.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def existing_doc_folder(doc_id: str) -> Path:
    from openpyxl import load_workbook

    book = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
    wb = load_workbook(book, read_only=True, data_only=True)
    try:
        ws = wb["Документи"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] == doc_id:
                return ROOT / row[20]
    finally:
        wb.close()
    raise RuntimeError(f"Не знайдено папку {doc_id}")


def main() -> None:
    mapping = json.loads(MAP_FILE.read_text(encoding="utf-8"))
    base = load_base()
    base.INBOX = INBOX
    base.MAP_FILE = MAP_FILE
    base.PREPARED = PREPARED
    base.PREPARED_DOCS = PREPARED / "documents"
    base.PREPARED_RAW = PREPARED / "raw_archives"
    base.PREPARED_EVIDENCE = PREPARED / "evidence"
    base.MANIFEST = PREPARED / "BATCH_0008_manifest_draft.json"
    base.FINAL_DOC_ROOT = ROOT / "02_РОЗПАКОВАНО" / "6_754_150_26"
    base.FINAL_RAW_ROOT = ROOT / "01_ОПРАЦЬОВАНО" / "6_754_150_26" / "ДЖЕРЕЛЬНІ_ПАКЕТИ"
    base.DOC_META = DOC_META

    def reset_prepared() -> None:
        if PREPARED.exists():
            resolved = PREPARED.resolve()
            allowed = (ROOT / "tmp" / "finalize").resolve()
            if allowed not in resolved.parents or resolved.name != "BATCH_0008_PREPARED":
                raise RuntimeError(f"Небезпечний шлях очищення: {resolved}")
            shutil.rmtree(PREPARED)
        base.PREPARED_DOCS.mkdir(parents=True)
        base.PREPARED_RAW.mkdir(parents=True)
        base.PREPARED_EVIDENCE.mkdir(parents=True)

    base.reset_prepared = reset_prepared
    base.main()

    manifest = json.loads(base.MANIFEST.read_text(encoding="utf-8"))
    manifest["batch_id"] = "BATCH_0008"
    manifest["proceeding"] = "6/754/150/26"
    manifest["relationship_findings"] = mapping["supplemental"]

    for evidence in manifest["evidence"]:
        evidence["planned_relative"] = str((ROOT / "01_ОПРАЦЬОВАНО" / "6_754_150_26" / "00_ДОКАЗИ" / evidence["normalized_name"]).relative_to(ROOT))

    planned_docs = {item["doc_id"]: ROOT / item["planned_folder"] for item in manifest["documents"]}
    prepared_docs = {item["doc_id"]: ROOT / item["prepared_folder"] for item in manifest["documents"]}
    existing_supplemental = []
    profile = PREPARED / "supplemental_chrome_profile"
    profile.mkdir()

    for finding in mapping["supplemental"]:
        doc_id = finding["doc_id"]
        if doc_id in prepared_docs:
            stage_root = prepared_docs[doc_id]
            planned_root = planned_docs[doc_id]
            is_existing = False
        else:
            stage_root = PREPARED / f"supplemental_{doc_id}"
            stage_root.mkdir()
            planned_root = existing_doc_folder(doc_id)
            is_existing = True

        for item in finding["technology_files"]:
            source = ROOT / item["source"]
            suffix = ".p7s" if source.name.lower().endswith(".p7s") else source.suffix.lower()
            role = "Картка_після_реєстрації_АСДС" if suffix == ".html" else "Підпис_картки_після_реєстрації"
            date = "2026-02-25" if doc_id == "DOC_0070" else ("2026-05-27" if doc_id == "DOC_0076" else "2026-03-26")
            target = stage_root / f"{date}_{doc_id}__{role}{suffix}"
            shutil.copy2(source, target)
            rec = base.build_record(doc_id, source, target, planned_root / target.name, "КАРТКА_РУХУ" if suffix == ".html" else "ПІДПИС", role, finding["note"])
            manifest["files"].append(rec)
            if is_existing:
                existing_supplemental.append(rec)
            if suffix == ".html":
                pdf_target = target.with_suffix(".pdf")
                base.convert_html(target, pdf_target, profile)
                pdf_rec = base.build_record(doc_id, target, pdf_target, planned_root / pdf_target.name, "КАРТКА_РУХУ", role, "Робоча PDF-копія післяреєстраційної картки АСДС.", True)
                manifest["files"].append(pdf_rec)
                if is_existing:
                    existing_supplemental.append(pdf_rec)

    manifest["supplemental_files_existing"] = existing_supplemental

    package_doc = {
        "F9EC2780": "DOC_0070",
        "92241AE0": "DOC_0076",
        "9618B520": "DOC_0079",
        "ED10B110": "DOC_0077",
        "472C36A0": "DOC_0078",
        "09358B60": "DOC_0079",
    }
    for archive in manifest["archive_files"]:
        upper = archive["original_name"].upper()
        for marker, doc_id in package_doc.items():
            if marker in upper:
                archive["doc_id"] = doc_id
                archive["note"] = "Повний джерельний пакет; збережений без зміни складу."
                break

    base.MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    if profile.exists():
        shutil.rmtree(profile)
    print(json.dumps({
        "documents": len(manifest["documents"]),
        "files": len(manifest["files"]),
        "supplemental_existing": len(existing_supplemental),
        "archives": len(manifest["archive_files"]),
        "evidence": len(manifest["evidence"]),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
