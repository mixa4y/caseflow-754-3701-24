from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
STAGING = ROOT / "tmp" / "staging" / "2_754_207_25" / "BATCH_0003_FULL"
MANIFEST = STAGING / "staging_manifest.json"
TEXT_INDEX = STAGING / "text" / "text_index.json"
REGISTER = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
CATALOG = STAGING / "logical_catalog.json"
SUMMARY_TASKS = ROOT / "tmp" / "summary_agent" / "batch_0003_tasks.json"


DEFINITIONS = [
    {
        "doc_id": "DOC_0010", "packages": ["COURT_0001"], "main_package": "COURT_0001",
        "main_entry": "Судова повістка про виклик в суд.html", "document_date": "2024-03-20",
        "incoming_date": "2024-03-21", "number": None,
        "title": "Судова повістка позивачу на 14.05.2024", "type": "Лист",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Судова_повістка_позивачу_на_14-05-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0011", "packages": ["COURT_0002"], "main_package": "COURT_0002",
        "main_entry": "Судова повістка про виклик в суд.html", "document_date": "2024-03-20",
        "incoming_date": "2024-03-21", "number": None,
        "title": "Судова повістка представнику позивача на 14.05.2024", "type": "Лист",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Судова_повістка_представнику_позивача_на_14-05-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0012", "packages": ["COURT_0003"], "main_package": "COURT_0003",
        "main_entry": "про відкладення судового розгляду.pdf", "document_date": "2024-05-13",
        "incoming_date": "2024-05-13", "number": "21674/24-Вх",
        "title": "Заява представника відповідача про відкладення судового засідання", "type": "Заява",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Заява_про_відкладення_судового_засідання", "expected_attachments": 7,
    },
    {
        "doc_id": "DOC_0013", "packages": ["COURT_0004"], "main_package": "COURT_0004",
        "main_entry": "Судова повістка про виклик в суд.html", "document_date": "2024-05-14",
        "incoming_date": "2024-05-14", "number": None,
        "title": "Судова повістка відповідачу на 18.06.2024", "type": "Лист",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Судова_повістка_відповідачу_на_18-06-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0014", "packages": ["COURT_0005"], "main_package": "COURT_0005",
        "main_entry": "Судова повістка про виклик в суд.html", "document_date": "2024-05-14",
        "incoming_date": "2024-05-14", "number": None,
        "title": "Судова повістка представнику відповідача на 18.06.2024", "type": "Лист",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Судова_повістка_представнику_відповідача_на_18-06-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0015", "packages": ["COURT_0006"], "main_package": "COURT_0006",
        "main_entry": "Внесення дат слухання.html", "document_date": "2024-05-14",
        "incoming_date": "2024-05-14", "number": None,
        "title": "Внесення дати підготовчого засідання 18.06.2024", "type": "Інше",
        "classification": "Технологічний", "stream": "Від суду",
        "slug": "Внесення_дати_підготовчого_засідання_18-06-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0016", "packages": ["COURT_0007"], "main_package": "COURT_0007",
        "main_entry": "Протокол судового засідання підсистеми ВКЗ.html", "document_date": "2024-05-14",
        "incoming_date": "2024-05-14", "number": "2861253",
        "title": "Протокол судового засідання ВКЗ від 14.05.2024", "type": "Інше",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Протокол_судового_засідання_ВКЗ_14-05-2024", "expected_attachments": 0,
        "primary_proceeding": "2/754/2724/24", "cabinet_proceeding": "2/754/207/25",
    },
    {
        "doc_id": "DOC_0017", "packages": ["COURT_0008"], "main_package": "COURT_0008",
        "main_entry": "про проведення судового засідання в режимі відеоконференції.pdf",
        "document_date": "2024-06-13", "incoming_date": "2024-06-14", "number": "27242/24-Вх",
        "title": "Заява представника відповідача про участь у засіданні в режимі відеоконференції",
        "type": "Заява", "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Заява_про_участь_у_засіданні_в_режимі_відеоконференції", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0018", "packages": ["COURT_0009"], "main_package": "COURT_0009",
        "main_entry": "Ухвала.html", "document_date": "2024-06-14", "incoming_date": "2024-06-14",
        "number": None, "title": "Ухвала щодо участі представника відповідача в режимі відеоконференції",
        "type": "Ухвала", "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Ухвала_щодо_участі_у_засіданні_в_режимі_відеоконференції", "expected_attachments": 0,
        "primary_proceeding": "2/754/2724/24", "cabinet_proceeding": "2/754/207/25",
    },
    {
        "doc_id": "DOC_0019", "packages": ["COURT_0010"], "main_package": "COURT_0010",
        "main_entry": "Судова повістка про виклик в суд.html", "document_date": "2024-06-20",
        "incoming_date": "2024-06-20", "number": None,
        "title": "Судова повістка свідку на 09.09.2024", "type": "Лист",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Судова_повістка_свідку_на_09-09-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0020", "packages": ["COURT_0011"], "main_package": "COURT_0011",
        "main_entry": "Внесення дат слухання.html", "document_date": "2024-09-10",
        "incoming_date": "2024-09-10", "number": None,
        "title": "Внесення дати судового розгляду 28.10.2024", "type": "Інше",
        "classification": "Технологічний", "stream": "Від суду",
        "slug": "Внесення_дати_судового_розгляду_28-10-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0021", "packages": ["COURT_0012", "COURT_0013"], "main_package": "COURT_0013",
        "main_entry": "Внесення дат слухання.html", "document_date": "2024-10-28",
        "incoming_date": "2024-10-28", "number": None,
        "title": "Внесення дати судового розгляду 13.11.2024", "type": "Інше",
        "classification": "Технологічний", "stream": "Від суду",
        "slug": "Внесення_дати_судового_розгляду_13-11-2024", "expected_attachments": 0,
        "duplicate_source_packages": True,
    },
    {
        "doc_id": "DOC_0022", "packages": ["COURT_0014"], "main_package": "COURT_0014",
        "main_entry": "Судова повістка про виклик в суд.html", "document_date": "2024-10-28",
        "incoming_date": "2024-10-28", "number": None,
        "title": "Судова повістка свідку на 13.11.2024", "type": "Лист",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Судова_повістка_свідку_на_13-11-2024", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0023", "packages": ["COURT_0015"], "main_package": "COURT_0015",
        "main_entry": "Протокол судового засідання підсистеми ВКЗ.html", "document_date": "2024-10-28",
        "incoming_date": "2024-10-29", "number": "3542861",
        "title": "Протокол судового засідання ВКЗ від 28.10.2024", "type": "Інше",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Протокол_судового_засідання_ВКЗ_28-10-2024", "expected_attachments": 0,
        "primary_proceeding": "2/754/2724/24", "cabinet_proceeding": "2/754/207/25",
    },
    {
        "doc_id": "DOC_0024", "packages": ["COURT_0016"], "main_package": "COURT_0016",
        "main_entry": "Протокол судового засідання підсистеми ВКЗ.html", "document_date": "2024-12-17",
        "incoming_date": "2024-12-18", "number": "3795947",
        "title": "Протокол судового засідання ВКЗ від 17.12.2024", "type": "Інше",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Протокол_судового_засідання_ВКЗ_17-12-2024", "expected_attachments": 0,
        "primary_proceeding": "2/754/2724/24", "cabinet_proceeding": "2/754/207/25",
    },
    {
        "doc_id": "DOC_0025", "packages": ["COURT_0017"], "main_package": "COURT_0017",
        "main_entry": "Рішення.html", "document_date": "2025-01-31", "incoming_date": "2025-02-14",
        "number": "125102170", "title": "Рішення про часткове задоволення позову щодо відшкодування збитків",
        "type": "Рішення", "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Рішення_часткове_задоволення_позову_про_відшкодування_збитків", "expected_attachments": 1,
    },
    {
        "doc_id": "DOC_0026", "packages": ["COURT_0018"], "main_package": "COURT_0018",
        "main_entry": "Протокол судового засідання підсистеми ВКЗ.html", "document_date": "2025-01-31",
        "incoming_date": "2025-01-31", "number": "3980957",
        "title": "Протокол судового засідання ВКЗ від 30.01.2025", "type": "Інше",
        "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Протокол_судового_засідання_ВКЗ_30-01-2025", "expected_attachments": 0,
        "date_note": "У тексті протоколу зазначено 30.01.2025, у картці руху та протоколі КЕП — 31.01.2025.",
    },
    {
        "doc_id": "DOC_0027", "packages": ["COURT_0019", "MINE_0001"], "main_package": "MINE_0001",
        "main_entry": "Заява про видачу виконавчого листа.pdf", "document_date": "2025-08-09",
        "incoming_date": "2025-08-09", "registration_date": "2025-08-11", "number": "40132/25-Вх",
        "title": "Заява про видачу виконавчого листа", "type": "Заява",
        "classification": "Процесуальний", "stream": "Мій документ",
        "slug": "Заява_про_видачу_виконавчого_листа", "expected_attachments": 8,
    },
    {
        "doc_id": "DOC_0028", "packages": ["COURT_0020", "MINE_0005"], "main_package": "MINE_0005",
        "main_entry": "Заява про видачу виконавчого листа велектронній формі (кабінет єСуд).pdf",
        "document_date": "2026-02-01", "incoming_date": "2026-02-01", "registration_date": "2026-02-02",
        "number": "2026020/1; 5267/26-Вх", "title": "Заява про видачу виконавчого листа в електронній формі",
        "type": "Заява", "classification": "Процесуальний", "stream": "Мій документ",
        "slug": "Заява_про_видачу_виконавчого_листа_в_електронній_формі", "expected_attachments": 5,
    },
    {
        "doc_id": "DOC_0029", "packages": ["COURT_0021"], "main_package": "COURT_0021",
        "main_entry": "Виконавчий лист.html", "document_date": "2026-02-19", "incoming_date": "2026-02-22",
        "number": None, "title": "Виконавчий лист на стягнення 109 067,50 грн",
        "type": "Виконавчий документ", "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Виконавчий_лист_стягнення_109067_50_грн", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0030", "packages": ["COURT_0022"], "main_package": "COURT_0022",
        "main_entry": "Виконавчий лист.html", "document_date": "2026-02-20", "incoming_date": "2026-02-22",
        "number": None, "title": "Виконавчий лист на стягнення 2 411,35 грн",
        "type": "Виконавчий документ", "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Виконавчий_лист_стягнення_2411_35_грн", "expected_attachments": 0,
    },
    {
        "doc_id": "DOC_0031", "packages": ["COURT_0023"], "main_package": "COURT_0023",
        "main_entry": "Виконавчий лист.html", "document_date": "2026-02-20", "incoming_date": "2026-02-22",
        "number": None, "title": "Виконавчий лист на стягнення 7 000,00 грн",
        "type": "Виконавчий документ", "classification": "Процесуальний", "stream": "Від суду",
        "slug": "Виконавчий_лист_стягнення_7000_00_грн", "expected_attachments": 0,
    },
]

EXISTING_SUPPLEMENTS = [
    {"doc_id": "DOC_0006", "packages": ["MINE_0002"]},
    {"doc_id": "DOC_0007", "packages": ["MINE_0003"]},
    {"doc_id": "DOC_0008", "packages": ["MINE_0004"]},
]


def main() -> None:
    staging = json.loads(MANIFEST.read_text(encoding="utf-8"))
    text_index = json.loads(TEXT_INDEX.read_text(encoding="utf-8"))
    package_map = {item["package_id"]: item for item in staging["packages"]}
    text_map = {
        (item["package_id"], item["entry"]): item for item in text_index["records"]
    }

    workbook = load_workbook(REGISTER, read_only=False, data_only=False)
    sheet = workbook["Документи"]
    existing_doc_ids = {
        str(sheet.cell(row, 1).value)
        for row in range(2, sheet.max_row + 1)
        if sheet.cell(row, 1).value
    }
    workbook.close()
    new_ids = {item["doc_id"] for item in DEFINITIONS}
    overlap = existing_doc_ids & new_ids
    if overlap:
        raise ValueError(f"DOC_ID already exists: {sorted(overlap)}")

    catalog_docs: list[dict] = []
    summary_items: list[dict] = []
    for definition in DEFINITIONS:
        for package_id in definition["packages"]:
            if package_id not in package_map:
                raise KeyError(package_id)
        key = (definition["main_package"], definition["main_entry"])
        if key not in text_map:
            raise KeyError(key)
        text_record = text_map[key]
        main_source = str((ROOT / text_record["staged_relative"]).resolve())
        evidence = [
            str((ROOT / record["staged_relative"]).resolve())
            for package_id in definition["packages"]
            for record in package_map[package_id]["records"]
            if record.get("staged_relative")
        ]
        item = dict(definition)
        item["main_source_path"] = main_source
        item["main_sha256"] = text_record.get("sha256")
        item["evidence_paths"] = evidence
        item["proceeding"] = "2/754/207/25"
        catalog_docs.append(item)
        summary_items.append(
            {
                "doc_id": item["doc_id"],
                "source_path": main_source,
                "evidence_paths": evidence,
                "title": item["title"],
                "document_date": item["document_date"],
                "classification": item["classification"],
            }
        )

    catalog = {
        "schema_version": 1,
        "batch_id": "BATCH_0003",
        "proceeding": "2/754/207/25",
        "documents": catalog_docs,
        "existing_document_supplements": EXISTING_SUPPLEMENTS,
    }
    CATALOG.write_text(json.dumps(catalog, ensure_ascii=False, indent=2), encoding="utf-8")
    SUMMARY_TASKS.parent.mkdir(parents=True, exist_ok=True)
    SUMMARY_TASKS.write_text(
        json.dumps({"schema_version": 1, "items": summary_items}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(
        json.dumps(
            {
                "catalog": str(CATALOG),
                "new_documents": len(catalog_docs),
                "summary_tasks": len(summary_items),
                "supplemented_existing_documents": len(EXISTING_SUPPLEMENTS),
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
