from __future__ import annotations

import importlib.util
import json
import shutil
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "22-ц_824_9360_2025"
SOURCE_MAP = ROOT / "tmp" / "processing_queue" / "22-ц_824_9360_2025" / "main_attachment_map.json"
COMPAT_MAP = ROOT / "tmp" / "processing_queue" / "22-ц_824_9360_2025" / "main_attachment_map_compat.json"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0005_PREPARED"
INPUT_STAGE = ROOT / "tmp" / "finalize" / "BATCH_0005_INPUT"


DOC_META = {
    "DOC_0044": {
        "date": "2025-03-18", "incoming": "2025-03-19T04:26:00", "number": "б/н",
        "title": "Протокол автоматизованого розподілу справи", "short": "визначення_складу_суду",
        "flow": "Від суду", "type": "Протокол",
        "summary": "Автоматизованим розподілом визначено колегію Київського апеляційного суду: головуючий Приходько К.П., судді Журба С.О. та Писана Т.О.",
        "classification": "Технологічний", "verification": "not_verifiable",
        "next_action": "Використовувати як доказ первинного визначення складу суду апеляційної інстанції.",
    },
    "DOC_0045": {
        "date": "2025-03-19", "incoming": "2025-03-20T04:12:00", "number": "б/н",
        "title": "Ухвала про витребування матеріалів справи", "short": "витребування_справи_з_першої_інстанції",
        "flow": "Від суду", "type": "Ухвала",
        "summary": "Київський апеляційний суд витребував із Деснянського районного суду матеріали справи №754/3701/24 для розгляду апеляційної скарги.",
        "classification": "Процесуальний", "verification": "not_verifiable",
        "next_action": "Пов’язати з фактичним надходженням матеріалів 25.03.2025.",
    },
    "DOC_0046": {
        "date": "2025-03-25", "incoming": "2025-03-29T05:12:00", "number": "37681",
        "title": "Надходження матеріалів справи з суду першої інстанції", "short": "матеріали_надійшли_до_апеляції",
        "flow": "Від суду", "type": "Картка руху",
        "summary": "Карткою руху зафіксовано надходження до Київського апеляційного суду матеріалів справи №754/3701/24 із суду першої інстанції.",
        "classification": "Технологічний", "verification": "not_verifiable",
        "next_action": "Враховувати як підтвердження виконання ухвали про витребування матеріалів.",
    },
    "DOC_0047": {
        "date": "2025-04-01", "incoming": "2025-04-02T03:55:00", "number": "б/н",
        "title": "Ухвала про відкриття апеляційного провадження", "short": "відкриття_апеляційного_провадження",
        "flow": "Від суду", "type": "Ухвала",
        "summary": "Київський апеляційний суд відкрив апеляційне провадження за скаргою на рішення від 31.01.2025.",
        "classification": "Процесуальний", "verification": "not_verifiable",
        "next_action": "Пов’язати з ухвалою про призначення апеляційної скарги до розгляду.",
    },
    "DOC_0048": {
        "date": "2025-04-01", "incoming": "2025-04-02T03:55:00", "number": "б/н",
        "title": "Ухвала про призначення апеляційної скарги до розгляду", "short": "засідання_29_05_2025_12_45",
        "flow": "Від суду", "type": "Ухвала",
        "summary": "Апеляційну скаргу призначено до розгляду на 29.05.2025 о 12:45 у Київському апеляційному суді.",
        "classification": "Процесуальний", "verification": "not_verifiable",
        "next_action": "Зіставити з подальшим перенесенням судового засідання.",
    },
    "DOC_0049": {
        "date": "2025-04-29", "incoming": "2025-04-29T00:00:00", "number": "б/н",
        "title": "Перенесення судового засідання в апеляційній інстанції", "short": "засідання_перенесено",
        "flow": "Від суду", "type": "Картка руху",
        "summary": "Карткою руху зафіксовано перенесення судового засідання в апеляційному провадженні.",
        "classification": "Технологічний", "verification": "not_verifiable",
        "next_action": "Уточнити нову дату засідання за наступними документами провадження.",
    },
    "DOC_0050": {
        "date": "2025-06-17", "incoming": "2025-06-23T16:33:47", "number": "б/н",
        "title": "Постанова Київського апеляційного суду", "short": "рішення_залишено_без_змін",
        "flow": "Від суду", "type": "Постанова",
        "summary": "Київський апеляційний суд залишив рішення Деснянського районного суду від 31.01.2025 без змін, а апеляційну скаргу — без задоволення.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Враховувати як остаточний результат апеляційного перегляду та підставу для виконання рішення.",
    },
    "DOC_0051": {
        "date": "2026-02-01", "incoming": "2026-02-02T14:20:00", "number": "б/н",
        "title": "Заява про видачу виконавчого документа", "short": "видача_виконавчого_документа",
        "flow": "Мій документ", "type": "Заява",
        "summary": "Стягувач звернувся до Київського апеляційного суду із заявою про видачу виконавчого документа. Картка руху містить сім додатків.",
        "classification": "Процесуальний", "verification": "match",
        "next_action": "Перевірити результат розгляду заяви та фактичну видачу виконавчого документа.",
    },
}


def load_base_module():
    spec = importlib.util.spec_from_file_location("batch4_prep", ROOT / "scripts" / "prepare_batch_0004_files.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def safe_extract_attachment(source: Path) -> tuple[Path, Path]:
    if INPUT_STAGE.exists():
        shutil.rmtree(INPUT_STAGE)
    INPUT_STAGE.mkdir(parents=True)
    with zipfile.ZipFile(source) as archive:
        for info in archive.infolist():
            target = (INPUT_STAGE / info.filename).resolve()
            if INPUT_STAGE.resolve() not in target.parents:
                raise RuntimeError("Небезпечний шлях у вкладеному ZIP")
            if not info.is_dir():
                target.parent.mkdir(parents=True, exist_ok=True)
                with archive.open(info) as src, target.open("wb") as dst:
                    shutil.copyfileobj(src, dst)
    html = next(INPUT_STAGE.rglob("*.html"))
    signature = next(INPUT_STAGE.rglob("*.p7s"))
    return html, signature


def main() -> None:
    mapping = json.loads(SOURCE_MAP.read_text(encoding="utf-8"))
    if mapping.get("ambiguities"):
        raise RuntimeError("Карта містить неоднозначності")

    postanova = next(item for item in mapping["documents"] if item["doc_id"] == "DOC_0050")
    original = ROOT / postanova["main"]["source"] if isinstance(postanova["main"], list) else ROOT / postanova["main"]["source"]
    copied = INBOX / "01_ВІД_СУДУ" / "2025-06-17_Постанова Київського апеляційного суду.pdf"
    if not copied.exists():
        shutil.copy2(original, copied)

    compat_docs = []
    for item in mapping["documents"]:
        main_record = item["main"] if isinstance(item["main"], dict) else item["main"][0]
        attachments = list(item["attachments"])
        technology = list(item["technology_files"])
        if item["doc_id"] == "DOC_0050":
            main_record = {"source": str(copied.relative_to(ROOT)), "name": copied.name}
        if item["doc_id"] == "DOC_0051":
            nested = next(record for record in attachments if record["name"].lower().endswith(".zip"))
            html, signature = safe_extract_attachment(ROOT / nested["source"])
            attachments = [record for record in attachments if record is not nested]
            attachments.append({"source": str(html.relative_to(ROOT)), "name": html.name})
            technology.append({"source": str(signature.relative_to(ROOT)), "name": signature.name})
        compat_docs.append({
            "doc_id": item["doc_id"], "title": item["title"],
            "main": [main_record], "attachments": attachments,
            "attachments_expected": 7 if item["doc_id"] == "DOC_0051" else 0,
            "technology_files": technology,
        })
    COMPAT_MAP.write_text(json.dumps({"documents": compat_docs, "ambiguities": []}, ensure_ascii=False, indent=2), encoding="utf-8")

    base = load_base_module()
    base.INBOX = INBOX
    base.MAP_FILE = COMPAT_MAP
    base.PREPARED = PREPARED
    base.PREPARED_DOCS = PREPARED / "documents"
    base.PREPARED_RAW = PREPARED / "raw_archives"
    base.PREPARED_EVIDENCE = PREPARED / "evidence"
    base.MANIFEST = PREPARED / "BATCH_0005_manifest_draft.json"
    base.FINAL_DOC_ROOT = ROOT / "02_РОЗПАКОВАНО" / "22-ц_824_9360_2025"
    base.FINAL_RAW_ROOT = ROOT / "01_ОПРАЦЬОВАНО" / "22-ц_824_9360_2025" / "ДЖЕРЕЛЬНІ_ПАКЕТИ"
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
    manifest["batch_id"] = "BATCH_0005"
    manifest["proceeding"] = "22-ц/824/9360/2025"
    for evidence in manifest["evidence"]:
        evidence["planned_relative"] = str((ROOT / "01_ОПРАЦЬОВАНО" / "22-ц_824_9360_2025" / "00_ДОКАЗИ" / evidence["normalized_name"]).relative_to(ROOT))
    base.MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")


if __name__ == "__main__":
    main()
