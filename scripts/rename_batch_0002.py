from __future__ import annotations

import json
import re
import shutil
from datetime import datetime
from pathlib import Path, PurePosixPath


ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0002_manifest.json"

DOC_DATE = {
    "DOC_0006": "2026-05-15",
    "DOC_0007": "2026-05-27",
    "DOC_0008": "2026-06-29",
    "DOC_0009": "2026-07-02",
}
REG_DATE = {
    "DOC_0006": "2026-05-15",
    "DOC_0007": "2026-05-28",
    "DOC_0008": "2026-06-30",
    "DOC_0009": "2026-07-02",
}
SUBJECT = {
    "DOC_0006": "заява_про_виконавчі_листи",
    "DOC_0007": "припинення_повноважень_представника",
    "DOC_0008": "повторне_виключення_представника",
    "DOC_0009": "перевірка_видалення_представника",
}

MAIN = {
    "DOC_0006": "2026-05-15_Заява_виправлення_помилок_у_виконавчих_листах.pdf",
    "DOC_0007": "2026-05-27_Заява_припинення_повноважень_представника.pdf",
    "DOC_0008": "2026-06-29_Заява_виключення_представника_та_припинення_доступу.pdf",
    "DOC_0009": "2026-07-02_Супровідний_лист_перевірка_видалення_представника.html",
}

ARCHIVE = {
    "DOC_0006": "2026-05-15_Архів_заява_про_виконавчі_листи.zip",
    "DOC_0007": "2026-05-28_Архів_заява_про_припинення_повноважень_представника.zip",
    "DOC_0008": "2026-06-30_Архів_повторна_заява_про_виключення_представника.zip",
    "DOC_0009": "2026-07-02_Архів_супровідний_лист_про_видалення_представника.zip",
}

ATTACHMENTS = {
    "DOC_0006": {
        "20250131_6_754_207_25_Рішення Деснянського суду про відшкодування збитків.pdf":
            "2025-01-31_Рішення_відшкодування_збитків.pdf",
        "20250617_Постанова Києвський апеляційний суд на рішення від 31.01.2025.pdf":
            "2025-06-17_Постанова_апеляція_рішення_про_відшкодування_збитків.pdf",
        "20251021_6_754_253_25_Ухвала_ про відстрочку виконання рішення до 31.01.2026.pdf":
            "2025-10-21_Ухвала_відстрочка_виконання_до_31-01-2026.pdf",
        "20260129_Постанова Кїівський апеляційний суд на ухвалу про відстрочку від 21.10.2025.pdf":
            "2026-01-29_Постанова_апеляція_відстрочка_виконання.pdf",
        "ВЛ 109067,5.zip": "2026-02-19_Архів_виконавчий_лист_109067_50.zip",
        "ВЛ 7000.zip": "2026-02-20_Архів_виконавчий_лист_7000_00.zip",
        "ВЛ 2411,35.zip": "2026-02-20_Архів_виконавчий_лист_2411_35.zip",
        "протокол до ВЛ 2411,35.pdf": "2026-04-16_Протокол_КЕП_виконавчий_лист_2411_35.pdf",
        "протокол до ВЛ 109067,5.pdf": "2026-04-16_Протокол_КЕП_виконавчий_лист_109067_50.pdf",
        "протокол до ВЛ 7000.pdf": "2026-04-16_Протокол_КЕП_виконавчий_лист_7000_00.pdf",
        "Заява про видачу виконавчого листа велектронній формі (кабінет єСуд).pdf":
            "2026-02-01_Заява_видача_електронного_виконавчого_документа.pdf",
        "Заява про надання матеріалів справи для ознайомлення.pdf":
            "2026-03-26_Заява_ознайомлення_з_матеріалами_виконання.pdf",
        "Доказ надсилання копій .pdf": "2026-05-15_Доказ_надсилання_копій.pdf",
    },
    "DOC_0008": {
        "Договір Дивак Ткачук М.В. .pdf": "2026-06-29_Договір_підстава_колишнього_представництва.pdf",
        "PNG-зображення 3.png": "2026-06-29_Зображення_відображення_представника_в_ЄСІТС.png",
        "картка руху  Заява про надання доступу до технічного запису судового засідання через систему ВКЗ 25.06.2026.pdf":
            "2026-06-25_Картка_руху_доступ_до_технічного_запису_ВКЗ.pdf",
        "картка руху Зауваження до протоколу 24.06.2026.pdf":
            "2026-06-24_Картка_руху_зауваження_до_протоколу.pdf",
        "картка руху Ухвала 15.06.2026.pdf": "2026-06-15_Картка_руху_ухвала.pdf",
        "2026027_Виключення даних представника Дивака В.В. З матеріалів справи.pdf":
            "2026-05-27_Заява_припинення_повноважень_представника_дублікат.pdf",
    },
}

NESTED = {
    "ДОДАТОК_05": ("2026-02-19", "виконавчий_лист_109067_50"),
    "ДОДАТОК_06": ("2026-02-20", "виконавчий_лист_7000_00"),
    "ДОДАТОК_07": ("2026-02-20", "виконавчий_лист_2411_35"),
}


def safe_piece(value: str) -> str:
    value = value.replace("№", "")
    value = re.sub(r"[/\\()']", "_", value)
    value = re.sub(r"[<>:\"|?*]", "_", value)
    value = re.sub(r"\s+", "_", value)
    value = re.sub(r"_+", "_", value).strip("_. ")
    return value


def compound_suffix(name: str) -> str:
    lower = name.lower()
    if lower.endswith(".p7s.2"):
        return ".p7s.2"
    return Path(name).suffix.lower()


def nested_key(record: dict) -> str | None:
    for part in Path(record["final_path"]).parts:
        if part in NESTED:
            return part
        if part.startswith("ДОДАТОК_0") and "ВКЛАДЕНІ" in part:
            return part.split("__", 1)[0]
    return None


def desired_non_signature(record: dict) -> str:
    doc_id = record["doc_id"]
    original = record["original_name"]
    component = record["component"]
    old_suffix = compound_suffix(record["normalized_name"])

    if component == "ІНШЕ" and old_suffix == ".zip":
        return ARCHIVE[doc_id]
    if original in ATTACHMENTS.get(doc_id, {}):
        return ATTACHMENTS[doc_id][original]
    if component == "ОСНОВНИЙ":
        if record.get("generated"):
            return str(Path(MAIN[doc_id]).with_suffix(".pdf"))
        return MAIN[doc_id]
    if original == "Реєстраційна картка вхідного документу.html":
        return f"{REG_DATE[doc_id]}_Картка_реєстрації_{SUBJECT[doc_id]}.html"
    if record.get("generated") and component == "КАРТКА_РУХУ":
        return f"{REG_DATE[doc_id]}_Картка_реєстрації_{SUBJECT[doc_id]}.pdf"
    if component == "КАРТКА_РУХУ":
        return f"{REG_DATE[doc_id]}_Картка_руху_{SUBJECT[doc_id]}.pdf"
    if component == "ПРОТОКОЛ_КЕП":
        return f"{REG_DATE[doc_id]}_Протокол_КЕП_{SUBJECT[doc_id]}.pdf"

    key = nested_key(record)
    if key:
        date, subject = NESTED[key]
        return f"{date}_Виконавчий_лист_{subject.removeprefix('виконавчий_лист_')}{old_suffix}"

    if component == "ДОДАТОК":
        fallback = safe_piece(Path(PurePosixPath(original).name).stem)
        return f"{DOC_DATE[doc_id]}_Додаток_{fallback}{old_suffix}"
    raise ValueError(f"No naming rule for {doc_id}: {original}")


def signature_base_original(original: str) -> tuple[str, str]:
    lower = original.lower()
    if lower.endswith(".p7s.2"):
        return original[:-6], ".p7s.2"
    if lower.endswith(".p7s"):
        return original[:-4], ".p7s"
    raise ValueError(original)


def main() -> None:
    data = json.loads(MANIFEST.read_text(encoding="utf-8"))
    if len(data["files"]) != 80:
        raise ValueError(f"Expected 80 records, found {len(data['files'])}")

    content_names: dict[tuple[str, str], str] = {}
    desired: list[tuple[dict, Path, Path]] = []

    for record in data["files"]:
        if record["component"] == "ПІДПИС":
            continue
        name = desired_non_signature(record)
        content_names[(record["doc_id"], record["original_name"])] = name

    for record in data["files"]:
        source = Path(record["final_path"])
        if not source.exists():
            raise FileNotFoundError(source)
        if record["component"] != "ПІДПИС":
            name = content_names[(record["doc_id"], record["original_name"])]
        else:
            base_original, signature_suffix = signature_base_original(record["original_name"])
            name = content_names.get((record["doc_id"], base_original))
            if name is None:
                key = nested_key(record)
                if not key:
                    raise KeyError(f"Cannot link signature: {record['original_name']}")
                date, subject = NESTED[key]
                name = f"{date}_Виконавчий_лист_{subject.removeprefix('виконавчий_лист_')}.html"
            name = name + signature_suffix
        suffix = compound_suffix(name)
        base = name[:-len(suffix)] if suffix else name
        name = safe_piece(base) + suffix
        target = source.with_name(name)
        desired.append((record, source, target))

    targets = [target for _, _, target in desired]
    if len({str(path).casefold() for path in targets}) != len(targets):
        duplicates = [str(path) for path in targets if targets.count(path) > 1]
        raise FileExistsError("Duplicate targets:\n" + "\n".join(duplicates))
    occupied = [str(target) for _, source, target in desired if target != source and target.exists()]
    if occupied:
        raise FileExistsError("Occupied targets:\n" + "\n".join(occupied))

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = MANIFEST.with_name(f"BATCH_0002_manifest__до_перейменування__{stamp}.json")
    shutil.copy2(MANIFEST, backup)

    log: list[dict] = []
    for record, source, target in desired:
        if source != target:
            source.rename(target)
        record["normalized_name"] = target.name
        record["final_path"] = str(target)
        record["relative_path"] = str(target.relative_to(ROOT)).replace("/", "\\")
        record["extension"] = compound_suffix(target.name)
        log.append({"from": source.name, "to": target.name, "doc_id": record["doc_id"]})

    data["renamed_at"] = datetime.now().isoformat(timespec="seconds")
    data["naming_rule"] = "дата_назва документа_коротко про що"
    MANIFEST.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    log_path = MANIFEST.with_name("BATCH_0002_rename_log.json")
    log_path.write_text(json.dumps(log, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"renamed": len(log), "manifest_backup": backup.name}, ensure_ascii=False))


if __name__ == "__main__":
    main()
