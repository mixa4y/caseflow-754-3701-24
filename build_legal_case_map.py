#!/usr/bin/env python3
"""Build the autonomous evidence map for case 754/3701/24.

The generator is intentionally self-contained: it reads the live XLSX register
with Python's standard library, audits local files, builds map-data.json and
embeds the same data into two network-free HTML files.
"""

from __future__ import annotations

import argparse
import hashlib
import html
import json
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import quote
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parent
REGISTER_PATH = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
OUTPUT_DIR = ROOT / "output" / "legal-case-map"
CACHE_PATH = ROOT / "tmp" / "legal_case_map" / "hash_inventory_cache.json"

CANONICAL_PROCEEDINGS = [
    "2/754/207/25",
    "22-ц/824/9360/2025",
    "6/754/253/25",
    "22-ц/824/4576/2026",
    "6/754/166/26",
    "6/754/150/26",
    "2-во/754/141/26",
    "22-ц/824/9925/2026",
]

FOLDER_KEYS = {
    "2/754/207/25": "2_754_207_25",
    "22-ц/824/9360/2025": "22-ц_824_9360_2025",
    "6/754/253/25": "6_754_253_25",
    "22-ц/824/4576/2026": "22-ц_824_4576_2026",
    "6/754/166/26": "6_754_166_26",
    "6/754/150/26": "6_754_150_26",
    "2-во/754/141/26": "2-во_754_141_26",
    "22-ц/824/9925/2026": "22-ц_824_9925_2026",
}

KEY_DOCUMENT_IDS = {
    "DOC_0001", "DOC_0002", "DOC_0003", "DOC_0025", "DOC_0029",
    "DOC_0030", "DOC_0031", "DOC_0033", "DOC_0034", "DOC_0035",
    "DOC_0043", "DOC_0047", "DOC_0050", "DOC_0052", "DOC_0058",
    "DOC_0061", "DOC_0067", "DOC_0070", "DOC_0072", "DOC_0078",
    "DOC_0080", "DOC_0091", "DOC_0097", "DOC_0100", "DOC_0102",
    "DOC_0106", "DOC_0108", "DOC_0109", "DOC_0110", "DOC_0111",
}

MANUAL_FORMATS = {
    ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff",
    ".heic", ".zip", ".rar", ".7z", ".p7s", ".p7s.2", ".m4a",
    ".mp3", ".wav", ".mp4", ".mov", ".avi", ".mkv", ".2", ".3",
}

CLASSIFICATION_LABELS = {
    "confirmed_fact": "Підтверджений факт",
    "user_position": "Позиція користувача",
    "other_party_position": "Позиція іншої сторони",
    "contradiction": "Суперечність",
    "needs_verification": "Потребує перевірки",
    "possible_violation": "Можливе порушення",
    "legal_conclusion": "Правовий висновок",
}


def proceeding_id(number: str) -> str:
    normalized = number.lower().replace("№", "")
    normalized = normalized.replace("-ц", "c").replace("-во", "vo")
    normalized = re.sub(r"[^0-9a-zа-яіїєґ]+", "-", normalized, flags=re.I)
    return "proc-" + normalized.strip("-")


PROC_IDS = {number: proceeding_id(number) for number in CANONICAL_PROCEEDINGS}


def normalize_proceeding(value: Any) -> str:
    text = str(value or "").strip().replace("№", "")
    text = re.sub(r"\s+", "", text)
    for canonical, folder in FOLDER_KEYS.items():
        candidates = {
            canonical.lower(),
            folder.lower(),
            canonical.lower().replace("/", "_"),
            canonical.lower().replace("/", "-"),
        }
        if text.lower() in candidates:
            return canonical
    return text


def column_index(cell_ref: str) -> int:
    letters = re.match(r"[A-Z]+", cell_ref.upper())
    if not letters:
        return 0
    value = 0
    for char in letters.group(0):
        value = value * 26 + ord(char) - 64
    return value - 1


def xlsx_value(cell: ET.Element, shared_strings: list[str], ns: dict[str, str]) -> Any:
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.findall(".//m:t", ns))
    value_node = cell.find("m:v", ns)
    if value_node is None:
        return None
    raw = value_node.text or ""
    if cell_type == "s":
        try:
            return shared_strings[int(raw)]
        except (ValueError, IndexError):
            return raw
    if cell_type in {"str", "e"}:
        return raw
    if cell_type == "b":
        return raw == "1"
    try:
        number = float(raw)
        return int(number) if number.is_integer() else number
    except ValueError:
        return raw


def read_xlsx_sheets(path: Path, wanted: Iterable[str]) -> dict[str, list[list[Any]]]:
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pkg_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns = {"m": main_ns, "r": rel_ns}
    wanted_set = set(wanted)
    result: dict[str, list[list[Any]]] = {}

    with zipfile.ZipFile(path) as archive:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in root.findall(f"{{{main_ns}}}si"):
                shared_strings.append(
                    "".join(node.text or "" for node in item.iter(f"{{{main_ns}}}t"))
                )

        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        rel_targets = {
            rel.get("Id"): rel.get("Target", "")
            for rel in relationships.findall(f"{{{pkg_rel_ns}}}Relationship")
        }

        for sheet in workbook.findall("m:sheets/m:sheet", ns):
            name = sheet.get("name", "")
            if name not in wanted_set:
                continue
            rel_id = sheet.get(f"{{{rel_ns}}}id")
            target = rel_targets.get(rel_id, "")
            if target.startswith("/"):
                xml_path = target.lstrip("/")
            else:
                xml_path = "xl/" + target.lstrip("/")
            worksheet = ET.fromstring(archive.read(xml_path))
            rows: list[list[Any]] = []
            for row in worksheet.findall(".//m:sheetData/m:row", ns):
                values: dict[int, Any] = {}
                for cell in row.findall("m:c", ns):
                    values[column_index(cell.get("r", "A1"))] = xlsx_value(
                        cell, shared_strings, ns
                    )
                if values:
                    width = max(values) + 1
                    rows.append([values.get(index) for index in range(width)])
                else:
                    rows.append([])
            max_width = max((len(row) for row in rows), default=0)
            result[name] = [row + [None] * (max_width - len(row)) for row in rows]

    missing = wanted_set.difference(result)
    if missing:
        raise RuntimeError(f"У реєстрі відсутні аркуші: {', '.join(sorted(missing))}")
    return result


def rows_as_dicts(rows: list[list[Any]]) -> list[dict[str, Any]]:
    if not rows:
        return []
    headers = [str(value or "").strip() for value in rows[0]]
    output: list[dict[str, Any]] = []
    for row in rows[1:]:
        record = {headers[i]: row[i] if i < len(row) else None for i in range(len(headers))}
        if any(value not in (None, "") for value in record.values()):
            output.append(record)
    return output


def excel_datetime(value: Any, include_time: bool = False) -> str | None:
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        converted = datetime(1899, 12, 30) + timedelta(days=float(value))
        if include_time and (converted.hour or converted.minute or converted.second):
            return converted.isoformat(timespec="seconds")
        return converted.date().isoformat()
    text = str(value).strip()
    return text or None


def clean(value: Any) -> Any:
    if value in (None, "", "#NAME?", "#VALUE!", "#REF!"):
        return None
    return value


def relpath(path_value: Any) -> str | None:
    if not path_value:
        return None
    path = Path(str(path_value))
    try:
        return path.resolve().relative_to(ROOT.resolve()).as_posix()
    except (ValueError, OSError):
        text = str(path_value).replace("\\", "/")
        return text


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def audit_local_files(skip_hash: bool = False) -> dict[str, Any]:
    roots = [ROOT / "01_ОПРАЦЬОВАНО", ROOT / "02_РОЗПАКОВАНО"]
    paths = sorted(path for base in roots for path in base.rglob("*") if path.is_file())
    extension_counts = Counter(path.suffix.lower() or "[без розширення]" for path in paths)
    total_bytes = sum(path.stat().st_size for path in paths)
    if skip_hash:
        return {
            "actualFileCount": len(paths),
            "actualUniqueSha256": None,
            "actualDuplicateRows": None,
            "actualBytes": total_bytes,
            "extensionCounts": dict(sorted(extension_counts.items())),
            "hashAuditSkipped": True,
            "hashes": {},
        }

    CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
    try:
        cache = json.loads(CACHE_PATH.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        cache = {}

    hashes: dict[str, str] = {}
    pending: list[tuple[Path, str, int, int]] = []
    new_cache: dict[str, Any] = {}
    for path in paths:
        relative = path.relative_to(ROOT).as_posix()
        stat = path.stat()
        cached = cache.get(relative)
        if cached and cached.get("size") == stat.st_size and cached.get("mtimeNs") == stat.st_mtime_ns:
            hashes[relative] = cached["sha256"]
            new_cache[relative] = cached
        else:
            pending.append((path, relative, stat.st_size, stat.st_mtime_ns))

    def compute(item: tuple[Path, str, int, int]) -> tuple[str, int, int, str]:
        path, relative, size, mtime_ns = item
        return relative, size, mtime_ns, sha256_file(path)

    if pending:
        with ThreadPoolExecutor(max_workers=min(4, max(1, os.cpu_count() or 1))) as pool:
            for relative, size, mtime_ns, digest in pool.map(compute, pending):
                hashes[relative] = digest
                new_cache[relative] = {"size": size, "mtimeNs": mtime_ns, "sha256": digest}

    CACHE_PATH.write_text(
        json.dumps(new_cache, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )
    unique_hashes = len(set(hashes.values()))
    return {
        "actualFileCount": len(paths),
        "actualUniqueSha256": unique_hashes,
        "actualDuplicateRows": len(paths) - unique_hashes,
        "actualBytes": total_bytes,
        "extensionCounts": dict(sorted(extension_counts.items())),
        "hashAuditSkipped": False,
        "hashes": hashes,
    }


def document_classification(stream: str | None, verification: str | None) -> str:
    verification = str(verification or "").lower()
    if verification == "mismatch":
        return "contradiction"
    if verification == "not_verifiable":
        return "needs_verification"
    if "мій" in str(stream or "").lower():
        return "user_position"
    return "confirmed_fact"


def status_list(*values: Any) -> list[str]:
    return list(dict.fromkeys(str(value) for value in values if clean(value)))


def build_file_objects(file_rows: list[dict[str, Any]], local_hashes: dict[str, str]) -> tuple[list[dict[str, Any]], dict[str, list[dict[str, Any]]], dict[str, Any]]:
    files: list[dict[str, Any]] = []
    files_by_doc: dict[str, list[dict[str, Any]]] = defaultdict(list)
    hash_groups: dict[str, list[str]] = defaultdict(list)
    registered_paths: set[str] = set()
    mismatches: list[str] = []
    missing_paths: list[str] = []

    raw_names_by_doc: dict[str, set[str]] = defaultdict(set)
    for row in file_rows:
        doc_id = str(row.get("ID документа") or "")
        raw_names_by_doc[doc_id].add(str(row.get("Оригінальна назва") or "").casefold())

    p7s_rows = 0
    p7s_paired = 0
    for row in file_rows:
        file_id = str(row.get("ID файла") or "")
        doc_id = str(row.get("ID документа") or "")
        relative = relpath(row.get("Повний локальний шлях") or row.get("Відносний шлях"))
        extension = str(row.get("Розширення") or Path(relative or "").suffix).lower()
        sha = str(row.get("SHA-256") or "").upper() or None
        component = str(row.get("Компонент") or "ІНШЕ")
        original_name = str(row.get("Оригінальна назва") or row.get("Нормалізована назва") or file_id)
        is_signature = component == "ПІДПИС" or extension.startswith(".p7s")
        signature_for = None
        if is_signature:
            p7s_rows += 1
            signature_for = re.sub(r"\.p7s(?:\.\d+)?$", "", original_name, flags=re.I)
            if signature_for.casefold() in raw_names_by_doc[doc_id]:
                p7s_paired += 1
        if relative:
            registered_paths.add(relative)
            actual = local_hashes.get(relative)
            if actual and sha and actual != sha:
                mismatches.append(relative)
            if not (ROOT / relative).exists():
                missing_paths.append(relative)
        file_obj = {
            "id": file_id,
            "component": component,
            "name": original_name,
            "path": relative,
            "format": extension.lstrip(".") or "невідомо",
            "size": clean(row.get("Розмір, байт")),
            "sha256": sha,
            "duplicate": str(row.get("Дублікат?") or "").lower() in {"так", "yes", "true", "1"},
            "integrity": clean(row.get("Цілісність")),
            "isSignature": is_signature,
            "signatureFor": signature_for,
            "signatureVerified": False if is_signature else None,
            "manualReview": extension in MANUAL_FORMATS,
        }
        files.append(file_obj)
        files_by_doc[doc_id].append(file_obj)
        if sha:
            hash_groups[sha].append(file_id)

    for file_obj in files:
        if file_obj["sha256"] and len(hash_groups[file_obj["sha256"]]) > 1:
            file_obj["duplicate"] = True
            file_obj["duplicateFileIds"] = [
                item for item in hash_groups[file_obj["sha256"]] if item != file_obj["id"]
            ]

    sha_values = [file_obj["sha256"] for file_obj in files if file_obj["sha256"]]
    stats = {
        "registeredPhysicalFiles": len(files),
        "registeredUniqueSha256": len(set(sha_values)),
        "registeredDuplicateRows": len(sha_values) - len(set(sha_values)),
        "registeredPaths": registered_paths,
        "hashMismatches": mismatches,
        "missingRegisteredPaths": missing_paths,
        "signatureRows": p7s_rows,
        "signatureFilenamePairs": p7s_paired,
        "signatureUnpairedRows": p7s_rows - p7s_paired,
        "signaturesCryptographicallyVerified": 0,
    }
    return files, files_by_doc, stats


def choose_primary_file(items: list[dict[str, Any]]) -> dict[str, Any] | None:
    if not items:
        return None
    priorities = {"pdf": 0, "html": 1, "docx": 2, "zip": 5, "p7s": 9}
    return min(
        items,
        key=lambda item: (
            0 if item["component"] == "ОСНОВНИЙ" else 1,
            priorities.get(item["format"], 4),
            item["id"],
        ),
    )


def build_documents(doc_rows: list[dict[str, Any]], files_by_doc: dict[str, list[dict[str, Any]]]) -> list[dict[str, Any]]:
    cross_links = {
        "DOC_0043": ["6/754/166/26"],
        "DOC_0070": ["6/754/166/26"],
        "DOC_0076": ["6/754/166/26"],
        "DOC_0080": ["2-во/754/141/26"],
        "DOC_0097": ["22-ц/824/9925/2026"],
        "DOC_0100": ["22-ц/824/9925/2026"],
    }
    documents: list[dict[str, Any]] = []
    for row in doc_rows:
        doc_id = str(row.get("ID документа") or "")
        if not doc_id:
            continue
        items = files_by_doc.get(doc_id, [])
        primary = choose_primary_file(items)
        proceeding = normalize_proceeding(row.get("Провадження"))
        numbers = [proceeding] if proceeding in PROC_IDS else []
        numbers.extend(number for number in cross_links.get(doc_id, []) if number not in numbers)
        verification = clean(row.get("Статус звірки"))
        summary = str(row.get("Опис / пов’язана подія") or "").strip()
        stream = clean(row.get("Потік"))
        classification = document_classification(str(stream or ""), str(verification or ""))
        notes = str(row.get("Примітки") or "").strip()
        manual = any(item["manualReview"] for item in items)
        scanned = bool(re.search(r"сканован|текстов(ий|ого) шар.*відсут", notes, re.I))
        if scanned:
            manual = True
        if classification == "user_position":
            confirmed_facts = [f"Факт існування та реєстрації документа {doc_id} підтверджений локальним реєстром."]
            user_position = summary or None
        elif classification == "confirmed_fact":
            confirmed_facts = [summary] if summary else []
            user_position = None
        else:
            confirmed_facts = []
            user_position = summary if "мій" in str(stream or "").lower() else None
        document = {
            "id": doc_id,
            "date": excel_datetime(row.get("Дата документа")),
            "submittedDate": excel_datetime(row.get("Дата надходження/подання")),
            "name": clean(row.get("Назва документа")) or doc_id,
            "role": clean(row.get("Тип документа")) or "Інше",
            "format": primary["format"] if primary else None,
            "path": primary["path"] if primary else None,
            "sha256": primary["sha256"] if primary else None,
            "proceedingIds": [PROC_IDS[number] for number in numbers],
            "proceedingNumbers": numbers,
            "statuses": status_list(
                row.get("Статус комплектності"), verification,
                *(item.get("integrity") for item in items),
            ),
            "summary": summary or "Короткий опис у реєстрі відсутній; потрібен ручний перегляд.",
            "isKey": doc_id in KEY_DOCUMENT_IDS,
            "sourcePaths": list(dict.fromkeys(item["path"] for item in items if item["path"])),
            "source": clean(row.get("Суд / джерело")),
            "stream": stream,
            "classification": classification,
            "classificationLabel": CLASSIFICATION_LABELS[classification],
            "participants": [],
            "confirmedFacts": confirmed_facts,
            "userPosition": user_position,
            "otherPartyPosition": None,
            "contradictions": [notes] if classification == "contradiction" and notes else [],
            "legalQuestions": [],
            "processConsequence": summary if clean(row.get("Тип документа")) in {"Рішення", "Ухвала", "Постанова", "Виконавчий документ"} else None,
            "verificationStatus": verification or "Не звірено",
            "manualReview": manual,
            "textStatus": "скан / ручний перегляд" if scanned else ("опис за реєстром" if summary else "ручний перегляд"),
            "notes": notes or None,
            "files": items,
        }
        documents.append(document)
    return documents


def proceeding_specs() -> list[dict[str, Any]]:
    specs = [
        {
            "canonicalNumber": "2/754/207/25",
            "title": "Розгляд позову в першій інстанції",
            "kind": "Цивільне позовне провадження",
            "court": "Деснянський районний суд міста Києва",
            "instance": "Перша інстанція",
            "openedDate": "2024-03-19",
            "status": "Рішення набрало законної сили; тривають похідні питання виконання",
            "summary": "Позов про відшкодування збитків від ДТП розглянуто по суті; 31.01.2025 вимоги задоволено частково.",
            "applicant": "Ткачук Михайло Васильович (позивач)",
            "participants": ["Ткачук Михайло Васильович", "Довгий Богдан Сергійович"],
            "judge": "Бабко В.В.",
            "parentId": "doc-DOC_0001",
            "basis": "Позовна заява; автоматизований розподіл 14.03.2024; ухвала про відкриття 19.03.2024.",
            "originDocumentIds": ["DOC_0001", "DOC_0002", "DOC_0003"],
            "claims": [
                "Стягнути 218 135,00 грн матеріальних збитків.",
                "Покласти на відповідача судові витрати; на час позову зазначено 23 000,00 грн інших витрат плюс судовий збір.",
            ],
            "submittedEvidence": [
                "Постанова Оболонського районного суду від 21.06.2023 у справі № 756/4740/23.",
                "Страхова виплата 125 000,00 грн.",
                "Ремонтна калькуляція та звіт про матеріальний збиток.",
                "Договір і документи про правничу допомогу та оцінку.",
            ],
            "objections": ["В апеляційній постанові викладено заперечення відповідача щодо вини та допустимості звіту оцінювача."],
            "interimRulings": ["Ухвала про відкриття провадження від 19.03.2024; судові засідання протягом 2024-2025 років."],
            "finalDecision": "Рішення від 31.01.2025: 109 067,50 грн шкоди, 2 411,35 грн судового збору і 7 000,00 грн правничої допомоги.",
            "result": "Позов задоволено частково; рішення залишено без змін апеляцією 17.06.2025.",
            "consequences": ["Набрання законної сили 17.06.2025.", "Видано три виконавчі листи у лютому 2026 року.", "Виникли провадження про відстрочку, розстрочку та виправлення виконавчих листів."],
        },
        {
            "canonicalNumber": "22-ц/824/9360/2025",
            "title": "Апеляційний перегляд рішення від 31.01.2025",
            "kind": "Апеляційне цивільне провадження",
            "court": "Київський апеляційний суд",
            "instance": "Апеляційна інстанція",
            "openedDate": "2025-04-01",
            "status": "Завершено",
            "summary": "Апеляцію Довгого Б.С. на рішення про часткове відшкодування збитків залишено без задоволення.",
            "applicant": "Довгий Богдан Сергійович (апелянт)",
            "participants": ["Довгий Богдан Сергійович", "Ткачук Михайло Васильович"],
            "judge": "Приходько К.П.; Журба С.О.; Писана Т.О.",
            "parentId": PROC_IDS["2/754/207/25"],
            "basis": "Апеляційна скарга відповідача на рішення від 31.01.2025; її зміст відтворено у постанові DOC_0050.",
            "originDocumentIds": ["DOC_0025", "DOC_0047", "DOC_0050"],
            "claims": ["Скасувати рішення першої інстанції та відмовити у позові."],
            "submittedEvidence": ["Матеріали справи № 754/3701/24; доводи про вину учасників ДТП та звіт оцінювача."],
            "objections": ["Ткачук М.В. просив залишити рішення без змін і заперечував доводи апеляції."],
            "interimRulings": ["Витребування справи 19.03.2025; відкриття і призначення розгляду 01.04.2025."],
            "finalDecision": "Постанова від 17.06.2025: рішення залишено без змін, апеляційну скаргу - без задоволення.",
            "result": "Рішення першої інстанції набрало законної сили 17.06.2025.",
            "consequences": ["Створено підставу для видачі виконавчих листів."],
        },
        {
            "canonicalNumber": "6/754/253/25",
            "title": "Відстрочка виконання рішення",
            "kind": "Провадження щодо виконання рішення",
            "court": "Деснянський районний суд міста Києва",
            "instance": "Перша інстанція / виконання",
            "openedDate": "2025-08-13",
            "status": "Завершено; відстрочка сплинула 31.01.2026",
            "summary": "За заявою боржника виконання присуджених сум відстрочено до 31.01.2026.",
            "applicant": "Довгий Богдан Сергійович (боржник)",
            "participants": ["Довгий Богдан Сергійович", "Ткачук Михайло Васильович"],
            "judge": "Бабко В.В.",
            "parentId": PROC_IDS["2/754/207/25"],
            "basis": "Заява боржника від 21.07.2025 про відстрочку виконання рішення.",
            "originDocumentIds": ["DOC_0025", "DOC_0033", "DOC_0034"],
            "claims": ["Відстрочити виконання рішення у справі № 754/3701/24."],
            "submittedEvidence": ["Заява боржника та матеріали про його обставини; локальний основний PDF є сканованим."],
            "objections": ["Стягувач подав заперечення DOC_0038 та додаткові пояснення DOC_0040."],
            "interimRulings": ["Передача судді Бабко В.В.; слухання 02.09.2025 і 21.10.2025."],
            "finalDecision": "Ухвала від 21.10.2025: виконання відстрочено до 31.01.2026.",
            "result": "Заяву боржника задоволено.",
            "consequences": ["Виконання визначено з 01.02.2026.", "Ухвалу оскаржено у № 22-ц/824/4576/2026.", "Після завершення відстрочки подано заяву про розстрочку."],
        },
        {
            "canonicalNumber": "22-ц/824/4576/2026",
            "title": "Апеляція на ухвалу про відстрочку та судовий збір",
            "kind": "Апеляційне цивільне провадження",
            "court": "Київський апеляційний суд",
            "instance": "Апеляційна інстанція",
            "openedDate": "2025-12-15",
            "status": "Завершено",
            "summary": "Апеляцію стягувача на відстрочку залишено без задоволення; стягнуто 484,48 грн судового збору.",
            "applicant": "Ткачук Михайло Васильович (апелянт)",
            "participants": ["Ткачук Михайло Васильович", "Довгий Богдан Сергійович"],
            "judge": "Оніщук М.І.; Кафідова О.В.; Шебуєва В.А.",
            "parentId": PROC_IDS["6/754/253/25"],
            "basis": "Апеляційна скарга DOC_0052 на ухвалу про відстрочку від 21.10.2025.",
            "originDocumentIds": ["DOC_0034", "DOC_0052", "DOC_0061"],
            "claims": ["Скасувати відстрочку та відмовити боржнику у заяві."],
            "submittedEvidence": ["Апеляційна скарга з 12 додатками; докази усунення недоліків."],
            "objections": ["У реєстрі окремий відзив боржника не виділено."],
            "interimRulings": ["04.12.2025 скаргу залишено без руху; 15.12.2025 відкрито провадження і відстрочено сплату 484,48 грн збору."],
            "finalDecision": "Постанова від 29.01.2026: скаргу без задоволення, ухвалу без змін; з апелянта стягнуто 484,48 грн.",
            "result": "Відстрочку залишено чинною; виник обов'язок зі сплати судового збору.",
            "consequences": ["Судовий збір, за позицією користувача, сплачено 17.02.2026.", "25.02.2026 видано виконавчий лист на 484,48 грн у № 6/754/253/25."],
            "numberHistory": ["У протоколі розподілу DOC_0055 зазначено № 22-ц/824/19280/2025; актуальний ключ реєстру - № 22-ц/824/4576/2026."],
        },
        {
            "canonicalNumber": "6/754/166/26",
            "title": "Визнання виконавчого листа таким, що не підлягає виконанню",
            "kind": "Провадження щодо виконання рішення",
            "court": "Деснянський районний суд міста Києва",
            "instance": "Перша інстанція / виконання",
            "openedDate": "2026-03-03",
            "status": "Заяву повернуто без розгляду",
            "summary": "Суд створив це провадження для заяви про виконавчий лист на 484,48 грн, первинно поданої з номером 6/754/253/25.",
            "applicant": "Ткачук Михайло Васильович (боржник за листом на користь держави)",
            "participants": ["Ткачук Михайло Васильович", "Державна судова адміністрація України", "Довгий Богдан Сергійович"],
            "judge": "Бабко В.В.",
            "parentId": "milestone-court-fee-writ",
            "basis": "Заява DOC_0043 про лист на 484,48 грн; первинний номер 6/754/253/25, кабінетне провадження 6/754/166/26.",
            "originDocumentIds": ["DOC_0035", "DOC_0043", "DOC_0072"],
            "claims": ["Визнати лист таким, що не підлягає виконанню, оскільки збір, за позицією заявника, сплачено до його видачі.", "До розгляду зупинити або заборонити виконання."],
            "submittedEvidence": ["Виконавчий лист; квитанція від 17.02.2026; квитанція надсилання ДСА України; інші додатки."],
            "objections": ["Позиція іншої сторони окремим документом у реєстрі не зафіксована."],
            "interimRulings": ["Передача судді Бабко В.В. 03.03.2026."],
            "finalDecision": "Ухвала від 03.03.2026: заяву залишено без розгляду та повернуто; роз'яснено право повторного звернення.",
            "result": "Питання по суті не вирішено.",
            "consequences": ["Можливе повторне звернення після усунення недоліків.", "Первинний і фактичний номери проваджень збережено як cross_proceeding."],
        },
        {
            "canonicalNumber": "6/754/150/26",
            "title": "Розстрочення після відстрочки",
            "kind": "Провадження щодо виконання рішення",
            "court": "Деснянський районний суд міста Києва",
            "instance": "Перша інстанція / виконання",
            "openedDate": "2026-02-25",
            "status": "Ухвалу оскаржено",
            "summary": "Після спливу відстрочки суд частково задовольнив заяву боржника про розстрочку на 12 місяців.",
            "applicant": "Довгий Богдан Сергійович (боржник)",
            "participants": ["Довгий Богдан Сергійович", "Ткачук Михайло Васильович"],
            "judge": "Бабко В.В.",
            "parentId": PROC_IDS["6/754/253/25"],
            "basis": "Заява боржника DOC_0070 від 12.02.2026 після завершення відстрочки.",
            "originDocumentIds": ["DOC_0034", "DOC_0070", "DOC_0078"],
            "claims": ["Розстрочити виконання загальної суми 118 478,85 грн."],
            "submittedEvidence": ["Заява боржника про матеріальний стан і зайнятість."],
            "objections": ["Стягувач оскаржив розстрочку як необґрунтовану."],
            "interimRulings": ["Передача судді Бабко В.В. 25.02.2026."],
            "finalDecision": "Ухвала від 19.03.2026: 12 платежів по 9 873,24 грн до 25 числа кожного місяця.",
            "result": "Заяву задоволено частково.",
            "consequences": ["30.03.2026 подано апеляційну скаргу DOC_0100.", "Перегляд триває у № 22-ц/824/9925/2026."],
        },
        {
            "canonicalNumber": "2-во/754/141/26",
            "title": "Виправлення помилок у виконавчих листах",
            "kind": "Провадження про виправлення виконавчих документів",
            "court": "Деснянський районний суд міста Києва",
            "instance": "Перша інстанція / виконання",
            "openedDate": "2026-05-18",
            "status": "Ухвалу оскаржено; зауваження до запису очікують розгляду",
            "summary": "Заяву про помилки у трьох виконавчих листах задоволено частково; подано окрему апеляцію.",
            "applicant": "Ткачук Михайло Васильович (стягувач)",
            "participants": ["Ткачук Михайло Васильович", "Довгий Богдан Сергійович"],
            "judge": "Бабко В.В.",
            "parentId": "milestone-three-writs",
            "basis": "Заява DOC_0080, адресована до 2/754/207/25; суд створив 2-во/754/141/26.",
            "originDocumentIds": ["DOC_0029", "DOC_0030", "DOC_0031", "DOC_0080"],
            "claims": ["Виправити помилки та неповні реквізити у трьох листах.", "Видати один належний лист на 118 478,85 грн або виправити кожен окремо."],
            "submittedEvidence": ["Три виконавчі листи та пов'язані заяви; частину додатків відновлено з пізнішого пакета."],
            "objections": ["Позиція боржника окремим документом у реєстрі не виділена."],
            "interimRulings": ["Відеоконференція; засідання 15.06.2026; подані зауваження до технічного запису."],
            "finalDecision": "Ухвала від 15.06.2026: часткове виправлення відомостей у трьох листах, у решті відмовлено.",
            "result": "Часткове задоволення; в ухвалі виявлено дату 19.03.2025 замість 19.03.2026.",
            "consequences": ["30.06.2026 подано апеляційну скаргу DOC_0097.", "Скаргу приєднано до № 22-ц/824/9925/2026 і призначено на 10.09.2026."],
        },
        {
            "canonicalNumber": "22-ц/824/9925/2026",
            "title": "Апеляційний перегляд розстрочки та виправлення виконавчих листів",
            "kind": "Апеляційне цивільне провадження",
            "court": "Київський апеляційний суд",
            "instance": "Апеляційна інстанція",
            "openedDate": "2026-07-03",
            "status": "Відкрито; два розгляди призначено",
            "summary": "Під одним номером зафіксовано дві самостійні скарги: на розстрочку і на ухвалу щодо виконавчих листів.",
            "applicant": "Ткачук Михайло Васильович (апелянт у двох скаргах)",
            "participants": ["Ткачук Михайло Васильович", "Довгий Богдан Сергійович"],
            "judge": "Кафідова О.В.; Оніщук М.І.; Шебуєва В.А.",
            "parentId": PROC_IDS["6/754/150/26"],
            "basis": "Скарга DOC_0100 на розстрочку та окрема скарга DOC_0097 щодо виправлення виконавчих листів.",
            "originDocumentIds": ["DOC_0078", "DOC_0100", "DOC_0091", "DOC_0097", "DOC_0108", "DOC_0110"],
            "claims": ["Скасувати ухвалу від 19.03.2026 про розстрочку.", "Переглянути ухвалу від 15.06.2026 і вимоги щодо трьох виконавчих листів."],
            "submittedEvidence": ["10 додатків до скарги на розстрочку; 20 додатків до скарги щодо виконавчих листів; додаткові докази і квитанції."],
            "objections": ["На дату зрізу окремі відзиви інших учасників у реєстрі не виділено."],
            "interimRulings": ["25.06.2026 скаргу на розстрочку залишено без руху до сплати 532,48 грн; недоліки усунуто 26.06.2026.", "03.07.2026 відкрито провадження за обома скаргами."],
            "finalDecision": "Не ухвалено станом на дату зрізу; апеляційні розгляди призначено на 03.09.2026 та 10.09.2026.",
            "result": "Розгляд не завершено станом на 03.07.2026.",
            "consequences": ["Скаргу на розстрочку призначено на 03.09.2026 о 10:30.", "Скаргу щодо виконавчих листів призначено на 10.09.2026 о 10:00."],
            "relatedParentIds": [PROC_IDS["6/754/150/26"], PROC_IDS["2-во/754/141/26"]],
        },
    ]
    for spec in specs:
        number = spec["canonicalNumber"]
        spec["id"] = PROC_IDS[number]
        spec["folderKey"] = FOLDER_KEYS[number]
    return specs


def build_events(event_rows: list[dict[str, Any]], doc_index: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    events: list[dict[str, Any]] = []
    for row in event_rows:
        event_id = str(row.get("ID події") or "")
        if not event_id:
            continue
        number = normalize_proceeding(row.get("Провадження"))
        doc_id = str(row.get("ID документа") or "")
        doc = doc_index.get(doc_id)
        classification = "confirmed_fact"
        if doc and doc["classification"] in {"contradiction", "needs_verification"}:
            classification = doc["classification"]
        title = clean(row.get("Документ / подія")) or clean(row.get("Тип події")) or event_id
        description_parts = [clean(row.get("Статус / результат")), clean(row.get("Наступна дія"))]
        events.append({
            "id": event_id,
            "date": excel_datetime(row.get("Дата / час"), include_time=True),
            "title": title,
            "type": clean(row.get("Тип події")) or "Подія",
            "description": " · ".join(str(part) for part in description_parts if part) or str(title),
            "classification": classification,
            "classificationLabel": CLASSIFICATION_LABELS[classification],
            "proceedingIds": [PROC_IDS[number]] if number in PROC_IDS else [],
            "proceedingNumbers": [number] if number else [],
            "documentIds": [doc_id] if doc_id else [],
            "actor": clean(row.get("Учасник / орган")),
            "direction": clean(row.get("Напрям / джерело")),
            "status": clean(row.get("Статус / результат")),
            "nextAction": clean(row.get("Наступна дія")),
            "deadline": clean(row.get("Строк")),
            "path": relpath(row.get("Посилання / шлях")),
            "notes": clean(row.get("Примітки")),
        })
    return events


def enrich_proceedings(
    proceedings: list[dict[str, Any]],
    documents: list[dict[str, Any]],
    events: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    related_map = {
        "2/754/207/25": ["22-ц/824/9360/2025", "6/754/253/25", "2-во/754/141/26"],
        "22-ц/824/9360/2025": ["2/754/207/25"],
        "6/754/253/25": ["2/754/207/25", "22-ц/824/4576/2026", "6/754/166/26", "6/754/150/26"],
        "22-ц/824/4576/2026": ["6/754/253/25", "6/754/166/26"],
        "6/754/166/26": ["22-ц/824/4576/2026", "6/754/253/25"],
        "6/754/150/26": ["6/754/253/25", "22-ц/824/9925/2026"],
        "2-во/754/141/26": ["2/754/207/25", "22-ц/824/9925/2026"],
        "22-ц/824/9925/2026": ["6/754/150/26", "2-во/754/141/26"],
    }
    for proceeding in proceedings:
        proc_id = proceeding["id"]
        doc_ids = [doc["id"] for doc in documents if proc_id in doc["proceedingIds"]]
        for doc_id in proceeding.get("originDocumentIds", []):
            if doc_id not in doc_ids:
                doc_ids.append(doc_id)
        proceeding["documentIds"] = doc_ids
        proceeding["eventIds"] = [event["id"] for event in events if proc_id in event["proceedingIds"]]
        proceeding["relatedProceedingIds"] = [
            PROC_IDS[number] for number in related_map[proceeding["canonicalNumber"]]
        ]
        proceeding["currentStatus"] = proceeding["status"]
        proceeding["evidenceDocumentIds"] = list(dict.fromkeys(proceeding.get("originDocumentIds", [])))
    return proceedings


def graph_model() -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    nodes = [
        {"id": "doc-DOC_0001", "type": "document", "refId": "DOC_0001", "label": "Позовна заява", "subtitle": "подано 14.03.2024 · документ датовано 27.11.2023", "level": 0, "lane": 2, "classification": "contradiction"},
        {"id": PROC_IDS["2/754/207/25"], "type": "proceeding", "refId": PROC_IDS["2/754/207/25"], "label": "№ 2/754/207/25", "subtitle": "розгляд позову", "level": 1, "lane": 2, "classification": "confirmed_fact"},
        {"id": "milestone-first-decision", "type": "milestone", "refId": "milestone-first-decision", "label": "Рішення 31.01.2025", "subtitle": "часткове задоволення", "level": 2, "lane": 0, "classification": "confirmed_fact", "basisDocumentIds": ["DOC_0025"]},
        {"id": PROC_IDS["22-ц/824/9360/2025"], "type": "proceeding", "refId": PROC_IDS["22-ц/824/9360/2025"], "label": "№ 22-ц/824/9360/2025", "subtitle": "апеляція на рішення", "level": 3, "lane": 0, "classification": "confirmed_fact"},
        {"id": "milestone-three-writs", "type": "milestone", "refId": "milestone-three-writs", "label": "Три виконавчі листи", "subtitle": "109 067,50 · 2 411,35 · 7 000,00 грн", "level": 2, "lane": 1, "classification": "needs_verification", "basisDocumentIds": ["DOC_0029", "DOC_0030", "DOC_0031"]},
        {"id": PROC_IDS["2-во/754/141/26"], "type": "proceeding", "refId": PROC_IDS["2-во/754/141/26"], "label": "№ 2-во/754/141/26", "subtitle": "виправлення виконавчих листів", "level": 3, "lane": 1, "classification": "contradiction"},
        {"id": PROC_IDS["6/754/253/25"], "type": "proceeding", "refId": PROC_IDS["6/754/253/25"], "label": "№ 6/754/253/25", "subtitle": "відстрочка", "level": 2, "lane": 3, "classification": "confirmed_fact"},
        {"id": PROC_IDS["22-ц/824/4576/2026"], "type": "proceeding", "refId": PROC_IDS["22-ц/824/4576/2026"], "label": "№ 22-ц/824/4576/2026", "subtitle": "апеляція на відстрочку", "level": 3, "lane": 2, "classification": "confirmed_fact"},
        {"id": "milestone-court-fee", "type": "milestone", "refId": "milestone-court-fee", "label": "Судовий збір 484,48 грн", "subtitle": "стягнуто постановою 29.01.2026", "level": 4, "lane": 2, "classification": "confirmed_fact", "basisDocumentIds": ["DOC_0061", "DOC_0067"]},
        {"id": "milestone-court-fee-writ", "type": "milestone", "refId": "milestone-court-fee-writ", "label": "Виконавчий лист 484,48 грн", "subtitle": "видано 25.02.2026 у № 6/754/253/25", "level": 5, "lane": 2, "classification": "needs_verification", "basisDocumentIds": ["DOC_0035"]},
        {"id": PROC_IDS["6/754/166/26"], "type": "proceeding", "refId": PROC_IDS["6/754/166/26"], "label": "№ 6/754/166/26", "subtitle": "лист не підлягає виконанню?", "level": 6, "lane": 2, "classification": "needs_verification"},
        {"id": PROC_IDS["6/754/150/26"], "type": "proceeding", "refId": PROC_IDS["6/754/150/26"], "label": "№ 6/754/150/26", "subtitle": "розстрочка після відстрочки", "level": 3, "lane": 4, "classification": "confirmed_fact"},
        {"id": PROC_IDS["22-ц/824/9925/2026"], "type": "proceeding", "refId": PROC_IDS["22-ц/824/9925/2026"], "label": "№ 22-ц/824/9925/2026", "subtitle": "дві апеляційні скарги", "level": 4, "lane": 4, "classification": "needs_verification"},
    ]
    edges = [
        {"id": "rel-001", "from": "doc-DOC_0001", "to": PROC_IDS["2/754/207/25"], "type": "initiates", "label": "позов зареєстровано і відкрито провадження", "basisDocumentIds": ["DOC_0001", "DOC_0002", "DOC_0003"], "classification": "confirmed_fact", "notes": "Дата документа 27.11.2023 відрізняється від дати подання/реєстрації 14.03.2024."},
        {"id": "rel-002", "from": PROC_IDS["2/754/207/25"], "to": "milestone-first-decision", "type": "results_in", "label": "рішення по суті", "basisDocumentIds": ["DOC_0025"], "classification": "confirmed_fact", "notes": None},
        {"id": "rel-003", "from": "milestone-first-decision", "to": PROC_IDS["22-ц/824/9360/2025"], "type": "appealed_in", "label": "апеляційний перегляд", "basisDocumentIds": ["DOC_0025", "DOC_0047", "DOC_0050"], "classification": "confirmed_fact", "notes": None},
        {"id": "rel-004", "from": PROC_IDS["2/754/207/25"], "to": "milestone-three-writs", "type": "enforced_by", "label": "видано виконавчі листи", "basisDocumentIds": ["DOC_0029", "DOC_0030", "DOC_0031"], "classification": "confirmed_fact", "notes": "Два листи не розрізняються у списку кабінету за сумами без відкриття документа."},
        {"id": "rel-005", "from": "milestone-three-writs", "to": PROC_IDS["2-во/754/141/26"], "type": "corrected_in", "label": "заява про виправлення", "basisDocumentIds": ["DOC_0080", "DOC_0091"], "classification": "confirmed_fact", "notes": "Первинний документ адресовано до 2/754/207/25; суд створив 2-во/754/141/26."},
        {"id": "rel-006", "from": PROC_IDS["2/754/207/25"], "to": PROC_IDS["6/754/253/25"], "type": "execution_deferred_in", "label": "відстрочка виконання", "basisDocumentIds": ["DOC_0033", "DOC_0034"], "classification": "confirmed_fact", "notes": None},
        {"id": "rel-007", "from": PROC_IDS["6/754/253/25"], "to": PROC_IDS["22-ц/824/4576/2026"], "type": "appealed_in", "label": "оскарження відстрочки", "basisDocumentIds": ["DOC_0034", "DOC_0052", "DOC_0067"], "classification": "confirmed_fact", "notes": None},
        {"id": "rel-008", "from": PROC_IDS["22-ц/824/4576/2026"], "to": "milestone-court-fee", "type": "creates_fee", "label": "стягнення збору", "basisDocumentIds": ["DOC_0061", "DOC_0067"], "classification": "confirmed_fact", "notes": None},
        {"id": "rel-009", "from": "milestone-court-fee", "to": "milestone-court-fee-writ", "type": "enforced_by", "label": "виконавчий лист", "basisDocumentIds": ["DOC_0035", "DOC_0067"], "classification": "needs_verification", "notes": "Лист локально наявний; відповідний рядок кабінету не вдалося однозначно звірити."},
        {"id": "rel-010", "from": "milestone-court-fee-writ", "to": PROC_IDS["6/754/166/26"], "type": "challenged_in", "label": "заява про невиконуваність", "basisDocumentIds": ["DOC_0035", "DOC_0043", "DOC_0072"], "classification": "needs_verification", "notes": "Первинне провадження заяви - 6/754/253/25; фактичне в кабінеті - 6/754/166/26."},
        {"id": "rel-011", "from": PROC_IDS["6/754/253/25"], "to": PROC_IDS["6/754/150/26"], "type": "followed_by", "label": "розстрочка після відстрочки", "basisDocumentIds": ["DOC_0034", "DOC_0070", "DOC_0078"], "classification": "confirmed_fact", "notes": None},
        {"id": "rel-012", "from": PROC_IDS["6/754/150/26"], "to": PROC_IDS["22-ц/824/9925/2026"], "type": "appealed_in", "label": "апеляція на розстрочку", "basisDocumentIds": ["DOC_0078", "DOC_0100", "DOC_0108", "DOC_0109"], "classification": "confirmed_fact", "notes": None},
        {"id": "rel-013", "from": PROC_IDS["2-во/754/141/26"], "to": PROC_IDS["22-ц/824/9925/2026"], "type": "appealed_in", "label": "окрема апеляція щодо листів", "basisDocumentIds": ["DOC_0091", "DOC_0097", "DOC_0110", "DOC_0111"], "classification": "confirmed_fact", "notes": "Дві самостійні скарги відображені під одним номером апеляційного провадження."},
    ]
    return nodes, edges


def legal_review_items() -> list[dict[str, Any]]:
    cpc_url = "https://zakon.rada.gov.ua/laws/show/1618-15"
    enforcement_url = "https://zakon.rada.gov.ua/laws/show/1404-19"
    return [
        {
            "id": "legal-001",
            "title": "Дата позову: 27.11.2023 чи 14.03.2024",
            "classification": "contradiction",
            "fact": "На підписаній сторінці DOC_0001 стоїть 27.11.2023; автоматизований розподіл і реєстрація відбулися 14.03.2024.",
            "userPosition": "Центральний вузол користувач визначив як позов від 14.03.2024.",
            "question": "У подальших процесуальних документах слід чітко розрізняти дату складання документа і дату його подання/реєстрації.",
            "causalConsequence": "Помилкове змішування дат ускладнює хронологію, але саме по собі не доводить процесуального порушення.",
            "documentIds": ["DOC_0001", "DOC_0002", "DOC_0003"],
            "norms": [],
        },
        {
            "id": "legal-002",
            "title": "Виконавчий лист на 484,48 грн після заявленої добровільної сплати",
            "classification": "possible_violation",
            "fact": "Постанова DOC_0067 стягнула 484,48 грн; DOC_0035 датовано 25.02.2026; у DOC_0043 заявник посилається на квитанцію від 17.02.2026.",
            "userPosition": "Обов'язок було виконано до видачі виконавчого листа.",
            "question": "Чи була оплата правильно зарахована до бюджету саме за цим обов'язком і чи мав суд відомості про неї до видачі листа?",
            "causalConsequence": "Якщо добровільне виконання підтвердиться, стаття 432 ЦПК допускає визнання документа таким, що не підлягає виконанню повністю або частково.",
            "documentIds": ["DOC_0067", "DOC_0035", "DOC_0043", "DOC_0072"],
            "norms": [{"title": "ЦПК України", "article": "стаття 432, частини 1-3", "url": cpc_url}],
        },
        {
            "id": "legal-003",
            "title": "Три виконавчі листи замість одного",
            "classification": "needs_verification",
            "fact": "У лютому 2026 року видано окремі листи на 109 067,50 грн, 2 411,35 грн і 7 000,00 грн.",
            "userPosition": "Заявник просив один належний лист на 118 478,85 грн або повне виправлення кожного листа.",
            "question": "Чи існувала передбачена ЦПК підстава для кількох листів і чи кожен документ містить усі обов'язкові реквізити?",
            "causalConsequence": "Належність реквізитів впливає на прийняття документа до примусового виконання і є предметом процедури виправлення.",
            "documentIds": ["DOC_0029", "DOC_0030", "DOC_0031", "DOC_0080", "DOC_0091"],
            "norms": [
                {"title": "ЦПК України", "article": "статті 431-432", "url": cpc_url},
                {"title": "Закон України «Про виконавче провадження»", "article": "стаття 4", "url": enforcement_url},
            ],
        },
        {
            "id": "legal-004",
            "title": "Дата 19.03.2025 у ухвалі про виправлення",
            "classification": "contradiction",
            "fact": "У DOC_0091 від 15.06.2026 дата ухвали про розстрочку наведена як 19.03.2025, тоді як DOC_0078 датовано 19.03.2026.",
            "userPosition": "Помилка впливає на зміст виправлених виконавчих листів і має бути усунена.",
            "question": "Чи є це технічною опискою, яка перенесена до резолютивної частини або реєстру виконавчих документів?",
            "causalConsequence": "Неправильна дата рішення у виконавчому документі може створити перешкоду для ідентифікації підстави виконання.",
            "documentIds": ["DOC_0078", "DOC_0091", "DOC_0097"],
            "norms": [
                {"title": "ЦПК України", "article": "стаття 432", "url": cpc_url},
                {"title": "Закон України «Про виконавче провадження»", "article": "стаття 4, частина 1", "url": enforcement_url},
            ],
        },
        {
            "id": "legal-005",
            "title": "Повернення заяви у № 6/754/166/26 без розгляду",
            "classification": "needs_verification",
            "fact": "DOC_0072 посилається на неналежну сторону та відсутність доказів надсилання всім учасникам; у локальному пакеті DOC_0043 є квитанція надсилання ДСА України, але окремий доказ надсилання Довгому Б.С. не ідентифіковано.",
            "userPosition": "Заява мала бути розглянута по суті, оскільки збір сплачено.",
            "question": "Хто є стягувачем і повним колом учасників за листом на користь держави, і кому саме закон вимагав направити копії?",
            "causalConsequence": "Стаття 183 ЦПК вимагає докази надсилання на стадії виконання і передбачає повернення заяви при недодержанні цих вимог; оцінка залежить від повного складу сторін та квитанцій.",
            "documentIds": ["DOC_0035", "DOC_0043", "DOC_0072"],
            "norms": [{"title": "ЦПК України", "article": "стаття 183, частини 2 і 4", "url": cpc_url}],
        },
        {
            "id": "legal-006",
            "title": "Пізня поява DOC_0070 у пакеті іншого провадження",
            "classification": "needs_verification",
            "fact": "Заява боржника про розстрочку відсутня серед восьми додатків первинної картки DOC_0043, але з'явилася у судовому пакеті після реєстрації; належне провадження - 6/754/150/26.",
            "userPosition": "Документ було помилково або пізніше долучено до пакета 6/754/166/26.",
            "question": "Чи це лише технічне відображення ЄСІТС, чи зміна складу пакета; потрібні журнали реєстрації та історія вкладень.",
            "causalConsequence": "Без системних журналів це не можна кваліфікувати як порушення; у мапі зафіксовано cross_proceeding і розбіжність складу.",
            "documentIds": ["DOC_0043", "DOC_0070"],
            "norms": [],
        },
        {
            "id": "legal-007",
            "title": "Номери 2/754/2724/24 і 2/754/207/25",
            "classification": "contradiction",
            "fact": "Протокол DOC_0002 і ухвала DOC_0003 містять 2/754/2724/24; папка та актуальний реєстр використовують 2/754/207/25.",
            "userPosition": None,
            "question": "Чи це річне перенумерування провадження, описка або інша технічна зміна; потрібна картка справи з історією номера.",
            "causalConsequence": "До підтвердження історії обидва номери зберігаються, а жоден не переписується автоматично.",
            "documentIds": ["DOC_0002", "DOC_0003"],
            "norms": [],
        },
    ]


def build_case_data(skip_hash_audit: bool = False) -> dict[str, Any]:
    sheets = read_xlsx_sheets(
        REGISTER_PATH,
        ["Партії", "Документи", "Хронологія", "Файли", "Провадження"],
    )
    doc_rows = rows_as_dicts(sheets["Документи"])
    event_rows = rows_as_dicts(sheets["Хронологія"])
    file_rows = rows_as_dicts(sheets["Файли"])
    batch_rows = rows_as_dicts(sheets["Партії"])

    local_audit = audit_local_files(skip_hash=skip_hash_audit)
    local_hashes = local_audit.pop("hashes")
    files, files_by_doc, file_stats = build_file_objects(file_rows, local_hashes)
    documents = build_documents(doc_rows, files_by_doc)
    doc_index = {document["id"]: document for document in documents}
    events = build_events(event_rows, doc_index)
    proceedings = enrich_proceedings(proceeding_specs(), documents, events)
    graph_nodes, relations = graph_model()

    registered_paths = file_stats.pop("registeredPaths")
    actual_paths = set(local_hashes)
    file_stats["unregisteredActualPaths"] = len(actual_paths.difference(registered_paths)) if local_hashes else None
    file_stats["registeredPathsNotInActualScan"] = len(registered_paths.difference(actual_paths)) if local_hashes else None

    document_counts = Counter()
    event_counts = Counter()
    for document in documents:
        if document["proceedingNumbers"]:
            document_counts[document["proceedingNumbers"][0]] += 1
    for event in events:
        if event["proceedingNumbers"]:
            event_counts[event["proceedingNumbers"][0]] += 1

    source_modified = datetime.fromtimestamp(REGISTER_PATH.stat().st_mtime, tz=timezone.utc)
    latest_event = max((event["date"] or "" for event in events), default="")
    initial_claim_path = doc_index.get("DOC_0001", {}).get("path")
    inventory = {
        "verifiedProceedings": len(proceedings),
        "logicalDocuments": len(documents),
        "chronologyEvents": len(events),
        "documentCountsByProceeding": dict(document_counts),
        "eventCountsByProceeding": dict(event_counts),
        **file_stats,
        **local_audit,
        "controlStateComparison": {
            "previousClaimedUniqueDocuments": 785,
            "previousClaimedEvents": 816,
            "confirmedByCurrentRegister": False,
            "note": "Числа 785/816 не підтверджені живим реєстром: у ньому 112 логічних документів і 223 події. Фізичні файли обліковуються окремо.",
        },
    }

    data = {
        "schemaVersion": "1.0.0",
        "generatedFrom": "03_РЕЄСТР/Реєстр_754_3701_24.xlsx",
        "generatedAt": datetime.now(tz=timezone.utc).isoformat(timespec="seconds"),
        "sourceRegisterModifiedAt": source_modified.isoformat(timespec="seconds"),
        "case": {
            "id": "case-754-3701-24",
            "number": "754/3701/24",
            "title": "Доказова мапа справи № 754/3701/24",
            "court": "Деснянський районний суд міста Києва; похідні апеляції - Київський апеляційний суд",
            "status": "Основне рішення набрало законної сили; частина похідних проваджень завершена, № 22-ц/824/9925/2026 триває",
            "dataCutoff": latest_event,
            "confidentialityWarning": "Мапа містить персональні, контактні, банківські та інші конфіденційні дані без маскування. Використовуйте її лише локально і не публікуйте без окремого дозволу.",
            "initialClaim": {
                "documentId": "DOC_0001",
                "title": "Позовна заява про стягнення збитків з додатками",
                "documentDate": "2023-11-27",
                "submittedDate": "2024-03-14",
                "registeredDate": "2024-03-14T15:35:58",
                "dateNote": "Користувач визначив центральний вузол як позов від 14.03.2024; оригінал підписано 27.11.2023, а 14.03.2024 є датою подання/реєстрації та розподілу.",
                "plaintiff": "Ткачук Михайло Васильович",
                "plaintiffRepresentative": "адвокат Дивак Володимир Володимирович",
                "defendants": ["Довгий Богдан Сергійович"],
                "subject": "Стягнення матеріальних збитків, пов'язаних із пошкодженням Volkswagen Golf у ДТП 06.04.2023.",
                "claimPrice": "218 135,00 грн",
                "initialDemands": [
                    "Стягнути з Довгого Б.С. 218 135,00 грн матеріальних збитків.",
                    "Стягнути судові витрати; у позові зазначено 23 000,00 грн витрат, що підлягали уточненню, плюс сплачений судовий збір.",
                ],
                "factualCircumstances": [
                    "06.04.2023 під час маневру автомобіля Peugeot під керуванням відповідача позивач змінив напрямок руху та зіткнувся з відбійником.",
                    "У позові стверджено причинний зв'язок між порушенням відповідачем п. 16.6 ПДР та пошкодженням автомобіля позивача.",
                    "Збиток за звітом оцінювача - 343 135,00 грн; страхова виплата - 125 000,00 грн; заявлена різниця - 218 135,00 грн.",
                ],
                "legalGroundsStatedInClaim": [
                    "Статті 995, 1166, 1191, 1194 ЦК України.",
                    "Статті 6 і 36 Закону про обов'язкове страхування цивільно-правової відповідальності власників наземних транспортних засобів.",
                    "Стаття 27 Закону України «Про страхування» та процесуальні статті ЦПК, зазначені у тексті позову.",
                ],
                "amounts": [
                    {"label": "Матеріальний збиток за звітом", "value": "343 135,00 грн"},
                    {"label": "Страхова виплата", "value": "125 000,00 грн"},
                    {"label": "Ціна позову", "value": "218 135,00 грн"},
                    {"label": "Судовий збір", "value": "2 411,35 грн"},
                    {"label": "Правнича допомога", "value": "15 000,00 грн"},
                    {"label": "Ремонтна калькуляція", "value": "4 500,00 грн"},
                    {"label": "Підготовка звіту", "value": "3 500,00 грн"},
                ],
                "attachedEvidence": [
                    "Квитанція про сплату судового збору.",
                    "Постанова Оболонського районного суду від 21.06.2023 у справі № 756/4740/23.",
                    "Платіжне доручення страхової виплати 125 000,00 грн.",
                    "Ремонтна калькуляція № 8613 і звіт № 8613/2 про матеріальний збиток.",
                    "Договір, ордер, свідоцтво і розписка щодо правничої допомоги.",
                    "Акт здачі-приймання робіт та платіжні інструкції щодо оцінки.",
                    "Копія позовної заяви з додатками для відповідача.",
                ],
                "proofOfSending": "У переліку додатків є копія позову з додатками для відповідача; окремий доказ фактичного направлення у складі DOC_0001 не ідентифіковано.",
                "amendments": "Окремих документів про зміну предмета, підстав або розміру первинного позову у поточному реєстрі не виявлено.",
                "originalFile": initial_claim_path,
                "verificationStatus": "needs_verification",
                "classification": "contradiction",
                "basisDocumentIds": ["DOC_0001", "DOC_0002", "DOC_0003", "DOC_0025", "DOC_0050"],
            },
            "inventory": inventory,
            "classificationLabels": CLASSIFICATION_LABELS,
            "graph": {"rootId": "doc-DOC_0001", "nodes": graph_nodes},
            "legalReview": legal_review_items(),
            "batchCount": len(batch_rows),
        },
        "proceedings": proceedings,
        "events": events,
        "documents": documents,
        "relations": relations,
    }
    return data


HTML_TEMPLATE = r'''<!doctype html>
<html lang="uk">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src 'self' data: file:; media-src 'self' file:; connect-src 'self'; font-src 'none'; object-src 'none'; base-uri 'none'; form-action 'self'">
  <title>Доказова мапа справи № 754/3701/24</title>
  <style>
    :root {
      color-scheme: light;
      --bg: #f4f1ea;
      --surface: #fffdf8;
      --surface-2: #eee9dd;
      --text: #1d2525;
      --muted: #5e6868;
      --border: #cfc8ba;
      --accent: #155e63;
      --accent-2: #0e7c79;
      --accent-soft: #d9ece9;
      --focus: #b45309;
      --danger: #9f2d2d;
      --warning: #8a5600;
      --fact: #176b57;
      --user: #7357a6;
      --other: #3566a8;
      --contradiction: #a33c32;
      --verify: #9a6700;
      --possible: #a3436c;
      --legal: #315c86;
      --shadow: 0 12px 32px rgba(38, 45, 43, .08);
      --radius: 16px;
      --font: "Segoe UI Variable Text", "Segoe UI", Arial, sans-serif;
      --font-mono: "Cascadia Mono", "Cascadia Code", Consolas, monospace;
    }
    html[data-theme="dark"] {
      color-scheme: dark;
      --bg: #191a21;
      --surface: #282a36;
      --surface-2: #343746;
      --text: #f8f8f2;
      --muted: #b7bdd2;
      --border: #4d5167;
      --accent: #50fa7b;
      --accent-2: #8be9fd;
      --accent-soft: #243d32;
      --focus: #bd93f9;
      --danger: #ff5555;
      --warning: #f1fa8c;
      --fact: #50fa7b;
      --user: #bd93f9;
      --other: #8be9fd;
      --contradiction: #ff5555;
      --verify: #f1fa8c;
      --possible: #ff79c6;
      --legal: #8be9fd;
      --shadow: 0 18px 44px rgba(8, 8, 12, .48);
    }
    * { box-sizing: border-box; }
    html { scroll-behavior: smooth; }
    body { margin: 0; background: var(--bg); color: var(--text); font-family: var(--font); font-synthesis: none; line-height: 1.5; }
    html[data-theme="dark"] body {
      background-image:
        radial-gradient(circle at 8% -8%, rgba(80, 250, 123, .09), transparent 32rem),
        radial-gradient(circle at 94% 0%, rgba(189, 147, 249, .08), transparent 30rem);
      background-attachment: fixed;
    }
    button, input, select, textarea { font: inherit; }
    button, select, input { min-height: 42px; }
    button, .button-link {
      border: 1px solid var(--border); border-radius: 10px; background: var(--surface);
      color: var(--text); padding: 8px 12px; cursor: pointer; text-decoration: none;
    }
    button:hover, .button-link:hover { border-color: var(--accent); }
    button[aria-pressed="true"], button[aria-selected="true"], .primary { background: var(--accent); color: var(--bg); border-color: var(--accent); }
    :focus-visible { outline: 3px solid var(--focus); outline-offset: 2px; }
    a { color: var(--accent); overflow-wrap: anywhere; }
    h1, h2, h3 { line-height: 1.2; margin: 0; font-weight: 650; }
    h1 { font-size: clamp(1.65rem, 4vw, 3rem); letter-spacing: -.035em; }
    h2 { font-size: clamp(1.25rem, 2vw, 1.65rem); }
    h3 { font-size: 1.05rem; }
    p { margin: 0; }
    ul { margin: 8px 0 0; padding-left: 20px; }
    dl { display: grid; grid-template-columns: minmax(140px, .7fr) minmax(0, 1.8fr); gap: 8px 14px; margin: 0; }
    dt { color: var(--muted); }
    dd { margin: 0; overflow-wrap: anywhere; }
    .app { width: min(1540px, 100%); margin: 0 auto; padding: 20px clamp(12px, 3vw, 40px) 48px; }
    .topbar { display: flex; justify-content: space-between; gap: 18px; align-items: flex-start; }
    .eyebrow { color: var(--accent); font-weight: 700; letter-spacing: .08em; text-transform: uppercase; font-size: .78rem; margin-bottom: 8px; }
    .subtitle { color: var(--muted); max-width: 78ch; margin-top: 10px; }
    .privacy { margin-top: 18px; padding: 12px 14px; border-left: 4px solid var(--danger); background: color-mix(in srgb, var(--danger) 9%, var(--surface)); border-radius: 8px; }
    .top-actions { display: flex; gap: 8px; flex-wrap: wrap; justify-content: flex-end; }
    .import-panel { margin: 16px 0; padding: 14px; display: grid; grid-template-columns: minmax(220px,.65fr) minmax(320px,1.35fr); gap: 14px; align-items: stretch; }
    .import-fields { display: grid; gap: 10px; align-content: center; }
    .drop-zone { min-height: 150px; border: 2px dashed var(--border); border-radius: 13px; display: grid; place-items: center; text-align: center; padding: 18px; background: color-mix(in srgb,var(--accent-soft) 38%,var(--surface)); cursor: pointer; transition: .16s ease; }
    .drop-zone:hover, .drop-zone.is-dragging, .drop-zone:focus-visible { border-color: var(--accent); background: var(--accent-soft); }
    .drop-zone strong, .drop-zone small { display: block; }
    .drop-zone strong { font-size: 1.05rem; }
    .drop-zone small { color: var(--muted); margin: 5px auto 11px; max-width: 64ch; }
    .drop-message { color: var(--muted); font-size: .84rem; min-height: 1.3em; }
    .stats { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 10px; margin: 18px 0; }
    .stat { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 12px 14px; }
    .stat strong { display: block; font-size: 1.35rem; color: var(--accent); }
    .stat span { color: var(--muted); font-size: .86rem; }
    .tabs { display: flex; flex-wrap: wrap; gap: 8px; border-bottom: 1px solid var(--border); padding-bottom: 10px; margin: 6px 0 14px; }
    .tab-panel[hidden] { display: none; }
    .toolbar { display: grid; grid-template-columns: minmax(240px, 1.6fr) repeat(3, minmax(150px, .8fr)) auto; gap: 10px; margin: 12px 0 16px; align-items: end; }
    .field { display: grid; gap: 5px; color: var(--muted); font-size: .85rem; }
    input, select, textarea { width: 100%; border: 1px solid var(--border); border-radius: 10px; background: var(--surface); color: var(--text); padding: 9px 10px; }
    textarea { min-height: 110px; resize: vertical; }
    .layout { display: grid; grid-template-columns: minmax(0, 2.1fr) minmax(310px, .9fr); gap: 16px; align-items: start; }
    .panel { background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius); box-shadow: var(--shadow); }
    .panel-heading { display: flex; align-items: center; justify-content: space-between; gap: 10px; padding: 14px 16px; border-bottom: 1px solid var(--border); }
    .graph-wrap { position: relative; min-height: 1060px; overflow: hidden; background-image: radial-gradient(circle at 1px 1px, color-mix(in srgb, var(--border) 55%, transparent) 1px, transparent 0); background-size: 22px 22px; border-radius: 0 0 var(--radius) var(--radius); }
    .graph-svg { position: absolute; inset: 0; width: 100%; height: 100%; pointer-events: none; }
    .graph-edge { fill: none; stroke: var(--border); stroke-width: 2; }
    .graph-edge[data-classification="needs_verification"] { stroke: var(--verify); stroke-dasharray: 6 5; }
    .graph-edge[data-classification="contradiction"] { stroke: var(--contradiction); stroke-dasharray: 3 4; }
    .graph-edge-label { fill: var(--text); font: 600 11px var(--font); paint-order: stroke; stroke: var(--surface); stroke-width: 5px; stroke-linejoin: round; }
    .graph-node { position: absolute; width: 190px; min-height: 82px; text-align: left; padding: 10px 11px 10px 15px; box-shadow: 0 7px 18px rgba(0,0,0,.08); transition: transform .16s ease, opacity .16s ease; }
    .graph-node::before { content: ""; position: absolute; inset: 0 auto 0 0; width: 5px; border-radius: 10px 0 0 10px; background: var(--fact); }
    .graph-node[data-classification="contradiction"]::before { background: var(--contradiction); }
    .graph-node[data-classification="needs_verification"]::before { background: var(--verify); }
    .graph-node[data-type="document"] { background: var(--accent-soft); }
    .graph-node[data-type="milestone"] { border-style: dashed; }
    .graph-node.is-selected { transform: translateY(-2px); border-color: var(--accent); box-shadow: 0 0 0 3px color-mix(in srgb, var(--accent) 28%, transparent), var(--shadow); }
    .graph-node.is-dimmed { opacity: .2; }
    .graph-node strong, .graph-node small { display: block; }
    .graph-node small { color: var(--muted); margin-top: 4px; line-height: 1.25; }
    .detail { position: sticky; top: 12px; max-height: calc(100vh - 24px); overflow: auto; }
    .detail-body { padding: 16px; display: grid; gap: 15px; }
    .detail-section { display: grid; gap: 7px; }
    .muted { color: var(--muted); }
    .badges { display: flex; flex-wrap: wrap; gap: 6px; }
    .badge { display: inline-flex; align-items: center; gap: 5px; border: 1px solid currentColor; border-radius: 999px; padding: 3px 8px; font-size: .78rem; color: var(--muted); }
    .badge[data-classification="confirmed_fact"] { color: var(--fact); }
    .badge[data-classification="user_position"] { color: var(--user); }
    .badge[data-classification="other_party_position"] { color: var(--other); }
    .badge[data-classification="contradiction"] { color: var(--contradiction); }
    .badge[data-classification="needs_verification"] { color: var(--verify); }
    .badge[data-classification="possible_violation"] { color: var(--possible); }
    .badge[data-classification="legal_conclusion"] { color: var(--legal); }
    .evidence-list { display: grid; gap: 8px; }
    .evidence-item { border-left: 3px solid var(--border); padding-left: 10px; }
    .legend { display: flex; flex-wrap: wrap; gap: 8px; padding: 12px 16px; border-top: 1px solid var(--border); }
    .table-wrap { overflow-x: auto; border: 1px solid var(--border); border-radius: var(--radius); background: var(--surface); }
    table { width: 100%; border-collapse: collapse; min-width: 880px; }
    th, td { text-align: left; vertical-align: top; border-bottom: 1px solid var(--border); padding: 9px 10px; }
    th { position: sticky; top: 0; background: var(--surface-2); z-index: 1; }
    tr:last-child td { border-bottom: 0; }
    tr:hover td { background: color-mix(in srgb, var(--accent-soft) 55%, transparent); }
    .documents-table th:last-child,
    .documents-table td:last-child {
      width: 1%; min-width: 104px; text-align: center; vertical-align: middle; white-space: nowrap;
    }
    .documents-table .button-link {
      display: inline-flex; align-items: center; justify-content: center; min-height: 36px;
      padding: 6px 12px; line-height: 1; white-space: nowrap;
    }
    .link-button { border: 0; padding: 0; min-height: 0; color: var(--accent); background: transparent; text-align: left; text-decoration: underline; }
    .timeline { display: grid; gap: 10px; }
    .tree-controls { display: flex; gap: 8px; flex-wrap: wrap; padding: 13px 16px; border-bottom: 1px solid var(--border); }
    .work-filter { min-height: 34px; padding: 5px 10px; border-radius: 999px; font-size: .82rem; }
    .work-filter strong { margin-left: 4px; }
    .document-tree { padding: 14px; display: grid; gap: 10px; }
    .tree-proceeding, .tree-document { border: 1px solid var(--border); border-radius: 11px; background: var(--surface); overflow: hidden; }
    .tree-proceeding > summary, .tree-document > summary { cursor: pointer; list-style: none; display: flex; align-items: center; gap: 9px; padding: 10px 12px; }
    .tree-proceeding > summary::-webkit-details-marker, .tree-document > summary::-webkit-details-marker { display: none; }
    .tree-proceeding > summary::before, .tree-document > summary::before { content: '›'; color: var(--accent); font-size: 1.35rem; line-height: 1; transition: transform .15s; }
    .tree-proceeding[open] > summary::before, .tree-document[open] > summary::before { transform: rotate(90deg); }
    .tree-proceeding-title, .tree-document-title { min-width: 0; flex: 1; }
    .tree-proceeding-title strong, .tree-proceeding-title small, .tree-document-title strong, .tree-document-title small { display: block; }
    .tree-proceeding-title small, .tree-document-title small { color: var(--muted); font-size: .8rem; margin-top: 2px; }
    .tree-documents { display: grid; gap: 7px; padding: 0 10px 10px 30px; border-top: 1px solid var(--border); }
    .tree-document { position: relative; margin-top: 8px; }
    .tree-status { border: 1px solid currentColor; border-radius: 999px; padding: 3px 8px; font-size: .76rem; white-space: nowrap; }
    .tree-status.completed { color: var(--fact); }.tree-status.in_progress { color: var(--accent-2); }.tree-status.waiting { color: var(--warning); }.tree-status.needs_review { color: var(--danger); }
    .tree-document-body { padding: 12px 14px 14px 37px; border-top: 1px solid var(--border); display: grid; gap: 10px; }
    .status-editor { display: flex; align-items: center; gap: 9px; flex-wrap: wrap; color: var(--muted); font-size: .82rem; }
    .status-editor select, .status-select { width: auto; min-width: 150px; min-height: 34px; padding: 5px 28px 5px 9px; }
    .tree-file-group { border-left: 2px solid var(--border); padding-left: 12px; }
    .tree-file-group h4 { margin: 0 0 6px; color: var(--accent); font-size: .86rem; }
    .tree-file { display: flex; justify-content: space-between; gap: 12px; padding: 6px 8px; border-radius: 7px; background: var(--surface-2); font-size: .82rem; margin-top: 5px; }
    .tree-file span { min-width: 0; overflow-wrap: anywhere; }.tree-file small { color: var(--muted); white-space: nowrap; }
    .relation-list { display: grid; gap: 8px; }
    .relation-card { display: grid; gap: 4px; padding: 9px 10px; border: 1px solid var(--border); border-left: 4px solid var(--accent); border-radius: 9px; background: var(--surface-2); }
    .relation-card[data-classification="contradiction"] { border-left-color: var(--contradiction); }
    .relation-card[data-classification="needs_verification"] { border-left-color: var(--verify); }
    .relation-card small { color: var(--muted); }
    .timeline details, .legal-card { background: var(--surface); border: 1px solid var(--border); border-radius: 12px; padding: 10px 12px; }
    .timeline summary { cursor: pointer; display: grid; grid-template-columns: 150px 1fr auto; gap: 12px; align-items: baseline; }
    .timeline .event-body { padding: 10px 0 2px 162px; }
    .legal-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px; }
    .legal-card { display: grid; gap: 10px; border-left: 5px solid var(--verify); }
    .legal-card[data-classification="contradiction"] { border-left-color: var(--contradiction); }
    .legal-card[data-classification="possible_violation"] { border-left-color: var(--possible); }
    .source-note { font-family: var(--font-mono); font-size: .8rem; overflow-wrap: anywhere; color: var(--muted); }
    .empty { padding: 30px; text-align: center; color: var(--muted); }
    .sr-only { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip: rect(0,0,0,0); white-space: nowrap; border: 0; }
    footer { margin-top: 22px; color: var(--muted); font-size: .84rem; }
    @media (max-width: 1040px) {
      .toolbar { grid-template-columns: repeat(2, minmax(0, 1fr)); }
      .layout { grid-template-columns: 1fr; }
      .detail { position: static; max-height: none; }
      .graph-wrap { min-height: 1480px; }
    }
    @media (max-width: 720px) {
      .app { padding-top: 12px; }
      .topbar { align-items: stretch; }
      .topbar .top-actions { display: grid; }
      .stats { grid-template-columns: repeat(2, minmax(0, 1fr)); }
      .toolbar { grid-template-columns: 1fr; }
      dl { grid-template-columns: 1fr; gap: 2px; }
      dd { margin-bottom: 8px; }
      .timeline summary { grid-template-columns: 1fr; gap: 3px; }
      .timeline .event-body { padding-left: 0; }
      .legal-grid { grid-template-columns: 1fr; }
      .import-panel { grid-template-columns: 1fr; }
      .graph-wrap { min-height: 1580px; }
    }
    @media (max-width: 420px) {
      .topbar { display: grid; }
      .stats { grid-template-columns: 1fr; }
      .tabs button { flex: 1 1 45%; }
      .panel-heading { align-items: flex-start; flex-direction: column; }
    }
    @media (prefers-reduced-motion: reduce) { * { scroll-behavior: auto !important; transition: none !important; } }
    @media print { .toolbar, .tabs, .top-actions, #branch-action, .notes-box { display: none !important; } .app { width: 100%; padding: 0; } .panel { box-shadow: none; } .detail { max-height: none; position: static; } }
  </style>
</head>
<body>
  <main class="app">
    <header>
      <div class="topbar">
        <div>
          <div class="eyebrow">Локальна доказова система</div>
          <h1>Справа № 754/3701/24</h1>
          <p class="subtitle">Документ → підтверджений факт → процесуальна подія → причинний зв'язок → окрема правова перевірка.</p>
        </div>
        <div class="top-actions"><a id="caseflow-back" class="button-link" href="/" hidden>← CaseFlow</a><button id="add-document" class="primary" type="button">＋ Додати документ</button><button id="theme-toggle" type="button" aria-label="Змінити тему">Темна тема</button></div>
      </div>
      <p class="privacy" id="privacy-warning"></p>
      <div class="stats" aria-label="Контрольні показники">
        <div class="stat"><strong id="stat-proceedings">8</strong><span>проваджень</span></div>
        <div class="stat"><strong id="stat-documents"></strong><span>логічних документів</span></div>
        <div class="stat"><strong id="stat-events"></strong><span>подій у хронології</span></div>
        <div class="stat"><strong id="stat-files"></strong><span>унікальних SHA-256 у реєстрі</span></div>
      </div>
      <section class="panel import-panel" id="import-panel" aria-labelledby="import-title">
        <div class="import-fields">
          <div><div class="eyebrow">Локальне додавання</div><h2 id="import-title">Новий пакет документа</h2></div>
          <label class="field">Провадження<select id="import-proceeding"></select></label>
          <label class="field">Потік<select id="import-stream"><option>Мій документ</option><option>Від суду</option></select></label>
          <p class="drop-message" id="drop-message">В інсталяційній версії пакет зберігається у 00_INBOX; автономний HTML показує локальний попередній перегляд.</p>
        </div>
        <div class="drop-zone" id="drop-zone" tabindex="0" role="button" aria-label="Додати RAR, ZIP або окремий файл">
          <input id="local-file-input" type="file" accept=".rar,.zip,.pdf,.doc,.docx,.rtf,.txt,.html,.htm,.png,.jpg,.jpeg,.p7s" multiple hidden>
          <div><strong>Перетягніть RAR-архів або окремий файл</strong><small>RAR/ZIP зберігається як один пакет, а його склад розкладається у дереві: основний документ, додатки, технічні файли та підписи КЕП.</small><button id="choose-local-file" type="button">Вибрати файл</button></div>
        </div>
      </section>
    </header>

    <nav class="tabs" aria-label="Розділи мапи">
      <button type="button" data-tab="map" aria-selected="true">Причинна мапа</button>
      <button type="button" data-tab="documents" aria-selected="false">Реєстр документів</button>
      <button type="button" data-tab="tree" aria-selected="false">Дерево документів</button>
      <button type="button" data-tab="timeline" aria-selected="false">Хронологія</button>
      <button type="button" data-tab="legal" aria-selected="false">Правова перевірка</button>
      <button type="button" data-tab="inventory" aria-selected="false">Інвентаризація</button>
    </nav>

    <section class="toolbar" aria-label="Пошук і фільтри">
      <label class="field">Пошук
        <input id="search" type="search" placeholder="Номер, дата, документ, учасник, статус…" autocomplete="off">
      </label>
      <label class="field">Провадження
        <select id="filter-proceeding"><option value="">Усі провадження</option></select>
      </label>
      <label class="field">Класифікація
        <select id="filter-classification"><option value="">Усі категорії</option></select>
      </label>
      <label class="field">Вид документа
        <select id="filter-role"><option value="">Усі види</option></select>
      </label>
      <button id="reset-filters" type="button">Скинути</button>
    </section>

    <section id="tab-map" class="tab-panel">
      <div class="layout">
        <section class="panel" aria-labelledby="graph-title">
          <div class="panel-heading"><div><h2 id="graph-title">Причинний граф</h2><p class="muted">Виберіть вузол; пунктиром позначено зв'язки, що потребують перевірки.</p></div><button id="expand-all" type="button">Розгорнути все</button></div>
          <div id="graph" class="graph-wrap" role="group" aria-label="Інтерактивна причинна мапа">
            <svg id="graph-svg" class="graph-svg" aria-hidden="true"></svg>
          </div>
          <div id="legend" class="legend" aria-label="Легенда класифікації"></div>
        </section>
        <aside id="detail" class="panel detail" aria-live="polite">
          <div class="panel-heading"><h2>Детальна картка</h2><button id="branch-action" type="button">Згорнути гілку</button></div>
          <div id="detail-body" class="detail-body"></div>
        </aside>
      </div>
    </section>

    <section id="tab-documents" class="tab-panel" hidden>
      <div class="panel-heading"><div><h2>Повний реєстр логічних документів</h2><p class="muted" id="documents-count"></p></div></div>
      <div class="table-wrap"><table class="documents-table"><thead><tr><th>Дата</th><th>ID</th><th>Провадження</th><th>Назва</th><th>Вид</th><th>Класифікація</th><th>Статус</th><th>Файл</th></tr></thead><tbody id="documents-body"></tbody></table></div>
    </section>

    <section id="tab-tree" class="tab-panel" hidden>
      <div class="panel">
        <div class="panel-heading"><div><h2>Детальне дерево документів</h2><p class="muted" id="tree-count"></p></div></div>
        <div class="tree-controls" role="group" aria-label="Статус опрацювання">
          <button class="work-filter" type="button" data-work-status="all" aria-pressed="true">Усі <strong id="work-all">0</strong></button>
          <button class="work-filter" type="button" data-work-status="completed" aria-pressed="false">Завершені <strong id="work-completed">0</strong></button>
          <button class="work-filter" type="button" data-work-status="in_progress" aria-pressed="false">В роботі <strong id="work-in-progress">0</strong></button>
          <button class="work-filter" type="button" data-work-status="waiting" aria-pressed="false">Очікують <strong id="work-waiting">0</strong></button>
          <button class="work-filter" type="button" data-work-status="needs_review" aria-pressed="false">Потребують перевірки <strong id="work-needs-review">0</strong></button>
        </div>
        <div class="document-tree" id="document-tree"></div>
      </div>
    </section>

    <section id="tab-timeline" class="tab-panel" hidden>
      <div class="panel-heading"><div><h2>Хронологія подій</h2><p class="muted" id="events-count"></p></div></div>
      <div id="timeline" class="timeline"></div>
    </section>

    <section id="tab-legal" class="tab-panel" hidden>
      <div class="panel-heading"><div><h2>Окрема правова перевірка</h2><p class="muted">Це перелік питань і можливих ризиків, а не встановлені судом факти чи остаточні правові висновки.</p></div></div>
      <div id="legal-grid" class="legal-grid"></div>
    </section>

    <section id="tab-inventory" class="tab-panel" hidden>
      <div class="panel"><div class="panel-heading"><h2>Інвентаризація та дедуплікація</h2></div><div id="inventory-body" class="detail-body"></div></div>
    </section>

    <footer>Зріз даних: <span id="cutoff"></span>. Автономний файл працює без мережі; інсталяційна версія звертається лише до локального CaseFlow на 127.0.0.1.</footer>
  </main>

  <script>const DATA=__INLINE_DATA__;</script>
  <script>
  (() => {
    'use strict';
    const $ = (selector, root=document) => root.querySelector(selector);
    const $$ = (selector, root=document) => [...root.querySelectorAll(selector)];
    const procById = new Map(DATA.proceedings.map(item => [item.id, item]));
    const docById = new Map(DATA.documents.map(item => [item.id, item]));
    const eventById = new Map(DATA.events.map(item => [item.id, item]));
    const graphNodeById = new Map(DATA.case.graph.nodes.map(item => [item.id, item]));
    const relById = new Map(DATA.relations.map(item => [item.id, item]));
    const labels = DATA.case.classificationLabels;
    const state = { selectedId: DATA.case.graph.rootId, collapsed: new Set(), query: '', proceeding: '', classification: '', role: '' };
    const localDocuments = [];
    const backendDocuments = [];
    const backendStatuses = new Map();
    let localDocumentCounter = 0;
    let treeWorkStatus = 'all';
    let backendAvailable = false;
    let csrfToken = '';
    const workLabels = {completed:'Завершено',in_progress:'В роботі',waiting:'Очікує',needs_review:'Потребує перевірки'};
    const storedStatusOverrides = (() => { try { return JSON.parse(localStorage.getItem('legal-case-map-statuses') || '{}'); } catch { return {}; } })();
    const allDocuments = () => [...DATA.documents, ...backendDocuments, ...localDocuments];

    const esc = value => String(value ?? '').replace(/[&<>'"]/g, char => ({'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}[char]));
    const arr = value => Array.isArray(value) ? value : (value ? [value] : []);
    const norm = value => String(value ?? '').toLocaleLowerCase('uk-UA').replace(/№/g,'').replace(/[^0-9a-zа-яіїєґ]+/giu,'');
    const fmtDate = value => {
      if (!value) return 'Дата не вказана';
      const text = String(value).replace('T',' ');
      const parts = text.slice(0,10).split('-');
      const date = parts.length === 3 ? `${parts[2]}.${parts[1]}.${parts[0]}` : text;
      return text.length > 10 ? `${date} ${text.slice(11,16)}` : date;
    };
    const badge = classification => `<span class="badge" data-classification="${esc(classification)}">${esc(labels[classification] || classification)}</span>`;
    const list = items => arr(items).filter(Boolean).length ? `<ul>${arr(items).filter(Boolean).map(item => `<li>${esc(item)}</li>`).join('')}</ul>` : '<p class="muted">Не зафіксовано.</p>';
    const fileHref = path => {
      if (!path) return '';
      const fromOutput = location.pathname.replace(/\\/g,'/').toLocaleLowerCase().includes('/output/legal-case-map/');
      const prefix = fromOutput ? '../../' : './';
      return encodeURI(prefix + String(path).replace(/\\/g,'/'));
    };
    const linkForPath = (path, label='Відкрити оригінал') => path ? `<a class="button-link" href="${esc(fileHref(path))}" target="_blank" rel="noopener">${esc(label)}</a>` : '<span class="muted">Оригінал не визначено</span>';
    const noteKey = id => `legal-case-map-note:${id}`;
    const formatBytes = value => { const size=Number(value)||0; if(!size)return '0 Б'; const units=['Б','КБ','МБ','ГБ']; const index=Math.min(Math.floor(Math.log(size)/Math.log(1024)),3); return `${(size/1024**index).toFixed(index?1:0)} ${units[index]}`; };
    const statusOptions = current => Object.entries(workLabels).map(([value,label]) => `<option value="${value}" ${value===current?'selected':''}>${esc(label)}</option>`).join('');

    function workStatus(doc) {
      const explicit = storedStatusOverrides[doc.id] || backendStatuses.get(doc.id);
      if (explicit && workLabels[explicit]) return explicit;
      if (doc.local) return 'in_progress';
      const statuses = arr(doc.statuses).join(' ').toLocaleUpperCase('uk-UA');
      if (doc.manualReview || /ПЕРЕВІР|НЕПОВН|ПОШКОДЖ|NOT_VERIFIABLE/.test(`${statuses} ${String(doc.verificationStatus||'').toLocaleUpperCase('uk-UA')}`)) return 'needs_review';
      if (/ОЧІКУ/.test(statuses)) return 'waiting';
      if (/КОМПЛЕКТ/.test(statuses)) return 'completed';
      return 'in_progress';
    }

    async function caseflowApi(path, options={}) {
      const headers={...(options.headers||{})};
      if(options.method && options.method!=='GET') headers['X-Caseflow-Token']=csrfToken;
      if(options.body && !(options.body instanceof FormData)){headers['Content-Type']='application/json';options.body=JSON.stringify(options.body)}
      const response=await fetch(path,{...options,headers});
      const payload=await response.json();
      if(!response.ok||payload.ok===false)throw new Error(payload.error||`HTTP ${response.status}`);
      return payload;
    }

    async function loadBackendTree() {
      if(!backendAvailable)return;
      const tree=await caseflowApi('/api/documents/tree');
      backendDocuments.splice(0);
      backendStatuses.clear();
      const dataIds=new Set(DATA.documents.map(doc=>doc.id));
      for(const group of arr(tree.proceedings)){
        const proceeding=DATA.proceedings.find(item=>item.canonicalNumber===group.number);
        for(const source of arr(group.documents)){
          backendStatuses.set(source.id,source.status);
          if(dataIds.has(source.id))continue;
          const doc={id:source.id,date:source.date||'',submittedDate:null,name:source.name||source.id,role:source.type||'Вхідний пакет',format:'',path:'',sha256:'',proceedingIds:[proceeding?.id||group.number],proceedingNumbers:[group.number],statuses:[source.completeness||'У РОБОТІ'],summary:source.summary||'Пакет у локальній черзі CaseFlow.',isKey:false,source:'CaseFlow',stream:source.flow||'',classification:source.status==='needs_review'?'needs_verification':'confirmed_fact',verificationStatus:source.status,manualReview:source.status==='needs_review',textStatus:'очікує опрацювання',notes:source.statusNote||'',files:arr(source.files).map(file=>({component:file.component,name:file.name,path:file.path,format:String(file.name||'').split('.').at(-1),size:file.bytes,integrity:file.integrity})),backend:true};
          backendDocuments.push(doc);docById.set(doc.id,doc);
        }
      }
      renderDocuments();renderDocumentTree();
    }

    async function initializeBackend() {
      if(!['127.0.0.1','localhost'].includes(location.hostname))return;
      const status=await caseflowApi('/api/status');
      csrfToken=status.csrfToken;backendAvailable=true;
      $('#caseflow-back').hidden=false;
      $('#drop-message').textContent=status.archiveSupport?.rar?'RAR і ZIP зберігаються у 00_INBOX та читаються сервером локально.':'ZIP доступний; для RAR інсталяційний майстер має знайти 7-Zip.';
      await loadBackendTree();
    }

    async function setDocumentStatus(docId,status) {
      storedStatusOverrides[docId]=status;
      localStorage.setItem('legal-case-map-statuses',JSON.stringify(storedStatusOverrides));
      if(backendAvailable){await caseflowApi('/api/documents/status',{method:'POST',body:{docId,status}});await loadBackendTree()}
      renderDocuments();renderDocumentTree();
    }

    function bindStatusEditors(root=document) {
      $$('[data-status-doc]',root).forEach(select=>{
        select.addEventListener('click',event=>event.stopPropagation());
        select.addEventListener('change',()=>setDocumentStatus(select.dataset.statusDoc,select.value).catch(error=>{$('#drop-message').textContent=error.message}));
      });
    }

    function searchable(value) {
      return norm(typeof value === 'string' ? value : JSON.stringify(value));
    }
    function matchesCommon(item) {
      if (state.query && !searchable(item).includes(norm(state.query))) return false;
      if (state.classification && item.classification !== state.classification) return false;
      if (state.proceeding) {
        const ids = arr(item.proceedingIds);
        const number = item.canonicalNumber;
        if (!ids.includes(state.proceeding) && PROC_ID(number) !== state.proceeding && item.id !== state.proceeding) return false;
      }
      return true;
    }
    function PROC_ID(number) { const item = DATA.proceedings.find(p => p.canonicalNumber === number); return item ? item.id : ''; }

    function updateThemeButton(theme) {
      const button = $('#theme-toggle');
      button.textContent = theme === 'dark' ? 'Світла тема' : 'Dracula Mint';
      button.title = theme === 'dark' ? 'Перейти до світлої теми' : 'Увімкнути темну тему Dracula Mint';
    }
    function initializeTheme() {
      const stored = localStorage.getItem('legal-case-map-theme');
      const theme = stored || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
      document.documentElement.dataset.theme = theme;
      updateThemeButton(theme);
    }
    $('#theme-toggle').addEventListener('click', () => {
      const next = document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark';
      document.documentElement.dataset.theme = next;
      localStorage.setItem('legal-case-map-theme', next);
      updateThemeButton(next);
      requestAnimationFrame(drawEdges);
    });

    function populateControls() {
      $('#filter-proceeding').insertAdjacentHTML('beforeend', DATA.proceedings.map(p => `<option value="${esc(p.id)}">${esc(p.canonicalNumber)}</option>`).join(''));
      $('#import-proceeding').innerHTML = DATA.proceedings.map(p => `<option value="${esc(p.id)}">${esc(p.canonicalNumber)}</option>`).join('');
      $('#filter-classification').insertAdjacentHTML('beforeend', Object.entries(labels).map(([key,label]) => `<option value="${esc(key)}">${esc(label)}</option>`).join(''));
      const roles = [...new Set(DATA.documents.map(doc => doc.role).filter(Boolean))].sort((a,b) => a.localeCompare(b,'uk'));
      $('#filter-role').insertAdjacentHTML('beforeend', roles.map(role => `<option value="${esc(role)}">${esc(role)}</option>`).join(''));
      $('#legend').innerHTML = Object.keys(labels).map(badge).join('');
    }

    function switchTab(name) {
      $$('.tabs button').forEach(button => button.setAttribute('aria-selected', String(button.dataset.tab === name)));
      $$('.tab-panel').forEach(panel => { panel.hidden = panel.id !== `tab-${name}`; });
      if (name === 'map') requestAnimationFrame(layoutGraph);
    }
    $$('.tabs button').forEach(button => button.addEventListener('click', () => switchTab(button.dataset.tab)));

    function applyFilters() {
      state.query = $('#search').value.trim();
      state.proceeding = $('#filter-proceeding').value;
      state.classification = $('#filter-classification').value;
      state.role = $('#filter-role').value;
      renderDocuments(); renderDocumentTree(); renderTimeline(); renderLegal(); renderGraphHighlights();
    }
    ['search','filter-proceeding','filter-classification','filter-role'].forEach(id => $(`#${id}`).addEventListener(id === 'search' ? 'input' : 'change', applyFilters));
    $('#reset-filters').addEventListener('click', () => {
      ['search','filter-proceeding','filter-classification','filter-role'].forEach(id => { $(`#${id}`).value = ''; });
      applyFilters();
    });

    function decodeZipName(bytes, utf8) {
      try { return new TextDecoder(utf8 ? 'utf-8' : 'windows-1251').decode(bytes); }
      catch { return new TextDecoder('utf-8').decode(bytes); }
    }
    async function inspectZip(file) {
      const buffer = await file.arrayBuffer();
      const view = new DataView(buffer);
      let eocd = -1;
      for (let offset=Math.max(0,buffer.byteLength-65557); offset<=buffer.byteLength-22; offset++) {
        if (view.getUint32(offset,true) === 0x06054b50) eocd = offset;
      }
      if (eocd < 0) throw new Error('Не знайдено каталог ZIP.');
      const total = view.getUint16(eocd+10,true);
      let offset = view.getUint32(eocd+16,true);
      const entries = [];
      for (let index=0; index<total && offset+46<=buffer.byteLength; index++) {
        if (view.getUint32(offset,true) !== 0x02014b50) break;
        const flags=view.getUint16(offset+8,true), size=view.getUint32(offset+24,true);
        const nameLength=view.getUint16(offset+28,true), extraLength=view.getUint16(offset+30,true), commentLength=view.getUint16(offset+32,true);
        const name=decodeZipName(new Uint8Array(buffer,offset+46,nameLength),Boolean(flags&0x800)).replace(/\\/g,'/');
        offset += 46+nameLength+extraLength+commentLength;
        const parts=name.split('/').filter(Boolean);
        if (!parts.length || name.endsWith('/') || parts.includes('..') || name.startsWith('/')) continue;
        const section=parts[0].toLocaleLowerCase('uk-UA');
        const component=name.toLocaleLowerCase('uk-UA').endsWith('.p7s')?'ПІДПИС КЕП':section==='main'?'ОСНОВНИЙ':section==='atch'?'ДОДАТОК':section==='tech'?'ТЕХНІЧНИЙ':'ФАЙЛ АРХІВУ';
        entries.push({component,name:parts.at(-1),path:name,format:parts.at(-1).split('.').at(-1),size,integrity:'У ZIP',local:true});
      }
      return entries;
    }
    async function addLocalFiles(fileList) {
      const files=[...fileList];
      if(!files.length)return;
      const proceedingId=$('#import-proceeding').value;
      const proceeding=procById.get(proceedingId);
      if(backendAvailable){
        $('#drop-message').textContent='Зберігаю пакет у 00_INBOX…';
        const form=new FormData();
        form.append('proceeding',proceeding?.canonicalNumber||'НОВЕ_ПРОВАДЖЕННЯ');
        const courtStream=$('#import-stream').value==='Від суду';
        form.append('flow',courtStream?'01_ВІД_СУДУ':'02_МОЇ_ДОКУМЕНТИ');
        form.append('channel',courtStream?'ЕСУД_СУД':'ЕСУД_МОЇ');
        form.append('options',JSON.stringify({extractArchives:true,includeOriginals:true,includeCards:true,includeSignatures:true}));
        files.forEach(file=>form.append('files',file,file.name));
        const result=await caseflowApi('/api/upload',{method:'POST',body:form});
        await loadBackendTree();
        $('#drop-message').textContent=`Збережено ${result.saved.length} файл(ів) у ${result.destination}. Статус: «В роботі».`;
        $('#local-file-input').value='';switchTab('tree');return;
      }
      $('#drop-message').textContent='Читаю локальні файли…';
      for (const file of files) {
        const suffix=file.name.split('.').at(-1).toLocaleLowerCase('uk-UA');
        const isArchive=['zip','rar'].includes(suffix);
        let components=[{component:isArchive?`${suffix.toLocaleUpperCase('uk-UA')}-АРХІВ`:'ВХІДНИЙ ФАЙЛ',name:file.name,path:'',format:suffix,size:file.size,integrity:'Локально',local:true}];
        if(suffix==='zip') components=components.concat(await inspectZip(file));
        const id=`LOCAL_${String(++localDocumentCounter).padStart(4,'0')}`;
        const doc={id,date:new Date(file.lastModified||Date.now()).toISOString().slice(0,10),submittedDate:null,name:file.name,role:isArchive?`${suffix.toLocaleUpperCase('uk-UA')}-архів`:'Новий файл',format:suffix,path:'',sha256:'',proceedingIds:[proceedingId],proceedingNumbers:[proceeding?.canonicalNumber||'Невизначене'],statuses:['У РОБОТІ'],summary:suffix==='rar'?'Локальний RAR додано. Повний склад читається інсталяційною версією через 7-Zip.':'Локально доданий пакет; ще не внесений до Реєстру.',isKey:false,source:'Локальний файл',stream:$('#import-stream').value,classification:'needs_verification',verificationStatus:'in_progress',manualReview:false,textStatus:'ще не опрацьовано',notes:'Тимчасовий запис до перезавантаження сторінки.',files:components,local:true};
        localDocuments.push(doc);docById.set(id,doc);
      }
      $('#drop-message').textContent=`Додано ${files.length} файл(ів). Вони позначені «В роботі» та доступні у дереві.`;
      $('#local-file-input').value='';
      renderDocuments();renderDocumentTree();switchTab('tree');
    }
    const dropZone=$('#drop-zone');
    $('#add-document').addEventListener('click',()=>{$('#import-panel').scrollIntoView({behavior:'smooth',block:'center'});dropZone.focus()});
    $('#choose-local-file').addEventListener('click',event=>{event.stopPropagation();$('#local-file-input').click()});
    dropZone.addEventListener('click',()=>$('#local-file-input').click());
    dropZone.addEventListener('keydown',event=>{if(event.key==='Enter'||event.key===' '){event.preventDefault();$('#local-file-input').click()}});
    $('#local-file-input').addEventListener('change',event=>addLocalFiles(event.target.files).catch(error=>{$('#drop-message').textContent=error.message}));
    ['dragenter','dragover'].forEach(type=>dropZone.addEventListener(type,event=>{event.preventDefault();dropZone.classList.add('is-dragging')}));
    ['dragleave','drop'].forEach(type=>dropZone.addEventListener(type,event=>{event.preventDefault();dropZone.classList.remove('is-dragging')}));
    dropZone.addEventListener('drop',event=>addLocalFiles(event.dataTransfer.files).catch(error=>{$('#drop-message').textContent=error.message}));

    function reachableNodes() {
      const visible = new Set([DATA.case.graph.rootId]);
      let changed = true;
      while (changed) {
        changed = false;
        DATA.relations.forEach(rel => {
          if (visible.has(rel.from) && !state.collapsed.has(rel.from) && !visible.has(rel.to)) {
            visible.add(rel.to); changed = true;
          }
        });
      }
      return visible;
    }

    function renderGraph() {
      const graph = $('#graph');
      $$('.graph-node', graph).forEach(node => node.remove());
      DATA.case.graph.nodes.forEach(node => {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = 'graph-node';
        button.dataset.id = node.id;
        button.dataset.type = node.type;
        button.dataset.classification = node.classification;
        button.innerHTML = `<strong>${esc(node.label)}</strong><small>${esc(node.subtitle)}</small>`;
        button.setAttribute('aria-label', `${node.label}. ${node.subtitle}`);
        button.addEventListener('click', () => selectNode(node.id));
        graph.appendChild(button);
      });
      layoutGraph();
    }

    function layoutGraph() {
      const graph = $('#graph');
      const visible = reachableNodes();
      const width = graph.clientWidth;
      const mobile = width < 740;
      const nodeElements = $$('.graph-node', graph);
      if (mobile) {
        const ordered = [...DATA.case.graph.nodes].sort((a,b) => a.level-b.level || a.lane-b.lane);
        let y = 24;
        ordered.forEach(node => {
          const element = nodeElements.find(item => item.dataset.id === node.id);
          if (!visible.has(node.id)) { element.hidden = true; return; }
          element.hidden = false;
          const indent = Math.min(46, node.level * 7 + Math.max(0,node.lane-2)*5);
          element.style.width = `${Math.max(210, width - indent - 24)}px`;
          element.style.left = `${12 + indent}px`;
          element.style.top = `${y}px`;
          y += Math.max(104, element.offsetHeight + 28);
        });
        graph.style.minHeight = `${Math.max(900, y + 30)}px`;
      } else {
        const nodeWidth = width > 1180 ? 205 : 176;
        const lanes = 5;
        const pad = 18;
        const span = Math.max(1, width - nodeWidth - pad*2);
        nodeElements.forEach(element => {
          const node = graphNodeById.get(element.dataset.id);
          if (!visible.has(node.id)) { element.hidden = true; return; }
          element.hidden = false;
          element.style.width = `${nodeWidth}px`;
          const x = pad + (node.lane / (lanes-1)) * span;
          const y = 28 + node.level * 145;
          element.style.left = `${Math.round(x)}px`;
          element.style.top = `${y}px`;
        });
        graph.style.minHeight = '1060px';
      }
      renderGraphHighlights();
      requestAnimationFrame(drawEdges);
    }

    function drawEdges() {
      const graph = $('#graph');
      const svg = $('#graph-svg');
      const graphRect = graph.getBoundingClientRect();
      svg.setAttribute('viewBox', `0 0 ${graph.clientWidth} ${graph.clientHeight}`);
      svg.innerHTML = `<defs><marker id="arrow" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto"><path d="M0,0 L8,4 L0,8 z" fill="var(--border)"></path></marker></defs>`;
      DATA.relations.forEach(rel => {
        const from = $(`.graph-node[data-id="${CSS.escape(rel.from)}"]`, graph);
        const to = $(`.graph-node[data-id="${CSS.escape(rel.to)}"]`, graph);
        if (!from || !to || from.hidden || to.hidden) return;
        const a = from.getBoundingClientRect(); const b = to.getBoundingClientRect();
        const x1 = a.left - graphRect.left + a.width/2; const y1 = a.bottom - graphRect.top;
        const x2 = b.left - graphRect.left + b.width/2; const y2 = b.top - graphRect.top;
        const mid = y1 + (y2-y1)*.52;
        const path = document.createElementNS('http://www.w3.org/2000/svg','path');
        path.setAttribute('d', `M ${x1} ${y1} C ${x1} ${mid}, ${x2} ${mid}, ${x2} ${y2}`);
        path.setAttribute('class','graph-edge'); path.dataset.classification = rel.classification;
        path.setAttribute('marker-end','url(#arrow)');
        svg.appendChild(path);
        const label=document.createElementNS('http://www.w3.org/2000/svg','text');
        label.setAttribute('x',String((x1+x2)/2));label.setAttribute('y',String((y1+y2)/2-7));
        label.setAttribute('text-anchor','middle');label.setAttribute('class','graph-edge-label');
        label.dataset.classification=rel.classification;
        label.textContent=rel.label.length>44?`${rel.label.slice(0,41)}…`:rel.label;
        const title=document.createElementNS('http://www.w3.org/2000/svg','title');title.textContent=rel.label;label.appendChild(title);
        svg.appendChild(label);
      });
    }

    function renderGraphHighlights() {
      $$('.graph-node').forEach(element => {
        const node = graphNodeById.get(element.dataset.id);
        const relevantProc = node.type === 'proceeding' ? node.refId : '';
        const queryOk = !state.query || searchable(node).includes(norm(state.query));
        const classOk = !state.classification || node.classification === state.classification;
        const procOk = !state.proceeding || relevantProc === state.proceeding || arr(node.basisDocumentIds).some(id => arr(docById.get(id)?.proceedingIds).includes(state.proceeding));
        const roleOk = !state.role || (node.type === 'document' && docById.get(node.refId)?.role === state.role);
        element.classList.toggle('is-dimmed', !(queryOk && classOk && procOk && roleOk));
        element.classList.toggle('is-selected', element.dataset.id === state.selectedId);
      });
    }

    function documentEvidenceLinks(ids) {
      const docs = arr(ids).map(id => docById.get(id)).filter(Boolean);
      if (!docs.length) return '<p class="muted">Документи-підстави не визначено.</p>';
      return `<div class="evidence-list">${docs.map(doc => `<div class="evidence-item"><button class="link-button" type="button" data-open-doc="${esc(doc.id)}">${esc(doc.id)} · ${esc(doc.name)}</button><div class="muted">${esc(fmtDate(doc.date))} · ${esc(doc.proceedingNumbers.join(', '))}</div></div>`).join('')}</div>`;
    }

    function relationNodeLabel(id) {
      const node=graphNodeById.get(id);
      if(!node)return id;
      if(node.type==='proceeding')return procById.get(node.refId)?.canonicalNumber||node.label;
      if(node.type==='document')return `${node.refId} · ${docById.get(node.refId)?.name||node.label}`;
      return node.label;
    }

    function relationshipDetails(nodeId) {
      const related=DATA.relations.filter(rel=>rel.from===nodeId||rel.to===nodeId);
      if(!related.length)return '<p class="muted">Прямих причинних зв’язків для цього вузла не визначено.</p>';
      return `<div class="relation-list">${related.map(rel=>{
        const outgoing=rel.from===nodeId,other=outgoing?rel.to:rel.from;
        const basis=arr(rel.basisDocumentIds);
        return `<article class="relation-card" data-classification="${esc(rel.classification)}"><strong>${outgoing?'→':'←'} ${esc(rel.label)}</strong><span>${outgoing?'Веде до':'Походить від'}: ${esc(relationNodeLabel(other))}</span><small>${esc(labels[rel.classification]||rel.classification)} · документів-підстав: ${basis.length}</small>${rel.note?`<small>${esc(rel.note)}</small>`:''}${documentEvidenceLinks(basis)}</article>`;
      }).join('')}</div>`;
    }

    function baseDetail(title, classification, subtitle='') {
      return `<div><div class="badges">${badge(classification)}</div><h3 style="margin-top:8px">${esc(title)}</h3>${subtitle ? `<p class="muted">${esc(subtitle)}</p>` : ''}</div>`;
    }
    function field(label, value) {
      if (value === null || value === undefined || value === '') return '';
      return `<dt>${esc(label)}</dt><dd>${esc(value)}</dd>`;
    }
    function detailProceeding(proc) {
      const graphNode=DATA.case.graph.nodes.find(node=>node.type==='proceeding'&&node.refId===proc.id);
      return baseDetail(proc.canonicalNumber, 'confirmed_fact', proc.title) +
        `<dl>${field('Технічний ключ',proc.folderKey)}${field('Вид',proc.kind)}${field('Суд / інстанція',`${proc.court} · ${proc.instance}`)}${field('Відкрито',fmtDate(proc.openedDate))}${field('Заявник',proc.applicant)}${field('Суддя / склад',proc.judge)}${field('Поточний статус',proc.currentStatus)}${field('Підстава',proc.basis)}${field('Результат',proc.result)}</dl>` +
        `<section class="detail-section"><h3>Заявлені вимоги</h3>${list(proc.claims)}</section>` +
        `<section class="detail-section"><h3>Подані докази</h3>${list(proc.submittedEvidence)}</section>` +
        `<section class="detail-section"><h3>Заперечення</h3>${list(proc.objections)}</section>` +
        `<section class="detail-section"><h3>Проміжні ухвали</h3>${list(proc.interimRulings)}</section>` +
        `<section class="detail-section"><h3>Остаточне рішення</h3><p>${esc(proc.finalDecision || 'Розгляд не завершено.')}</p></section>` +
        `<section class="detail-section"><h3>Процесуальні наслідки</h3>${list(proc.consequences)}</section>` +
        `<section class="detail-section"><h3>Пов'язані провадження</h3>${list(proc.relatedProceedingIds.map(id => procById.get(id)?.canonicalNumber).filter(Boolean))}</section>` +
        `<section class="detail-section"><h3>Документи-підстави</h3>${documentEvidenceLinks(proc.evidenceDocumentIds)}</section>` +
        `<section class="detail-section"><h3>Вхідні та вихідні зв’язки</h3>${graphNode?relationshipDetails(graphNode.id):'<p class="muted">Вузол провадження ще не додано до причинної схеми.</p>'}</section>`;
    }
    function detailDocument(doc) {
      const files = doc.files || [];
      const graphNode=DATA.case.graph.nodes.find(node=>node.type==='document'&&node.refId===doc.id);
      const fileRows = files.length ? `<div class="evidence-list">${files.map(file => `<div class="evidence-item"><div><strong>${esc(file.component)}</strong> · ${esc(file.name)}</div><div class="muted">${esc(file.format.toUpperCase())} · ${file.size ? Number(file.size).toLocaleString('uk-UA')+' байт' : 'розмір невідомий'}${file.manualReview ? ' · Потрібен ручний перегляд' : ''}${file.isSignature ? ' · Підпис не перевірено криптографічно' : ''}</div>${linkForPath(file.path,'Відкрити файл')}</div>`).join('')}</div>` : '<p class="muted">Файли не прив’язані.</p>';
      return baseDetail(`${doc.id} · ${doc.name}`, doc.classification, `${fmtDate(doc.date)} · ${doc.role}`) +
        `<dl>${field('Провадження',doc.proceedingNumbers.join(', '))}${field('Джерело / потік',[doc.source,doc.stream].filter(Boolean).join(' · '))}${field('Статус звірки',doc.verificationStatus)}${field('SHA-256 основного файла',doc.sha256)}${field('Текст',doc.textStatus)}</dl>` +
        `<section class="detail-section"><h3>Короткий нейтральний опис</h3><p>${esc(doc.summary)}</p></section>` +
        `<section class="detail-section"><h3>Підтверджені факти</h3>${list(doc.confirmedFacts)}</section>` +
        (doc.userPosition ? `<section class="detail-section"><h3>Позиція користувача</h3><p>${esc(doc.userPosition)}</p></section>` : '') +
        (arr(doc.contradictions).length ? `<section class="detail-section"><h3>Суперечності</h3>${list(doc.contradictions)}</section>` : '') +
        `<section class="detail-section"><h3>Процесуальний наслідок</h3><p>${esc(doc.processConsequence || 'Окремий наслідок не встановлено.')}</p></section>` +
        `<section class="detail-section"><h3>Оригінальний комплект</h3>${fileRows}</section>` +
        `<section class="detail-section"><h3>Зв’язки документа на карті</h3>${graphNode?relationshipDetails(graphNode.id):'<p class="muted">Документ є у дереві доказів, але не винесений в окремий причинний вузол.</p>'}</section>`;
    }
    function detailMilestone(node) {
      const related = DATA.relations.filter(rel => rel.from === node.id || rel.to === node.id);
      return baseDetail(node.label, node.classification, node.subtitle) +
        `<section class="detail-section"><h3>Причинні зв'язки</h3>${relationshipDetails(node.id)}</section>` +
        `<section class="detail-section"><h3>Документи-підстави</h3>${documentEvidenceLinks(node.basisDocumentIds || related.flatMap(rel => rel.basisDocumentIds))}</section>`;
    }
    function detailClaim() {
      const claim = DATA.case.initialClaim;
      return baseDetail(claim.title, claim.classification, `подано ${fmtDate(claim.submittedDate)}`) +
        `<dl>${field('Дата документа',fmtDate(claim.documentDate))}${field('Дата подання',fmtDate(claim.submittedDate))}${field('Дата реєстрації',fmtDate(claim.registeredDate))}${field('Позивач',claim.plaintiff)}${field('Представник',claim.plaintiffRepresentative)}${field('Відповідач',claim.defendants.join(', '))}${field('Предмет',claim.subject)}${field('Ціна позову',claim.claimPrice)}</dl>` +
        `<section class="detail-section"><h3>Розмежування дат</h3><p>${esc(claim.dateNote)}</p></section>` +
        `<section class="detail-section"><h3>Первинні вимоги</h3>${list(claim.initialDemands)}</section>` +
        `<section class="detail-section"><h3>Фактичні обставини</h3>${list(claim.factualCircumstances)}</section>` +
        `<section class="detail-section"><h3>Правові підстави, зазначені у позові</h3>${list(claim.legalGroundsStatedInClaim)}</section>` +
        `<section class="detail-section"><h3>Заявлені суми</h3>${list(claim.amounts.map(item => `${item.label}: ${item.value}`))}</section>` +
        `<section class="detail-section"><h3>Додані докази</h3>${list(claim.attachedEvidence)}</section>` +
        `<section class="detail-section"><h3>Направлення учасникам</h3><p>${esc(claim.proofOfSending)}</p></section>` +
        `<section class="detail-section"><h3>Зміни й уточнення</h3><p>${esc(claim.amendments)}</p></section>` +
        `<section class="detail-section"><h3>Оригінал</h3>${linkForPath(claim.originalFile)}</section>` +
        `<section class="detail-section"><h3>Документи-підстави</h3>${documentEvidenceLinks(claim.basisDocumentIds)}</section>`;
    }

    function selectNode(id) {
      state.selectedId = id;
      const node = graphNodeById.get(id);
      let content = '';
      if (id === 'doc-DOC_0001') content = detailClaim();
      else if (node?.type === 'proceeding') content = detailProceeding(procById.get(node.refId));
      else if (node?.type === 'document') content = detailDocument(docById.get(node.refId));
      else if (node) content = detailMilestone(node);
      else if (docById.has(id)) content = detailDocument(docById.get(id));
      else if (procById.has(id)) content = detailProceeding(procById.get(id));
      else content = '<p class="empty">Картку не знайдено.</p>';
      const notes = localStorage.getItem(noteKey(id)) || '';
      content += `<section class="detail-section notes-box"><h3>Власні примітки</h3><textarea id="local-note" aria-label="Власні примітки" placeholder="Зберігаються тільки у цьому браузері">${esc(notes)}</textarea></section>`;
      $('#detail-body').innerHTML = content;
      $('#local-note')?.addEventListener('input', event => localStorage.setItem(noteKey(id), event.target.value));
      $$('[data-open-doc]', $('#detail-body')).forEach(button => button.addEventListener('click', () => { selectNode(button.dataset.openDoc); $('#detail').scrollIntoView({behavior:'smooth',block:'start'}); }));
      const canCollapse = graphNodeById.has(id) && DATA.relations.some(rel => rel.from === id);
      $('#branch-action').hidden = !canCollapse;
      $('#branch-action').textContent = state.collapsed.has(id) ? 'Розгорнути гілку' : 'Згорнути гілку';
      renderGraphHighlights();
    }
    $('#branch-action').addEventListener('click', () => {
      if (state.collapsed.has(state.selectedId)) state.collapsed.delete(state.selectedId); else state.collapsed.add(state.selectedId);
      selectNode(state.selectedId); layoutGraph();
    });
    $('#expand-all').addEventListener('click', () => { state.collapsed.clear(); layoutGraph(); selectNode(state.selectedId); });

    function renderDocumentTree() {
      const documents=allDocuments();
      const counts={all:documents.length,completed:0,in_progress:0,waiting:0,needs_review:0};
      documents.forEach(doc=>{counts[workStatus(doc)]++});
      $('#work-all').textContent=counts.all;$('#work-completed').textContent=counts.completed;$('#work-in-progress').textContent=counts.in_progress;$('#work-waiting').textContent=counts.waiting;$('#work-needs-review').textContent=counts.needs_review;
      const filtered=documents.filter(doc=>matchesCommon(doc)&&(!state.role||doc.role===state.role)&&(treeWorkStatus==='all'||workStatus(doc)===treeWorkStatus));
      const groups=new Map();
      filtered.forEach(doc=>{const procId=arr(doc.proceedingIds)[0]||'unassigned';if(!groups.has(procId))groups.set(procId,[]);groups.get(procId).push(doc)});
      $('#tree-count').textContent=`Показано ${filtered.length} із ${documents.length}. Статус визначено за комплектністю, звіркою та локальною чергою.`;
      $('#document-tree').innerHTML=[...groups.entries()].map(([procId,docs])=>{
        const proc=procById.get(procId);docs.sort((a,b)=>String(b.date||'').localeCompare(String(a.date||''))||a.id.localeCompare(b.id));
        const number=proc?.canonicalNumber||docs[0]?.proceedingNumbers?.[0]||'Невизначене провадження';
        const groupCounts=docs.reduce((result,doc)=>{const status=workStatus(doc);result[status]=(result[status]||0)+1;return result},{});
        const chips=Object.entries(groupCounts).map(([status,value])=>`<span class="tree-status ${esc(status)}">${esc(workLabels[status])}: ${value}</span>`).join('');
        const open=docs.some(doc=>doc.local)||/відкрит|триває|робот/i.test(proc?.currentStatus||'');
        return `<details class="tree-proceeding" ${open?'open':''}><summary><span class="tree-proceeding-title"><strong>${esc(number)}</strong><small>${esc(proc?.currentStatus||'Новий локальний пакет')} · ${docs.length} документів</small></span>${chips}</summary><div class="tree-documents">${docs.map(renderTreeDocument).join('')}</div></details>`;
      }).join('')||'<p class="empty">Документів за вибраними фільтрами немає.</p>';
      bindStatusEditors($('#document-tree'));
    }

    function renderTreeDocument(doc) {
      const status=workStatus(doc);
      const grouped=arr(doc.files).reduce((result,file)=>{const key=file.component||'ІНШЕ';(result[key]??=[]).push(file);return result},{});
      const files=Object.entries(grouped).map(([component,items])=>`<section class="tree-file-group"><h4>${esc(component)} · ${items.length}</h4>${items.map(file=>`<div class="tree-file"><span>${file.path?`<a href="${esc(fileHref(file.path))}" target="_blank" rel="noopener">${esc(file.name)}</a>`:esc(file.name)}</span><small>${esc(String(file.format||'').toLocaleUpperCase('uk-UA'))} · ${formatBytes(file.size)}</small></div>`).join('')}</section>`).join('');
      return `<details class="tree-document"><summary><span class="tree-document-title"><strong>${esc(doc.id)} · ${esc(doc.name)}</strong><small>${esc(fmtDate(doc.date))} · ${esc(doc.role)} · ${esc(doc.stream||'Потік не вказано')}</small></span><span class="tree-status ${esc(status)}">${esc(workLabels[status])}</span></summary><div class="tree-document-body"><p>${esc(doc.summary||'Опис відсутній.')}</p><label class="status-editor">Робочий статус <select data-status-doc="${esc(doc.id)}">${statusOptions(status)}</select></label><div class="badges">${badge(doc.classification)}${arr(doc.statuses).map(value=>`<span class="badge">${esc(value)}</span>`).join('')}</div>${files||'<p class="muted">Файли не прив’язані.</p>'}</div></details>`;
    }
    $$('[data-work-status]').forEach(button=>button.addEventListener('click',()=>{treeWorkStatus=button.dataset.workStatus;$$('[data-work-status]').forEach(item=>item.setAttribute('aria-pressed',String(item===button)));renderDocumentTree()}));

    function renderDocuments() {
      const documents=allDocuments();
      const filtered = documents.filter(doc => matchesCommon(doc) && (!state.role || doc.role === state.role));
      $('#documents-count').textContent = `Показано ${filtered.length} із ${documents.length}.`;
      $('#documents-body').innerHTML = filtered.length ? filtered.map(doc => `<tr><td>${esc(fmtDate(doc.date))}</td><td><button type="button" class="link-button" data-doc-row="${esc(doc.id)}">${esc(doc.id)}</button></td><td>${esc(doc.proceedingNumbers.join(', '))}</td><td>${esc(doc.name)}${doc.isKey ? '<div class="muted">Ключовий документ</div>' : ''}</td><td>${esc(doc.role)}</td><td>${badge(doc.classification)}</td><td><select class="status-select" data-status-doc="${esc(doc.id)}">${statusOptions(workStatus(doc))}</select></td><td>${doc.local?'<span class="muted">Локально</span>':linkForPath(doc.path,'Відкрити')}</td></tr>`).join('') : '<tr><td colspan="8" class="empty">Нічого не знайдено.</td></tr>';
      $$('[data-doc-row]').forEach(button => button.addEventListener('click', () => { selectNode(button.dataset.docRow); switchTab('map'); $('#detail').scrollIntoView({behavior:'smooth'}); }));
      bindStatusEditors($('#documents-body'));
    }

    function renderTimeline() {
      const filtered = DATA.events.filter(event => matchesCommon(event)).sort((a,b) => String(a.date||'').localeCompare(String(b.date||'')) || a.id.localeCompare(b.id));
      $('#events-count').textContent = `Показано ${filtered.length} із ${DATA.events.length}.`;
      $('#timeline').innerHTML = filtered.length ? filtered.map(event => `<details><summary><time>${esc(fmtDate(event.date))}</time><strong>${esc(event.title)}</strong>${badge(event.classification)}</summary><div class="event-body"><p>${esc(event.description)}</p><dl>${field('Провадження',event.proceedingNumbers.join(', '))}${field('Учасник / орган',event.actor)}${field('Статус',event.status)}${field('Наступна дія',event.nextAction)}${field('Строк',event.deadline)}</dl>${event.documentIds.length ? `<div style="margin-top:10px">${documentEvidenceLinks(event.documentIds)}</div>` : ''}</div></details>`).join('') : '<p class="empty">Подій не знайдено.</p>';
      $$('[data-open-doc]', $('#timeline')).forEach(button => button.addEventListener('click', () => { selectNode(button.dataset.openDoc); switchTab('map'); }));
    }

    function renderLegal() {
      const items = DATA.case.legalReview.filter(item => {
        if (state.query && !searchable(item).includes(norm(state.query))) return false;
        if (state.classification && item.classification !== state.classification) return false;
        if (state.proceeding && !item.documentIds.some(id => arr(docById.get(id)?.proceedingIds).includes(state.proceeding))) return false;
        return true;
      });
      $('#legal-grid').innerHTML = items.length ? items.map(item => `<article class="legal-card" data-classification="${esc(item.classification)}"><div class="badges">${badge(item.classification)}</div><h3>${esc(item.title)}</h3><div><strong>Факт</strong><p>${esc(item.fact)}</p></div>${item.userPosition ? `<div><strong>Позиція користувача</strong><p>${esc(item.userPosition)}</p></div>` : ''}<div><strong>Питання для перевірки</strong><p>${esc(item.question)}</p></div><div><strong>Можливий наслідок</strong><p>${esc(item.causalConsequence)}</p></div><div><strong>Документи</strong>${documentEvidenceLinks(item.documentIds)}</div>${item.norms.length ? `<div><strong>Норми</strong>${list(item.norms.map(normItem => `${normItem.title}, ${normItem.article}. Офіційне джерело: ${normItem.url}`))}</div>` : ''}</article>`).join('') : '<p class="empty">Питань не знайдено.</p>';
      $$('[data-open-doc]', $('#legal-grid')).forEach(button => button.addEventListener('click', () => { selectNode(button.dataset.openDoc); switchTab('map'); }));
    }

    function renderInventory() {
      const inv = DATA.case.inventory;
      const ext = Object.entries(inv.extensionCounts || {}).sort((a,b) => b[1]-a[1]).map(([key,value]) => `${key}: ${Number(value).toLocaleString('uk-UA')}`);
      $('#inventory-body').innerHTML = `<div class="stats"><div class="stat"><strong>${Number(inv.logicalDocuments).toLocaleString('uk-UA')}</strong><span>логічних документів</span></div><div class="stat"><strong>${Number(inv.registeredPhysicalFiles).toLocaleString('uk-UA')}</strong><span>фізичних рядків у реєстрі</span></div><div class="stat"><strong>${Number(inv.registeredUniqueSha256).toLocaleString('uk-UA')}</strong><span>унікальних SHA-256 у реєстрі</span></div><div class="stat"><strong>${inv.actualUniqueSha256 == null ? '—' : Number(inv.actualUniqueSha256).toLocaleString('uk-UA')}</strong><span>унікальних SHA-256 у 01/02</span></div></div>` +
        `<dl>${field('Фактичних файлів у 01/02',inv.actualFileCount)}${field('Дублікатних фізичних рядків у реєстрі',inv.registeredDuplicateRows)}${field('Дублікатних файлів у фактичному скані',inv.actualDuplicateRows)}${field('Розбіжностей SHA з реєстром',inv.hashMismatches.length)}${field('Відсутніх зареєстрованих шляхів',inv.missingRegisteredPaths.length)}${field('P7S та похідних підписів',inv.signatureRows)}${field('Зіставлено за назвою',inv.signatureFilenamePairs)}${field('Криптографічно перевірено',inv.signaturesCryptographicallyVerified)}</dl>` +
        `<section class="detail-section"><h3>Розширення фактичних файлів</h3>${list(ext)}</section>` +
        `<section class="detail-section"><h3>Контрольний стан 785/816</h3><p>${esc(inv.controlStateComparison.note)}</p></section>` +
        `<section class="detail-section"><h3>Метод</h3><p>Логічні документи рахуються за аркушем «Документи», події - за «Хронологією», фізичні файли - за «Файлами» та рекурсивним скануванням 01_ОПРАЦЬОВАНО і 02_РОЗПАКОВАНО. Однаковий SHA-256 не створює нового логічного вузла.</p></section>`;
    }

    function initializeSummary() {
      const inv = DATA.case.inventory;
      $('#privacy-warning').textContent = DATA.case.confidentialityWarning;
      $('#stat-proceedings').textContent = DATA.proceedings.length.toLocaleString('uk-UA');
      $('#stat-documents').textContent = DATA.documents.length.toLocaleString('uk-UA');
      $('#stat-events').textContent = DATA.events.length.toLocaleString('uk-UA');
      $('#stat-files').textContent = inv.registeredUniqueSha256.toLocaleString('uk-UA');
      $('#cutoff').textContent = fmtDate(DATA.case.dataCutoff);
    }

    initializeTheme(); populateControls(); initializeSummary(); renderGraph(); renderDocuments(); renderDocumentTree(); renderTimeline(); renderLegal(); renderInventory(); selectNode(state.selectedId);
    initializeBackend().catch(error=>{$('#drop-message').textContent=`Локальний сервер недоступний: ${error.message}. Працює автономний режим.`});
    addEventListener('resize', () => requestAnimationFrame(layoutGraph));
    if ('ResizeObserver' in window) new ResizeObserver(() => requestAnimationFrame(layoutGraph)).observe($('#graph'));
  })();
  </script>
</body>
</html>'''


def write_outputs(data: dict[str, Any]) -> dict[str, Path]:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    json_path = OUTPUT_DIR / "map-data.json"
    json_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    inline = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    inline = inline.replace("</", "<\\/").replace("<!--", "<\\!--")
    rendered = HTML_TEMPLATE.replace("__INLINE_DATA__", inline)
    index_path = OUTPUT_DIR / "index.html"
    embedded_path = ROOT / "legal-case-mind-map.html"
    served_path = ROOT / "caseflow" / "static" / "legal-case-map.html"
    pages_path = ROOT / "docs" / "map.html"
    index_path.write_text(rendered, encoding="utf-8")
    embedded_path.write_text(rendered, encoding="utf-8")
    served_path.parent.mkdir(parents=True, exist_ok=True)
    served_path.write_text(rendered, encoding="utf-8")
    pages_path.parent.mkdir(parents=True, exist_ok=True)
    pages_path.write_text(rendered, encoding="utf-8")
    return {"json": json_path, "index": index_path, "embedded": embedded_path, "served": served_path, "pages": pages_path}


def validate(data: dict[str, Any], paths: dict[str, Path]) -> list[str]:
    errors: list[str] = []
    numbers = {item["canonicalNumber"] for item in data["proceedings"]}
    missing = set(CANONICAL_PROCEEDINGS).difference(numbers)
    if missing:
        errors.append("Відсутні провадження: " + ", ".join(sorted(missing)))
    ids = {doc["id"] for doc in data["documents"]}
    for relation in data["relations"]:
        absent = set(relation["basisDocumentIds"]).difference(ids)
        if absent:
            errors.append(f"{relation['id']}: відсутні документи-підстави {sorted(absent)}")
    html_text = paths["index"].read_text(encoding="utf-8")
    forbidden = ["XMLHttpRequest", "WebSocket(", "https://cdn", "fonts.googleapis"]
    for token in forbidden:
        if token in html_text:
            errors.append(f"В HTML знайдено заборонений мережевий маркер: {token}")
    if paths["embedded"].stat().st_size > 2 * 1024 * 1024:
        errors.append(f"Вбудована HTML-версія перевищує 2 МБ: {paths['embedded'].stat().st_size} байт")
    if html_text.count("__INLINE_DATA__"):
        errors.append("Дані не вбудовано до HTML")
    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description="Побудувати автономну доказову мапу справи 754/3701/24")
    parser.add_argument("--skip-hash-audit", action="store_true", help="не перераховувати SHA-256 фактичних файлів")
    args = parser.parse_args()
    if not REGISTER_PATH.exists():
        print(f"Не знайдено реєстр: {REGISTER_PATH}", file=sys.stderr)
        return 2
    data = build_case_data(skip_hash_audit=args.skip_hash_audit)
    paths = write_outputs(data)
    errors = validate(data, paths)
    report = {
        "proceedings": len(data["proceedings"]),
        "documents": len(data["documents"]),
        "events": len(data["events"]),
        "relations": len(data["relations"]),
        "registeredPhysicalFiles": data["case"]["inventory"]["registeredPhysicalFiles"],
        "registeredUniqueSha256": data["case"]["inventory"]["registeredUniqueSha256"],
        "actualFileCount": data["case"]["inventory"]["actualFileCount"],
        "actualUniqueSha256": data["case"]["inventory"]["actualUniqueSha256"],
        "embeddedBytes": paths["embedded"].stat().st_size,
        "errors": errors,
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 1 if errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
