from __future__ import annotations

import hashlib
import json
import mimetypes
import re
import shutil
import subprocess
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path, PurePosixPath

from openpyxl import load_workbook
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
STAGING_ROOT = ROOT / "tmp" / "staging" / "2_754_207_25" / "BATCH_0003_FULL"
STAGING_MANIFEST = STAGING_ROOT / "staging_manifest.json"
CATALOG = STAGING_ROOT / "logical_catalog.json"
REGISTER = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
UNPACKED = ROOT / "02_РОЗПАКОВАНО" / "2_754_207_25"
PREPARED_ROOT = ROOT / "tmp" / "finalize" / "BATCH_0003_PREPARED"
PREPARED_DOCS = PREPARED_ROOT / "documents"
PREPARED_SUPPLEMENTS = PREPARED_ROOT / "supplements"
PREPARED_ARCHIVES = PREPARED_ROOT / "processed_archives"
PREPARED_EVIDENCE = PREPARED_ROOT / "evidence"
DRAFT_MANIFEST = PREPARED_ROOT / "BATCH_0003_manifest_draft.json"
CHROME = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")
SCREENSHOT = (
    ROOT
    / "00_INBOX"
    / "2_754_207_25"
    / "2026-07-17_Скріншот вкладки документи користувача у провадженні 2_754_207_25.png"
)


def rel(path: Path) -> str:
    return str(path.relative_to(ROOT)).replace("/", "\\")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def compound_suffix(name: str) -> str:
    lower = name.lower()
    if lower.endswith(".p7s.2"):
        return ".p7s.2"
    return Path(name).suffix.lower()


def mime_for(path: Path) -> str:
    lower = path.name.lower()
    if lower.endswith(".p7s") or lower.endswith(".p7s.2"):
        return "application/pkcs7-signature"
    return mimetypes.guess_type(path.name)[0] or "application/octet-stream"


def sanitize(value: str, limit: int = 92) -> str:
    value = value.replace("№", "")
    value = re.sub(r"[/\\()']", "_", value)
    value = re.sub(r"[<>:\"|?*]", "_", value)
    value = re.sub(r"[\s,;]+", "_", value)
    value = re.sub(r"_+", "_", value).strip("_. ")
    return value[:limit].rstrip("_. ") or "файл"


def descriptive_leaf(entry: str, limit: int = 34) -> str:
    leaf = PurePosixPath(entry.replace("\\", "/")).name
    leaf = re.sub(r"\.p7s(?:\.2)?$", "", leaf, flags=re.I)
    return sanitize(Path(leaf).stem, limit)


def unique_target(folder: Path, stem: str, suffix: str) -> Path:
    candidate = folder / f"{stem}{suffix}"
    counter = 2
    while candidate.exists():
        candidate = folder / f"{stem}_{counter}{suffix}"
        counter += 1
    return candidate


def reset_prepared_root() -> None:
    target = PREPARED_ROOT.resolve()
    allowed = (ROOT / "tmp" / "finalize").resolve()
    if target.exists():
        if allowed not in target.parents or target.name != "BATCH_0003_PREPARED":
            raise RuntimeError(f"Unsafe prepared target: {target}")
        shutil.rmtree(target)
    PREPARED_DOCS.mkdir(parents=True)
    PREPARED_SUPPLEMENTS.mkdir(parents=True)
    PREPARED_ARCHIVES.mkdir(parents=True)
    PREPARED_EVIDENCE.mkdir(parents=True)


def convert_html(source: Path, target: Path, profile_root: Path) -> None:
    profile = profile_root / hashlib.sha256(str(target).encode("utf-8")).hexdigest()[:20]
    profile.mkdir(parents=True)
    command = [
        str(CHROME),
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--disable-dev-shm-usage",
        "--no-first-run",
        "--no-default-browser-check",
        f"--user-data-dir={profile}",
        "--print-to-pdf-no-header",
        f"--print-to-pdf={target}",
        source.resolve().as_uri(),
    ]
    result = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )
    if result.returncode != 0 or not target.exists():
        raise RuntimeError(
            f"HTML-to-PDF failed for {source.name}: {(result.stderr or result.stdout)[-1200:]}"
        )
    if not PdfReader(str(target)).pages:
        raise RuntimeError(f"Generated PDF has no pages: {target}")


def classify_record(doc: dict, package: dict, record: dict) -> tuple[str, str, str]:
    entry = record["entry"]
    leaf = PurePosixPath(entry.replace("\\", "/")).name
    lower = entry.lower().replace("\\", "/")
    suffix = compound_suffix(leaf)
    is_main = record["sha256"] == doc["main_sha256"]
    if is_main:
        return "ОСНОВНИЙ", "ОСНОВНИЙ", "Основний логічний документ пакета."
    if leaf == "Реєстраційна картка вхідного документу.html":
        return (
            "КАРТКА_РУХУ",
            "КАРТКА_РЕЄСТРАЦІЇ_ВХІДНОГО_ДОКУМЕНТА",
            "Технологічна картка реєстрації вхідного документа судом.",
        )
    if "додаткові_файли/" in lower and "картка_руху" in lower and suffix == ".pdf":
        if package["stream"] == "02_МОЇ_ДОКУМЕНТИ":
            return (
                "КАРТКА_РУХУ",
                "КАРТКА_ПОДАННЯ_ДО_РЕЄСТРАЦІЇ",
                "Перша технологічна картка: рух заяви від підписання/надсилання до реєстрації судом.",
            )
        if doc["stream"] == "Мій документ":
            return (
                "КАРТКА_РУХУ",
                "КАРТКА_РУХУ_ПІСЛЯ_РЕЄСТРАЦІЇ",
                "Друга технологічна картка: рух документа після реєстрації судом.",
            )
        return (
            "КАРТКА_РУХУ",
            "КАРТКА_РУХУ_СУДОВОГО_ДОКУМЕНТА",
            "Технологічна картка руху судового документа; може бути доказом доставки.",
        )
    if "додаткові_файли/" in lower and "протокол_перевірки_кеп" in lower:
        role = "ПРОТОКОЛ_КЕП_ПОДАННЯ" if package["stream"] == "02_МОЇ_ДОКУМЕНТИ" else "ПРОТОКОЛ_КЕП"
        return "ПРОТОКОЛ_КЕП", role, "Технологічний протокол перевірки КЕП."
    if suffix in {".p7s", ".p7s.2"}:
        return "ПІДПИС", "ПІДПИС", "Технологічний файл електронного підпису."
    if record["depth"] > 0:
        return "ДОДАТОК", "ВКЛАДЕНИЙ_ДОКУМЕНТ", "Вкладений файл усередині ZIP-додатка; не створює окремої події."
    return "ДОДАТОК", "ДОДАТОК", "Додаток до основного документа; не створює окремої події."


def build_file_record(
    *,
    doc_id: str,
    target: Path,
    planned: Path,
    original_name: str,
    component: str,
    role: str,
    note: str,
    packages: list[str],
    generated: bool = False,
) -> dict:
    return {
        "doc_id": doc_id,
        "component": component,
        "role": role,
        "original_name": original_name,
        "normalized_name": target.name,
        "prepared_relative": rel(target),
        "planned_relative": rel(planned),
        "size": target.stat().st_size,
        "sha256": sha256(target),
        "extension": compound_suffix(target.name),
        "mime": mime_for(target),
        "source_packages": packages,
        "generated": generated,
        "note": note,
    }


def load_existing_hashes() -> tuple[dict[str, str], dict[str, dict]]:
    workbook = load_workbook(REGISTER, read_only=False, data_only=False)
    files = workbook["Файли"]
    hash_to_file: dict[str, str] = {}
    for row in files.iter_rows(min_row=2, values_only=True):
        file_id = row[0]
        digest = str(row[11] or "").strip().upper()
        if file_id and digest:
            hash_to_file.setdefault(digest, str(file_id))
    docs = workbook["Документи"]
    doc_meta = {}
    for row in docs.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        doc_meta[str(row[0])] = {
            "date": row[3].date().isoformat() if hasattr(row[3], "date") else str(row[3]),
            "title": str(row[8] or row[0]),
            "folder": str(row[20] or ""),
        }
    workbook.close()
    return hash_to_file, doc_meta


def main() -> int:
    if not CHROME.exists():
        raise FileNotFoundError(CHROME)
    reset_prepared_root()
    staging = json.loads(STAGING_MANIFEST.read_text(encoding="utf-8"))
    catalog = json.loads(CATALOG.read_text(encoding="utf-8"))
    packages = {item["package_id"]: item for item in staging["packages"]}
    existing_hash_to_file, existing_doc_meta = load_existing_hashes()
    batch_first_by_hash: dict[str, tuple[str, str]] = {}
    records: list[dict] = []
    documents_meta: list[dict] = []
    profile_root = PREPARED_ROOT / "chrome_profiles"
    profile_root.mkdir()

    for doc in catalog["documents"]:
        folder_name = f"{doc['doc_id']}__{doc['document_date']}__{sanitize(doc['slug'], 58)}"
        prepared_doc = PREPARED_DOCS / folder_name
        planned_doc = UNPACKED / folder_name
        prepared_doc.mkdir()
        seen: dict[str, dict] = {}
        attachment_instances = 0
        attachment_numbers: dict[str, int] = {}
        main_working: str | None = None

        for package_id in doc["packages"]:
            package = packages[package_id]
            for source_record in sorted(package["records"], key=lambda item: (item["depth"], item["entry"])):
                if source_record.get("unsafe_path"):
                    raise RuntimeError(f"Unsafe archive entry: {package_id} {source_record['entry']}")
                digest = source_record["sha256"].upper()
                component, role, note = classify_record(doc, package, source_record)
                if (
                    package_id == doc["main_package"]
                    and component == "ДОДАТОК"
                    and source_record["depth"] == 0
                ):
                    attachment_instances += 1
                if digest in seen:
                    if package_id not in seen[digest]["source_packages"]:
                        seen[digest]["source_packages"].append(package_id)
                    seen[digest].setdefault("duplicate_entries", []).append(source_record["entry"])
                    continue
                source = ROOT / source_record["staged_relative"]
                suffix = compound_suffix(source_record["entry"])
                if component == "ДОДАТОК" and source_record["depth"] == 0:
                    attachment_numbers.setdefault(digest, len(attachment_numbers) + 1)
                    role_for_name = f"ДОДАТОК_{attachment_numbers[digest]:02d}"
                elif component == "ДОДАТОК":
                    role_for_name = role
                else:
                    role_for_name = role
                base = f"{doc['document_date']}_{sanitize(doc['title'], 38)}"
                if component in {"ДОДАТОК", "ПІДПИС"}:
                    stem = f"{base}__{role_for_name}__{descriptive_leaf(source_record['entry'])}"
                else:
                    stem = f"{base}__{role_for_name}"
                target = unique_target(prepared_doc, stem, suffix)
                shutil.copy2(source, target)
                item = build_file_record(
                    doc_id=doc["doc_id"],
                    target=target,
                    planned=planned_doc / target.name,
                    original_name=source_record["entry"],
                    component=component,
                    role=role,
                    note=note,
                    packages=[package_id],
                )
                if digest in existing_hash_to_file:
                    item["duplicate_of_existing_file_id"] = existing_hash_to_file[digest]
                if digest in batch_first_by_hash:
                    item["duplicate_of_batch"] = {
                        "doc_id": batch_first_by_hash[digest][0],
                        "normalized_name": batch_first_by_hash[digest][1],
                    }
                else:
                    batch_first_by_hash[digest] = (doc["doc_id"], target.name)
                records.append(item)
                seen[digest] = item

                if suffix == ".html":
                    pdf_target = unique_target(prepared_doc, target.stem, ".pdf")
                    convert_html(target, pdf_target, profile_root)
                    pdf_item = build_file_record(
                        doc_id=doc["doc_id"],
                        target=pdf_target,
                        planned=planned_doc / pdf_target.name,
                        original_name=f"ЗГЕНЕРОВАНО З {source_record['entry']}",
                        component=component,
                        role=role,
                        note=f"Робоча PDF-копія HTML. {note}",
                        packages=[package_id],
                        generated=True,
                    )
                    records.append(pdf_item)
                    if component == "ОСНОВНИЙ":
                        main_working = pdf_item["planned_relative"]
                elif component == "ОСНОВНИЙ":
                    main_working = item["planned_relative"]

        documents_meta.append(
            {
                "doc_id": doc["doc_id"],
                "prepared_folder": rel(prepared_doc),
                "planned_folder": rel(planned_doc),
                "main_working_relative": main_working,
                "expected_attachments": doc["expected_attachments"],
                "actual_attachments": attachment_instances,
                "classification": doc["classification"],
            }
        )

    supplements_meta: list[dict] = []
    for supplement in catalog["existing_document_supplements"]:
        doc_id = supplement["doc_id"]
        meta = existing_doc_meta[doc_id]
        existing_folder = ROOT / meta["folder"]
        if not existing_folder.exists():
            raise FileNotFoundError(existing_folder)
        existing_hashes = {sha256(path) for path in existing_folder.rglob("*") if path.is_file()}
        prepared_supplement = PREPARED_SUPPLEMENTS / doc_id
        prepared_supplement.mkdir()
        added: list[str] = []
        skipped: list[dict] = []
        seen_supplement: set[str] = set()
        base = f"{meta['date']}_{sanitize(meta['title'], 38)}"
        for package_id in supplement["packages"]:
            package = packages[package_id]
            pseudo_doc = {
                "main_sha256": "",
                "stream": "Мій документ",
            }
            for source_record in sorted(package["records"], key=lambda item: (item["depth"], item["entry"])):
                digest = source_record["sha256"].upper()
                if digest in existing_hashes or digest in seen_supplement:
                    skipped.append({"package_id": package_id, "entry": source_record["entry"], "sha256": digest})
                    continue
                component, role, note = classify_record(pseudo_doc, package, source_record)
                source = ROOT / source_record["staged_relative"]
                suffix = compound_suffix(source_record["entry"])
                stem = f"{base}__{role}__{descriptive_leaf(source_record['entry'])}"
                target = unique_target(prepared_supplement, stem, suffix)
                shutil.copy2(source, target)
                planned = existing_folder / target.name
                item = build_file_record(
                    doc_id=doc_id,
                    target=target,
                    planned=planned,
                    original_name=source_record["entry"],
                    component=component,
                    role=role,
                    note=f"Додано з повного пакета «Мої документи». {note}",
                    packages=[package_id],
                )
                records.append(item)
                added.append(item["planned_relative"])
                seen_supplement.add(digest)
        supplements_meta.append(
            {
                "doc_id": doc_id,
                "packages": supplement["packages"],
                "added_files": added,
                "skipped_duplicate_files": skipped,
            }
        )

    archive_records: list[dict] = []
    archive_hash_first: dict[str, str] = {}
    doc_by_package = {
        package_id: doc
        for doc in catalog["documents"]
        for package_id in doc["packages"]
    }
    supplement_doc_by_package = {
        package_id: supplement["doc_id"]
        for supplement in catalog["existing_document_supplements"]
        for package_id in supplement["packages"]
    }
    for package_id, package in packages.items():
        if package_id in doc_by_package:
            doc = doc_by_package[package_id]
            date = doc["incoming_date"]
            title = doc["title"]
            doc_id = doc["doc_id"]
        else:
            doc_id = supplement_doc_by_package[package_id]
            meta = existing_doc_meta[doc_id]
            date = meta["date"]
            title = meta["title"]
        stream_folder = package["stream"]
        prepared_stream = PREPARED_ARCHIVES / stream_folder
        prepared_stream.mkdir(exist_ok=True)
        source = ROOT / package["source_relative"]
        name = f"{date}_{sanitize(title, 66)}__{package_id}__ПОВНИЙ_АРХІВ.zip"
        target = prepared_stream / name
        shutil.copy2(source, target)
        planned = ROOT / "01_ОПРАЦЬОВАНО" / "2_754_207_25" / stream_folder / name
        digest = sha256(target)
        archive_records.append(
            {
                "package_id": package_id,
                "doc_id": doc_id,
                "source_relative": package["source_relative"],
                "source_name": package["source_name"],
                "prepared_relative": rel(target),
                "planned_relative": rel(planned),
                "normalized_name": name,
                "size": target.stat().st_size,
                "sha256": digest,
                "duplicate_of_package": archive_hash_first.get(digest),
            }
        )
        archive_hash_first.setdefault(digest, package_id)

    evidence_records: list[dict] = []
    if SCREENSHOT.exists():
        name = "2026-07-17_Скріншот_документи_суду_і_користувача_2_754_207_25.png"
        target = PREPARED_EVIDENCE / name
        shutil.copy2(SCREENSHOT, target)
        planned = ROOT / "01_ОПРАЦЬОВАНО" / "2_754_207_25" / "00_ДОКАЗИ" / name
        evidence_records.append(
            {
                "source_relative": rel(SCREENSHOT),
                "prepared_relative": rel(target),
                "planned_relative": rel(planned),
                "normalized_name": name,
                "size": target.stat().st_size,
                "sha256": sha256(target),
                "note": "Скриншот переліку судових і користувацьких документів; доказ звірки, не окремий логічний документ.",
            }
        )

    for item in records:
        digest = item["sha256"]
        if digest in existing_hash_to_file:
            item.setdefault("duplicate_of_existing_file_id", existing_hash_to_file[digest])

    manifest = {
        "schema_version": 1,
        "batch_id": "BATCH_0003",
        "proceeding": "2/754/207/25",
        "prepared_at": datetime.now().isoformat(timespec="seconds"),
        "documents": documents_meta,
        "supplements": supplements_meta,
        "files": sorted(records, key=lambda item: (item["doc_id"], item["planned_relative"])),
        "source_archives": archive_records,
        "evidence": evidence_records,
    }
    DRAFT_MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    shutil.rmtree(profile_root)
    print(
        json.dumps(
            {
                "manifest": rel(DRAFT_MANIFEST),
                "documents": len(documents_meta),
                "files": len(records),
                "supplements": {
                    item["doc_id"]: len(item["added_files"]) for item in supplements_meta
                },
                "archives": len(archive_records),
                "evidence": len(evidence_records),
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
