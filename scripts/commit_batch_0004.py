from __future__ import annotations

import hashlib
import json
import os
import shutil
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
PREP = ROOT / "tmp" / "finalize" / "BATCH_0004_PREPARED"
MANIFEST_DRAFT = PREP / "BATCH_0004_manifest_draft.json"
CANDIDATE = PREP / "register_candidate.xlsx"
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
BACKUP_DIR = ROOT / "03_РЕЄСТР" / "BACKUP"
FINAL_MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0004_manifest.json"
INBOX_PROCEEDING = ROOT / "00_INBOX" / "6_754_253_25"
BATCH_ID = "BATCH_0004"
EXPECTED_TABLES = {
    "Документи": ("DocumentsTable", "A1:Z44"),
    "Хронологія": ("TimelineTable", "A1:N76"),
    "Файли": ("FilesTable", "A1:U454"),
}


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def within(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def verify_source_item(item: dict) -> None:
    source = ROOT / item["source_relative"]
    if not within(source, ROOT / "00_INBOX") or not source.exists():
        raise RuntimeError(f"Missing or unsafe source: {item['source_relative']}")
    if item["kind"] == "file":
        if sha256(source) != item["sha256"]:
            raise RuntimeError(f"Source hash changed: {item['source_relative']}")
        return
    expected = {member["relative"]: member for member in item["members"]}
    actual_files = [path for path in source.rglob("*") if path.is_file()]
    actual_rel = {str(path.relative_to(source)).replace("/", "\\"): path for path in actual_files}
    if set(actual_rel) != set(expected):
        raise RuntimeError(f"Source tree changed: {item['source_relative']}")
    for relative, details in expected.items():
        path = actual_rel[relative]
        if path.stat().st_size != details["size"] or sha256(path) != details["sha256"]:
            raise RuntimeError(f"Source member changed: {item['source_relative']}::{relative}")


def verify_candidate(manifest: dict) -> None:
    if not CANDIDATE.exists() or not LIVE.exists():
        raise RuntimeError("Candidate or live workbook is missing")
    workbook = load_workbook(CANDIDATE, read_only=False, data_only=False)
    try:
        for sheet_name, (table_name, table_ref) in EXPECTED_TABLES.items():
            sheet = workbook[sheet_name]
            if table_name not in sheet.tables or sheet.tables[table_name].ref != table_ref:
                raise RuntimeError(f"Unexpected table layout: {sheet_name}")
        doc_ids = {
            workbook["Документи"].cell(row=row, column=1).value
            for row in range(2, workbook["Документи"].max_row + 1)
        }
        expected_ids = {item["doc_id"] for item in manifest["documents"]}
        if not expected_ids.issubset(doc_ids):
            raise RuntimeError("Candidate workbook lacks prepared documents")
    finally:
        workbook.close()


def main() -> None:
    manifest = json.loads(MANIFEST_DRAFT.read_text(encoding="utf-8"))
    if FINAL_MANIFEST.exists():
        raise RuntimeError(f"{BATCH_ID} is already committed")
    if (LIVE.parent / f"~${LIVE.name}").exists():
        raise RuntimeError("Live workbook is still open in Excel")
    verify_candidate(manifest)

    prepared_folders: list[tuple[Path, Path]] = []
    for doc in manifest["documents"]:
        source = ROOT / doc["prepared_folder"]
        target = ROOT / doc["planned_folder"]
        if not within(source, PREP / "documents") or not source.is_dir():
            raise RuntimeError(f"Missing prepared folder: {doc['doc_id']}")
        if not within(target, ROOT / "02_РОЗПАКОВАНО") or target.exists():
            raise RuntimeError(f"Unsafe or occupied document target: {doc['doc_id']}")
        prepared_folders.append((source, target))

    raw_moves: list[tuple[Path, Path]] = []
    for item in manifest["raw_items"]:
        verify_source_item(item)
        source = ROOT / item["source_relative"]
        target = ROOT / item["planned_relative"]
        if not within(target, ROOT / "01_ОПРАЦЬОВАНО") or target.exists():
            raise RuntimeError(f"Unsafe or occupied raw target: {item['planned_relative']}")
        raw_moves.append((source, target))

    evidence_moves: list[tuple[Path, Path]] = []
    proceeding_root = INBOX_PROCEEDING
    for item in manifest["evidence"]:
        source = proceeding_root / item["original_name"]
        target = ROOT / item["planned_relative"]
        if not source.is_file() or sha256(source) != item["sha256"]:
            raise RuntimeError(f"Evidence changed or missing: {item['original_name']}")
        if not within(target, ROOT / "01_ОПРАЦЬОВАНО") or target.exists():
            raise RuntimeError(f"Unsafe or occupied evidence target: {item['planned_relative']}")
        evidence_moves.append((source, target))

    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BACKUP_DIR / f"Реєстр_754_3701_24__перед_{BATCH_ID}__{timestamp}.xlsx"
    shutil.copy2(LIVE, backup)

    copied_targets: list[Path] = []
    moved_pairs: list[tuple[Path, Path]] = []
    try:
        for source, target in prepared_folders:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copytree(source, target)
            copied_targets.append(target)
        for source, target in raw_moves + evidence_moves:
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(source), str(target))
            moved_pairs.append((source, target))

        replacement = LIVE.with_name(f".{LIVE.stem}.{BATCH_ID}.tmp.xlsx")
        shutil.copy2(CANDIDATE, replacement)
        os.replace(replacement, LIVE)

        committed = dict(manifest)
        committed["committed_at"] = datetime.now().astimezone().isoformat(timespec="seconds")
        committed["backup_relative"] = str(backup.relative_to(ROOT))
        committed["workbook_relative"] = str(LIVE.relative_to(ROOT))
        committed["workbook_sha256"] = sha256(LIVE)
        FINAL_MANIFEST.parent.mkdir(parents=True, exist_ok=True)
        temp_manifest = FINAL_MANIFEST.with_suffix(".json.tmp")
        temp_manifest.write_text(json.dumps(committed, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(temp_manifest, FINAL_MANIFEST)
    except Exception:
        for source, target in reversed(moved_pairs):
            if target.exists() and not source.exists():
                source.parent.mkdir(parents=True, exist_ok=True)
                shutil.move(str(target), str(source))
        for target in reversed(copied_targets):
            if target.exists():
                shutil.rmtree(target)
        if backup.exists():
            shutil.copy2(backup, LIVE)
        raise

    print(json.dumps({
        "status": "committed",
        "documents": len(manifest["documents"]),
        "files": len(manifest["files"]) + len(manifest["archive_files"]) + len(manifest["evidence"]),
        "raw_items": len(manifest["raw_items"]),
        "backup": backup.name,
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
