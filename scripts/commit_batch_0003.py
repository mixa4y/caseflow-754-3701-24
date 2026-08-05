from __future__ import annotations

import hashlib
import json
import os
import shutil
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0003_PREPARED"
DRAFT = PREPARED / "BATCH_0003_manifest_draft.json"
CANDIDATE = PREPARED / "register_with_summaries.xlsx"
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
BACKUPS = ROOT / "03_РЕЄСТР" / "BACKUP"
MANIFESTS = ROOT / "03_РЕЄСТР" / "manifests"
FINAL_MANIFEST = MANIFESTS / "BATCH_0003_manifest.json"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def rel(path: Path) -> str:
    return str(path.relative_to(ROOT)).replace("/", "\\")


def assert_within(path: Path, parent: Path) -> None:
    resolved = path.resolve()
    allowed = parent.resolve()
    if resolved != allowed and allowed not in resolved.parents:
        raise RuntimeError(f"Path escapes intended root: {path}")


def main() -> int:
    manifest = json.loads(DRAFT.read_text(encoding="utf-8"))
    if manifest.get("batch_id") != "BATCH_0003":
        raise ValueError("Wrong batch manifest")
    if FINAL_MANIFEST.exists():
        raise FileExistsError(FINAL_MANIFEST)

    workbook = load_workbook(CANDIDATE, data_only=False)
    docs = workbook["Документи"]
    doc_ids = {docs.cell(row, 1).value for row in range(2, docs.max_row + 1) if docs.cell(row, 1).value}
    expected_ids = {f"DOC_{number:04d}" for number in range(1, 32)}
    if doc_ids != expected_ids:
        raise ValueError(f"Candidate workbook document coverage mismatch: {sorted(doc_ids ^ expected_ids)}")
    if docs.tables["DocumentsTable"].ref != "A1:Z32":
        raise ValueError("Candidate DocumentsTable ref mismatch")
    if workbook["Файли"].tables["FilesTable"].ref != "A1:U311":
        raise ValueError("Candidate FilesTable ref mismatch")
    workbook.close()

    planned_targets: list[Path] = []
    for document in manifest["documents"]:
        target = ROOT / document["planned_folder"]
        assert_within(target, ROOT / "02_РОЗПАКОВАНО" / "2_754_207_25")
        planned_targets.append(target)
    for supplement in manifest["supplements"]:
        for item in supplement["added_files"]:
            target = ROOT / item
            assert_within(target, ROOT / "02_РОЗПАКОВАНО" / "2_754_207_25")
            planned_targets.append(target)
    for archive in manifest["source_archives"]:
        source = ROOT / archive["source_relative"]
        target = ROOT / archive["planned_relative"]
        assert_within(source, ROOT / "00_INBOX" / "2_754_207_25")
        assert_within(target, ROOT / "01_ОПРАЦЬОВАНО" / "2_754_207_25")
        if sha256(source) != archive["sha256"]:
            raise ValueError(f"Source archive changed after staging: {archive['package_id']}")
        planned_targets.append(target)
    for evidence in manifest["evidence"]:
        source = ROOT / evidence["source_relative"]
        target = ROOT / evidence["planned_relative"]
        assert_within(source, ROOT / "00_INBOX" / "2_754_207_25")
        assert_within(target, ROOT / "01_ОПРАЦЬОВАНО" / "2_754_207_25")
        if sha256(source) != evidence["sha256"]:
            raise ValueError("Evidence screenshot changed after staging")
        planned_targets.append(target)
    occupied = [rel(path) for path in planned_targets if path.exists()]
    if occupied:
        raise FileExistsError("Commit targets already exist: " + ", ".join(occupied[:20]))

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    BACKUPS.mkdir(parents=True, exist_ok=True)
    backup = BACKUPS / f"Реєстр_754_3701_24__перед_BATCH_0003__{stamp}.xlsx"
    shutil.copy2(LIVE, backup)

    for document in manifest["documents"]:
        source = ROOT / document["prepared_folder"]
        target = ROOT / document["planned_folder"]
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copytree(source, target)
    for supplement in manifest["supplements"]:
        for item in supplement["added_files"]:
            target = ROOT / item
            source = PREPARED / "supplements" / supplement["doc_id"] / target.name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)
    for archive in manifest["source_archives"]:
        source = ROOT / archive["source_relative"]
        target = ROOT / archive["planned_relative"]
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(source), str(target))
    for evidence in manifest["evidence"]:
        source = ROOT / evidence["source_relative"]
        target = ROOT / evidence["planned_relative"]
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(source), str(target))

    temp_live = LIVE.with_name("Реєстр_754_3701_24.__BATCH_0003_tmp__.xlsx")
    shutil.copy2(CANDIDATE, temp_live)
    os.replace(temp_live, LIVE)

    manifest["committed_at"] = datetime.now().isoformat(timespec="seconds")
    manifest["backup_relative"] = rel(backup)
    manifest["workbook_relative"] = rel(LIVE)
    MANIFESTS.mkdir(parents=True, exist_ok=True)
    FINAL_MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        json.dumps(
            {
                "backup": backup.name,
                "documents": len(manifest["documents"]),
                "supplement_files": sum(len(item["added_files"]) for item in manifest["supplements"]),
                "archives_moved": len(manifest["source_archives"]),
                "evidence_moved": len(manifest["evidence"]),
                "workbook": LIVE.name,
                "manifest": FINAL_MANIFEST.name,
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
