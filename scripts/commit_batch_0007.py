from __future__ import annotations

import importlib.util
import json
import shutil
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    prepared = ROOT / "tmp" / "finalize" / "BATCH_0007_PREPARED"
    manifest_path = prepared / "BATCH_0007_manifest_draft.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    copied_supplemental: list[Path] = []
    try:
        for item in manifest.get("supplemental_files", []):
            source = ROOT / item["prepared_relative"]
            target = ROOT / item["planned_relative"]
            if not source.is_file() or target.exists():
                raise RuntimeError(f"Небезпечна або зайнята ціль доповнення: {target.name}")
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)
            copied_supplemental.append(target)

        spec = importlib.util.spec_from_file_location("commit_base", ROOT / "scripts" / "commit_batch_0004.py")
        module = importlib.util.module_from_spec(spec)
        assert spec.loader is not None
        spec.loader.exec_module(module)
        module.PREP = prepared
        module.MANIFEST_DRAFT = manifest_path
        module.CANDIDATE = prepared / "register_candidate.xlsx"
        module.FINAL_MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0007_manifest.json"
        module.INBOX_PROCEEDING = ROOT / "00_INBOX" / "6_754_166_26"
        module.BATCH_ID = "BATCH_0007"
        module.EXPECTED_TABLES = {
            "Документи": ("DocumentsTable", "A1:Z77"),
            "Хронологія": ("TimelineTable", "A1:N140"),
            "Файли": ("FilesTable", "A1:U665"),
        }
        module.main()
    except Exception:
        for target in reversed(copied_supplemental):
            if target.exists():
                target.unlink()
        raise


if __name__ == "__main__":
    main()
