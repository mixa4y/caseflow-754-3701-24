from __future__ import annotations

import importlib.util
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    spec = importlib.util.spec_from_file_location("commit_base", ROOT / "scripts" / "commit_batch_0004.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    module.PREP = ROOT / "tmp" / "finalize" / "BATCH_0009_PREPARED"
    module.MANIFEST_DRAFT = module.PREP / "BATCH_0009_manifest_draft.json"
    module.CANDIDATE = module.PREP / "register_candidate.xlsx"
    module.FINAL_MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0009_manifest.json"
    module.INBOX_PROCEEDING = ROOT / "00_INBOX" / "2-во_754_141_26"
    module.BATCH_ID = "BATCH_0009"
    module.EXPECTED_TABLES = {
        "Документи": ("DocumentsTable", "A1:Z100"),
        "Хронологія": ("TimelineTable", "A1:N193"),
        "Файли": ("FilesTable", "A1:U940"),
    }
    module.main()


if __name__ == "__main__":
    main()
