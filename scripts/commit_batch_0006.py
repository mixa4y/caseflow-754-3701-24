from __future__ import annotations

import importlib.util
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    spec = importlib.util.spec_from_file_location("commit_base", ROOT / "scripts" / "commit_batch_0004.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    prepared = ROOT / "tmp" / "finalize" / "BATCH_0006_PREPARED"
    module.PREP = prepared
    module.MANIFEST_DRAFT = prepared / "BATCH_0006_manifest_draft.json"
    module.CANDIDATE = prepared / "register_candidate.xlsx"
    module.FINAL_MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0006_manifest.json"
    module.INBOX_PROCEEDING = ROOT / "00_INBOX" / "22-ц_824_4576_2026"
    module.BATCH_ID = "BATCH_0006"
    module.EXPECTED_TABLES = {
        "Документи": ("DocumentsTable", "A1:Z70"),
        "Хронологія": ("TimelineTable", "A1:N122"),
        "Файли": ("FilesTable", "A1:U617"),
    }
    module.main()


if __name__ == "__main__":
    main()
