from __future__ import annotations

import importlib.util
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    spec = importlib.util.spec_from_file_location("verify_base", ROOT / "scripts" / "verify_batch_0006.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    module.MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0007_manifest.json"
    module.EXPECTED_TABLES = {
        "Документи": ("DocumentsTable", "A1:Z77"),
        "Хронологія": ("TimelineTable", "A1:N140"),
        "Файли": ("FilesTable", "A1:U665"),
    }
    module.EXPECTED_TOTALS = {"documents": 76, "events": 139, "files": 664}
    module.main()


if __name__ == "__main__":
    main()
