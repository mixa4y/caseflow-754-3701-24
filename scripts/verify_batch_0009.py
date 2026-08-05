from __future__ import annotations

import importlib.util
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    spec = importlib.util.spec_from_file_location("verify_base", ROOT / "scripts" / "verify_batch_0006.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    module.MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0009_manifest.json"
    module.EXPECTED_TABLES = {
        "Документи": ("DocumentsTable", "A1:Z100"),
        "Хронологія": ("TimelineTable", "A1:N193"),
        "Файли": ("FilesTable", "A1:U940"),
    }
    module.EXPECTED_TOTALS = {"documents": 99, "events": 192, "files": 939}
    module.main()


if __name__ == "__main__":
    main()
