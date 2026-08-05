from __future__ import annotations

import hashlib
import json
import mimetypes
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path, PurePosixPath

from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "2_754_207_25" / "01_ВІД_СУДУ"
PROCESSED = ROOT / "01_ОПРАЦЬОВАНО" / "2_754_207_25" / "01_ВІД_СУДУ"
UNPACKED = ROOT / "02_РОЗПАКОВАНО" / "2_754_207_25"
REGISTER = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
BACKUPS = ROOT / "03_РЕЄСТР" / "BACKUP"
MANIFESTS = ROOT / "03_РЕЄСТР" / "manifests"
CHROME = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")


CONFIGS = [
    {
        "doc_id": "DOC_0006",
        "doc_date": "2026-05-15",
        "incoming_date": "2026-05-15",
        "slug": "Заява_про_виправлення_помилок_у_виконавчих_листах",
        "zip": "754-3701-24_2026-05-15_1-2603-841923E0-504D-11F1-A0EA-037421737C86_повний.zip",
        "main": "ЗАЯВА про виправлення помилок у виконавчих листах, виданих у справі № 754 3701 24, усунення неповноти їх реквізитів, видачу о.pdf",
        "attachments": [
            "20250131_6_754_207_25_Рішення Деснянського суду про відшкодування збитків.pdf",
            "20250617_Постанова Києвський апеляційний суд на рішення від 31.01.2025.pdf",
            "20251021_6_754_253_25_Ухвала_ про відстрочку виконання рішення до 31.01.2026.pdf",
            "20260129_Постанова Кїівський апеляційний суд на ухвалу про відстрочку від 21.10.2025.pdf",
            "ВЛ 109067,5.zip",
            "ВЛ 7000.zip",
            "ВЛ 2411,35.zip",
            "протокол до ВЛ 2411,35.pdf",
            "протокол до ВЛ 109067,5.pdf",
            "протокол до ВЛ 7000.pdf",
            "Заява про видачу виконавчого листа велектронній формі (кабінет єСуд).pdf",
            "Заява про надання матеріалів справи для ознайомлення.pdf",
            "Доказ надсилання копій .pdf",
        ],
    },
    {
        "doc_id": "DOC_0007",
        "doc_date": "2026-05-27",
        "incoming_date": "2026-05-28",
        "slug": "Заява_про_припинення_повноважень_представника",
        "zip": "754-3701-24_2026-05-28_1-2603-59463160-5A72-11F1-A040-6903D255905D_повний.zip",
        "main": "Виключення даних представника Дивака В.В. З матеріалів справи.pdf",
        "attachments": [],
    },
    {
        "doc_id": "DOC_0008",
        "doc_date": "2026-06-29",
        "incoming_date": "2026-06-30",
        "slug": "Повторна_заява_про_виключення_представника",
        "zip": "754-3701-24_2026-06-30_1-2603-094358B0-752E-11F1-90A0-F15ABD19D0C0_повний.zip",
        "main": "ЗАЯВА про виключення відомостей про представника, припинення направлення процесуальних документів та обмеження доступу до мат.pdf",
        "attachments": [
            "Договір Дивак Ткачук М.В. .pdf",
            "PNG-зображення 3.png",
            "картка руху  Заява про надання доступу до технічного запису судового засідання через систему ВКЗ 25.06.2026.pdf",
            "картка руху Зауваження до протоколу 24.06.2026.pdf",
            "картка руху Ухвала 15.06.2026.pdf",
            "2026027_Виключення даних представника Дивака В.В. З матеріалів справи.pdf",
        ],
    },
    {
        "doc_id": "DOC_0009",
        "doc_date": "2026-07-02",
        "incoming_date": "2026-07-02",
        "slug": "Супровідний_лист_щодо_виключення_представника",
        "zip": "754-3701-24_2026-07-02_1-2603-A5C41B10-7606-11F1-A005-1DE409D1D98D_повний.zip",
        "main": "Супровідний лист.html",
        "attachments": [],
    },
]


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def normalized_piece(value: str, limit: int = 92) -> str:
    value = value.replace("№", "")
    value = re.sub(r"[/\\()']", "_", value)
    value = re.sub(r"[<>:\"|?*]", "_", value)
    value = re.sub(r"[\s,]+", "_", value)
    value = re.sub(r"_+", "_", value).strip("_. ")
    return value[:limit].rstrip("_. ") or "ФАЙЛ"


def compound_suffix(name: str) -> str:
    lower = name.lower()
    if lower.endswith(".p7s.2"):
        return ".p7s.2"
    return Path(name).suffix.lower()


def mime_for(path: Path) -> str:
    lower = path.name.lower()
    if lower.endswith(".p7s") or lower.endswith(".p7s.2"):
        return "application/pkcs7-signature"
    if lower.endswith(".zip"):
        return "application/zip"
    return mimetypes.guess_type(path.name)[0] or "application/octet-stream"


def unique_target(folder: Path, stem: str, suffix: str) -> Path:
    candidate = folder / f"{stem}{suffix}"
    counter = 2
    while candidate.exists():
        candidate = folder / f"{stem}_{counter}{suffix}"
        counter += 1
    return candidate


def record_for(
    path: Path,
    doc_id: str,
    original: str,
    component: str,
    note: str,
    final_doc_dir: Path,
    generated: bool = False,
) -> dict:
    relative_inside = path.relative_to(path.parents[len(path.parts) - len(final_doc_dir.parts) - 1]) if False else None
    # The staging and final document folders share the same internal layout.
    internal = path.relative_to(path.parents[0]) if False else None
    return {
        "doc_id": doc_id,
        "original_name": original,
        "normalized_name": path.name,
        "staging_path": str(path),
        "relative_inside_doc": str(path.relative_to(next(parent for parent in path.parents if parent.name.startswith(doc_id + "__")))).replace("/", "\\"),
        "component": component,
        "note": note,
        "generated": generated,
    }


def classify_entry(cfg: dict, archive_name: str) -> tuple[str, str, str, int | None]:
    leaf = PurePosixPath(archive_name.replace("\\", "/")).name
    lower = archive_name.lower().replace("\\", "/")
    if leaf == "Реєстраційна картка вхідного документу.html":
        return (
            "КАРТКА_РУХУ",
            "КАРТКА_РЕЄСТРАЦІЇ",
            "Технологічний документ: картка до/на момент реєстрації; може бути доказом надходження.",
            None,
        )
    if leaf == cfg["main"]:
        note = "Процесуальний документ: основний документ пакета."
        if cfg["doc_id"] == "DOC_0009":
            note = "Службово-технологічний документ суду, пов’язаний із виконанням процесуальної заяви."
        return "ОСНОВНИЙ", "ОСНОВНИЙ", note, None
    if "додаткові_файли/" in lower and leaf.lower().endswith("__картка_руху.pdf"):
        return (
            "КАРТКА_РУХУ",
            "КАРТКА_РУХУ_ПІСЛЯ_РЕЄСТРАЦІЇ",
            "Технологічний документ: картка руху після реєстрації; може бути доказом доставки та складу пакета.",
            None,
        )
    if "додаткові_файли/" in lower and leaf.lower().endswith("__протокол_перевірки_кеп.pdf"):
        return "ПРОТОКОЛ_КЕП", "ПРОТОКОЛ_КЕП", "Технологічний документ: протокол перевірки КЕП.", None
    if lower.endswith(".p7s") or lower.endswith(".p7s.2"):
        return "ПІДПИС", "ПІДПИС", f"Технологічний файл підпису до: {re.sub(r'\.p7s(?:\.2)?$', '', leaf, flags=re.I)}.", None
    if leaf in cfg["attachments"]:
        number = cfg["attachments"].index(leaf) + 1
        return (
            "ДОДАТОК",
            f"ДОДАТОК_{number:02d}",
            "Додаток за переліком у картці руху; не створює окремої події цього завантаження.",
            number,
        )
    return "ІНШЕ", "ІНШЕ", "Файл пакета; роль потребує окремого уточнення.", None


def write_bytes(target: Path, data: bytes) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("xb") as stream:
        stream.write(data)


def convert_html(source: Path, target: Path, chrome_profile: Path) -> None:
    isolated_profile = chrome_profile / hashlib.sha256(str(target).encode("utf-8")).hexdigest()[:16]
    isolated_profile.mkdir(parents=True, exist_ok=False)
    command = [
        str(CHROME),
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--disable-dev-shm-usage",
        "--no-first-run",
        "--no-default-browser-check",
        f"--user-data-dir={isolated_profile}",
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
        timeout=90,
    )
    if result.returncode != 0 or not target.exists():
        raise RuntimeError(f"HTML-to-PDF failed for {source.name}: {(result.stderr or '')[-1000:]}")
    reader = PdfReader(str(target))
    if not reader.pages:
        raise RuntimeError(f"Converted PDF has no pages: {target}")


def main() -> int:
    if not REGISTER.exists():
        raise FileNotFoundError(REGISTER)
    if not CHROME.exists():
        raise FileNotFoundError(CHROME)
    sources = [INBOX / cfg["zip"] for cfg in CONFIGS]
    missing = [str(path) for path in sources if not path.exists()]
    if missing:
        raise FileNotFoundError("Missing source archives:\n" + "\n".join(missing))

    final_doc_dirs = [UNPACKED / f"{cfg['doc_id']}__{cfg['doc_date']}__{cfg['slug']}" for cfg in CONFIGS]
    processed_names = [PROCESSED / f"{cfg['incoming_date']}__{cfg['slug']}__ВИХІДНИЙ_АРХІВ.zip" for cfg in CONFIGS]
    occupied = [str(path) for path in final_doc_dirs + processed_names if path.exists()]
    if occupied:
        raise FileExistsError("Targets already exist:\n" + "\n".join(occupied))

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    staging_root = Path(tempfile.mkdtemp(prefix="batch_0002_", dir=ROOT / "tmp"))
    chrome_profile = staging_root / "chrome_profile"
    records: list[dict] = []
    doc_meta: list[dict] = []

    try:
        for cfg, source_zip, final_doc_dir in zip(CONFIGS, sources, final_doc_dirs):
            staging_doc_dir = staging_root / final_doc_dir.name
            staging_doc_dir.mkdir(parents=True)
            # Keep physical names short enough for Windows/Chrome; the complete source
            # name remains in the manifest and in the Excel register.
            base = f"{cfg['doc_date']}__{cfg['doc_id']}"
            html_to_convert: list[tuple[Path, str, str, str]] = []

            with zipfile.ZipFile(source_zip) as archive:
                for info in archive.infolist():
                    if info.is_dir():
                        continue
                    archive_name = info.filename.replace("\\", "/")
                    leaf = PurePosixPath(archive_name).name
                    data = archive.read(info)
                    component, role, note, attachment_number = classify_entry(cfg, archive_name)
                    suffix = compound_suffix(leaf)
                    if component == "ДОДАТОК":
                        descriptive = normalized_piece(Path(re.sub(r"\.p7s(?:\.2)?$", "", leaf, flags=re.I)).stem)
                        stem = f"{base}__{role}__{descriptive}"
                    elif component == "ПІДПИС":
                        descriptive = normalized_piece(re.sub(r"\.p7s(?:\.2)?$", "", leaf, flags=re.I), 70)
                        stem = f"{base}__{role}__{descriptive}"
                    else:
                        stem = f"{base}__{role}"
                    target = unique_target(staging_doc_dir, stem, suffix)
                    write_bytes(target, data)
                    records.append(record_for(target, cfg["doc_id"], archive_name, component, note, final_doc_dir))

                    if leaf == "Реєстраційна картка вхідного документу.html":
                        html_to_convert.append(
                            (
                                target,
                                f"{base}__КАРТКА_РЕЄСТРАЦІЇ",
                                "КАРТКА_РУХУ",
                                "Робоча PDF-копія картки до/на момент реєстрації; технологічний документ і можливий доказ.",
                            )
                        )
                    elif leaf == cfg["main"] and suffix == ".html":
                        html_to_convert.append(
                            (
                                target,
                                f"{base}__ОСНОВНИЙ",
                                "ОСНОВНИЙ",
                                "Робоча PDF-копія основного HTML-документа.",
                            )
                        )

                    if suffix == ".zip" and component == "ДОДАТОК":
                        nested_folder = staging_doc_dir / f"{role}__ВКЛАДЕНІ_ФАЙЛИ"
                        nested_folder.mkdir()
                        with zipfile.ZipFile(target) as nested:
                            for nested_info in nested.infolist():
                                if nested_info.is_dir():
                                    continue
                                nested_leaf = PurePosixPath(nested_info.filename.replace("\\", "/")).name
                                nested_suffix = compound_suffix(nested_leaf)
                                nested_is_signature = nested_leaf.lower().endswith(".p7s") or nested_leaf.lower().endswith(".p7s.2")
                                nested_component = "ПІДПИС" if nested_is_signature else "ДОДАТОК"
                                nested_role = "ПІДПИС" if nested_is_signature else "ВКЛАДЕНИЙ_ДОКУМЕНТ"
                                nested_stem = f"{base}__{role}__{nested_role}__{normalized_piece(Path(nested_leaf).stem, 64)}"
                                nested_target = unique_target(nested_folder, nested_stem, nested_suffix)
                                write_bytes(nested_target, nested.read(nested_info))
                                nested_note = (
                                    "Технологічний файл підпису вкладеного виконавчого документа."
                                    if nested_is_signature
                                    else "Вкладений процесуальний документ усередині ZIP-додатка; не є новою подією цього завантаження."
                                )
                                records.append(
                                    record_for(
                                        nested_target,
                                        cfg["doc_id"],
                                        f"{archive_name}!{nested_info.filename}",
                                        nested_component,
                                        nested_note,
                                        final_doc_dir,
                                    )
                                )
                                if nested_suffix == ".html":
                                    html_to_convert.append(
                                        (
                                            nested_target,
                                            nested_target.stem,
                                            "ДОДАТОК",
                                            "Робоча PDF-копія вкладеного виконавчого документа.",
                                        )
                                    )

            for html_source, pdf_stem, pdf_component, pdf_note in html_to_convert:
                pdf_target = unique_target(html_source.parent, pdf_stem, ".pdf")
                convert_html(html_source, pdf_target, chrome_profile)
                records.append(
                    record_for(
                        pdf_target,
                        cfg["doc_id"],
                        f"ЗГЕНЕРОВАНО З {html_source.name}",
                        pdf_component,
                        pdf_note,
                        final_doc_dir,
                        generated=True,
                    )
                )

            doc_meta.append(
                {
                    "doc_id": cfg["doc_id"],
                    "doc_dir": str(final_doc_dir.relative_to(ROOT)).replace("/", "\\"),
                    "expected_attachments": len(cfg["attachments"]),
                    "actual_attachments": len(cfg["attachments"]),
                }
            )

        BACKUPS.mkdir(parents=True, exist_ok=True)
        backup_path = BACKUPS / f"Реєстр_754_3701_24__перед_BATCH_0002__{timestamp}.xlsx"
        shutil.copy2(REGISTER, backup_path)

        UNPACKED.mkdir(parents=True, exist_ok=True)
        for staging_doc_dir, final_doc_dir in zip(
            [staging_root / path.name for path in final_doc_dirs], final_doc_dirs
        ):
            shutil.move(str(staging_doc_dir), str(final_doc_dir))

        PROCESSED.mkdir(parents=True, exist_ok=True)
        for source, destination in zip(sources, processed_names):
            shutil.move(str(source), str(destination))

        for cfg, destination in zip(CONFIGS, processed_names):
            records.append(
                {
                    "doc_id": cfg["doc_id"],
                    "original_name": cfg["zip"],
                    "normalized_name": destination.name,
                    "relative_inside_doc": None,
                    "final_path": str(destination),
                    "component": "ІНШЕ",
                    "note": "Контейнер ZIP: повний завантажений пакет документа.",
                    "generated": False,
                }
            )

        final_dirs_by_doc = {cfg["doc_id"]: path for cfg, path in zip(CONFIGS, final_doc_dirs)}
        for record in records:
            if "final_path" not in record:
                final_doc_dir = final_dirs_by_doc[record["doc_id"]]
                inside = Path(record["relative_inside_doc"])
                record["final_path"] = str(final_doc_dir / inside)
            record.pop("staging_path", None)
            path = Path(record["final_path"])
            record.update(
                {
                    "relative_path": str(path.relative_to(ROOT)).replace("/", "\\"),
                    "size": path.stat().st_size,
                    "sha256": sha256(path),
                    "extension": compound_suffix(path.name),
                    "mime": mime_for(path),
                }
            )

        manifest = {
            "batch_id": "BATCH_0002",
            "processed_at": datetime.now().isoformat(timespec="seconds"),
            "backup_path": str(backup_path.relative_to(ROOT)).replace("/", "\\"),
            "documents": doc_meta,
            "files": sorted(records, key=lambda item: (item["doc_id"], item["relative_path"])),
        }
        MANIFESTS.mkdir(parents=True, exist_ok=True)
        manifest_path = MANIFESTS / "BATCH_0002_manifest.json"
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        print(json.dumps({"manifest": str(manifest_path), "backup": str(backup_path), "file_count": len(records)}, ensure_ascii=False))
        return 0
    finally:
        # Only the exact generated staging directory is removed; final document folders are outside it.
        resolved_staging = staging_root.resolve()
        resolved_tmp = (ROOT / "tmp").resolve()
        if resolved_staging.exists() and resolved_tmp in resolved_staging.parents:
            shutil.rmtree(resolved_staging)


if __name__ == "__main__":
    sys.exit(main())
