from __future__ import annotations

import importlib.util
import html
import json
import shutil
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "22-ц_824_4576_2026"
MAP_FILE = ROOT / "tmp" / "processing_queue" / "22-ц_824_4576_2026" / "main_attachment_map.json"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0006_PREPARED"


DOC_META = {
    "DOC_0052": {"date":"2025-11-17","incoming":"2025-11-17T14:45:00","number":"б/н","title":"Апеляційна скарга на ухвалу про відстрочення виконання рішення","short":"скасування_відстрочки_виконання","flow":"Мій документ","type":"Апеляційна скарга","summary":"Стягувач оскаржив ухвалу від 21.10.2025 про відстрочення виконання рішення та просив відмовити боржнику у відстрочці. До скарги долучено 12 файлів, які збережено як її додатки.","classification":"Процесуальний","verification":"match","next_action":"Врахувати результат апеляційного перегляду за постановою DOC_0067."},
    "DOC_0053": {"date":"2025-11-17","incoming":"2025-11-20T21:02:00","number":"б/н","title":"Реєстрація апеляційної справи","short":"первинна_реєстрація_справи","flow":"Від суду","type":"Картка руху","summary":"Карткою руху зафіксовано первинну реєстрацію апеляційного провадження 22-ц/824/4576/2026.","classification":"Технологічний","verification":"match","next_action":"Зберігати як підтвердження створення провадження."},
    "DOC_0054": {"date":"2025-11-17","incoming":"2025-11-20T21:02:00","number":"б/н","title":"Подання апеляції позивачем","short":"фіксація_подання_апеляції","flow":"Від суду","type":"Картка руху","summary":"Карткою АСДС зафіксовано подання апеляційної скарги Ткачуком М.В.","classification":"Технологічний","verification":"match","next_action":"Пов’язано з основною апеляційною скаргою DOC_0052."},
    "DOC_0055": {"date":"2025-11-17","incoming":"2025-11-20T21:02:00","number":"б/н","title":"Протокол автоматизованого розподілу справи","short":"визначення_складу_апеляційного_суду","flow":"Від суду","type":"Протокол","summary":"Автоматизованим розподілом визначено склад суду для розгляду апеляційної скарги у провадженні 22-ц/824/4576/2026.","classification":"Технологічний","verification":"match","next_action":"Зберігати як доказ автоматизованого визначення складу суду."},
    "DOC_0056": {"date":"2025-11-18","incoming":"2025-11-20T21:02:00","number":"б/н","title":"Витребування справи з суду першої інстанції","short":"витребування_матеріалів_справи","flow":"Від суду","type":"Картка руху","summary":"Карткою руху зафіксовано витребування матеріалів справи №754/3701/24 із суду першої інстанції.","classification":"Технологічний","verification":"match","next_action":"Пов’язано з надходженням матеріалів за DOC_0057."},
    "DOC_0057": {"date":"2025-12-02","incoming":"2025-12-04T09:15:00","number":"153249","title":"Надходження матеріалів справи з суду першої інстанції","short":"матеріали_надійшли_до_апеляції","flow":"Від суду","type":"Картка руху","summary":"До Київського апеляційного суду надійшли матеріали справи із суду першої інстанції за вхідним №153249.","classification":"Технологічний","verification":"match","next_action":"Враховувати як підтвердження виконання витребування DOC_0056."},
    "DOC_0058": {"date":"2025-12-04","incoming":"2025-12-05T09:46:00","number":"б/н","title":"Ухвала про залишення апеляційної скарги без руху","short":"потрібні_докази_надсилання_копій","flow":"Від суду","type":"Ухвала","summary":"Апеляційну скаргу залишено без руху через відсутність доказів надсилання її копії та доданих матеріалів іншим учасникам. Для усунення недоліків надано п’ять днів від отримання ухвали.","classification":"Процесуальний","verification":"match","next_action":"Пов’язано із заявою про усунення недоліків DOC_0060."},
    "DOC_0059": {"date":"2025-12-04","incoming":"2025-12-04T17:45:00","number":"754_3701_24_260375_2025","title":"Надсилання ухвали про залишення апеляційної скарги без руху","short":"доставка_ухвали_про_недоліки","flow":"Від суду","type":"Супровідний документ","summary":"Суд надіслав учаснику ухвалу про залишення апеляційної скарги без руху. Ухвала є одним додатком до повідомлення.","classification":"Технологічний","verification":"match","next_action":"Використовувати для контролю моменту отримання та строку усунення недоліків."},
    "DOC_0060": {"date":"2025-12-08","incoming":"2025-12-09T09:40:00","number":"б/н","title":"Заява про усунення недоліків апеляційної скарги","short":"докази_надсилання_копій","flow":"Мій документ","type":"Заява","summary":"Стягувач подав заяву про усунення недоліків апеляційної скарги та додав чотири поштові докази: чек послуг, чек конверта, опис вкладення і ТТН.","classification":"Процесуальний","verification":"match","next_action":"Пов’язано з подальшим відкриттям апеляційного провадження DOC_0061."},
    "DOC_0061": {"date":"2025-12-15","incoming":"2025-12-17T09:13:00","number":"б/н","title":"Ухвала про відкриття апеляційного провадження","short":"поновлено_строк_відстрочено_збір","flow":"Від суду","type":"Ухвала","summary":"Суд поновив строк апеляційного оскарження, відстрочив сплату 484,48 грн судового збору до ухвалення рішення та відкрив апеляційне провадження.","classification":"Процесуальний","verification":"match","next_action":"Врахувати відстрочений судовий збір та результат за постановою DOC_0067."},
    "DOC_0062": {"date":"2025-12-15","incoming":"2025-12-17T09:13:00","number":"б/н","title":"Ухвала про призначення апеляційної скарги до розгляду","short":"засідання_29_01_2026_13_45","flow":"Від суду","type":"Ухвала","summary":"Апеляційну скаргу призначено до розгляду на 29.01.2026 о 13:45 у залі №1102 Київського апеляційного суду.","classification":"Процесуальний","verification":"match","next_action":"Пов’язано з завершенням розгляду та постановою від 29.01.2026."},
    "DOC_0063": {"date":"2025-12-16","incoming":"2025-12-16T15:25:00","number":"754_3701_24_268032_2025","title":"Надсилання ухвали про відкриття апеляційного провадження","short":"доставка_ухвали_про_відкриття","flow":"Від суду","type":"Супровідний документ","summary":"Суд надіслав учасникам ухвалу про поновлення строку, відстрочення судового збору та відкриття апеляційного провадження. Ухвала збережена як додаток до повідомлення.","classification":"Технологічний","verification":"match","next_action":"Зберігати як підтвердження надсилання ухвали учасникам."},
    "DOC_0064": {"date":"2026-01-28","incoming":"2026-01-29T10:11:00","number":"б/н","title":"Заява про припинення повноважень представника","short":"припинення_повноважень_Дивака","flow":"Мій документ","type":"Заява","summary":"Стягувач подав заяву про припинення повноважень представника та повідомив представника через електронний кабінет. Квитанція доставки є додатком.","classification":"Процесуальний","verification":"match","next_action":"Перевіряти подальші документи без участі припиненого представника."},
    "DOC_0065": {"date":"2026-01-29","incoming":"2025-12-17T09:13:00","number":"б/н","title":"Призначення судового засідання на 29.01.2026","short":"засідання_29_01_2026_13_45","flow":"Від суду","type":"Картка руху","summary":"Технологічною карткою зафіксовано засідання 29.01.2026 о 13:45 у залі №1102; інформацію доставлено до кабінету 17.12.2025.","classification":"Технологічний","verification":"match","next_action":"Пов’язано з ухвалою про призначення DOC_0062."},
    "DOC_0066": {"date":"2026-01-29","incoming":"2026-01-30T09:00:00","number":"б/н","title":"Завершення розгляду за відсутності учасників","short":"розгляд_завершено_без_учасників","flow":"Від суду","type":"Картка руху","summary":"Карткою руху зафіксовано завершення апеляційного розгляду 29.01.2026 за відсутності учасників справи.","classification":"Технологічний","verification":"match","next_action":"Пов’язано з постановою DOC_0067."},
    "DOC_0067": {"date":"2026-01-29","incoming":"2026-01-30T09:00:00","number":"б/н","title":"Постанова Київського апеляційного суду","short":"скаргу_без_задоволення_збір_484_48","flow":"Від суду","type":"Постанова","summary":"Апеляційну скаргу Ткачука М.В. залишено без задоволення, а ухвалу від 21.10.2025 про відстрочення виконання — без змін. Із Ткачука М.В. стягнуто 484,48 грн судового збору; повний текст складено 03.02.2026.","classification":"Процесуальний","verification":"match","next_action":"Врахувати обов’язок зі сплати 484,48 грн і зв’язок із подальшим виконавчим листом та заявою про його невиконуваність."},
    "DOC_0068": {"date":"2026-02-04","incoming":"2026-02-04T11:10:00","number":"754_3701_24_21899_2026","title":"Надсилання постанови апеляційного суду","short":"доставка_постанови_29_01_2026","flow":"Від суду","type":"Супровідний документ","summary":"Суд надіслав постанову від 29.01.2026 учасникам справи; підписаний текст постанови є одним додатком до повідомлення.","classification":"Технологічний","verification":"match","next_action":"Зберігати як підтвердження направлення постанови."},
    "DOC_0069": {"date":"2026-02-05","incoming":"2026-02-06T08:52:00","number":"б/н","title":"Передача справи до канцелярії","short":"справу_передано_до_канцелярії","flow":"Від суду","type":"Картка руху","summary":"Після завершення апеляційного розгляду справу передано до канцелярії. Другий файл із назвою про закінчення провадження містить ту саму картку передачі й облікований як технологічна копія.","classification":"Технологічний","verification":"match","next_action":"Враховувати як завершальний рух матеріалів у цьому апеляційному провадженні."},
}


def load_base_module():
    spec = importlib.util.spec_from_file_location("batch4_prep", ROOT / "scripts" / "prepare_batch_0004_files.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def convert_docx(source: Path, target: Path) -> None:
    """Локальна конвертація DOCX через його XML та друк HTML у PDF.

    Word COM у фоновій сесії Windows може зависати на Protected View, тому
    цей шлях не змінює оригінал і не залежить від інтерактивних діалогів.
    """
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(source) as archive:
        root = ET.fromstring(archive.read("word/document.xml"))

    def text_of(node: ET.Element) -> str:
        parts = []
        for element in node.iter():
            if element.tag == f"{{{ns['w']}}}t":
                parts.append(element.text or "")
            elif element.tag == f"{{{ns['w']}}}tab":
                parts.append("\t")
            elif element.tag in {f"{{{ns['w']}}}br", f"{{{ns['w']}}}cr"}:
                parts.append("\n")
        return "".join(parts)

    blocks = []
    body = root.find("w:body", ns)
    if body is None:
        raise RuntimeError("DOCX не містить тіла документа")
    for child in body:
        if child.tag == f"{{{ns['w']}}}p":
            value = text_of(child)
            blocks.append(f"<p>{html.escape(value) or '&nbsp;'}</p>")
        elif child.tag == f"{{{ns['w']}}}tbl":
            rows = []
            for row in child.findall("w:tr", ns):
                cells = [f"<td>{html.escape(text_of(cell))}</td>" for cell in row.findall("w:tc", ns)]
                rows.append("<tr>" + "".join(cells) + "</tr>")
            blocks.append("<table>" + "".join(rows) + "</table>")

    temp = PREPARED / "docx_render"
    temp.mkdir(exist_ok=True)
    html_path = temp / "source.html"
    short_pdf = temp / "source.pdf"
    profile = temp / "chrome_profile"
    profile.mkdir(exist_ok=True)
    document = "<!doctype html><html><head><meta charset='utf-8'><style>@page{size:A4;margin:18mm}body{font:14px Arial,sans-serif;line-height:1.35;color:#111}p{margin:0 0 8px;white-space:pre-wrap}table{border-collapse:collapse;width:100%;margin:8px 0}td{border:1px solid #888;padding:4px;vertical-align:top;white-space:pre-wrap}</style></head><body>" + "".join(blocks) + "</body></html>"
    html_path.write_text(document, encoding="utf-8")
    chrome = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")
    command = [str(chrome), "--headless=new", "--disable-gpu", "--no-sandbox", "--no-first-run", f"--user-data-dir={profile}", "--print-to-pdf-no-header", f"--print-to-pdf={short_pdf}", html_path.resolve().as_uri()]
    result = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=120)
    if result.returncode != 0 or not short_pdf.is_file():
        raise RuntimeError(f"Не вдалося перетворити DOCX у PDF: {(result.stderr or result.stdout)[-800:]}")
    shutil.move(str(short_pdf), str(target))


def main() -> None:
    base = load_base_module()
    base.INBOX = INBOX
    base.MAP_FILE = MAP_FILE
    base.PREPARED = PREPARED
    base.PREPARED_DOCS = PREPARED / "documents"
    base.PREPARED_RAW = PREPARED / "raw_archives"
    base.PREPARED_EVIDENCE = PREPARED / "evidence"
    base.MANIFEST = PREPARED / "BATCH_0006_manifest_draft.json"
    base.FINAL_DOC_ROOT = ROOT / "02_РОЗПАКОВАНО" / "22-ц_824_4576_2026"
    base.FINAL_RAW_ROOT = ROOT / "01_ОПРАЦЬОВАНО" / "22-ц_824_4576_2026" / "ДЖЕРЕЛЬНІ_ПАКЕТИ"
    base.DOC_META = DOC_META

    def reset_prepared():
        if PREPARED.exists():
            shutil.rmtree(PREPARED)
        base.PREPARED_DOCS.mkdir(parents=True)
        base.PREPARED_RAW.mkdir(parents=True)
        base.PREPARED_EVIDENCE.mkdir(parents=True)

    base.reset_prepared = reset_prepared
    base.main()

    manifest = json.loads(base.MANIFEST.read_text(encoding="utf-8"))
    manifest["batch_id"] = "BATCH_0006"
    manifest["proceeding"] = "22-ц/824/4576/2026"
    for evidence in manifest["evidence"]:
        evidence["planned_relative"] = str((ROOT / "01_ОПРАЦЬОВАНО" / "22-ц_824_4576_2026" / "00_ДОКАЗИ" / evidence["normalized_name"]).relative_to(ROOT))

    # Два пакети одного повідомлення адресовані різним учасникам і мають
    # однакову нормалізовану назву. Зберігаємо обидва джерельні ZIP окремо.
    used_planned = {}
    for raw in manifest["raw_items"]:
        if raw["kind"] != "file" or not raw["planned_relative"].lower().endswith(".zip"):
            continue
        original = raw["planned_relative"]
        used_planned[original] = used_planned.get(original, 0) + 1
        occurrence = used_planned[original]
        if occurrence == 1:
            continue
        planned_path = Path(original)
        renamed = str(planned_path.with_name(f"{planned_path.stem}__Адресат_{occurrence:02d}{planned_path.suffix}"))
        raw["planned_relative"] = renamed
        for archive in manifest["archive_files"]:
            if archive["sha256"] == raw["sha256"] and archive["planned_relative"] == original:
                archive["planned_relative"] = renamed
                archive["normalized_name"] = Path(renamed).name
                break

    generated = []
    for item in list(manifest["files"]):
        if item["extension"].lower() != ".docx":
            continue
        source = ROOT / item["prepared_relative"]
        target = source.with_suffix(".pdf")
        convert_docx(source, target)
        planned = (ROOT / item["planned_relative"]).with_suffix(".pdf")
        generated.append(base.build_record(item["doc_id"], source, target, planned, "ДОДАТОК", item["role"], "Робоча PDF-копія DOCX-додатка; оригінал DOCX збережено.", True))
    manifest["files"].extend(generated)

    # Пакет HTML постанови є джерелом DOC_0067, хоча робочим основним файлом обрано підписаний PDF.
    for raw in manifest["raw_items"]:
        if "33ce8bd7" in raw["source_relative"]:
            raw["doc_id"] = "DOC_0067"
    base.MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "documents": len(manifest["documents"]),
        "attachments": sum(item["actual_attachments"] for item in manifest["documents"]),
        "files": len(manifest["files"]),
        "generated_pdfs": sum(1 for item in manifest["files"] if item.get("generated")),
        "archives": len(manifest["archive_files"]),
        "evidence": len(manifest["evidence"]),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
