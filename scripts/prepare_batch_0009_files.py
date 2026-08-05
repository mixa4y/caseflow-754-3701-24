from __future__ import annotations

import html
import importlib.util
import json
import shutil
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "2-во_754_141_26"
MAP_FILE = ROOT / "tmp" / "processing_queue" / "2-во_754_141_26" / "main_attachment_map.json"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0009_PREPARED"


def meta(date, incoming, number, title, short, flow, type_, summary, classification, verification, next_action, primary="2-во/754/141/26", cabinet="2-во/754/141/26"):
    return {"date": date, "incoming": incoming, "number": number, "title": title, "short": short, "flow": flow,
            "type": type_, "summary": summary, "classification": classification, "verification": verification,
            "next_action": next_action, "primary_proceeding": primary, "cabinet_proceeding": cabinet}


DOC_META = {
    "DOC_0080": meta("2026-05-13", "2026-05-18T10:49:54", "20260513/01", "Заява про виправлення помилок у виконавчих листах", "усунення_дефектів_трьох_ВЛ", "Мій документ", "Заява",
        "Стягувач просив усунути помилки та неповноту реквізитів у трьох виконавчих листах, видати один належний лист або виправити кожен із трьох, а також надати матеріали заяви боржника про розстрочку.", "Процесуальний", "cross_proceeding",
        "Зіставити всі заявлені помилки з ухвалою DOC_0091 та апеляційною скаргою DOC_0097; відновити первинний пакет із 13 додатків за наявності.", "2/754/207/25", "2-во/754/141/26"),
    "DOC_0081": meta("2026-05-18", "2026-05-18T15:54:00", "б/н", "Передача справи раніше визначеному складу суду", "передача_судді_Бабко", "Від суду", "Протокол", "Провадження про виправлення описок передано раніше визначеному складу суду; головуючою визначено суддю Бабко В.В.", "Технологічний", "match", "Зберігати як доказ визначення складу суду."),
    "DOC_0082": meta("2026-05-27", "2026-05-28T02:07:00", "б/н", "Внесення дати слухання 15.06.2026 о 10:40", "засідання_15_06_2026_10_40", "Від суду", "Картка руху", "Технологічним документом призначено розгляд на 15.06.2026 о 10:40 у залі №20.", "Технологічний", "match", "Зіставити із повістками, протоколом ВКЗ та ухвалою DOC_0091."),
    "DOC_0083": meta("2026-05-27", "2026-05-28T02:07:00", "б/н", "Судова повістка заявнику Ткачуку М.В. на 15.06.2026", "виклик_заявника", "Від суду", "Судова повістка", "Ткачука М.В. викликано як заявника на 15.06.2026 о 10:40, зал №20.", "Процесуальний", "match", "Зберігати як підтвердження виклику."),
    "DOC_0084": meta("2026-05-27", "2026-05-28T02:07:00", "б/н", "Судова повістка представнику позивача Диваку В.В. на 15.06.2026", "виклик_представника_позивача", "Від суду", "Судова повістка", "Представника позивача викликано на 15.06.2026 о 10:40, зал №20.", "Процесуальний", "match", "Зберігати разом із заявою про виключення даних представника."),
    "DOC_0085": meta("2026-05-27", "2026-05-28T06:57:00", "б/н", "Судова повістка відповідачу Довгому Б.С. на 15.06.2026", "виклик_боржника", "Від суду", "Судова повістка", "Довгого Б.С. викликано як відповідача на 15.06.2026 о 10:40, зал №20.", "Процесуальний", "match", "Зберігати як підтвердження виклику боржника."),
    "DOC_0086": meta("2026-05-27", "2026-05-28T02:07:00", "б/н", "Судова повістка представнику відповідача Сидоренку В.В. на 15.06.2026", "виклик_представника_боржника", "Від суду", "Судова повістка", "Представника відповідача Сидоренка В.В. викликано на 15.06.2026 о 10:40, зал №20.", "Процесуальний", "match", "Зберігати як підтвердження виклику представника боржника."),
    "DOC_0087": meta("2026-05-27", "2026-05-28T02:07:00", "б/н", "Судова повістка свідку Герлику О.О. на 15.06.2026", "виклик_свідка", "Від суду", "Судова повістка", "Герлика О.О. викликано як свідка на 15.06.2026 о 10:40, зал №20.", "Процесуальний", "match", "Зберігати як підтвердження виклику свідка."),
    "DOC_0088": meta("2026-05-28", "2026-05-28T09:58:00", "32819/26-Вх", "Заява щодо неможливості особистої участі у судовому засіданні", "неособиста_участь_і_представництво", "Мій документ", "Заява", "Стягувач повідомив про неможливість особистої участі та надав документи щодо представництва; до заяви додано п’ять файлів.", "Процесуальний", "match", "Зіставити з фактичною участю в засіданні 15.06.2026."),
    "DOC_0089": meta("2026-06-03", "2026-06-04T15:42:00", "34674/26-Вх", "Клопотання про участь у судовому засіданні в режимі відеоконференції", "участь_через_ВКЗ", "Мій документ", "Клопотання", "Стягувач просив забезпечити участь у засіданні 15.06.2026 у режимі відеоконференції; додано два файли.", "Процесуальний", "match", "Зіставити з ухвалою DOC_0090 та протоколом DOC_0092."),
    "DOC_0090": meta("2026-06-11", "2026-06-12T00:04:00", "б/н", "Ухвала про задоволення клопотання щодо відеоконференції", "ВКЗ_задоволено", "Від суду", "Ухвала", "Суд задовольнив клопотання Ткачука М.В. і постановив провести засідання поза приміщенням суду через систему ВКЗ з використанням власних технічних засобів.", "Процесуальний", "match", "Зіставити з фактичним протоколом ВКЗ DOC_0092."),
    "DOC_0091": meta("2026-06-15", "2026-06-18T01:37:00", "б/н", "Ухвала про часткове виправлення описок у трьох виконавчих листах", "часткове_виправлення_трьох_ВЛ", "Від суду", "Ухвала", "Суд частково задовольнив заяву та визначив виправлені відомості для трьох виконавчих листів, але відмовив у решті вимог. У тексті ухвали дати ухвали про розстрочку наведено як 19.03.2025.", "Процесуальний", "match", "Контролювати апеляційний перегляд за DOC_0097 та окремо перевірити помилкове зазначення 19.03.2025 замість 19.03.2026."),
    "DOC_0092": meta("2026-06-15", "2026-06-25T16:23:00", "6616586", "Протокол судового засідання підсистеми ВКЗ від 15.06.2026", "протокол_ВКЗ_і_відеозапис", "Від суду", "Протокол", "Протокол підсистеми ВКЗ фіксує засідання 15.06.2026; картка вказує один додаток — відеозапис MP4.", "Технологічний", "match", "Зберігати разом із відеозаписом та заявами про зауваження."),
    "DOC_0093": meta("2026-06-19", "2026-06-19T15:00:00", "38797/26-Вх", "Заява про видачу електронної копії технічного запису судового засідання", "копія_технічного_запису", "Мій документ", "Заява", "Стягувач просив видати електронну копію технічного запису засідання; до заяви додано шість файлів, у тому числі три DOCX.", "Процесуальний", "match", "Перевірити фактичне надання повної копії запису та доступність відеофайла."),
    "DOC_0094": meta("2026-06-22", "2026-06-24T17:12:00", "39841/26-Вх", "Заява про зауваження щодо технічного запису та протоколу засідання", "зауваження_до_протоколу_і_запису", "Мій документ", "Заява", "Стягувач подав зауваження до технічного запису й протоколу засідання 15.06.2026 та додав вісім доказових файлів, включно з власним записом і стенограмою.", "Процесуальний", "match", "Зіставити з листами DOC_0096 і DOC_0098 та контролювати процесуальний розгляд зауважень."),
    "DOC_0095": meta("2026-06-24", "2026-06-25T00:00:00", "39875/26-Вх", "Заява про доступ до технічного запису через систему ВКЗ", "доступ_до_запису_ВКЗ", "Мій документ", "Заява", "Первинна картка зафіксувала помилку реєстрації, однак судова картка підтверджує подальшу реєстрацію за вхідним 39875/26-Вх; склад із трьох додатків не змінився.", "Процесуальний", "match", "Перевірити фактичне надання доступу; зберігати обидва стани картки як доказ відновлення після помилки."),
    "DOC_0096": meta("2026-06-30", "2026-07-01T13:58:00", "б/н", "Лист секретаря судового засідання щодо зауважень до протоколу", "протокол_визнано_належним", "Від суду", "Лист", "Секретар повідомила, що після звірки протоколу з технічним записом неповноти або неправильності не встановлено й протокол відповідає вимогам ЦПК.", "Процесуальний", "match", "Зіставити з позицією судді у DOC_0098 та перевірити, чи є цей лист належним процесуальним вирішенням зауважень."),
    "DOC_0097": meta("2026-06-30", "2026-07-01T09:40:00", "20260630/1", "Апеляційна скарга на ухвалу від 15.06.2026", "оскарження_виправлення_ВЛ", "Мій документ", "Апеляційна скарга", "Стягувач оскаржив часткове виправлення виконавчих листів, просив усунути посилання на ухвалу від 19.03.2026, визнати три листи виданими помилково та видати один належний електронний виконавчий лист; додано 20 файлів.", "Процесуальний", "cross_proceeding", "Контролювати відкриття і рух апеляційного провадження 22-ц/824/9925/2026.", "2-во/754/141/26", "22-ц/824/9925/2026"),
    "DOC_0098": meta("2026-07-02", "2026-07-02T18:57:00", "б/н", "Супровідний лист про відкладення розгляду зауважень до повернення справи", "розгляд_зауважень_відкладено", "Від суду", "Лист", "Суддя повідомила, що матеріали справи направлено до Київського апеляційного суду 22.06.2026, тому заяву про зауваження буде розглянуто після повернення справи.", "Процесуальний", "match", "Контролювати повернення матеріалів і фактичний розгляд зауважень; зіставити з листом DOC_0096."),
    "DOC_0099": meta("2026-07-02", "2026-07-02T12:46:00", "41724/26-Вх", "Заява про уточнення банківських реквізитів стягувача", "актуальні_банківські_реквізити", "Мій документ", "Заява", "Стягувач уточнив актуальні банківські реквізити й технічну неточність у попередніх документах; додано реквізити, заяву боржника про їх витребування та доказ надсилання.", "Процесуальний", "match", "Перевірити використання актуальних реквізитів у виконавчих документах та платежах боржника."),
}


def load_base():
    spec = importlib.util.spec_from_file_location("batch4_prep", ROOT / "scripts" / "prepare_batch_0004_files.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def docx_to_html(source: Path, target: Path) -> None:
    with zipfile.ZipFile(source) as zf:
        xml = zf.read("word/document.xml")
    root = ET.fromstring(xml)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    blocks = []
    body = root.find("w:body", ns)
    if body is not None:
        for child in body:
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p":
                text = "".join(node.text or "" for node in child.findall(".//w:t", ns)).strip()
                if text:
                    blocks.append(f"<p>{html.escape(text)}</p>")
            elif tag == "tbl":
                rows = []
                for tr in child.findall("./w:tr", ns):
                    cells = []
                    for tc in tr.findall("./w:tc", ns):
                        text = " ".join("".join(n.text or "" for n in p.findall(".//w:t", ns)).strip() for p in tc.findall(".//w:p", ns)).strip()
                        cells.append(f"<td>{html.escape(text)}</td>")
                    rows.append("<tr>" + "".join(cells) + "</tr>")
                blocks.append("<table>" + "".join(rows) + "</table>")
    page = """<!doctype html><html><head><meta charset='utf-8'><style>
    @page{size:A4;margin:20mm} body{font-family:'Times New Roman',serif;font-size:12pt;line-height:1.25;color:#000}
    p{margin:0 0 8pt;text-align:justify} table{border-collapse:collapse;width:100%;margin:8pt 0} td{border:1px solid #777;padding:4pt;vertical-align:top}
    </style></head><body>""" + "\n".join(blocks) + "</body></html>"
    target.write_text(page, encoding="utf-8")


def main() -> None:
    mapping = json.loads(MAP_FILE.read_text(encoding="utf-8"))
    base = load_base()
    base.INBOX = INBOX
    base.MAP_FILE = MAP_FILE
    base.PREPARED = PREPARED
    base.PREPARED_DOCS = PREPARED / "documents"
    base.PREPARED_RAW = PREPARED / "raw_archives"
    base.PREPARED_EVIDENCE = PREPARED / "evidence"
    base.MANIFEST = PREPARED / "BATCH_0009_manifest_draft.json"
    base.FINAL_DOC_ROOT = ROOT / "02_РОЗПАКОВАНО" / "2-во_754_141_26"
    base.FINAL_RAW_ROOT = ROOT / "01_ОПРАЦЬОВАНО" / "2-во_754_141_26" / "ДЖЕРЕЛЬНІ_ПАКЕТИ"
    base.DOC_META = DOC_META

    def reset_prepared() -> None:
        if PREPARED.exists():
            resolved = PREPARED.resolve()
            allowed = (ROOT / "tmp" / "finalize").resolve()
            if allowed not in resolved.parents or resolved.name != "BATCH_0009_PREPARED":
                raise RuntimeError(f"Небезпечний шлях очищення: {resolved}")
            shutil.rmtree(PREPARED)
        base.PREPARED_DOCS.mkdir(parents=True)
        base.PREPARED_RAW.mkdir(parents=True)
        base.PREPARED_EVIDENCE.mkdir(parents=True)

    base.reset_prepared = reset_prepared
    base.main()
    manifest = json.loads(base.MANIFEST.read_text(encoding="utf-8"))
    manifest["batch_id"] = "BATCH_0009"
    manifest["proceeding"] = "2-во/754/141/26"
    manifest["relationship_findings"] = mapping["supplemental"]

    for evidence in manifest["evidence"]:
        evidence["planned_relative"] = str((ROOT / "01_ОПРАЦЬОВАНО" / "2-во_754_141_26" / "00_ДОКАЗИ" / evidence["normalized_name"]).relative_to(ROOT))

    documents = {item["doc_id"]: item for item in manifest["documents"]}
    profile = PREPARED / "supplemental_chrome_profile"
    profile.mkdir()

    generated_docx = []
    for item in list(manifest["files"]):
        if item["extension"] != ".docx" or item["component"] != "ДОДАТОК":
            continue
        source = ROOT / item["prepared_relative"]
        html_target = source.with_suffix(".html")
        pdf_target = source.with_suffix(".pdf")
        docx_to_html(source, html_target)
        base.convert_html(html_target, pdf_target, profile)
        planned = (ROOT / item["planned_relative"]).with_suffix(".pdf")
        rec = base.build_record(item["doc_id"], source, pdf_target, planned, "ДОДАТОК", item["role"], "Робоча PDF-копія DOCX-додатка.", True)
        generated_docx.append(rec)
        html_target.unlink()
    manifest["files"].extend(generated_docx)

    for finding in mapping["supplemental"]:
        doc_id = finding["doc_id"]
        prepared_root = ROOT / documents[doc_id]["prepared_folder"]
        planned_root = ROOT / documents[doc_id]["planned_folder"]
        date = DOC_META[doc_id]["date"]
        role_count = {}
        for item in finding["technology_files"]:
            source = ROOT / item["source"]
            lower = source.name.lower()
            suffix = ".p7s" if lower.endswith(".p7s") else source.suffix.lower()
            if lower == "реєстраційна картка вхідного документу.html":
                component, role = "КАРТКА_РУХУ", "Картка_після_реєстрації_АСДС"
            elif lower.endswith("реєстраційна картка вхідного документу.html.p7s"):
                component, role = "ПІДПИС", "Підпис_картки_після_реєстрації"
            elif "картка_руху" in lower:
                component, role = "КАРТКА_РУХУ", "Картка_руху_після_реєстрації"
            elif "протокол_перевірки_кеп" in lower:
                component, role = "ПРОТОКОЛ_КЕП", "Протокол_КЕП_після_реєстрації"
            else:
                component, role = "ІНШЕ", "Технологічний_файл_після_реєстрації"
            role_count[role] = role_count.get(role, 0) + 1
            stem = f"{date}_{doc_id}__{role}"
            if role_count[role] > 1:
                stem += f"_{role_count[role]:02d}"
            target = prepared_root / f"{stem}{suffix}"
            shutil.copy2(source, target)
            rec = base.build_record(doc_id, source, target, planned_root / target.name, component, role, finding["note"])
            manifest["files"].append(rec)
            if suffix == ".html":
                pdf_target = target.with_suffix(".pdf")
                base.convert_html(target, pdf_target, profile)
                manifest["files"].append(base.build_record(doc_id, target, pdf_target, planned_root / pdf_target.name, component, role, "Робоча PDF-копія післяреєстраційної картки АСДС.", True))

    error_card = next(p for p in (INBOX / "02_МОЇ_ДОКУМЕНТИ").iterdir() if p.is_file() and p.suffix.lower() == ".pdf")
    prepared95 = ROOT / documents["DOC_0095"]["prepared_folder"]
    planned95 = ROOT / documents["DOC_0095"]["planned_folder"]
    target95 = prepared95 / "2026-06-24_DOC_0095__Окрема_картка_стан_Помилка_реєстрації.pdf"
    shutil.copy2(error_card, target95)
    manifest["files"].append(base.build_record("DOC_0095", error_card, target95, planned95 / target95.name, "КАРТКА_РУХУ", "Картка_помилки_реєстрації", "Окремо завантажена картка початкового стану «Помилка реєстрації»."))

    package_doc = {
        "4E852240":"DOC_0081", "6B2979C0":"DOC_0082", "78265DA0":"DOC_0083", "8655CE10":"DOC_0084",
        "95BFE160":"DOC_0085", "A3FC7130":"DOC_0086", "B2734AE0":"DOC_0087", "419A01F0":"DOC_0088",
        "3B192690":"DOC_0088", "29C699A0":"DOC_0089", "4ACDFD70":"DOC_0089", "EE754BB0":"DOC_0090",
        "2372A5B0":"DOC_0091", "TURN-FILES_PROTOCOL":"DOC_0092", "FEC86650":"DOC_0093", "8F027480":"DOC_0093",
        "99F17D70":"DOC_0094", "627C9F30":"DOC_0094", "F153C300":"DOC_0095", "66C8C000":"DOC_0095",
        "15E1F890":"DOC_0096", "67E6B660":"DOC_0097", "B6E6A610":"DOC_0098", "3ECDD470":"DOC_0099", "8A63B2D0":"DOC_0099",
    }
    for archive in manifest["archive_files"]:
        upper = archive["original_name"].upper()
        for marker, doc_id in package_doc.items():
            if marker in upper:
                archive["doc_id"] = doc_id
                archive["note"] = "Повний джерельний пакет; збережений без зміни складу."
                break

    base.MANIFEST.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    if profile.exists():
        shutil.rmtree(profile)
    print(json.dumps({
        "documents": len(manifest["documents"]), "attachments": sum(x["actual_attachments"] for x in manifest["documents"]),
        "files": len(manifest["files"]), "generated_docx_pdfs": len(generated_docx), "archives": len(manifest["archive_files"]),
        "raw_items": len(manifest["raw_items"]), "evidence": len(manifest["evidence"]),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
