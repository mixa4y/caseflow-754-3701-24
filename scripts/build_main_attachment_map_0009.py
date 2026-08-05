from __future__ import annotations

import hashlib
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
INBOX = ROOT / "00_INBOX" / "2-во_754_141_26"
COURT = INBOX / "01_ВІД_СУДУ"
MINE = INBOX / "02_МОЇ_ДОКУМЕНТИ"
OUTPUT = ROOT / "tmp" / "processing_queue" / "2-во_754_141_26" / "main_attachment_map.json"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def rec(path: Path) -> dict:
    return {"source": str(path.relative_to(ROOT)), "name": path.name, "sha256": sha256(path), "size": path.stat().st_size}


def package(root: Path, marker: str) -> Path:
    found = [p for p in root.iterdir() if p.is_dir() and marker.lower() in p.name.lower()]
    if len(found) != 1:
        raise RuntimeError(f"Пакет {marker}: знайдено {len(found)}")
    return found[0]


def exact(folder: Path, name: str) -> Path:
    found = [p for p in folder.rglob("*") if p.is_file() and p.name == name]
    if len(found) != 1:
        raise RuntimeError(f"{folder.name}: {name}: знайдено {len(found)}")
    return found[0]


def first_nested_pdf(folder: Path, suffix: str) -> Path:
    found = [p for p in folder.rglob("*.pdf") if p.name.endswith(suffix) and "ДОДАТКОВІ_ФАЙЛИ" not in p.parts]
    if len(found) != 1:
        raise RuntimeError(f"{folder.name}: вкладений PDF {suffix}: знайдено {len(found)}")
    return found[0]


def remaining(folder: Path, used: set[Path]) -> list[Path]:
    return sorted(p for p in folder.rglob("*") if p.is_file() and p not in used)


def add(result: dict, doc_id: str, title: str, main: Path, attachments: list[Path], technology: list[Path], expected: int,
        primary: str = "2-во/754/141/26", cabinet: str = "2-во/754/141/26") -> None:
    result["documents"].append({
        "doc_id": doc_id, "title": title, "main": [rec(main)],
        "attachments": [rec(p) for p in attachments], "attachments_expected": expected,
        "technology_files": [rec(p) for p in technology],
        "primary_proceeding": primary, "cabinet_proceeding": cabinet,
    })


def post_registration(doc_id: str, folder: Path, duplicate_names: list[str], note: str) -> dict:
    duplicates = [exact(folder, name) for name in duplicate_names]
    registration = exact(folder, "Реєстраційна картка вхідного документу.html")
    registration_sig = exact(folder, "Реєстраційна картка вхідного документу.html.p7s")
    nested = [p for p in folder.rglob("*") if p.is_file() and p.parent != folder]
    tech = [registration, registration_sig, *nested]
    return {
        "doc_id": doc_id,
        "technology_files": [rec(p) for p in tech],
        "duplicate_materials": [rec(p) for p in duplicates],
        "note": note,
    }


def main() -> None:
    c15 = package(COURT, "15E1F890")
    c23 = package(COURT, "2372A5B0")
    c3b = package(COURT, "3B192690")
    c4a = package(COURT, "4ACDFD70")
    c4e = package(COURT, "4E852240")
    c62 = package(COURT, "627C9F30")
    c66 = package(COURT, "66C8C000")
    c6b = package(COURT, "6B2979C0")
    c78 = package(COURT, "78265DA0")
    c86 = package(COURT, "8655CE10")
    c8a = package(COURT, "8A63B2D0")
    c8f = package(COURT, "8F027480")
    c95 = package(COURT, "95BFE160")
    ca3 = package(COURT, "A3FC7130")
    cb2 = package(COURT, "B2734AE0")
    cb6 = package(COURT, "B6E6A610")
    cee = package(COURT, "EE754BB0")
    cvkz = package(COURT, "turn-files_protocol")

    m29 = package(MINE, "29c699a0")
    m3e = package(MINE, "3ecdd470")
    m41 = package(MINE, "419a01f0")
    m67 = package(MINE, "67e6b660")
    m99 = package(MINE, "99f17d70")
    mf1 = package(MINE, "f153c300")
    mfe = package(MINE, "fec86650")

    result = {"schema_version": 1, "proceeding": "2-во/754/141/26", "documents": [], "supplemental": [], "ambiguities": []}

    founding = exact(m99, "Заява_про виправлення помилок від 13.05.2026.pdf")
    add(result, "DOC_0080", "Заява про виправлення помилок у виконавчих листах", founding, [], [], 13,
        "2/754/207/25", "2-во/754/141/26")

    for doc_id, title, folder, filename in [
        ("DOC_0081", "Передача справи раніше визначеному складу суду", c4e, "Фіксація передачі судової справи раніше визначеному складу суду.html"),
        ("DOC_0082", "Внесення дати слухання 15.06.2026 о 10:40", c6b, "Внесення дат слухання.html"),
        ("DOC_0083", "Судова повістка заявнику Ткачуку М.В. на 15.06.2026", c78, "Судова повістка про виклик в суд.html"),
        ("DOC_0084", "Судова повістка представнику позивача Диваку В.В. на 15.06.2026", c86, "Судова повістка про виклик в суд.html"),
        ("DOC_0085", "Судова повістка відповідачу Довгому Б.С. на 15.06.2026", c95, "Судова повістка про виклик в суд.html"),
        ("DOC_0086", "Судова повістка представнику відповідача Сидоренку В.В. на 15.06.2026", ca3, "Судова повістка про виклик в суд.html"),
        ("DOC_0087", "Судова повістка свідку Герлику О.О. на 15.06.2026", cb2, "Судова повістка про виклик в суд.html"),
    ]:
        main = exact(folder, filename)
        add(result, doc_id, title, main, [], remaining(folder, {main}), 0)

    main88 = exact(m41, "Заява щодо неможливості особистої участі у судовому засіданні.pdf")
    att88 = [exact(m41, n) for n in ["Довіреність Ткачук І.С..pdf", "Картка руху заяви про виключення.pdf",
        "Виключення даних представника Дивака В.В. З матеріалів справи.pdf", "Форма 5.pdf", "Витяг з наказу .pdf"]]
    add(result, "DOC_0088", "Заява щодо неможливості особистої участі у судовому засіданні", main88, att88, remaining(m41, {main88, *att88}), 5)

    main89 = exact(m29, "Клопотання про участь у судовому засіданні в режимі відеоконференції.pdf")
    att89 = [exact(m29, "Форма 5.pdf"), exact(m29, "Витяг з наказу .pdf")]
    add(result, "DOC_0089", "Клопотання про участь у судовому засіданні в режимі відеоконференції", main89, att89, remaining(m29, {main89, *att89}), 2)

    main90 = exact(cee, "Ухвала.html")
    add(result, "DOC_0090", "Ухвала про задоволення клопотання щодо відеоконференції", main90, [], remaining(cee, {main90}), 0)

    main91 = exact(c23, "Ухвала.html")
    add(result, "DOC_0091", "Ухвала про часткове виправлення описок у трьох виконавчих листах", main91, [], remaining(c23, {main91}), 0)

    main92 = exact(cvkz, "Протокол судового засідання підсистеми ВКЗ.html")
    recording92 = exact(m67, "ea7a45bd929b6de9827b2527be6d83a3_c729e59b-f5cd-476b-869d-f9d2aebf5632.mp4")
    add(result, "DOC_0092", "Протокол судового засідання підсистеми ВКЗ від 15.06.2026", main92, [recording92], remaining(cvkz, {main92}), 1)

    main93 = exact(mfe, "Заява про видачу в електронному вигляді копії технічного запису судового засідання.pdf")
    att93 = [exact(mfe, n) for n in [
        "Заява_про_ознайомлення_матеріали_фото_iPhone12Pro_754_3701_24.docx",
        "Заява_про_технічну_фіксацію_та_відеофіксацію_iPhone_754_3701_24.docx",
        "Уточнена_заява_матриця_виступ_ВЛ_754_3701_24.docx",
        "Заява_про виправлення помилок від 13.05.2026.pdf", "receipt1.pdf",
        "Квитанція про надсилання стороні ТКАЧУК ІРИНА СЕРГІЇВНА 3419715423.pdf",
    ]]
    add(result, "DOC_0093", "Заява про видачу електронної копії технічного запису судового засідання", main93, att93, remaining(mfe, {main93, *att93}), 6)

    main94 = exact(m99, "Заява про зауваження щодо технічного запису судового засідання або протоколу судового засідання.pdf")
    att94 = [exact(m99, n) for n in [
        "Протокол 15.06.2026.pdf", "Запис на диктофон засідання суду 15.06.2026.m4a",
        "Відкоригована_стенограма_754_3701_24_з_таймінгами_суд.docx", "Заява_про виправлення помилок від 13.05.2026.pdf",
        "Заява_про_технічну_фіксацію_та_відеофіксацію_iPhone_754_3701_24.pdf",
        "Заява про ознайомлення з усіма матеріалами справи та пов'язаних проваджень.pdf",
        "Уточнена_заява_матриця_виступ_ВЛ_754_3701_24.pdf", "20260615_Ухвала_про виправлення_ВЛ.pdf",
    ]]
    add(result, "DOC_0094", "Заява про зауваження щодо технічного запису та протоколу засідання", main94, att94, remaining(m99, {main94, *att94, founding}), 8)

    main95 = exact(mf1, "Заява_про_доступ_до_техзапису_через_ВКЗ_754_3701_24.pdf")
    att95 = [exact(mf1, "receipt1.pdf"), exact(mf1, "Заява про видачу в електронному вигляді копії технічного запису судового засідання.pdf"),
        exact(mf1, "Квитанція про надсилання стороні Ткачук Ірина Сергіївна 3419715423.pdf")]
    add(result, "DOC_0095", "Заява про доступ до технічного запису через систему ВКЗ", main95, att95, remaining(mf1, {main95, *att95}), 3)

    main96 = exact(c15, "Лист по справі.html")
    add(result, "DOC_0096", "Лист секретаря судового засідання щодо зауважень до протоколу", main96, [], remaining(c15, {main96}), 0)

    main97 = first_nested_pdf(m67, "Апеляційна скарга пров 141.pdf")
    att97 = [exact(m67, n) for n in [
        "Ухвала від 15.06.2026 у справі № 754370124, провадження № 2-во75414126.pdf",
        "Картка руху до ухвали від 15.06.2026.pdf", "Заява пр виправлення помилок від 15.05.2026.pdf",
        "Уточнена заява про виправлення помилок _матриця помилок _ВЛ_754_3701_24 (2).pdf",
        "Заява про  видачу виконавчих документів від 01.02.2026 з реквізи стягув та боржн.pdf", "Виконавчі листи в одному файлі.pdf",
        "Протокол  судового засідання 15.062026 № 6616586.pdf", "Ручна розшифровка технічного запису засідання 15.06.2026_754_3701_24_з_таймінгами_суд (1).pdf",
        "ea7a45bd929b6de9827b2527be6d83a3_c729e59b-f5cd-476b-869d-f9d2aebf5632.mp4", "Заява про зауваження щодо змісту протоколу та техніч запису від 25.06.2026.pdf",
        " Рішення  від 31.01.2025.pdf", "Постанова Київського апеляційного суду від 17.06.2025.pdf",
        " Ухвала  від 21.10.2025 про відстрочку виконання рішення до 31.01.2026.pdf", "Постанова Київського апеляційного суду від 29.01.2026 щодо ухва про відст.pdf",
        "Ухвала від 19.03.2026 у  № 675415026.pdf", "Доказ сплати СЗ.pdf", "20260630_чек відправка.pdf", "20260630_чек квитанція.pdf",
        "20260630_ накладна.pdf", "20260630_Опис вкладення.pdf",
    ]]
    add(result, "DOC_0097", "Апеляційна скарга на ухвалу від 15.06.2026", main97, att97, remaining(m67, {main97, *att97}), 20,
        "2-во/754/141/26", "22-ц/824/9925/2026")

    main98 = exact(cb6, "Супровідний лист.html")
    add(result, "DOC_0098", "Супровідний лист про відкладення розгляду зауважень до повернення справи", main98, [], remaining(cb6, {main98}), 0)

    main99 = exact(m3e, "про уточнення актуальних банківських реквізитів стягувача та усунення технічної неточності у раніше поданих документах.pdf")
    att99 = [exact(m3e, "Реквізити Ткачук М.В..pdf"), exact(m3e, "Заява Довгий про витребування реквізитів.pdf"), exact(m3e, "20260702_Доказ надсилання реквізитів.pdf")]
    add(result, "DOC_0099", "Заява про уточнення банківських реквізитів стягувача", main99, att99, remaining(m3e, {main99, *att99}), 3)

    result["supplemental"] += [
        post_registration("DOC_0088", c3b, [p.name for p in [main88, *att88]] + [p.name + ".p7s" for p in [main88, *att88]], "Післяреєстраційний пакет тотожний користувацькому: основний документ і 5 додатків без змін."),
        post_registration("DOC_0089", c4a, [p.name for p in [main89, *att89]] + [p.name + ".p7s" for p in [main89, *att89]], "Післяреєстраційний пакет тотожний користувацькому: основний документ і 2 додатки без змін."),
        post_registration("DOC_0094", c62, [p.name for p in [main94, *att94]] + [p.name + ".p7s" for p in [main94, *att94]], "Післяреєстраційний пакет тотожний користувацькому: основний документ і 8 додатків без змін."),
        post_registration("DOC_0095", c66, [p.name for p in [main95, *att95]] + [p.name + ".p7s" for p in [main95, *att95]], "Після первинного стану «Помилка реєстрації» суд сформував післяреєстраційний пакет 39875/26-Вх з тим самим основним документом і 3 додатками."),
        post_registration("DOC_0099", c8a, [p.name for p in [main99, *att99]] + [p.name + ".p7s" for p in [main99, *att99]], "Післяреєстраційний пакет тотожний користувацькому: основний документ і 3 додатки без змін."),
        post_registration("DOC_0093", c8f, [p.name for p in [main93, *att93]] + [p.name + ".p7s" for p in [main93, *att93]], "Післяреєстраційний пакет тотожний користувацькому: основний документ і 6 додатків без змін."),
    ]

    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "documents": len(result["documents"]),
        "attachments": sum(len(x["attachments"]) for x in result["documents"]),
        "technology_files": sum(len(x["technology_files"]) for x in result["documents"]),
        "supplemental": len(result["supplemental"]),
        "ambiguities": len(result["ambiguities"]),
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
