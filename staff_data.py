"""Staff register, workbook mapping and report calculations."""
from collections import Counter
from contextlib import closing
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from io import BytesIO
from hashlib import sha256
import json
from pathlib import Path
import re
import sqlite3
import unicodedata
from zoneinfo import ZoneInfo
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

from transliteration import convert

# Excel's W column is blank. X holds the calculated age.
FIELDS = [
    ("region", "Hudud", "Худуд", "choice"),
    ("court", "Sud nomi", "Суд номи", "choice"),
    ("specialty", "Sud ixtisosligi", "Суд ихтисослиги", "choice"),
    ("name", "Xodim F.I.O.", "Ходим Ф.И.О", "text"),
    ("position", "Lavozimi", "Лавозими", "choice"),
    ("kind", "Xodim turi", "Бошқарув / Техник", "choice"),
    ("hired", "Ishga qabul qilingan sana", "Дастлаб мазкур судга ишга қабул қилинган сана", "date"),
    ("appointed", "Lavozimga o‘tkazilgan sana", "Ҳозирги лавозимга ўтказилган сана", "date"),
    ("rate", "Stavkasi", "Ставкаси", "choice"),
    ("gender", "Jinsi", "Жинси", "choice"),
    ("nationality", "Millati", "Миллати", "choice"),
    ("birth", "Tug‘ilgan sana", "Туғилган санаси", "date"),
    ("education", "Ma’lumoti", "Маълумоти", "choice"),
    ("rank", "Mansab darajasi", "Мансаб даржаси", "choice"),
    ("rank_date", "Daraja berilgan sana", "Мансаб даржаси берилган сана", "date"),
    ("agency", "Darajani bergan organ", "Мансаб даржаси қайси вазирилик томонидан берилган", "choice"),
    ("card", "Guvohnoma berilganmi?", "Хиз.Гувохнома берилганми", "choice"),
    ("card_end", "Guvohnoma muddati", "Гувохномани амал қилиш муддати", "date"),
    ("phones", "Mobil va xizmat telefonlari", "Мобил ва хизмат телефон рақами", "text"),
    ("attested", "Attestatsiya sanasi", "Аттестациядан ўтган сана", "date"),
    ("attestation", "Attestatsiya natijasi", "Аттестация натижаси", "choice"),
]
CATALOG = json.loads(Path(__file__).with_name("staff_catalog.json").read_text(encoding="utf-8"))
CORE = {"region", "court", "specialty", "position", "rate"}
REPORTS = [
    ("Ходимлар сони", "Xodimlar soni", ("region", "specialty", "position", "rate")),
    ("Вилоят бўлим ходим сони", "Viloyat bo‘limi xodimlari", ("region", "specialty", "position", "rate")),
    ("Жинси", "Jinsi", ("specialty", "gender", "kind")),
    ("Миллати", "Millati", ("specialty", "nationality")),
    ("Маълумоти", "Ma’lumoti", ("specialty", "education", "gender")),
    ("Ёши", "Yoshi", ("specialty", "age_group", "gender", "kind")),
    ("Вакант", "Vakant", ("specialty", "position")),
    ("Вакант (2)", "Vakant (2)", ("region", "court", "specialty", "position")),
]
LABELS = {key: title for key, title, _, _ in FIELDS} | {"age_group": "Yosh guruhi"}
ALIASES = {
    "name": ("Ф.И.О.", "ФИО", "Фамилия имя отчество", "FISH", "FIO"),
    "birth": ("Дата рождения", "Tug‘ilgan sanasi"),
    "region": ("Регион", "Ҳудуд", "Viloyat"), "court": ("Суд", "Наименование суда"),
    "specialty": ("Специализация",), "position": ("Должность", "Lavozim"),
    "kind": ("Ходим тури", "Категория"), "rate": ("Ставка",),
    "gender": ("Пол",), "nationality": ("Национальность",),
    "education": ("Образование",), "phones": ("Телефон", "Telefon"),
    "rank": ("Мансаб даражаси",), "rank_date": ("Мансаб даражаси берилган сана",),
}


def norm(value):
    value = unicodedata.normalize("NFKC", str(value or "")).replace("\u200e", "").replace("\u200f", "")
    return "".join(ch for ch in convert(value, "latin").casefold() if ch.isalnum())


def today():
    return datetime.now(ZoneInfo("Asia/Tashkent")).date()


def vacant(record):
    return str(record.get("rate", "")).startswith("Вакант")


def fields(custom):
    return FIELDS + [(item["key"], item["label"], item["label"], item["type"]) for item in custom]


def options(key, record, custom, positions=()):
    if key == "court":
        return list(dict.fromkeys(name for region, name in CATALOG["court_pairs"]
                                  if norm(region) == norm(record.get("region"))))
    if key in CATALOG:
        values = [str(x) for x in CATALOG[key]]
        if key == "position":
            values.extend(positions)
        return values
    return next((item.get("choices", []) for item in custom if item["key"] == key), [])


def clean_value(key, kind, raw, record, custom, positions=()):
    if raw is None or str(raw).strip() == "":
        return None
    if kind == "choice":
        entries = options(key, record, custom, positions)
        given = str(raw).strip()
        if key == "rate":
            try:
                return next(value for value in entries if not value.startswith("Вакант")
                            and Decimal(value) == Decimal(given.replace(",", ".")))
            except (InvalidOperation, StopIteration):
                pass
        value = next((item for item in entries if any(norm(convert(item, script)) == norm(given)
                     for script in ("latin", "cyrillic", "new_latin"))), None)
        if value is None:
            raise ValueError("ro‘yxatdagi qiymatdan foydalaning")
        return value
    if kind == "date":
        if isinstance(raw, datetime):
            return raw.date().isoformat()
        if isinstance(raw, date):
            return raw.isoformat()
        for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.strptime(str(raw).strip(), fmt).date().isoformat()
            except ValueError:
                pass
        raise ValueError("sanani KK.OO.YYYY shaklida yozing")
    if kind == "number":
        try:
            number = Decimal(str(raw).strip().replace(",", "."))
            if number.is_finite() and abs(number) < Decimal("1e15"):
                return str(number)
        except InvalidOperation:
            pass
        raise ValueError("son kiriting")
    value = str(raw).strip()
    if len(value) > 300:
        raise ValueError("matn 300 belgidan oshmasin")
    return value


def validate(record, custom):
    required = CORE | (set() if vacant(record) else {"name", "birth", "kind"})
    if not vacant(record):
        required |= {item["key"] for item in custom if item["required"]}
    missing = [label for key, label, _, _ in fields(custom) if key in required and not record.get(key)]
    if missing:
        raise ValueError("To‘ldirilmagan: " + ", ".join(missing))
    if record.get("court") not in options("court", record, custom):
        raise ValueError("Sud tanlangan hududga mos emas")
    if record.get("birth") and date.fromisoformat(record["birth"]) > today():
        raise ValueError("Tug‘ilgan sana kelajakda bo‘lishi mumkin emas")


def identity(record):
    return tuple(sorted((key, norm(value) if key == "name" else value) for key, value in record.items()))


def missing_rows(rows, existing):
    available = Counter(identity(record) for record in existing)
    for record in rows:
        key = identity(record)
        if available[key]:
            available[key] -= 1
            yield record, False
        else:
            yield record, True


class StaffStore:
    def __init__(self, path):
        self.path = path
        path.parent.mkdir(parents=True, exist_ok=True)
        with closing(self.connect()) as db, db:
            db.execute("CREATE TABLE IF NOT EXISTS records (id INTEGER PRIMARY KEY, body TEXT NOT NULL)")
            db.execute("CREATE TABLE IF NOT EXISTS staff_reviews (key TEXT PRIMARY KEY, body TEXT NOT NULL, resolved TEXT)")
            db.execute("CREATE TABLE IF NOT EXISTS custom_fields (key TEXT PRIMARY KEY, body TEXT NOT NULL)")

    def connect(self):
        return sqlite3.connect(self.path)

    def records(self):
        with closing(self.connect()) as db:
            return [(key, json.loads(body)) for key, body in db.execute("SELECT id, body FROM records ORDER BY id")]

    def custom(self):
        with closing(self.connect()) as db:
            return [json.loads(row[0]) for row in db.execute("SELECT body FROM custom_fields ORDER BY rowid")]

    def save(self, record, key=None):
        validate(record, self.custom())
        body = json.dumps(record, ensure_ascii=False)
        with closing(self.connect()) as db, db:
            if key is None:
                db.execute("INSERT INTO records(body) VALUES (?)", (body,))
            else:
                if not db.execute("UPDATE records SET body=? WHERE id=?", (body, key)).rowcount:
                    raise ValueError("Yozuv topilmadi")

    def import_rows(self, rows):
        custom = self.custom()
        with closing(self.connect()) as db, db:
            db.execute("BEGIN IMMEDIATE")
            existing = (json.loads(body) for (body,) in db.execute("SELECT body FROM records"))
            count = 0
            for record, missing in missing_rows(rows, existing):
                if not missing:
                    continue
                validate(record, custom)
                db.execute("INSERT INTO records(body) VALUES (?)", (json.dumps(record, ensure_ascii=False),))
                count += 1
        return count

    def review_items(self, pending_only=False):
        query = "SELECT key, body, resolved FROM staff_reviews"
        if pending_only:
            query += " WHERE resolved IS NULL"
        with closing(self.connect()) as db:
            return [(key, json.loads(body), json.loads(resolved) if resolved else None)
                    for key, body, resolved in db.execute(query + " ORDER BY rowid")]

    def positions(self):
        """Return approved additions, including approvals made before this feature."""
        used = {norm(position) for position in CATALOG["position"]}
        positions = []
        with closing(self.connect()) as db:
            for (body,) in db.execute("SELECT resolved FROM staff_reviews WHERE resolved IS NOT NULL ORDER BY rowid"):
                position = json.loads(body).get("position")
                if position and norm(position) not in used:
                    positions.append(position)
                    used.add(norm(position))
        return positions

    def queue_reviews(self, reviews):
        with closing(self.connect()) as db, db:
            db.executemany("INSERT OR IGNORE INTO staff_reviews(key,body) VALUES (?,?)",
                           ((key, json.dumps(body, ensure_ascii=False)) for key, body in reviews))

    def resolve_review(self, key, raw):
        record, errors = parse_record(raw, self.custom(), allow_original=True, positions=self.positions())
        if errors:
            raise ValueError("; ".join(errors.values()))
        with closing(self.connect()) as db, db:
            db.execute("BEGIN IMMEDIATE")
            body = json.dumps(record, ensure_ascii=False)
            updated = db.execute("UPDATE staff_reviews SET resolved=? WHERE key=? AND resolved IS NULL",
                                 (body, key)).rowcount
            if not updated:
                return False
            db.execute("INSERT INTO records(body) VALUES (?)", (body,))
            return True

    def add_field(self, field):
        known = {norm(label) for key, title, original, _ in fields(self.custom())
                 for label in (title, original, *ALIASES.get(key, ()))}
        if norm(field["label"]) in known:
            raise ValueError("Bu nomdagi maydon mavjud")
        with closing(self.connect()) as db, db:
            db.execute("INSERT INTO custom_fields VALUES (?,?)",
                       (field["key"], json.dumps(field, ensure_ascii=False)))


APPROVABLE_FIELDS = {"position", "kind", "gender", "nationality", "education", "rank", "agency", "attestation"}


def parse_record(raw, custom, allow_original=False, positions=()):
    record, errors = {}, {}
    for key, title, _, kind in fields(custom):
        try:
            value = clean_value(key, kind, raw.get(key), record, custom, positions)
        except ValueError as exc:
            original = str(raw.get(key) or "").strip()
            if allow_original and key in APPROVABLE_FIELDS and 0 < len(original) <= 300:
                value = original
            else:
                errors[key] = f"{title}: {exc}"
                continue
        if value is not None:
            record[key] = value
    required = CORE if vacant(record) else CORE | {"name", "birth", "kind"} | {
        item["key"] for item in custom if item["required"]}
    for key, title, _, _ in fields(custom):
        if key in required and not record.get(key):
            errors.setdefault(key, f"{title}: qiymat kiritilmagan")
    if not errors:
        try:
            validate(record, custom)
        except ValueError as exc:
            errors["birth" if "Tug‘ilgan" in str(exc) else "court"] = str(exc)
    return record, errors


def read_import(data, custom, existing, audit=None, valid_rows=None, totals=None, reviews=None, resolved=None, positions=()):
    with ZipFile(BytesIO(data)) as package:
        if sum(entry.file_size for entry in package.infolist()) > 64 * 1024 * 1024:
            raise ValueError("Excel ochilganda hajmi 64 MB dan oshmasligi kerak")
    workbook = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
    lookup = {}
    for key, title, original, _ in fields(custom):
        for label in (title, original, *ALIASES.get(key, ())):
            lookup[norm(label)] = key
            for script in ("latin", "cyrillic", "new_latin"):
                lookup.setdefault(norm(convert(label, script)), key)
    try:
        candidates = [s for s in workbook if norm(s.title) in {"royxat", "list", "spisok", "xodimlar"}]
        best = None
        for sheet in candidates or workbook.worksheets:
            if (sheet.max_row or 0) > 20000 or (sheet.max_column or 0) > 250:
                continue
            for number, row in enumerate(sheet.iter_rows(max_row=30, max_col=min(sheet.max_column or 100, 100), values_only=True), 1):
                mapped = {}
                unknown = []
                for index, cell in enumerate(row):
                    if not cell:
                        continue
                    header = re.split(r"[\n(]", str(cell))[0].strip()
                    key = lookup.get(norm(cell)) or lookup.get(norm(header))
                    if key and key not in mapped:
                        mapped[key] = index
                    elif norm(header) not in ("", "n", "no", "yoshi", "yosh"):
                        unknown.append(str(cell)[:70])
                if best is None or len(mapped) > len(best[2]):
                    best = (sheet, number, mapped, unknown)
        if not best or not CORE <= best[2].keys():
            raise ValueError("Excelda hudud, sud, ixtisoslik, lavozim va stavka ustunlari topilmadi")
        sheet, header, mapped, unknown = best
        rows, issues = [], []
        error_count = 0
        available = Counter(identity(record) for record in existing)
        occurrences = Counter()
        for number, row in enumerate(sheet.iter_rows(min_row=header + 1, max_col=max(mapped.values()) + 1, values_only=True), header + 1):
            present = [(index, row[index]) for index in mapped.values() if row[index] not in ("", None)]
            if not present or all(str(value).strip() == "-" for _, value in present):
                continue
            if number == header + 1 and len(present) >= 5 and all(value == index for index, value in present):
                continue
            raw = {key: (value.date().isoformat() if isinstance(value, datetime)
                         else value.isoformat() if isinstance(value, date) else value)
                   for key, index in mapped.items() if (value := row[index]) not in (None, "")}
            digest = sha256(json.dumps(raw, ensure_ascii=False, sort_keys=True).encode()).hexdigest()
            occurrences[digest] += 1
            review_key = f"{digest}:{occurrences[digest]}"
            if resolved and review_key in resolved:
                status = "Tasdiqlangan"
            else:
                record, errors = parse_record(raw, custom, positions=positions)
                if errors:
                    error_count += 1
                    reason = "; ".join(errors.values())
                    status = f"Qabul qilinmadi: {reason}"
                    if len(issues) < 12:
                        issues.append(f"{number}-qator · {reason}")
                    if reviews is not None:
                        reviews.append((review_key, {"row": number, "raw": raw, "errors": errors}))
                else:
                    if valid_rows is not None:
                        valid_rows.append(record)
                    signature = identity(record)
                    if available[signature]:
                        available[signature] -= 1
                        status = "Botda mavjud"
                    else:
                        rows.append(record)
                        status = "Importga tayyor"
            if audit is not None:
                audit.append((number, *[str(raw.get(key, ""))[:300]
                                        for key in ("name", "court", "position", "rate")], status))
        if totals is not None:
            for index, ((sheet_name, _, _), address) in enumerate(zip(
                    REPORTS, ("C12", "C9", "C10", "C10", "C10", "C10", "C11", "D43"))):
                if sheet_name in workbook.sheetnames:
                    report_sheet = workbook[sheet_name]
                    heading = norm(report_sheet["C3"].value if index < 7 else report_sheet["D3"].value)
                    expected = norm("Ишлаётган ходимлар сони" if index < 6 else "Вакант жойлар")
                    cached = report_sheet[address].value
                    if heading == expected and isinstance(cached, (int, float)) and not isinstance(cached, bool):
                        totals[index] = cached
        return rows, issues, error_count, unknown[:10]
    finally:
        workbook.close()


def age(record, on):
    born = date.fromisoformat(record["birth"])
    return on.year - born.year - ((on.month, on.day) < (born.month, born.day))


SAMARKAND_REGION = "Самарқанд"
SAMARKAND_ECONOMIC_COURT = "Самарқанд т.с"
SAMARKAND_ECONOMIC_SPECIALTY = "Иқтисодий"
SAMARKAND_INTERDISTRICT_NAME = "Самарқанд туманлараро иқтисодий суди"
SAMARKAND_COURT_REFORM = date(2026, 1, 1)


def is_interdistrict_economic(record):
    return (norm(record.get("region")) == norm(SAMARKAND_REGION)
            and norm(record.get("specialty")) == norm(SAMARKAND_ECONOMIC_SPECIALTY)
            and norm(record.get("court")) in {
                norm(SAMARKAND_ECONOMIC_COURT), norm(SAMARKAND_INTERDISTRICT_NAME),
            })


def calculate(records, report, filters=None, on=None, custom_key=None):
    on = on or today()
    dimensions = REPORTS[report][2] if custom_key is None else (custom_key,)
    counts = Counter()
    show_interdistrict = report == 7 and custom_key is None and on >= SAMARKAND_COURT_REFORM
    interdistrict_positions = set()
    for record in records:
        target = show_interdistrict and is_interdistrict_economic(record)
        if target:
            record = record | {"region": SAMARKAND_REGION, "court": SAMARKAND_ECONOMIC_COURT,
                               "specialty": SAMARKAND_ECONOMIC_SPECIALTY}
        if filters and any(record.get(key) != value for key, value in filters.items()):
            continue
        if target and record.get("position"):
            interdistrict_positions.add(record["position"])
        if vacant(record) != (report in (6, 7) and custom_key is None):
            continue
        if not vacant(record) and not record.get("birth"):
            continue
        if custom_key is None and report == 1 and norm(record.get("specialty")) != norm("ВС Бўлим"):
            continue
        values = dict(record)
        if target:
            values["court"] = SAMARKAND_INTERDISTRICT_NAME
        if report == 5 and custom_key is None:
            values["age_group"] = "30 yoshgacha (30 ham kiradi)" if age(record, on) <= 30 else "31 yoshdan boshlab"
        weight = Decimal(re.search(r"\((.*?)\)", record["rate"])[1].replace(",", ".")) if vacant(record) else 1
        counts[tuple(str(values.get(key, "Kiritilmagan")) for key in dimensions)] += weight
    interdistrict_filters = {"region": SAMARKAND_REGION, "court": SAMARKAND_ECONOMIC_COURT,
                             "specialty": SAMARKAND_ECONOMIC_SPECIALTY}
    if show_interdistrict and all(interdistrict_filters.get(key) == value for key, value in (filters or {}).items()):
        for position in interdistrict_positions or {"—"}:
            counts.setdefault((SAMARKAND_REGION, SAMARKAND_INTERDISTRICT_NAME,
                               SAMARKAND_ECONOMIC_SPECIALTY, position), Decimal(0))
    return sorted(counts.items())


def append_literal(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def header_style(sheet, number):
    for cell in sheet[number]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="07574F")
        sheet.column_dimensions[get_column_letter(cell.column)].width = 25
    sheet.freeze_panes = f"A{number + 1}"
    sheet.auto_filter.ref = f"A{number}:{get_column_letter(sheet.max_column)}{sheet.max_row}"


def catalog_sheet(book, register, custom, positions):
    lookup = book.create_sheet("база")
    pairs = sorted(CATALOG["court_pairs"], key=lambda pair: pair[0])
    for index, (region, court) in enumerate(pairs, 1):
        lookup.cell(index, 1, region)
        lookup.cell(index, 2, court)
    for name, col in (("StaffCourtRegions", "A"), ("StaffCourts", "B")):
        book.defined_names.add(DefinedName(name, attr_text=f"'база'!${col}$1:${col}${len(pairs)}"))
    validation = DataValidation(type="list", formula1="OFFSET(INDEX(StaffCourts,1),MATCH($B8,StaffCourtRegions,0)-1,0,COUNTIF(StaffCourtRegions,$B8),1)", allow_blank=True)
    register.add_data_validation(validation)
    validation.add("C8:C5040")

    column = 3
    for index, (key, _, _, kind) in enumerate(fields(custom), 2):
        if key == "court" or kind != "choice":
            continue
        choices = options(key, {}, custom, positions)
        if key == "rate":
            choices = CATALOG["rate"]
        if not choices:
            continue
        for offset, value in enumerate(choices, 1):
            cell = lookup.cell(offset, column, value)
            if isinstance(value, str):
                cell.data_type = "s"
        letter = get_column_letter(column)
        name = f"StaffChoices{column}"
        book.defined_names.add(DefinedName(name, attr_text=f"'база'!${letter}$1:${letter}${len(choices)}"))
        # Custom fields follow X, including custom fields that are not dropdowns.
        target = get_column_letter(index if index <= 22 else index + 2)
        validation = DataValidation(type="list", formula1=name, allow_blank=True)
        register.add_data_validation(validation)
        validation.add(f"{target}8:{target}5040")
        column += 1
    lookup.sheet_state = "hidden"


def export_xlsx(records, custom, report=None, filters=None, custom_key=None, script=None, positions=()):
    book = Workbook()
    sheet = book.active
    on = today()
    if report is None and custom_key is None:
        sheet.title = "РЎЙХАТ"
        sheet["C1"] = "Суд ходимлари ҳақида маълумот"
        sheet["C5"] = on
        append_literal(sheet, ["№", *[original for _, _, original, _ in FIELDS], None, "ёши",
                               *[item["label"] for item in custom]])
        for index, record in enumerate(records, 1):
            values = []
            for key, _, _, kind in FIELDS:
                value = record.get(key)
                if value is not None and kind == "date":
                    value = date.fromisoformat(value)
                if key == "rate" and value and not vacant(record):
                    value = float(value)
                values.append(value)
            if index == 1:
                sheet.cell(7, 24)
            append_literal(sheet, [index, *values, None, age(record, on) if record.get("birth") else None,
                                   *[record.get(item["key"]) for item in custom]])
        header_style(sheet, 6)
        for i in range(len(REPORTS)):
            add_report(book.create_sheet(REPORTS[i][0]), records, i)
        sheet.row_dimensions[6].height = 50
        for cell in sheet[6]:
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        sheet.freeze_panes = "E8"
        catalog_sheet(book, sheet, custom, positions)
    else:
        sheet.title = REPORTS[report][0] if custom_key is None else "Hisobot"
        add_report(sheet, records, report, filters, custom_key, custom)
    if script:
        for tab in book:
            if tab.sheet_state != "hidden":
                tab.title = convert(tab.title, script)[:31]
            for row in tab.iter_rows():
                for cell in row:
                    if cell.data_type == "s" and isinstance(cell.value, str):
                        cell.value = convert(cell.value, script)
                        cell.data_type = "s"
    stream = BytesIO()
    book.save(stream)
    return stream.getvalue()


def import_audit_xlsx(audit, script, summaries=()):
    book = Workbook()
    sheet = book.active
    sheet.title = convert("Import tekshiruvi", script)
    append_literal(sheet, [convert(label, script) for label in
                           ("Excel qatori", "Xodim F.I.O.", "Sud", "Lavozim", "Stavka", "Holat")])
    for number, *values in audit:
        append_literal(sheet, [number, *[convert(value, script) for value in values]])
    header_style(sheet, 1)
    sheet.column_dimensions["F"].width = 60
    summary = book.create_sheet(convert("Hisobotlar solishtiruvi", script), 0)
    append_literal(summary, [convert(title, script) for title in
                             ("Hisobot", "Excelda", "Botda", "Importdan keyin", "Excel bilan farq")])
    for index, excel, current, projected in summaries:
        diff = None if excel is None else round(float(excel) - float(projected), 8)
        append_literal(summary, [convert(REPORTS[index][1], script), excel, float(current), float(projected), diff])
    header_style(summary, 1)
    book.active = 0
    stream = BytesIO()
    book.save(stream)
    return stream.getvalue()


def add_report(sheet, records, index, filters=None, custom_key=None, custom=()):
    dimensions = REPORTS[index][2] if custom_key is None else (custom_key,)
    labels = LABELS | {item["key"]: item["label"] for item in custom}
    append_literal(sheet, [*[labels[key] for key in dimensions], "Vakant stavka" if index in (6, 7) and custom_key is None else "Xodim soni"])
    rows = calculate(records, index, filters, custom_key=custom_key)
    for values, count in rows:
        append_literal(sheet, [*values, float(count) if isinstance(count, Decimal) else count])
    append_literal(sheet, ["Jami", *([None] * (len(dimensions) - 1)),
                           float(sum(count for _, count in rows)) if index in (6, 7) and custom_key is None else sum(count for _, count in rows)])
    header_style(sheet, 1)
