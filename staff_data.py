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
from xml.etree import ElementTree as ET

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from copy import copy
from secrets import token_urlsafe
from openpyxl.utils.cell import column_index_from_string, quote_sheetname
from staff_layout import apply_position_layout, column_widths, hide_column, make_regional_report_live
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.protection import WorkbookProtection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.utils import get_column_letter

from transliteration import convert, convert_person_name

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
PRIOR_SERVICE_FIELDS = [
    ("prior_court_days", "Avvalgi sud staji (kun)", "Аввалги суд стажи (кун)", "whole"),
    ("prior_court_months", "Avvalgi sud staji (oy)", "Аввалги суд стажи (ой)", "whole"),
    ("prior_court_years", "Avvalgi sud staji (yil)", "Аввалги суд стажи (йил)", "whole"),
]
STUDY_FIELDS = [
    ("study_institution", "O‘quv muassasasi", "Ўқув муассасаси", "text"),
    ("study_year", "O‘qish kursi", "Ўқиш курси", "whole"),
    ("study_status", "O‘qish holati", "Ўқиш ҳолати", "choice"),
    ("study_program", "O‘qish yo‘nalishi", "Ўқиш йўналиши", "text"),
    ("study_institution_type", "O‘quv muassasasi turi", "Ўқув муассасаси тури", "choice"),
    ("study_entry_year", "O‘qishga kirgan yil", "Ўқишга кирган йил", "whole"),
    ("study_recommendation", "Oliy sud tavsiyasi", "Олий суд тавсияси", "choice"),
    ("study_recommendation_year", "Tavsiyanoma berilgan yil", "Тавсиянома берилган йил", "whole"),
]
STUDY_INSTITUTION_TYPES = ("Давлат", "Нодавлат", "Хорижий")
STUDY_STATUSES = ("Ўқияпти", "Ўқимайди", "Маълумот киритилмаган")
SUPPLEMENTAL_FIELDS = PRIOR_SERVICE_FIELDS + STUDY_FIELDS
SUPPLEMENTAL_KEYS = {field[0] for field in SUPPLEMENTAL_FIELDS}
PRIOR_SERVICE_TITLE = "Аввал суд тизимида ишлаган стажи"
PRIOR_SERVICE_UNITS = ("Кун", "Ой", "Йил")
CATALOG = json.loads(Path(__file__).with_name("staff_catalog.json").read_text(encoding="utf-8"))
CORE = {"region", "court", "specialty", "position", "rate"}
RANK_REMINDER_TITLE = "Мансаб даражаси бериш муддати келганлар"
ATTESTATION_REMINDER_TITLE = "Аттестациядан ўтиш муддати келганлар"
REPORTS = [
    ("Ходимлар сони", "Xodimlar soni", ("region", "specialty", "position", "rate")),
    ("Вилоят бўлим ходим сони", "Viloyat bo‘limi xodimlari soni", ("region", "specialty", "position", "rate")),
    ("Жинси", "Jinsi", ("specialty", "gender", "kind")),
    ("Миллати", "Millati", ("specialty", "nationality")),
    ("Маълумоти", "Ma’lumoti", ("specialty", "education", "gender")),
    ("Ёши", "Yoshi", ("specialty", "age_group", "gender", "kind")),
    ("Вакант", "Vakant", ("specialty", "position")),
    ("Вакант (2)", "Vakant (2)", ("region", "court", "specialty", "position")),
]
LABELS = {key: title for key, title, _, _ in FIELDS + SUPPLEMENTAL_FIELDS} | {"age_group": "Yosh guruhi"}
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


# The roster's presentation order is independent of SQLite insert and review order.
ROSTER_POSITIONS = (
    ("Кадр Бош консультант",),
    ("Малака ҳайъати котиби",),
    ("Биринчи бўлим бошлиғи",),
    ("ОАВ Бош консультант",),
    ("Девонхона мудири",),
    ("Девонхона Катта консультант",),
    ("Статистика Бош консультант",),
    ("Ижро мониторинги Бош консультант",),
    ("АКТ Бош мутахассис", "АКТ Бош мутахассиси", "АКТ Бош консультант"),
    ("Катта мутахассис",),
    ("Архив мудири",),
    ("Судья катта ёрдамчиси",),
    ("Иш юритувчи",),
    ("Хўжалик мудири",),
    ("Хайдовчи", "Ҳайдовчи"),
    ("Фаррош",),
    ("Ховли супурувчи", "Ҳовли супурувчи"),
    ("Боғбон",),
    ("Иситиш тизими оператори",),
)
REPORT_POSITION_ORDER = (
    ("Бош консультант", "Кадр Бош консультант", "ОАВ Бош консультант",
     "Статистика Бош консультант", "Ижро мониторинги Бош консультант", "АКТ Бош консультант"),
    ("Малака ҳайъати котиби",),
    ("Бўлим бошлиғи", "Биринчи бўлим бошлиғи", "Статистика Бўлим бошлиғи",
     "Ижро мониторинги Бўлим бошлиғи", "АКТ Бўлим бошлиғи"),
    ("Девонхона мудири",),
    ("Катта консультант", "Девонхона Катта консультант"),
    ("Бош мутахассис", "Бош мутахассиси", "АКТ Бош мутахассис", "АКТ Бош мутахассиси"),
    ("Катта мутахассис",),
    ("Судья катта ёрдамчиси",),
    ("Судья ёрдамчиси", "Судья ёрдамчи"),
    ("Архив мудири",),
    ("Архивариус",),
    ("Тизимни бошқариш мухандиси", "Тизимни бошқариш муҳандиси"),
    ("Иш юритувчи",),
    ("Хўжалик мудири",),
    ("Бино ишчиси",),
    ("Хайдовчи", "Ҳайдовчи"),
    ("Фаррош",),
    ("Ховли супурувчи", "Ҳовли супурувчи"),
    ("Боғбон",),
    ("Иситиш тизими оператори",),
)
DISTRICT_POSITIONS = (
    ("Девонхона мудири", "Девонхона"),
    ("Девонхона Катта консультант",),
    ("Архив мудири",),
    ("Архивариус",),
    ("Судья катта ёрдамчиси",),
    ("Судья ёрдамчиси", "Судья ёрдамчи"),
    ("Тизимни бошқариш мухандиси", "Тизимни бошқариш муҳандиси"),
    ("Бино ишчиси",),
    ("Хайдовчи", "Ҳайдовчи"),
    ("Фаррош",),
    ("Боғбон",),
    ("Ховли супурувчи", "Ҳовли супурувчи"),
    ("Иситиш тизими оператори",),
)
ROSTER_DISTRICTS = {
    "Жиноят": (
        "Самарқанд ш.с", "Самарқанд т.с", "Каттақўрғон ш.с", "Каттақўрғон т.с",
        "Булунғур т.с", "Жомбой т.с", "Иштихон т.с", "Қўшработ т.с",
        "Нарпай т.с", "Нуробод т.с", "Оқдарё т.с", "Пайариқ т.с",
        "Пастдарғом т.с", "Пахтачи т.с", "Тайлоқ т.с", "Ургут т.с",
    ),
    "Фуқаролик": (
        "Самарқанд ш.с", "Каттақўрғон т.с", "Иштихон т.с", "Жомбой т.с",
        "Тайлоқ т.с", "Пайариқ т.с", "Пастдарғом т.с", "Нуробод т.с", "Ургут т.с",
    ),
    "Иқтисодий": ("Самарқанд т.с",),
}
_ROSTER_ROLES = {norm(title): index for index, names in enumerate(ROSTER_POSITIONS) for title in names}
_REPORT_ROLES = {norm(title): index for index, names in enumerate(REPORT_POSITION_ORDER) for title in names}
_DISTRICT_ROLES = {norm(title): index for index, names in enumerate(DISTRICT_POSITIONS) for title in names}
_ROSTER_SPECIALTIES = {norm(title): index for index, title in enumerate(ROSTER_DISTRICTS)}
_ROSTER_COURTS = {norm(title): {norm(name): i for i, name in enumerate(courts)}
                  for title, courts in ROSTER_DISTRICTS.items()}


def roster_position_rank(title):
    return _ROSTER_ROLES.get(norm(title), len(ROSTER_POSITIONS))


def report_position_rank(title):
    return _REPORT_ROLES.get(norm(title), len(REPORT_POSITION_ORDER))


_REGIONAL_CHIEF_CONSULTANTS = {norm(title): index for index, title in enumerate((
    "Кадр Бош консультант", "ОАВ Бош консультант", "Статистика Бош консультант",
    "Ижро мониторинги Бош консультант", "АКТ Бош консультант",
))}


def regional_position_rank(title):
    key = norm(title)
    if key.endswith(norm("Бўлим бошлиғи")):
        return -1, 0 if key == norm("Биринчи бўлим бошлиғи") else 1
    if key.endswith(norm("Бош консультант")):
        return report_position_rank("Бош консультант"), _REGIONAL_CHIEF_CONSULTANTS.get(
            key, len(_REGIONAL_CHIEF_CONSULTANTS))
    for family in ("Катта консультант",
                   "Бош мутахассис", "Катта мутахассис"):
        ending = norm(family)
        if key.endswith((ending, ending + "i")):
            return report_position_rank(family), 0 if key == ending else 1
    return report_position_rank(title), 0


def roster_order(record):
    region = norm(record.get("region"))
    specialty = norm(record.get("specialty"))
    court = norm(record.get("court"))
    position = record.get("position")
    position_key = norm(position)
    position_rank = roster_position_rank(position)
    specialty_rank = _ROSTER_SPECIALTIES.get(specialty, len(ROSTER_DISTRICTS))
    appointed = record.get("appointed")
    appointment_order = (True, "")
    if appointed and not vacant(record):
        try:
            appointment_order = (False, clean_value("appointed", "date", appointed, record, ()))
        except ValueError:
            pass

    if region == norm("Самарқанд") and court == norm("Самарқанд В.С"):
        position_group = "" if position_key in _ROSTER_ROLES else position_key
        specialty_first = specialty_rank if position_key == norm("Судья катта ёрдамчиси") else 0
        return (0, position_rank, position_group, specialty_first, appointment_order, specialty_rank)

    courts = _ROSTER_COURTS.get(specialty, {})
    district_rank = _DISTRICT_ROLES.get(position_key, len(DISTRICT_POSITIONS))
    position_group = "" if position_key in _DISTRICT_ROLES else position_key
    district_order = (district_rank, position_rank if position_group else 0, position_group, appointment_order)
    if region == norm("Самарқанд"):
        return (1, specialty_rank, courts.get(court, len(courts)), court, *district_order)
    return (2, region, specialty_rank, specialty, court, *district_order)


def today():
    return datetime.now(ZoneInfo("Asia/Tashkent")).date()


def vacant(record):
    return str(record.get("rate", "")).startswith("Вакант")


def fields(custom):
    return FIELDS + SUPPLEMENTAL_FIELDS + [(item["key"], item["label"], item["label"], item["type"]) for item in custom]


def options(key, record, custom, positions=()):
    if key == "study_status":
        return list(STUDY_STATUSES)
    if key == "study_recommendation":
        return ["Ҳа", "Йўқ"]
    if key == "study_institution_type":
        return list(STUDY_INSTITUTION_TYPES)
    if key == "court":
        return list(dict.fromkeys(name for region, name in CATALOG["court_pairs"]
                                  if norm(region) == norm(record.get("region"))))
    if key in CATALOG:
        values = [str(x) for x in CATALOG[key]]
        if key == "position":
            values.extend(positions)
        return values
    return next((item.get("choices", []) for item in custom if item["key"] == key), [])


def position_label(value):
    title = " ".join(value.split()) if isinstance(value, str) else ""
    if not norm(title) or len(title) > 100:
        raise ValueError("Lavozim nomini 1–100 belgida yozing.")
    return title


def clean_value(key, kind, raw, record, custom, positions=()):
    if raw is None or str(raw).strip() == "":
        return None
    if kind == "choice":
        entries = options(key, record, custom, positions)
        given = str(raw).strip()
        if key == "specialty" and norm(given) == norm("Вилоят суди"):
            given = "ВС Бўлим"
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
    if kind == "whole":
        try:
            number = Decimal(str(raw).strip().replace(",", "."))
            if key in {"study_entry_year", "study_recommendation_year"}:
                if number.is_finite() and 1900 <= number <= today().year and number == number.to_integral_value():
                    return int(number)
                raise ValueError(f"Yilni 1900–{today().year} oralig‘ida yozing")
            if number.is_finite() and (1 if key == "study_year" else 0) <= number < 10**9 and number == number.to_integral_value():
                return int(number)
        except InvalidOperation:
            pass
        raise ValueError("Musbat butun son kiriting" if key == "study_year" else "0 yoki musbat butun son kiriting")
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
    return tuple(sorted(
        (key, norm(convert_person_name(value or "")) if key == "name" else value)
        for key, value in record.items()
    ))


def missing_rows(rows, existing):
    available = Counter(identity(record) for record in existing)
    for record in rows:
        key = identity(record)
        if available[key]:
            available[key] -= 1
            yield record, False
        else:
            yield record, True


AKT_CONSULTANT = "АКТ Бош консультант"
AKT_SPECIALIST = "АКТ Бош мутахассиси"


def akt_assignment(record):
    """Identify an AKT assignment independently of optional Excel fields."""
    return (norm(convert_person_name(record.get("name") or "")),
            *(norm(record.get(key)) for key in ("birth", "region", "court", "specialty", "rate")))


def import_changes(rows, existing):
    """Plan staff additions, known title corrections, and prior service updates."""
    rows = tuple(rows)
    incoming = Counter((akt_assignment(record), record.get("position")) for record in rows
                       if record.get("position") in (AKT_CONSULTANT, AKT_SPECIALIST) and not vacant(record))
    current = {}
    for index, record in enumerate(existing):
        if record.get("position") in (AKT_CONSULTANT, AKT_SPECIALIST) and not vacant(record):
            current.setdefault((akt_assignment(record), record["position"]), []).append(index)
    replacements = {}
    handled = set()
    for index, record in enumerate(rows):
        if record.get("position") != AKT_SPECIALIST or vacant(record):
            continue
        assignment = akt_assignment(record)
        before = assignment, AKT_CONSULTANT
        after = assignment, AKT_SPECIALIST
        old_rows = current.get(before, [])
        new_rows = current.get(after, [])
        if len(old_rows) == 1 and not incoming[before] and incoming[after] == 1 and len(new_rows) <= 1:
            old_index = old_rows[0]
            if new_rows and identity(existing[old_index] | {"position": AKT_SPECIALIST}) != identity(existing[new_rows[0]]):
                continue
            replacements[old_index] = None if new_rows else record
            handled.add(index)

    def without_supplemental_fields(record):
        return identity({key: value for key, value in record.items() if key not in SUPPLEMENTAL_KEYS})

    incoming_assignments = Counter(without_supplemental_fields(record) for record in rows if not vacant(record))
    saved_assignments = {}
    for index, record in enumerate(existing):
        if index not in replacements and not vacant(record):
            saved_assignments.setdefault(without_supplemental_fields(record), []).append(index)
    for index, record in enumerate(rows):
        if index in handled or vacant(record):
            continue
        key = without_supplemental_fields(record)
        saved = saved_assignments.get(key, [])
        if incoming_assignments[key] != 1 or len(saved) != 1:
            continue
        old_index = saved[0]
        data = {field: record[field] for field in SUPPLEMENTAL_KEYS if field in record}
        refreshed = existing[old_index] | data
        if refreshed != existing[old_index]:
            replacements[old_index] = refreshed
        handled.add(index)

    updated = [replacements.get(index, record) for index, record in enumerate(existing)]
    outstanding = (record for index, record in enumerate(rows) if index not in handled)
    additions = [record for record, missing in missing_rows(
        outstanding, (record for record in updated if record is not None)) if missing]
    return replacements, additions


class StaffStore:
    def __init__(self, path):
        self.path = path
        path.parent.mkdir(parents=True, exist_ok=True)
        with closing(self.connect()) as db, db:
            db.execute("CREATE TABLE IF NOT EXISTS records (id INTEGER PRIMARY KEY, body TEXT NOT NULL)")
            db.execute("CREATE TABLE IF NOT EXISTS staff_positions (key TEXT PRIMARY KEY, label TEXT NOT NULL)")
            db.execute("CREATE TABLE IF NOT EXISTS staff_layout (sheet INTEGER PRIMARY KEY, body TEXT NOT NULL)")
            db.execute("CREATE TABLE IF NOT EXISTS staff_reviews (key TEXT PRIMARY KEY, body TEXT NOT NULL, resolved TEXT)")
            db.execute("CREATE TABLE IF NOT EXISTS study_submitters (id INTEGER PRIMARY KEY)")
            db.execute("CREATE TABLE IF NOT EXISTS study_requests (id INTEGER PRIMARY KEY AUTOINCREMENT, "
                       "sender INTEGER NOT NULL, body TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'pending', "
                       "note TEXT, reviewer INTEGER)")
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

    def delete(self, key):
        with closing(self.connect()) as db, db:
            return bool(db.execute("DELETE FROM records WHERE id=?", (key,)).rowcount)

    def import_rows(self, rows):
        custom = self.custom()
        known_positions = {norm(title) for title in (*CATALOG["position"], *self.positions())}
        with closing(self.connect()) as db, db:
            db.execute("BEGIN IMMEDIATE")
            entries = [(key, json.loads(body)) for key, body in db.execute("SELECT id, body FROM records")]
            replacements, additions = import_changes(rows, [record for _, record in entries])
            for index, record in replacements.items():
                key = entries[index][0]
                if record is None:
                    db.execute("DELETE FROM records WHERE id=?", (key,))
                else:
                    validate(record, custom)
                    db.execute("UPDATE records SET body=? WHERE id=?", (json.dumps(record, ensure_ascii=False), key))
            for record in additions:
                validate(record, custom)
                key = norm(record["position"])
                if key not in known_positions:
                    title = position_label(record["position"])
                    db.execute("INSERT OR IGNORE INTO staff_positions VALUES (?,?)", (key, title))
                    known_positions.add(key)
                db.execute("INSERT INTO records(body) VALUES (?)", (json.dumps(record, ensure_ascii=False),))
            return len(replacements) + len(additions)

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
        positions = ["АКТ Бош мутахассиси"]
        used.add(norm(positions[0]))
        with closing(self.connect()) as db:
            for (label,) in db.execute("SELECT label FROM staff_positions ORDER BY rowid"):
                if norm(label) not in used:
                    positions.append(label)
                    used.add(norm(label))
            for (body,) in db.execute("SELECT resolved FROM staff_reviews WHERE resolved IS NOT NULL ORDER BY rowid"):
                position = json.loads(body).get("position")
                if position and norm(position) not in used:
                    positions.append(position)
                    used.add(norm(position))
        return positions

    def add_position(self, title):
        title = position_label(title)
        if norm(title) in {norm(value) for value in (*CATALOG["position"], *self.positions())}:
            raise ValueError("Bu lavozim ro‘yxatda bor.")
        with closing(self.connect()) as db, db:
            db.execute("INSERT INTO staff_positions VALUES (?,?)", (norm(title), title))

    def layout(self):
        with closing(self.connect()) as db:
            return {key: json.loads(body) for key, body in db.execute("SELECT sheet, body FROM staff_layout")}

    def edit_layout(self, sheet, command):
        layout = self.layout()
        entry = layout.get(sheet, {})
        parts = command.strip().split(maxsplit=2)
        if not parts:
            raise ValueError("Buyruq kiriting.")
        action = norm(parts[0])
        if action == "nom" and len(parts) >= 2:
            title = command.strip().split(maxsplit=1)[1].strip()
            if not title or len(title) > 31 or re.search(r"[\[\]:*?/\\']", title):
                raise ValueError("Varaq nomi 1–31 belgida bo‘lsin. Excelga mos belgilar ishlating.")
            labels = ["РЎЙХАТ", *[name for name, _, _ in REPORTS], "база"]
            if any(norm(title) == norm(layout.get(i, {}).get("name", name))
                   for i, name in enumerate(labels) if i != sheet):
                raise ValueError("Bu nomdagi varaq mavjud.")
            entry["name"] = title
        elif action == "joy" and len(parts) == 2 and parts[1].isdigit() and 1 <= int(parts[1]) <= 9:
            entry["order"] = int(parts[1])
        elif action in ("yashir", "och") and len(parts) == 1 and sheet != 0:
            entry["hidden"] = action == "yashir"
        elif action in ("qator", "ustun") and len(parts) == 3:
            key = parts[1].upper()
            if action == "qator":
                valid = key.isascii() and key.isdigit() and 1 <= int(key) <= 5048
            else:
                key = convert(key, "latin").upper()
                valid = bool(re.fullmatch("[A-Z]{1,3}", key)) and column_index_from_string(key) <= 512
            if not valid:
                raise ValueError("Qator yoki ustun manzili noto‘g‘ri.")
            if action == "qator":
                key = str(int(key))
            value = norm(parts[2])
            if value in ("yashir", "och"):
                entry.setdefault(action, {})[key] = value
            else:
                try:
                    size = float(parts[2].replace(",", "."))
                except ValueError:
                    size = 0
                if not 1 <= size <= 200:
                    raise ValueError("Yashir, och yoki 1–200 oralig‘idagi o‘lchamni yozing.")
                entry.setdefault(action, {})[key] = size
        elif action == "tikla" and len(parts) == 1:
            entry = {}
        else:
            raise ValueError("Buyruq noto‘g‘ri. Ekrandagi misollardan foydalaning.")
        with closing(self.connect()) as db, db:
            db.execute("INSERT INTO staff_layout VALUES (?,?) ON CONFLICT(sheet) DO UPDATE SET body=excluded.body",
                       (sheet, json.dumps(entry, ensure_ascii=False)))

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


def realign_duplicated_rate(raw):
    """Repair a second rate value that shifted the fields from gender through card."""
    if not raw.get("gender") or not raw.get("rate") or not raw.get("education"):
        return raw
    if norm(raw.get("nationality")) not in {norm(value) for value in CATALOG["gender"]}:
        return raw
    if norm(raw.get("birth")) not in {norm(value) for value in CATALOG["nationality"]}:
        return raw
    if norm(raw.get("card_end")) not in {norm(value) for value in CATALOG["card"]}:
        return raw
    try:
        rate = clean_value("rate", "choice", raw["rate"], raw, ())
        duplicate = clean_value("rate", "choice", raw["gender"], raw, ())
        clean_value("birth", "date", raw["education"], raw, ())
    except ValueError:
        return raw
    if rate != duplicate or vacant({"rate": rate}):
        return raw

    shifted = ("gender", "nationality", "birth", "education", "rank", "rank_date", "agency", "card", "card_end")
    corrected = raw | {target: raw.get(source) for target, source in zip(shifted, shifted[1:])}
    corrected.pop("card_end", None)
    return corrected


def parse_record(raw, custom, allow_original=False, positions=()):
    raw = realign_duplicated_rate(raw)
    # Some rows in the source put the card's yes/no flag one column to the right.
    misplaced_card = norm(raw.get("card_end")) in {norm(value) for value in CATALOG["card"]}
    if not raw.get("card") and misplaced_card:
        raw = raw | {"card": raw["card_end"], "card_end": None}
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


def read_import(data, custom, existing, audit=None, valid_rows=None, totals=None, reviews=None, resolved=None,
                positions=(), *, accept_new_positions=False):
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
    report_only_headers = {"", "n", "no", "yoshi", "yosh", norm(RANK_REMINDER_TITLE), norm(ATTESTATION_REMINDER_TITLE),
                           norm(PRIOR_SERVICE_TITLE)}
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
                    elif norm(header) not in report_only_headers:
                        unknown.append(str(cell)[:70])
                if best is None or len(mapped) > len(best[2]):
                    best = (sheet, number, mapped, unknown)
        if not best or not CORE <= best[2].keys():
            raise ValueError("Excelda hudud, sud, ixtisoslik, lavozim va stavka ustunlari topilmadi")
        sheet, header, mapped, unknown = best
        data_start = header + 1
        if norm(sheet.cell(header, 27).value) == norm(PRIOR_SERVICE_TITLE):
            units = [norm(sheet.cell(header + 1, col).value) for col in (27, 28, 29)]
            if units == [norm(unit) for unit in PRIOR_SERVICE_UNITS]:
                mapped.update({field[0]: index for index, field in enumerate(PRIOR_SERVICE_FIELDS, 26)})
                data_start += 1
        rows, issues = [], []
        error_count = 0
        available = Counter(identity(record) for record in existing)
        occurrences = Counter()
        positions = list(positions)
        for number, row in enumerate(sheet.iter_rows(min_row=data_start, max_col=max(mapped.values()) + 1, values_only=True), data_start):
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
            if resolved and review_key in resolved and norm(raw.get("position")) != norm(AKT_SPECIALIST):
                status = "Tasdiqlangan"
            else:
                record, errors = parse_record(raw, custom, positions=positions)
                if accept_new_positions and set(errors) == {"position"}:
                    try:
                        title = position_label(raw.get("position"))
                    except ValueError:
                        pass
                    else:
                        candidate, remaining = parse_record(raw, custom, positions=[*positions, title])
                        if not remaining:
                            record, errors = candidate, remaining
                            positions.append(title)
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
        if report == 5 and custom_key is None:
            values["age_group"] = "30 yoshgacha (30 ham kiradi)" if age(record, on) <= 30 else "31 yoshdan boshlab"
        weight = Decimal(re.search(r"\((.*?)\)", record["rate"])[1].replace(",", ".")) if vacant(record) else 1
        counts[tuple(str(values.get(key, "Kiritilmagan")) for key in dimensions)] += weight
    interdistrict_filters = {"region": SAMARKAND_REGION, "court": SAMARKAND_ECONOMIC_COURT,
                             "specialty": SAMARKAND_ECONOMIC_SPECIALTY}
    if show_interdistrict and all(interdistrict_filters.get(key) == value for key, value in (filters or {}).items()):
        for position in interdistrict_positions or {"—"}:
            counts.setdefault((SAMARKAND_REGION, SAMARKAND_ECONOMIC_COURT,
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


TEMPLATE = Path(__file__).with_name("templates") / "staff_register.xlsx"
REGISTER_LAST_ROW = 5040
ATTESTATION_HELPER_COLUMNS = tuple(map(get_column_letter, (251, 252, 253)))
FIRST_STUDY_COLUMN = 30
FIRST_CUSTOM_COLUMN = FIRST_STUDY_COLUMN + len(STUDY_FIELDS)


def put_value(sheet, row, column, value):
    cell = sheet.cell(row, column)
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def localize_workbook(book, script, layout=None):
    # Keep named lookup identifiers stable so dependent dropdown formulas remain valid.
    layout = layout or {}
    rename = {tab.title: convert(layout.get(index, {}).get("name", tab.title), script)[:31]
              for index, tab in enumerate(book) if tab.sheet_state == "visible"}
    used = {tab.title.casefold() for tab in book if tab.sheet_state != "visible"}
    for original, requested in rename.items():
        title = requested
        sequence = 2
        while title.casefold() in used:
            suffix = f" ({sequence})"
            title = requested[:31-len(suffix)] + suffix
            sequence += 1
        rename[original] = title
        used.add(title.casefold())
    references = re.compile(r"('([^']+)'|([\wЎўҚқҒғҲҳ]+))!")
    def rewrite(formula):
        return references.sub(lambda match: (
            "'" + rename[match[2] or match[3]] + "'!"
            if (match[2] or match[3]) in rename and rename[match[2] or match[3]] != (match[2] or match[3])
            else match[0]), formula)
    for name in book.defined_names.values():
        name.attr_text = rewrite(name.attr_text)
    roster = book.worksheets[0] if book.worksheets[0].title == "РЎЙХАТ" else None
    renamed_tabs = [(tab, rename[tab.title]) for tab in book if tab.title in rename]
    for tab in book:
        for cell in tab._cells.values():
            if cell.data_type == "s" and isinstance(cell.value, str):
                converter = convert_person_name if tab is roster and cell.column == 5 and cell.row >= 8 else convert
                cell.value = converter(cell.value, script)
                cell.data_type = "s"
            elif cell.data_type == "f":
                cell.value = rewrite(cell.value)
                if tab.title in ("Вакант", "Вакант (2)"):
                    cell.value = re.sub(r'"([^"]*[А-Яа-яЎўҚқҒғҲҳ][^"]*)"',
                                        lambda m: '"' + convert(m[1], script) + '"', cell.value)
        for validation in tab.data_validations.dataValidation:
            if validation.formula1:
                validation.formula1 = rewrite(validation.formula1)
                if validation.formula1.startswith('"'):
                    validation.formula1 = convert(validation.formula1, script)
    for index, (tab, _) in enumerate(renamed_tabs):
        tab.title = f"__staff_tmp_{index}__"
    for tab, title in renamed_tabs:
        tab.title = title


def mark_duplicate_names(roster):
    formatting = roster.conditional_formatting
    for area in list(formatting):
        if all(part.min_col == part.max_col == 5 for part in area.sqref.ranges):
            rules = formatting[area]
            rules[:] = [rule for rule in rules if rule.type != "duplicateValues"]
            if not rules:
                del formatting[str(area.sqref)]
    formatting.add(f"E8:E{REGISTER_LAST_ROW}", FormulaRule(
        formula=[f'AND($E8<>"",COUNTIF($E$8:$E${REGISTER_LAST_ROW},$E8)>1)'],
        font=Font(color="9C0006"), fill=PatternFill(patternType="solid", fgColor="FFC7CE")))


def template_book(records, custom, report, filters, positions, *, compact=False):
    positions = tuple(positions)
    book = load_workbook(TEMPLATE, keep_links=False)
    roster = book.worksheets[0]
    lookup = book["база"]
    # Excel permits using an existing AutoFilter when this protection flag is disabled.
    roster.protection.autoFilter = False
    mark_duplicate_names(roster)
    # The source template has default (locked) formatting in parts of row 213.
    for column in range(2, 23):
        cell = roster.cell(213, column)
        if cell.protection.locked:
            cell._style = copy(roster.cell(212, column)._style)
    if filters:
        records = [record for record in records if all(record.get(key) == value for key, value in filters.items())]
    if len(records) > REGISTER_LAST_ROW - 7:
        raise ValueError(f"Namuna {REGISTER_LAST_ROW - 7} ta yozuvni sig‘diradi.")
    for column, item in enumerate(custom, FIRST_CUSTOM_COLUMN):
        put_value(roster, 6, column, item["label"])._style = copy(roster["V6"]._style)
        if item["type"] != "choice":
            continue
        options_column = 24 + column - FIRST_CUSTOM_COLUMN
        letter = get_column_letter(options_column)
        for row, value in enumerate(item["choices"], 1):
            put_value(lookup, row, options_column, value)
        name = f"StaffChoices{column}"
        book.defined_names.add(DefinedName(name, attr_text=f"'база'!${letter}$1:${letter}${len(item['choices'])}"))
        validation = DataValidation(type="list", formula1=name, allow_blank=True)
        roster.add_data_validation(validation)
        letter = get_column_letter(column)
        validation.add(f"{letter}8:{letter}{REGISTER_LAST_ROW}")

    known = {norm(value) for value in CATALOG["position"]}
    extra_positions = []
    for value in [*positions, *(r.get("position") for r in records)]:
        if value and norm(value) not in known:
            extra_positions.append(value)
            known.add(norm(value))
    for row, value in enumerate(extra_positions, 32):
        put_value(lookup, row, 7, value)
    book.defined_names["лавозим"].attr_text = f"'база'!$G$5:$G${31 + len(extra_positions)}"
    list_columns = {"худуд": "B", "Судлар": "C", "суд": "D", "лавозим": "F",
                    "ходим": "G", "ставка": "J", "жинс": "K", "миллат": "L",
                    "малумот": "N", "даража": "O", "орган": "Q", "ха": "R"}
    for validation in roster.data_validations.dataValidation:
        if validation.type == "date":
            validation.sqref = " ".join(f"{column}8:{column}{REGISTER_LAST_ROW}" for column in "HIMPSU")
        elif validation.type == "list":
            column = list_columns.get(validation.formula1)
            if (validation.formula1 or "").startswith('"'):
                column = "V"
            if column:
                validation.sqref = f"{column}8:{column}{REGISTER_LAST_ROW}"
            if column == "F":
                validation.showErrorMessage = False

    for row in range(8, REGISTER_LAST_ROW + 1):
        roster.cell(row, 24).value = f'=IF(AND(ISNUMBER(M{row}),M{row}>0,M{row}<=$C$5),DATEDIF(M{row},$C$5,"Y"),0)'
    for row, record in enumerate(sorted(records, key=roster_order), 8):
        for column, (key, _, _, kind) in enumerate(FIELDS, 2):
            value = record.get(key)
            if value is not None and kind == "date":
                value = date.fromisoformat(value)
            if key == "rate" and value and not vacant(record):
                value = float(value)
            put_value(roster, row, column, value)
        if compact:
            continue
        for column, field in enumerate(PRIOR_SERVICE_FIELDS, 27):
            put_value(roster, row, column, record.get(field[0]))
        for column, field in enumerate(STUDY_FIELDS, FIRST_STUDY_COLUMN):
            put_value(roster, row, column, record.get(field[0]))
        for column, item in enumerate(custom, FIRST_CUSTOM_COLUMN):
            put_value(roster, row, column, record.get(item["key"]))

    # Preserve the report's rows and formulas while using the current register's court key.
    vacancy = book["Вакант (2)"]
    vacancy["B36"] = SAMARKAND_ECONOMIC_COURT
    courts = {(norm(region), norm(court)): court for region, court in CATALOG["court_pairs"]}
    for row in range(7, 43):
        court_cell = vacancy[f"B{row}"]
        key = (norm(vacancy[f"A{row}"].value), norm(court_cell.value))
        if key in courts:
            court_cell.value = courts[key]
    apply_position_layout(book, records, norm, report_position_rank, regional_position_rank, positions)
    if compact:
        book.remove(vacancy)
        roster.delete_cols(25, roster.max_column - 24)
        roster.auto_filter.ref = f"A7:X{REGISTER_LAST_ROW}"
        province = re.compile(re.escape("ВС Бўлим"), re.IGNORECASE)
        for tab in book:
            for cell in tab._cells.values():
                if isinstance(cell.value, str) and province.search(cell.value):
                    cell.value = province.sub("Вилоят суди", cell.value)
                    if cell.data_type == "s" and tab.title in {"Жинси", "Миллати", "Маълумоти", "Ёши"}:
                        tab.row_dimensions[cell.row].hidden = False
    book.active = 0 if report is None else report + 1
    for tab in book.worksheets:
        tab.sheet_view.tabSelected = tab is book.active
    return book


def prepare_reminder_column(roster, column, title):
    header = put_value(roster, 6, column, title)
    header._style = copy(roster["V6"]._style)
    header.protection = copy(roster["X8"].protection)
    header.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    dimension = roster.column_dimensions[get_column_letter(column)]
    dimension.min = dimension.max = column
    dimension.width = 58
    dimension.hidden = True
    # Allow opening the hidden reminder on a protected sheet.
    roster.protection.formatColumns = False


def add_rank_reminders(roster, script):
    """Add a hidden, printable-area-excluded reminder without modifying a recorded rank."""
    def label(value):
        return '"' + convert(value, script).replace('"', '""') + '"'

    management = label("Бошқарув ходими")
    archive = label("Архив мудири")
    registry_head = label("Девонхона мудири")
    qualification_secretary = label("Малака ҳайъати котиби")
    education = [label(title) for title in ("Олий юридик бакалавр", "Олий, юридик бўлмаган бакалавр")]
    fit = label("Лойиқ")
    no_rank = label("Даражаси йўқ")
    regional_court = label("Самарқанд В.С")
    first, second, third = [label(f"{grade}-даражали юрист") for grade in (1, 2, 3)]
    issue = label("ДАРАЖА БЕРИШ КЕРАК")
    promote = label("ДАРАЖАНИ КЎТАРИШ КЕРАК")
    check_appointment = label("Лавозимга ўтказилган санани текширинг")
    fill_details = label("МАЪЛУМОТЛАРНИ ТЎЛДИРИНГ")
    check_details = label("МАЪЛУМОТЛАРНИ ТЕКШИРИНГ")
    missing_rank = '"O · "&' + label("Берилган даражани танланг")
    missing_date = '"P · "&' + label("Даража берилган санани киритинг")
    invalid_date = '"P · "&' + label("Даража берилган санани текширинг")
    missing_issuer = '"Q · "&' + label("Даража берган вазирликни танланг")
    inconsistent = label("«Даражаси йўқ» танланган, лекин ") + '&"P "&' + label("ёки") + '&" Q "&' + label("тўлдирилган")
    days_label = label("Ҳозирги лавозимда ")
    prepare_reminder_column(roster, 25, convert(RANK_REMINDER_TITLE, script))
    reminder_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    line = Side(style="thin", color="FFB5C1CF")
    border = Border(left=line, right=line, top=line, bottom=line)
    reminder_font = Font(name="Calibri", size=11)
    for row in range(8, REGISTER_LAST_ROW + 1):
        eligible = (f'AND(ISNUMBER(J{row}),J{row}>0,G{row}={management},F{row}<>{archive},'
                    f'OR(N{row}={education[0]},N{row}={education[1]}),V{row}={fit})')
        current = f"O{row}"
        appointed = f"I{row}"
        issued = f"P{row}"
        uncapped = f"AND(F{row}<>{registry_head},F{row}<>{qualification_secretary})"
        can_promote = f"AND(C{row}={regional_court},OR({current}={third},AND({current}={second},{uncapped})))"
        next_rank = f"IF({current}={third},{second},{first})"
        valid_appointment = f"IFERROR(AND(ISNUMBER({appointed}),{appointed}>0,{appointed}<=$C$5),FALSE)"
        days_in_position = (f'IF({valid_appointment},{days_label}&(INT($C$5)-INT({appointed})+1)'
                            f'&" "&{label("кун")},{check_appointment})')
        promotion = f'{promote}&CHAR(10)&{next_rank}&" · "&{days_in_position}'
        valid_issued = f"IFERROR(AND(ISNUMBER({issued}),{issued}>0,{issued}<=$C$5),FALSE)"
        issuer = f"TRIM(Q{row})"
        rank = f"TRIM(O{row})"
        issued_blank = f'TRIM({issued})=""'
        missing_date_detail = f'IF({issued_blank},{missing_date},{invalid_date})'
        rank_details = (f'IF(NOT({valid_issued}),{missing_date_detail},"")'
                        f'&IF({issuer}="",IF(NOT({valid_issued})," · ","")&{missing_issuer},"")')
        due = f'IF($C$5>=EDATE({issued},30),{promotion},"")'
        issue_due = f'IF({eligible},{issue}&CHAR(10)&{third},"")'
        any_details = f'OR(NOT({issued_blank}),{issuer}<>"")'
        reminder = roster[f"Y{row}"]
        reminder.value = (
            f'=IF({rank}="",IF({any_details},{fill_details}&CHAR(10)&{missing_rank},""),'
            f'IF({rank}={no_rank},IF({any_details},{check_details}&CHAR(10)&{inconsistent},{issue_due}),'
            f'IF(OR(NOT({valid_issued}),{issuer}=""),{fill_details}&CHAR(10)&{rank_details},'
            f'IF(AND({eligible},{can_promote}),{due},""))))'
        )
        reminder.alignment = reminder_alignment
        reminder.font = reminder_font
        reminder.border = border

    area = f"Y8:Y{REGISTER_LAST_ROW}"
    for titles, color, background in (
        ((issue, promote), "FF9C1726", "FFFDEBEC"),
        ((fill_details, check_details), "FF795506", "FFFFF4D9"),
    ):
        starts_with = ",".join(f"LEFT(Y8,LEN({title}))={title}" for title in titles)
        roster.conditional_formatting.add(area, FormulaRule(
            formula=[f"OR({starts_with})"], font=Font(bold=False, color=color),
            fill=PatternFill(patternType="solid", fgColor=background, bgColor=background)))


def completed_months_formula(start, end):
    # Anchor the remaining days to the last completed calendar month.
    span = f"((YEAR({end})-YEAR({start}))*12+MONTH({end})-MONTH({start}))"
    return f"({span}-IF(EDATE({start},{span})>{end},1,0))"


def calendar_elapsed_formula(start, end, full_months, label):
    years = f"INT({full_months}/12)"
    months = f"MOD({full_months},12)"
    days = f"({end}-EDATE({start},{full_months}))"
    return (f'TRIM(IF({years}>0,{years}&{label(" йил ")},"")'
            f'&IF({months}>0,{months}&{label(" ой ")},"")'
            f'&IF({days}>0,{days}&{label(" кун")},""))')


def add_prior_service_columns(roster, script):
    roster.merge_cells("AA6:AC6")
    header = put_value(roster, 6, 27, convert(PRIOR_SERVICE_TITLE, script))
    header._style = copy(roster["V6"]._style)
    header.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    validation = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0",
                                allow_blank=True, showErrorMessage=True)
    roster.add_data_validation(validation)
    editable_style = copy(roster["J8"]._style)
    for column, unit in enumerate(PRIOR_SERVICE_UNITS, 27):
        letter = get_column_letter(column)
        dimension = roster.column_dimensions[letter]
        dimension.min = dimension.max = column
        dimension.width = 12
        put_value(roster, 7, column, convert(unit, script))._style = copy(roster["V7"]._style)
        validation.add(f"{letter}8:{letter}{REGISTER_LAST_ROW}")
        for row in range(8, REGISTER_LAST_ROW + 1):
            cell = roster.cell(row, column)
            cell._style = editable_style
            cell.number_format = "0"


def add_study_columns(roster, script, custom_count):
    """Keep study tracking and its live totals on the register sheet."""
    roster.merge_cells("AD2:AK2")
    title = put_value(roster, 2, FIRST_STUDY_COLUMN, convert("Ўқиётган ходимлар", script))
    title._style = copy(roster["V6"]._style)
    totals = ("бўйича жами", "Ўқиётганлар", "Ўқимайди", "Маълумот киритилмаган")
    for column, (field, width, total) in enumerate(zip(STUDY_FIELDS, (42, 18, 32, 38, 30, 20, 22, 24), (*totals, "", "", "", "")), FIRST_STUDY_COLUMN):
        letter = get_column_letter(column)
        dimension = roster.column_dimensions[letter]
        dimension.min = dimension.max = column
        dimension.width = width
        label = convert(total, script)
        if column == FIRST_STUDY_COLUMN:
            label = "N " + label
        if label:
            put_value(roster, 3, column, label)._style = copy(roster["V6"]._style)
        put_value(roster, 6, column, convert(field[2], script))._style = copy(roster["V6"]._style)
        put_value(roster, 7, column, column - 1)._style = copy(roster["V7"]._style)
        for row in range(8, REGISTER_LAST_ROW + 1):
            cell = roster.cell(row, column)
            cell._style = copy(roster["J8"]._style)
            cell.number_format = "0" if letter in {"AE", "AI", "AK"} else "General"

    for validation, letter in (
        (DataValidation(type="whole", operator="between", formula1="1", formula2=str(10**9 - 1),
                        allow_blank=True, showErrorMessage=True), "AE"),
        *((DataValidation(type="list", formula1='"' + ",".join(convert(value, script) for value in choices) + '"',
                          allow_blank=True, showErrorMessage=True), letter)
          for letter, choices in (("AF", STUDY_STATUSES), ("AH", STUDY_INSTITUTION_TYPES),
                                  ("AJ", options("study_recommendation", {}, [])))),
        *((DataValidation(type="whole", operator="between", formula1="1900", formula2="YEAR($C$5)",
                          allow_blank=True, showErrorMessage=True), letter) for letter in ("AI", "AK")),
    ):
        roster.add_data_validation(validation)
        validation.add(f"{letter}8:{letter}{REGISTER_LAST_ROW}")

    education_range = f"$N$8:$N${REGISTER_LAST_ROW}"
    legal_degrees = ("Олий юридик бакалавр", "Олий юридик МАГИСТР")
    exclusions = ",".join(f'{education_range},"<>{convert(degree, script)}"' for degree in legal_degrees)
    eligible = (f'$E$8:$E${REGISTER_LAST_ROW},"<>",$J$8:$J${REGISTER_LAST_ROW},">0",'
                f'{education_range},"<>",{exclusions}')
    roster["AD4"] = f"=COUNTIFS({eligible})"
    for col, status in zip(("AE", "AF"), STUDY_STATUSES):
        roster[f"{col}4"] = f'=COUNTIFS({eligible},$AF$8:$AF${REGISTER_LAST_ROW},"{convert(status, script)}")'
    roster["AG4"] = "=AD4-SUM(AE4:AF4)"
    studying = convert(STUDY_STATUSES[0], script)
    for col, institution_type in zip(("AH", "AI", "AJ"), STUDY_INSTITUTION_TYPES):
        label = convert(institution_type, script)
        put_value(roster, 3, column_index_from_string(col), label)._style = copy(roster["V6"]._style)
        roster[f"{col}4"] = (f'=COUNTIFS({eligible},$AF$8:$AF${REGISTER_LAST_ROW},"{studying}",'
                             f'$AH$8:$AH${REGISTER_LAST_ROW},"{label}")')
    for col in ("AD", "AE", "AF", "AG", "AH", "AI", "AJ"):
        roster[f"{col}4"]._style = copy(roster["V6"]._style)
        roster[f"{col}4"].number_format = "0"
    last_column = get_column_letter(FIRST_CUSTOM_COLUMN + custom_count - 1)
    roster.auto_filter.ref = f"A7:{last_column}{max(roster.max_row, REGISTER_LAST_ROW)}"


def add_attestation_reminders(roster, lookup, script):
    """Show due attestations and guidance for the first six months."""
    def label(value):
        return '"' + convert(value, script).replace('"', '""') + '"'

    management = label("Бошқарув ходими")
    technical = label("Техник ходим")
    archivist = label("Архивариус")
    conditional = label("Шартли лойиқ")
    unfit = label("Нолойиқ")
    initial = label("АТТЕСТАЦИЯДАН ЎТИШ КЕРАК")
    repeat = label("ҚАЙТА АТТЕСТАЦИЯДАН ЎТИШ КЕРАК")
    due_today = label("Муддат бугун келди")
    overdue_label = label(" ўтди")
    early = label("6 ОЙ ҲАЛИ ТЎЛМАГАН")
    by_application = label("АРИЗА АСОСИДА ЎТИШИ МУМКИН")
    in_role = label("Ҳозирги лавозимда ")
    service_label = label("Аввалги суд стажи ")
    deadline_label = label("Муддат ")
    fills_label = label(" да тўлади")
    zero_days = label("0 кун")
    prepare_reminder_column(roster, 26, convert(ATTESTATION_REMINDER_TITLE, script))
    roster.column_dimensions["Z"].width = 78
    line = Side(style="thin", color="FFB5C1CF")
    outline = Border(left=line, right=line, top=line, bottom=line)
    roster["Z6"].border = outline
    roster["Z7"].border = outline
    alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    reminder_font = Font(name="Calibri", size=11)
    roster_ref = quote_sheetname(roster.title)
    lookup_ref = quote_sheetname(lookup.title)
    deadline_column, overdue_column, tenure_column = ATTESTATION_HELPER_COLUMNS
    for row in range(8, REGISTER_LAST_ROW + 1):
        eligible = (f'AND(ISNUMBER(J{row}),J{row}>0,'
                    f'OR(G{row}={management},AND(G{row}={technical},F{row}={archivist})))')
        no_attestation = f'U{row}=""'
        repeat_soon = f'OR(V{row}={conditional},V{row}={unfit})'
        source_date = f'IF({roster_ref}!U{row}="",{roster_ref}!I{row},{roster_ref}!U{row})'
        retry = f'OR({roster_ref}!V{row}={conditional},{roster_ref}!V{row}={unfit})'
        months = f'IF(OR({roster_ref}!U{row}="",{retry}),6,36)'
        date_cell = f"{deadline_column}{row}"
        lookup[date_cell] = (f'=IFERROR(IF(AND(ISNUMBER({source_date}),{source_date}>0,'
                             f'{source_date}<={roster_ref}!$C$5),EDATE({source_date},{months}),0),0)')
        due = f"{lookup_ref}!{date_cell}"
        status = f'IF({no_attestation},{initial},{repeat})'
        today = "INT($C$5)"
        helper_today = f"INT({roster_ref}!$C$5)"
        helper_due = date_cell
        helper_start = f"{roster_ref}!I{row}"
        overdue_months = f"{overdue_column}{row}"
        tenure_months = f"{tenure_column}{row}"
        lookup[overdue_months] = (
            f'=IF(AND({helper_due}>0,{helper_today}>={helper_due}),'
            f'{completed_months_formula(helper_due, helper_today)},0)'
        )
        lookup[tenure_months] = (
            f'=IF(AND({helper_due}>{helper_today},{roster_ref}!U{row}=""),'
            f'{completed_months_formula(helper_start, helper_today)},0)'
        )
        overdue = calendar_elapsed_formula(due, today, f"{lookup_ref}!{overdue_months}", label)
        elapsed = f'IF(INT($C$5)={due},{due_today},{overdue}&{overdue_label})'
        source = (f'IF({no_attestation},"I "&{label("санаси + 6 ой")},'
                  f'"U "&IF({repeat_soon},{label("санаси + 6 ой")},{label("санаси + 3 йил")}))')
        valid_service = [f'OR({col}{row}="",AND(ISNUMBER({col}{row}),{col}{row}>=0,{col}{row}=INT({col}{row})))'
                         for col in ("AA", "AB", "AC")]
        prior_service = f'IFERROR(AND(SUM(AA{row}:AC{row})>0,{",".join(valid_service)}),FALSE)'
        parts = [f'IF({col}{row}>0,{col}{row}&{label(unit)},"")'
                 for col, unit in (("AC", " йил "), ("AB", " ой "), ("AA", " кун"))]
        formatted_service = f'TRIM({"&".join(parts)})'
        time_in_role = calendar_elapsed_formula(f"I{row}", today, f"{lookup_ref}!{tenure_months}", label)
        worked = f'{in_role}&IF({today}=INT(I{row}),{zero_days},{time_in_role})'
        early_note = (f'IF({prior_service},{by_application},{early})&CHAR(10)&{worked}&" · "&'
                      f'IF({prior_service},{service_label}&{formatted_service},'
                      f'{deadline_label}&TEXT({due},"dd.mm.yyyy")&{fills_label})')
        reached = f'{status}&CHAR(10)&{elapsed}&" · "&{source}'
        reminder = roster[f"Z{row}"]
        reminder.value = (f'=IF(AND({eligible},{due}>0),'
                          f'IF({today}>={due},{reached},IF({no_attestation},{early_note},"")),"")')
        reminder.alignment = alignment
        reminder.border = outline
        reminder.font = reminder_font

    roster.conditional_formatting.add(f"Z8:Z{REGISTER_LAST_ROW}", FormulaRule(
        formula=[f"OR(LEFT(Z8,LEN({initial}))={initial},LEFT(Z8,LEN({repeat}))={repeat})"],
        font=Font(bold=False, color="9C1726"),
        fill=PatternFill(patternType="solid", fgColor="FFFCE5E8", bgColor="FFFCE5E8")))
    roster.conditional_formatting.add(f"Z8:Z{REGISTER_LAST_ROW}", FormulaRule(
        formula=[f"OR(LEFT(Z8,LEN({early}))={early},LEFT(Z8,LEN({by_application}))={by_application})"],
        font=Font(bold=False, color="795506"),
        fill=PatternFill(patternType="solid", fgColor="FFFFF2CF", bgColor="FFFFF2CF")))


def limit_report_calculation_ranges(book, roster, lookup):
    """Calculate the live register boundary once for every report formula."""
    source = quote_sheetname(roster.title)
    helper = f"{quote_sheetname(lookup.title)}!$W$1"
    ranges = [f"{source}!${col}$8:${col}${REGISTER_LAST_ROW}" for col in "BDJM"]
    populated = "+".join(f'({area}<>"")' for area in ranges)
    lookup["W1"] = f"=IFERROR(LOOKUP(2,1/(({populated})>0),ROW({ranges[0]})),8)"
    sheets = "|".join(re.escape(name) for name in (source, roster.title))
    references = re.compile(
        rf"(?:{sheets})!\$([A-Z]{{1,3}})\$8:\$\1\${REGISTER_LAST_ROW}(?!\d)"
    )

    def shorten(match):
        col = match[1]
        name = f"StaffReportRows{col}"
        if name not in book.defined_names:
            book.defined_names.add(DefinedName(
                name, attr_text=f"{source}!${col}$8:INDEX({source}!${col}$8:${col}${REGISTER_LAST_ROW},{helper}-7)"
            ))
        return name

    for sheet in book.worksheets[1:-1]:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.data_type == "f" and isinstance(cell.value, str):
                    cell.value = references.sub(shorten, cell.value)


class SharedFormula(ArrayFormula):
    """Write OOXML shared formulas through openpyxl's formula-object writer."""

    def __init__(self, index, ref=None, text=None):
        super().__init__(ref, text)
        self.index = index

    def __iter__(self):
        yield "t", "shared"
        yield "si", str(self.index)
        if self.ref:
            yield "ref", self.ref


def share_register_formulas(roster, lookup):
    """Store each repeated column formula once, with relative references per row."""
    for sheet, columns in ((roster, ("X", "Y", "Z")), (lookup, ATTESTATION_HELPER_COLUMNS)):
        for index, column in enumerate(columns):
            first = sheet[f"{column}8"]
            if first.data_type != "f" or not isinstance(first.value, str):
                continue
            cells = [sheet[f"{column}{row}"] for row in range(9, REGISTER_LAST_ROW + 1)]
            translator = Translator(first.value, origin=first.coordinate)
            if not all(isinstance(cell.value, str) and cell.value == translator.translate_formula(cell.coordinate)
                       for cell in cells):
                continue
            first.value = SharedFormula(index, f"{first.coordinate}:{cells[-1].coordinate}", first.value)
            follower = SharedFormula(index)
            for cell in cells:
                cell.value = follower


# The coordinates set the visible Excel note boxes above row 6.
COMPACT_NOTES = {
    "D6": ("Вилоят суди — фақат умумюрисдикция вилоят судидаги ходимларга танланади.",
           (4, 8, 2, 0, 7, 0, 5, 0)),
    "J6": ("Агарда вакант иш ўрни бўлса 1, 2, 3, 5, 9 устунлар тўлдирилиши шарт. "
           "Қайси лавозим қанча ставкада вакантлиги кўрсатилади.", (8, 5, 0, 2, 12, 0, 4, 0)),
    "N6": ("Агарда юридик бакалавр бўлиб, магистр бошқа йўналишни битирган бўлса, "
           "ОЛИЙ ЮРИДИК БАКАЛАВР танланади.", (12, 5, 0, 2, 15, 0, 5, 0)),
    "Q6": ("Агарда олдинги иш жойидаги даражаси Олий суд раиси томонидан суд ходимига "
           "бериладиган даражага тенглаштирилган бўлса, Олий суд танланади.",
           (16, 5, 0, 2, 19, 0, 5, 0)),
}


def show_compact_notes(stream):
    """Set note positions and visibility in the VML written by openpyxl."""
    excel = "{urn:schemas-microsoft-com:office:excel}"
    vml = "{urn:schemas-microsoft-com:vml}"
    anchors = {column_index_from_string(ref[:-1]) - 1: coordinates
               for ref, (_, coordinates) in COMPACT_NOTES.items()}
    output = BytesIO()
    with ZipFile(stream) as source, ZipFile(output, "w") as target:
        for entry in source.infolist():
            content = source.read(entry)
            if entry.filename == "xl/drawings/commentsDrawing1.vml":
                drawing = ET.fromstring(content)
                for shape in drawing.findall(f"{vml}shape"):
                    note = shape.find(f"{excel}ClientData")
                    column = int(note.findtext(f"{excel}Column"))
                    if note.findtext(f"{excel}Row") == "5" and column in anchors:
                        shape.set("style", shape.get("style").replace("visibility:hidden", "visibility:visible"))
                        ET.SubElement(note, f"{excel}Anchor").text = ", ".join(map(str, anchors[column]))
                        ET.SubElement(note, f"{excel}Visible")
                content = ET.tostring(drawing)
            target.writestr(entry, content)
    return output.getvalue()


def export_xlsx(records, custom, report=None, filters=None, custom_key=None, script=None, positions=(), layout=None, print_report=False, *, compact=False):
    if custom_key is None:
        book = template_book(records, () if compact else custom, report, filters, positions, compact=compact)
    else:
        book = Workbook()
        book.active.title = "Hisobot"
        add_report(book.active, records, report, filters, custom_key, custom)
        book.active.protection.sheet = True
    report_tab = book.active
    roster, lookup = (book.worksheets[0], book.worksheets[-1]) if custom_key is None else (None, None)
    if script or (layout and custom_key is None):
        localize_workbook(book, script or "cyrillic", layout if custom_key is None else None)
    if custom_key is None and not print_report and not compact:
        add_rank_reminders(book.worksheets[0], script or "cyrillic")
        add_prior_service_columns(roster, script or "cyrillic")
        add_study_columns(roster, script or "cyrillic", len(custom))
        lookup = book.worksheets[-1]
        add_attestation_reminders(book.worksheets[0], lookup, script or "cyrillic")
    if custom_key is None and not print_report:
        _, position_range = next(book.defined_names["лавозим"].destinations)
        position_cells = [row[0] for row in lookup[position_range.replace("$", "")] if row[0].value]
        script_name = script or "cyrillic"
        technical_titles = {norm(title) for title in (
            "Хўжалик мудири", "Архивариус", "Иш юритувчи", "Тизимни бошқариш мухандиси",
            "Курьер", "Хайдовчи", "Комендант", "Бино ишчиси", "Боғбон", "Фаррош",
            "Ховли супурувчи", "Иситиш тизими оператори",
        )}
        make_regional_report_live(
            book.worksheets[2], book.worksheets[0], lookup, position_cells,
            regional_position_rank, REGISTER_LAST_ROW,
            technical_kind=convert("Техник ходим", script_name),
            management_kind=convert("Бошқарув ходими", script_name),
            technical_label=convert("Техник", script_name),
            management_label=convert("ХОДИМЛАР лавозимлари", script_name),
            technical_rows={cell.row for cell in position_cells if norm(cell.value) in technical_titles},
        )
    if custom_key is None:
        limit_report_calculation_ranges(book, book.worksheets[0], book.worksheets[-1])
    if custom_key is None and layout:
        tabs = list(book.worksheets[:9])
        for index, tab in enumerate(tabs):
            config = layout.get(index, {})
            if index and config.get("hidden"):
                tab.sheet_state = "hidden"
            for row, value in config.get("qator", {}).items():
                dim = tab.row_dimensions[int(row)]
                if isinstance(value, str):
                    dim.hidden = value == "yashir"
                else:
                    dim.height = value
            widths = column_widths(tab)
            for col, value in config.get("ustun", {}).items():
                idx = column_index_from_string(col)
                hide_column(tab, idx, widths, value == "yashir" if isinstance(value, str)
                            else tab.column_dimensions[col].hidden)
                if not isinstance(value, str):
                    tab.column_dimensions[col].width = value
        active = book.active
        for index, tab in enumerate(tabs):
            position = layout.get(index, {}).get("order")
            if position is not None:
                book.move_sheet(tab, offset=position - 1 - book.index(tab))
        book.active = active if active.sheet_state == "visible" else tabs[0]
    if print_report:
        from staff_report import prepare_print
        prepare_print(book, report_tab, report if custom_key is None else None)
    password = token_urlsafe(12)
    for tab in book:
        tab.protection.sheet = True
        if not tab.protection.password:
            tab.protection.set_password(password)
        tab.sheet_view.tabSelected = tab is book.active
    book.security = WorkbookProtection(lockStructure=True)
    book.security.set_workbook_password(password)
    if roster is not None and not print_report:
        share_register_formulas(roster, lookup)
    if compact and roster is not None:
        for address, (text, _) in COMPACT_NOTES.items():
            roster[address].comment = Comment(convert(text, script or "cyrillic"), "Court HR",
                                              height=59, width=245)
    stream = BytesIO()
    book.save(stream)
    return show_compact_notes(stream) if compact and roster is not None else stream.getvalue()


def import_audit_xlsx(audit, script, summaries=()):
    book = Workbook()
    sheet = book.active
    sheet.title = convert("Import tekshiruvi", script)
    append_literal(sheet, [convert(label, script) for label in
                           ("Excel qatori", "Xodim F.I.O.", "Sud", "Lavozim", "Stavka", "Holat")])
    for number, name, *values in audit:
        append_literal(sheet, [number, convert_person_name(name, script),
                               *[convert(value, script) for value in values]])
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
