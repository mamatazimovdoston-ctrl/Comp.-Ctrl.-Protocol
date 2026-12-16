"""Desk intake with main-bot approval and export of disciplinary cases."""
import asyncio
import json
import re
from contextlib import closing
from copy import copy
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from aiogram.types import BufferedInputFile, FSInputFile
from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

from document_generator import parse_date
from staff_menu import keys
from study_requests import ENTRY as STUDY_ENTRY, STATUS as STUDY_STATUS
from transliteration import convert, convert_person_name

ENTRY = "Хизмат текширувлар ва интизомий жавобгарлик"
EXPORT = "Жамланмани Excel’га юклаш"
FORMER = "Ишдан бўшаганлар · Excel"
ORDER_TYPES = {
    "Хизмат текшируви буйруқлари": 8,
    "Интизомий жазо буйруқлари": 18,
    "Жазони олиб ташлаш буйруқлари": 22,
}
ZIP_PART_BYTES = 49_000_000
ALL_ORDERS = "Барча буйруқларни юклаш"
FIND_ORDERS = "Ф.И.О. бўйича юклаш"
STAFF_MENU = "Xodimlar menyusi"
QUEUE = "Тасдиқ кутаётган ёзувлар"
OPEN_CASE = "Ёзув №"
EDIT_CASE = "Таҳрирлаш · №"
EDIT_BACK = "Қайтиш"
SAVE = "Админга юбориш"
CANCEL = "Бекор қилиш"
YES, NO = "Ҳа", "Йўқ"
DISCIPLINED = 25
NO_PENALTY = "Жазо қўлланмаган"
HEADERS = (
    "Суд номи", "Лавозими", "Ф.И.О.", "Хизмат текшируви ўтказилганми?", "Текширув бошланган сана",
    "Текширув буйруғи рақами", "Текширув буйруғи санаси", "Хизмат текширувига асос",
    "Текширув буйруғи файли", "Хизмат текшируви натижаси", "Текширув натижаси · қисқача ҳолат",
    "Текширув тугаган сана", "Интизомий жавобгарликка асос",
    "Интизомий жавобгарлик натижаси · қисқача ҳолат", "Интизомий жазо тури", "Жарима фоизи",
    "Жазо буйруғи рақами", "Жазо буйруғи санаси", "Жазо буйруғи файли",
    "Жазо олиб ташланганми", "Олиб ташлаш буйруғи рақами", "Олиб ташлаш буйруғи санаси",
    "Олиб ташлаш буйруғи файли", "Ходим ҳолати", "Ишдан бўшаган сана",
    "Интизомий жавобгарликка тортилганми?",
)
DATES = {4, 6, 11, 17, 21, 24}
FILES = {8, 18, 22}
ORDER_NUMBERS = {5, 16, 20}
CHOICES = {
    3: (YES, NO), 9: ("Тасдиғини топди", "Тасдиғини топмади"),
    14: ("Ҳайфсан", "Жарима", "Ишдан бўшатиш"),
    19: (YES, NO), 23: ("Ишлаётган", "Ишдан бўшаган"), DISCIPLINED: (YES, NO),
}
TEMPLATE = Path(__file__).resolve().parent / "templates" / "discipline-register.xlsx"


def required_columns(values):
    columns = list(range(4))
    if values.get("3") == YES:
        columns.extend(range(4, 12))
    columns.append(DISCIPLINED)
    if values.get(str(DISCIPLINED)) != YES:
        columns.extend(i for i in (23, 24) if str(i) in values)
        return columns
    columns.extend((12, 13, 14))
    if "14" in values:
        if values["14"] == "Жарима":
            columns.append(15)
        columns.extend(range(16, 20))
        if values.get("19") == YES:
            columns.extend((20, 21, 22))
    columns.append(23)
    if values.get("23") == "Ишдан бўшаган":
        columns.append(24)
    return columns


def order_filename(values, column, file):
    employee = convert_person_name(values.get("2") or "Xodim", "latin")
    employee = " ".join(re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", employee).split()) or "Xodim"
    penalty = values.get("14")
    if column == 8:
        label = "Xizmat tekshiruvi"
    elif column == 18:
        label = {
            "Ҳайфсан": "Hayfsan berish",
            "Жарима": "Jarima qo‘llash",
            "Ишдан бўшатиш": "Ishdan bo‘shatish",
        }.get(penalty, "Intizomiy jazo berish")
    else:
        label = {
            "Ҳайфсан": "Hayfsan olish",
            "Жарима": "Jarimani olib tashlash",
        }.get(penalty, "Intizomiy jazoni olib tashlash")
    extension = Path(file["name"]).suffix.lower()
    if not re.fullmatch(r"\.[a-z0-9]{1,8}", extension):
        extension = ""
    return f"{employee} {label}{extension}"


def workbook(rows, script="cyrillic"):
    book = load_workbook(TEMPLATE)
    sheet = book.active
    sheet["A2"] = "Хизмат текширувлари ва интизомий жавобгарлик бўйича жамланма"
    merged_ranges = [copy(region) for region in sheet.merged_cells.ranges]
    for region in merged_ranges:
        sheet.unmerge_cells(str(region))
    sheet.move_range("A1:Y5", cols=1)
    for region in merged_ranges:
        region.shift(col_shift=1)
        sheet.merge_cells(str(region))
    for column in range(25, 0, -1):
        old = get_column_letter(column)
        new = get_column_letter(column + 1)
        sheet.column_dimensions[new].width = sheet.column_dimensions[old].width
    sheet.column_dimensions["A"].width = 7
    sheet["A4"]._style = copy(sheet["B4"]._style)
    sheet["A4"] = "№"
    sheet.freeze_panes = "E5"
    sheet.title = convert(sheet.title, script)
    for header_row in sheet.iter_rows(max_row=4):
        for cell in header_row:
            if isinstance(cell.value, str):
                cell.value = convert(cell.value, script)
    for validation in sheet.data_validations.dataValidation:
        ranges = list(validation.sqref.ranges)
        for region in ranges:
            region.shift(col_shift=1)
        validation.sqref = " ".join(map(str, ranges))
        validation.formula1 = convert(validation.formula1, script)
    styles = [(copy(cell.font), copy(cell.alignment), copy(cell.border)) for cell in sheet[5][1:26]]
    sheet.delete_rows(5)
    for ordinal, (case_id, values) in enumerate(rows, 1):
        row = sheet.max_row + 1
        number_cell = sheet.cell(row, 1, ordinal)
        number_cell.font, number_cell.alignment, number_cell.border = styles[0]
        for index in range(25):
            value = values.get(str(index))
            if index == 14 and values.get(str(DISCIPLINED)) == NO:
                value = NO_PENALTY
            if index in FILES and value:
                value = f"{order_filename(values, index, value)} · /intizom_fayl {case_id} {index + 1}"
            elif index in DATES and value:
                value = parse_date(value)
            elif isinstance(value, str) and index not in ORDER_NUMBERS:
                converter = convert_person_name if index == 2 else convert
                value = converter(value, script)
            cell = sheet.cell(row, index + 2, value)
            cell.font, cell.alignment, cell.border = styles[index]
            if isinstance(value, str):
                cell.data_type = "s"
            if index in DATES:
                cell.number_format = "dd.mm.yyyy"
            if index == 15:
                cell.number_format = "0.##%"
    sheet.auto_filter.ref = f"A4:Z{max(5, sheet.max_row)}"
    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


class Discipline:
    def __init__(self, study):
        self.study = study
        self.store = study.store
        self.drafts = {}
        self.admin_edit = None
        self.order_search = None
        self.order_column = None
        with closing(self.store.connect()) as db, db:
            db.execute("""CREATE TABLE IF NOT EXISTS discipline_cases (
                id INTEGER PRIMARY KEY, sender INTEGER NOT NULL, body TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'pending'
            )""")

    def field_display(self, index, value):
        if index in FILES:
            return value["name"]
        if index == 15:
            return f"{value:.2%}"
        return value

    def summary(self, values):
        return "\n".join(f"{HEADERS[int(key)]} — {self.field_display(int(key), value)}"
                         for key, value in values.items())

    async def desk(self, message, uid):
        text = (message.text or "").strip()
        menu = [STUDY_ENTRY, STUDY_STATUS, ENTRY]
        if text in {STUDY_ENTRY, STUDY_STATUS} or text.split(" ", 1)[0].split("@", 1)[0] in {"/start", "/oqish"}:
            self.drafts.pop(uid, None)
            return False
        if text != ENTRY and uid not in self.drafts:
            return False
        if text == CANCEL:
            self.drafts.pop(uid, None)
            await message.answer("Киритиш бекор қилинди.", reply_markup=keys(menu))
            return True
        if text == ENTRY:
            self.study.drafts.pop((uid, True), None)
            self.drafts[uid] = {}
        values = self.drafts.setdefault(uid, {})
        index = next((i for i in required_columns(values) if str(i) not in values), None)
        if index is None and text == SAVE:
            with closing(self.store.connect()) as db, db:
                case_id = db.execute("INSERT INTO discipline_cases(sender,body) VALUES (?,?)",
                                     (uid, json.dumps(values, ensure_ascii=False))).lastrowid
            self.drafts.pop(uid, None)
            await message.answer(f"Ҳолат №{case_id} тасдиқлаш учун юборилди.", reply_markup=keys(menu))
            await self.study.notify_admin(message, f"Янги ҳолат №{case_id}\n/intizom_kor {case_id}", ENTRY)
            return True
        if index is not None and text != ENTRY:
            try:
                values[str(index)] = self.read_field(index, text, message.document, values)
            except ValueError as exc:
                await message.answer(str(exc))
                return True
            index = next((i for i in required_columns(values) if str(i) not in values), None)
        if index is None:
            await self.send_summary(message, "", values, keys([SAVE, CANCEL]))
        else:
            hint = " (КК.ОО.ЙЙЙЙ)" if index in DATES else " (ҳужжат юборинг)" if index in FILES else ""
            await message.answer(HEADERS[index] + hint, reply_markup=keys([*CHOICES.get(index, ()), CANCEL]))
        return True

    async def send_summary(self, message, heading, values, markup=None):
        content = self.summary(values)
        while len(content) > 3500:
            split = content.rfind("\n", 0, 3500)
            await message.answer(heading + content[:split])
            heading = ""
            content = content[split + 1:]
        await message.answer(heading + content, reply_markup=markup)

    def read_field(self, index, text, document, values):
        if index in FILES:
            if not document or (document.file_size or 0) > 19 * 1024 * 1024:
                raise ValueError("Буйруқ файлини ҳужжат сифатида юборинг. Ҳажми 19 МБ гача.")
            return {"name": (document.file_name or "Буйруқ")[:180], "id": document.file_id}
        if index in CHOICES and text not in CHOICES[index]:
            raise ValueError("Тугмалардан бирини танланг.")
        if index in DATES:
            day = parse_date(text)
            if (index == 11 and day < parse_date(values["4"])) or (
                index == 4 and "11" in values and day > parse_date(values["11"])
            ):
                raise ValueError("Текширув тугаган сана бошланган санадан олдин бўлмаслиги керак.")
        if index == 15:
            try:
                value = float(text.removesuffix("%").replace(",", "."))
                if 0 < value <= 100:
                    return value / 100
            except ValueError:
                pass
            raise ValueError("Жарима фоизини рақамда киритинг, масалан 20.")
        if not text or len(text) > 250:
            raise ValueError("Маълумотни 1–250 белгидан иборат матнда киритинг.")
        return text

    async def show_case(self, message, case_id, values):
        display = {
            key: {**value, "name": f"{value['name']} · /intizom_fayl {case_id} {int(key) + 1}"}
            if int(key) in FILES else value
            for key, value in values.items()
        }
        await self.send_summary(
            message, f"Ҳолат №{case_id}\n", display,
            keys([f"/intizom_tasdiq {case_id}", f"{EDIT_CASE}{case_id}", f"/intizom_qaytar {case_id}", ENTRY]),
        )

    async def edit_case(self, message, text):
        case_id, values, index = self.admin_edit
        if index is None:
            fields = {HEADERS[i]: i for i in required_columns(values)}
            if text not in fields:
                await message.answer("Таҳрирланадиган майдонни тугмалардан танланг.")
                return
            index = fields[text]
        else:
            try:
                value = self.read_field(index, text, message.document, values)
            except ValueError as exc:
                await message.answer(str(exc))
                return
            if index in FILES:
                value["source"] = "main"
            values[str(index)] = value
            columns = required_columns(values)
            values = {str(i): values[str(i)] for i in columns if str(i) in values}
            index = next((i for i in columns if str(i) not in values), None)
            if index is None:
                with closing(self.store.connect()) as db, db:
                    changed = db.execute("UPDATE discipline_cases SET body=? WHERE id=? AND status='pending'",
                                         (json.dumps(values, ensure_ascii=False), case_id)).rowcount
                self.admin_edit = None
                if not changed:
                    raise ValueError("Тасдиқ кутаётган бундай ёзув топилмади.")
                await self.show_case(message, case_id, values)
                return
        self.admin_edit = case_id, values, index
        hint = " (КК.ОО.ЙЙЙЙ)" if index in DATES else " (ҳужжат юборинг)" if index in FILES else ""
        current = values.get(str(index))
        display = self.field_display(index, current) if current is not None else "Киритилмаган"
        await message.answer(f"{HEADERS[index]}\nҲозирги қиймат: {display}\n\nЯнги қийматни киритинг{hint}.",
                             reply_markup=keys([*CHOICES.get(index, ()), EDIT_BACK]))

    def approved_rows(self):
        with closing(self.store.connect()) as db:
            return [(key, json.loads(body)) for key, body in
                    db.execute("SELECT id,body FROM discipline_cases WHERE status='approved' ORDER BY id")]

    async def download_order(self, message, file):
        file_bot = message.bot if file.get("source") == "main" else self.study.desk_bot
        if not file_bot:
            raise ValueError("Файл топилмади.")
        return await file_bot.download(file["id"])

    async def send_order(self, message, file):
        content = await self.download_order(message, file)
        await message.answer_document(BufferedInputFile(content.getvalue(), filename=file["name"]))

    async def send_orders(self, message, column, query=""):
        def name_key(name):
            return " ".join(convert_person_name(name, "latin").casefold().split())

        needle = name_key(query)
        files = [dict(values[str(column)], name=order_filename(values, column, values[str(column)]))
                 for _, values in self.approved_rows()
                 if values.get(str(column)) and needle in name_key(values.get("2", ""))]
        if not files:
            await message.answer("Мос буйруқ файллари топилмади.")
            return
        if query:
            for file in files:
                await self.send_order(message, file)
            return
        await self.send_orders_zip(message, files)

    async def send_orders_zip(self, message, files):
        with TemporaryDirectory(prefix="discipline-orders-") as directory:
            part = 1
            path = Path(directory) / "Buyruqlar.zip"
            size = 0
            used_names = set()
            for number, file in enumerate(files, start=1):
                content = await self.download_order(message, file)
                data = content.getbuffer()
                # Keep room for ZIP headers and stay below Telegram's 50 MB limit.
                entry_size = len(data) + 1024
                if size and size + entry_size > ZIP_PART_BYTES:
                    await message.answer_document(FSInputFile(path, filename=f"Buyruqlar-{part}.zip"))
                    path.unlink()
                    part += 1
                    size = 0
                name = file["name"].replace("\\", "/").rsplit("/", 1)[-1] or "Buyruq"
                while name.casefold() in used_names:
                    name = f"{number:04d}-{name}"
                used_names.add(name.casefold())
                with ZipFile(path, "a") as archive:
                    archive.writestr(name, data)
                size += entry_size
            filename = path.name if part == 1 else f"Buyruqlar-{part}.zip"
            await message.answer_document(FSInputFile(path, filename=filename))

    async def admin(self, message, uid, text, *, script="cyrillic"):
        if uid != self.study.admin:
            return False
        menu = [QUEUE, EXPORT, FORMER, *ORDER_TYPES, STAFF_MENU]
        menu_actions = {ENTRY, *menu}
        if text in menu_actions or text.startswith("/"):
            self.order_search = None
        elif self.order_search is not None:
            column = self.order_search
            self.order_search = None
            if text:
                await self.send_orders(message, column, text)
                await message.answer("Юклаш усулини танланг.", reply_markup=keys([ALL_ORDERS, FIND_ORDERS, ENTRY]))
            else:
                self.order_search = column
                await message.answer("Ходимнинг Ф.И.О.сини матн шаклида киритинг.")
            return True
        if text.startswith(EDIT_CASE):
            text = "/intizom_tahrir " + text.removeprefix(EDIT_CASE)
        if text.startswith(OPEN_CASE):
            case_number = text.removeprefix(OPEN_CASE).partition(" · ")[0]
            text = f"/intizom_kor {case_number}"
        if text == "/intizom_kor":
            text = QUEUE
        if self.admin_edit:
            if text == EDIT_BACK:
                text = f"/intizom_kor {self.admin_edit[0]}"
            if text.startswith("/") or text in menu_actions:
                self.admin_edit = None
            else:
                await self.edit_case(message, text)
                return True
        if text == ENTRY:
            self.order_column = None
            await message.answer("Жамланма ёки буйруқ турини танланг.", reply_markup=keys(menu))
        elif text in ORDER_TYPES:
            self.order_column = ORDER_TYPES[text]
            await message.answer(text, reply_markup=keys([ALL_ORDERS, FIND_ORDERS, ENTRY]))
        elif text in {ALL_ORDERS, FIND_ORDERS}:
            if self.order_column is None:
                await message.answer("Аввал буйруқ турини танланг.", reply_markup=keys(menu))
            elif text == FIND_ORDERS:
                self.order_search = self.order_column
                await message.answer("Ходимнинг Ф.И.О.сини киритинг.", reply_markup=keys([ENTRY]))
            else:
                await self.send_orders(message, self.order_column)
        elif text in {EXPORT, FORMER}:
            rows = self.approved_rows()
            if text == FORMER:
                rows = [(key, row) for key, row in rows if row.get("23") == "Ишдан бўшаган"]
            data = await asyncio.to_thread(workbook, rows, script)
            await message.answer_document(BufferedInputFile(data, filename=convert("Xizmat-va-intizom", script) + ".xlsx"))
        elif text == QUEUE:
            with closing(self.store.connect()) as db:
                rows = db.execute("SELECT id, body FROM discipline_cases WHERE status='pending' ORDER BY id LIMIT 30").fetchall()
            buttons = []
            for case_id, body in rows:
                name = " ".join(json.loads(body).get("2", "").split())
                buttons.append(f"{OPEN_CASE}{case_id}" + (f" · {name[:60]}" if name else ""))
            prompt = "Кўриб чиқиладиган ёзувни танланг." if buttons else "Тасдиқ кутаётган ёзув йўқ."
            await message.answer(prompt, reply_markup=keys([*buttons, ENTRY]))
        elif text.startswith(("/intizom_kor ", "/intizom_tasdiq ", "/intizom_qaytar ", "/intizom_tahrir ")):
            command, _, raw = text.partition(" ")
            if not raw.isascii() or not raw.isdecimal() or len(raw) > 18:
                raise ValueError("Ҳолат рақамини текширинг.")
            case_id = int(raw)
            with closing(self.store.connect()) as db, db:
                row = db.execute("SELECT sender, body FROM discipline_cases WHERE id=? AND status='pending'",
                                 (case_id,)).fetchone()
                if row and command in {"/intizom_tasdiq", "/intizom_qaytar"}:
                    status = "approved" if command == "/intizom_tasdiq" else "returned"
                    changed = db.execute("UPDATE discipline_cases SET status=? WHERE id=? AND status='pending'",
                                         (status, case_id)).rowcount
                    if not changed:
                        row = None
            if not row:
                raise ValueError("Тасдиқ кутаётган бундай ёзув топилмади.")
            if command == "/intizom_kor":
                await self.show_case(message, case_id, json.loads(row[1]))
            elif command == "/intizom_tahrir":
                values = json.loads(row[1])
                penalty = values.get("14")
                values.setdefault(str(DISCIPLINED), YES if penalty and penalty != NO_PENALTY else NO)
                self.admin_edit = case_id, values, None
                fields = [HEADERS[i] for i in required_columns(values)]
                await message.answer("Таҳрирланадиган майдонни танланг.",
                                     reply_markup=keys([*fields, EDIT_BACK]))
            else:
                notice = "тасдиқланди ва жадвалга қўшилди" if status == "approved" else "қайтарилди"
                await message.answer(f"Ҳолат №{case_id} {notice}.", reply_markup=keys(menu))
                await self.study.notify(message, row[0], f"Ҳолат №{case_id} {notice}.", desk=True)
        elif text.startswith("/intizom_fayl "):
            parts = text.split()
            if len(parts) != 3 or any(not part.isdecimal() or len(part) > 18 for part in parts[1:]):
                raise ValueError("Файл учун Excel’да кўрсатилган буйруқни тўлиқ киритинг.")
            case, column = map(int, parts[1:])
            with closing(self.store.connect()) as db:
                row = db.execute("SELECT body FROM discipline_cases WHERE id=?", (case,)).fetchone()
            values = json.loads(row[0]) if row else {}
            file = values.get(str(column - 1)) if column - 1 in FILES else None
            if not file:
                raise ValueError("Файл топилмади.")
            await self.send_order(message, dict(file, name=order_filename(values, column - 1, file)))
        else:
            return False
        return True
