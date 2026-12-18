"""Private Telegram menu for the staff register."""
import asyncio
import logging
import re
import subprocess
from dataclasses import dataclass, field
from io import BytesIO
from uuid import uuid4
import unicodedata

from aiogram.types import BufferedInputFile, KeyboardButton, ReplyKeyboardMarkup

import staff_data as data
from staff_report import render_report
from transliteration import convert, SCRIPTS

ENTRY = "👥 Xodimlar boshqaruvi"
BACK = "Botning asosiy menyusi"
MENU = "Xodimlar menyusi"
LIST = "Xodimlar ro‘yxati"
NEW = "Xodim qo‘shish"
VACANT = "Vakant joy qo‘shish"
FILL_VACANCY = "Vakant joyga xodim kiritish"
REPORTS = "Hisobotlar"
IMPORT = "Excel import"
EXPORT = "Excel eksport"
EXPORT_NEW = "Excel eksport yangi"
IMPORT_NEW = "Excel import yangi"
SETTINGS = "Menyu sozlamalari"
NEW_FIELD = "Yangi menyu qo‘shish"
NEW_POSITION = "Lavozim qo‘shish"
EXCEL_LAYOUT = "Excel ko‘rinishi"
SAVE = "Saqlash"
DELETE_RECORD = "Xodim yozuvini o‘chirish"
CONFIRM_DELETE = "Ha, yozuvni o‘chirish"
KEEP_RECORD = "O‘chirishni bekor qilish"
IMPORT_SAVE = "Tasdiqlash va import qilish"
SKIP = "O‘tkazib yuborish"
SEARCH_STAFF = "🔎 Xodimni qidirish"
SEARCH_COURT = "🔎 Sud bo‘yicha qidirish"
ROSTER_SEARCH = (SEARCH_STAFF, SEARCH_COURT)
NEXT = "Keyingi ›"
PREVIOUS = "‹ Oldingi"
REPORT_EXPORT = "Hisobotni Excelga chiqarish"
REPORT_PNG = "PNG yuklash"
REPORT_PDF = "PDF yuklash"
LOG = logging.getLogger(__name__)
ALL = "Barchasi"
FIELD_TYPES = {"Tanlash": "choice", "Matn": "text", "Sana": "date", "Son": "number"}
PAGE_SIZE = 10
SCRIPT_CHOICES = {"Кирилл ёзуви": "cyrillic", SCRIPTS["latin"]: "latin", SCRIPTS["new_latin"]: "new_latin"}
CHANGE_SCRIPT = "Yozuvni o‘zgartirish"
NEEDS_REVIEW = "Tekshirish kerak"
REVIEW_ACCEPT = "✅ To‘g‘ri, tasdiqlash"
REVIEW_EDIT = "Qiymatni tuzatish"
AUDIT_EXPORT = "Import tekshiruvini Excelga yuklash"


def button_key(text):
    normalized = unicodedata.normalize("NFC", text or "")
    visible = "".join(char for char in normalized if unicodedata.category(char) != "Cf")
    return " ".join(visible.split())


class LocalizedMessage:
    def __init__(self, original, session, preserve_commands=False):
        self.preserve_commands = preserve_commands
        self.original = original
        self.session = session
        self.text = session.button_labels.get(button_key(original.text), original.text)

    def __getattr__(self, name):
        return getattr(self.original, name)

    async def answer(self, text, **kwargs):
        script = self.session.script
        keyboard = kwargs.get("reply_markup")
        if isinstance(keyboard, ReplyKeyboardMarkup):
            mapping = {}
            for row in keyboard.keyboard:
                for button in row:
                    label = convert(button.text, script)
                    mapping[button_key(label)] = button.text
                    button.text = label
            self.session.button_labels = mapping
        if self.preserve_commands:
            pieces = re.split(r"(https?://[^\s]+|(?<!\w)/[a-z_]+)", text)
            text = "".join(part if index % 2 else convert(part, script) for index, part in enumerate(pieces))
        else:
            text = convert(text, script)
        return await self.original.answer(text, **kwargs)



def keys(labels):
    return ReplyKeyboardMarkup(keyboard=[[KeyboardButton(text=label)] for label in labels],
                               resize_keyboard=True)


def display(value):
    return data.convert(str(value), "latin").strip()


@dataclass
class StaffSession:
    mode: str = "script"
    script: str = "latin"
    button_labels: dict = field(default_factory=dict)
    audit: list = field(default_factory=list)
    audit_summaries: list = field(default_factory=list)
    review_key: str | None = None
    review_row: int = 0
    review_field: str = ""
    layout_sheet: int = 0
    review_raw: dict = field(default_factory=dict)
    record: dict = field(default_factory=dict)
    key: int | None = None
    pending: list | None = None
    choices: dict = field(default_factory=dict)
    items: list = field(default_factory=list)
    index: int = 0
    page: int = 0
    is_vacant: bool = False
    editing: bool = False
    report: int | str = 0
    filters: dict = field(default_factory=dict)
    report_image: tuple[bytes, bytes, bytes] | None = None
    custom_field: dict = field(default_factory=dict)


class StaffMenu:
    def __init__(self, store):
        self.store = store
        self.sessions = {}
        self.study_admin = None
        self.report_render_lock = asyncio.Lock()
        self.discipline_entry = None

    async def open(self, message, uid):
        self.sessions[uid] = StaffSession()
        await message.answer("Yozuv turini tanlang.", reply_markup=keys([*SCRIPT_CHOICES, BACK]))

    def canonical_text(self, uid, text):
        session = self.sessions.get(uid)
        return session.button_labels.get(button_key(text), text) if session else text

    async def main(self, message, uid, script):
        session = StaffSession(mode="menu", script=script)
        self.sessions[uid] = session
        if isinstance(message, LocalizedMessage):
            message = message.original
        await LocalizedMessage(message, session).answer("Xodimlar boshqaruvi", reply_markup=keys(
            [LIST, NEW, VACANT, NEEDS_REVIEW, *(["O‘qish arizalari"] if uid == self.study_admin else []),
             *([self.discipline_entry] if uid == self.study_admin and self.discipline_entry else []),
             REPORTS, IMPORT, IMPORT_NEW, EXPORT, EXPORT_NEW, SETTINGS, CHANGE_SCRIPT, BACK]))

    async def paged(self, message, session, heading, rows, extras=(), *, leading=()):
        session.items = rows
        last = max(0, (len(rows) - 1) // PAGE_SIZE)
        session.page = max(0, min(session.page, last))
        start = session.page * PAGE_SIZE
        visible = rows[start:start + PAGE_SIZE]
        session.choices = {f"{index}. {name[:74]}": value
                           for index, (name, value) in enumerate(visible, start + 1)}
        buttons = list(session.choices)
        if session.page > 0:
            buttons.append(PREVIOUS)
        if session.page < last:
            buttons.append(NEXT)
        await message.answer(heading, reply_markup=keys([*leading, *buttons, *extras, MENU, BACK]))

    async def prompt(self, message, session):
        custom = self.store.custom()
        fields = data.fields(custom)
        while session.index < len(fields):
            key, label, _, kind = fields[session.index]
            if session.is_vacant and key not in data.CORE:
                session.index += 1
                continue
            if key == "card_end" and data.norm(session.record.get("card")) == data.norm("ЙЎҚ"):
                session.record.pop(key, None)
                session.index += 1
                continue
            break
        if session.index >= len(fields):
            await self.review(message, session)
            return
        key, label, _, kind = fields[session.index]
        required = key in data.CORE or (not session.is_vacant and (key in {"name", "birth", "kind"}
                   or any(item["key"] == key and item["required"] for item in custom)))
        extras = () if required else (SKIP,)
        current = session.record.get(key)
        note = f"\nHozirgi qiymat: {display(current)}" if current else ""
        session.mode = "field"
        if kind == "choice":
            options = data.options(key, session.record, custom, self.store.positions())
            if key == "rate":
                options = [v for v in options if v.startswith("Вакант") == session.is_vacant]
            await self.paged(message, session, f"{label}ni tanlang.{note}",
                             [(display(option), option) for option in options], extras)
        else:
            session.choices.clear()
            hint = " · KK.OO.YYYY" if kind == "date" else ""
            await message.answer(f"{label}{hint}{note}",
                                 reply_markup=keys([*extras, MENU, BACK]))

    async def review(self, message, session):
        session.mode = "review"
        rows = []
        for key, label, _, _ in data.fields(self.store.custom()):
            if not session.is_vacant or key in data.CORE:
                value = display(session.record.get(key, "—"))
                rows.append((f"{label} · {value}", key))
        name = session.record.get("name", "Vakant joy")
        heading = f"{name}\nTahrirlash uchun maydonni tanlang."
        if session.record.get("birth"):
            heading += f"\nYoshi: {data.age(session.record, data.today())}"
        actions = (SAVE, DELETE_RECORD) if session.key is not None else (SAVE,)
        leading = (FILL_VACANCY,) if session.key is not None and session.is_vacant else ()
        await self.paged(message, session, heading, rows, actions, leading=leading)

    async def list_records(self, message, session, query="", *, by_court=False):
        entries = sorted(self.store.records(), key=lambda entry: data.roster_order(entry[1]))
        needle = data.norm(query)
        rows = []
        for key, record in entries:
            name = record.get("name")
            court = record.get("court") or ""
            position = record["position"]
            if needle and needle not in data.norm(court if by_court else name or position):
                continue
            label = f"Vakant · {display(position)}" if data.vacant(record) or not name else name
            if by_court and court:
                label = f"{label} · {display(court)}"
            rows.append((label, key))
        session.mode = "list"
        heading = f"Sud bo‘yicha natija · {len(rows)} yozuv" if by_court else (
            f"Ro‘yxat · {len(rows)} yozuv\nQidirish uchun F.I.O. yozing.")
        await self.paged(message, session, heading, rows, leading=ROSTER_SEARCH)

    async def reports(self, message, session):
        session.mode = "reports"
        rows = [(title, index) for index, (_, title, _) in enumerate(data.REPORTS)]
        rows.extend((item["label"], item["key"]) for item in self.store.custom() if item["report"])
        await self.paged(message, session, "Hisobotni tanlang.", rows)

    def report_title(self, session):
        if isinstance(session.report, int):
            return data.REPORTS[session.report][1]
        return next(item["label"] for item in self.store.custom() if item["key"] == session.report)

    async def report_view(self, message, session):
        session.mode = "report"
        session.report_image = None
        session.choices.clear()
        buttons = ["Hudud filtri", "Sud filtri", "Ixtisoslik filtri",
                   REPORT_PNG, REPORT_PDF, REPORT_EXPORT, REPORTS, MENU, BACK]
        criteria = ", ".join(display(value) for value in session.filters.values())
        await message.answer(f"{self.report_title(session)} · {criteria or ALL}",
                             reply_markup=keys(buttons))
        await self.send_report_image(message, session)

    async def send_report_image(self, message, session, format=None):
        title = convert(self.report_title(session), session.script)
        selection = session.report, session.filters.copy()
        index, filters = selection
        custom_key = index if isinstance(index, str) else None
        try:
            async with self.report_render_lock:
                if session.mode != "report" or selection != (session.report, session.filters):
                    return
                if session.report_image is None:
                    records = [record for _, record in self.store.records()]
                    args = (records, self.store.custom(), 0 if custom_key else index, filters,
                            custom_key, session.script, self.store.positions(), self.store.layout())
                    def render():
                        return render_report(data.export_xlsx(*args, print_report=True),
                                             single_page=custom_key is None)
                    images = await asyncio.to_thread(render)
                    if session.mode != "report" or selection != (session.report, session.filters):
                        return
                    session.report_image = images
                png, pdf, photo = session.report_image
        except (OSError, RuntimeError, subprocess.TimeoutExpired):
            LOG.exception("Unable to render staff report")
            await message.answer("Hisobot rasmi tayyorlanmadi. Excel faylini yuklashingiz mumkin.")
            return
        if format == "PNG":
            await message.answer_document(BufferedInputFile(png, filename=title + ".png"))
        elif format == "PDF":
            await message.answer_document(BufferedInputFile(pdf, filename=title + ".pdf"))
        else:
            await message.answer_photo(BufferedInputFile(photo, filename=title + ".jpg"))

    async def filter_options(self, message, session, key):
        records = [record for _, record in self.store.records()]
        value_set = {record[key] for record in records if record.get(key)
                     and (key != "court" or not session.filters.get("region")
                          or record.get("region") == session.filters["region"])}
        if session.report == 7 and key == "court":
            region = session.filters.get("region")
            specialty = session.filters.get("specialty")
            if region in (None, data.SAMARKAND_REGION) and specialty in (None, data.SAMARKAND_ECONOMIC_SPECIALTY):
                value_set.add(data.SAMARKAND_ECONOMIC_COURT)
        rows = [(display(value), value) for value in sorted(value_set)]
        await self.paged(message, session, f"{data.LABELS[key]} filtrini tanlang.", rows, (ALL,))

    async def export(self, message, session=None, *, compact=False):
        records = [record for _, record in self.store.records()]
        index = session.report if session else None
        custom_key = index if isinstance(index, str) else None
        if custom_key:
            index = 0
        file = await asyncio.to_thread(data.export_xlsx, records, self.store.custom(),
                                       index, session.filters if session else None, custom_key,
                                       message.session.script, self.store.positions(),
                                       None if compact else self.store.layout(), compact=compact)
        name = convert("Hisobot" if session else "Xodimlar-yangi" if compact else "Xodimlar", message.session.script)
        await message.answer_document(BufferedInputFile(file, filename=name + ".xlsx"))

    async def review_queue(self, message, session):
        session.mode = "import_review_list"
        rows = [(f"{body['row']}-qator", key)
                for key, body, _ in self.store.review_items(pending_only=True)]
        await self.paged(message, session, f"Tekshirish kerak · {len(rows)} ta yozuv", rows)

    async def review_detail(self, message, session):
        session.mode = "import_review_detail"
        _, errors = data.parse_record(session.review_raw, self.store.custom(), positions=self.store.positions())
        raw = session.review_raw
        lines = [f"{session.review_row}-qator · {raw.get('name') or 'Vakant yozuv'}",
                 f"Sud: {raw.get('court', '—')} · Stavka: {raw.get('rate', '—')}"]
        for key, error in errors.items():
            lines.append(f"{error} · Excel qiymati: {str(raw.get(key, '—'))[:100]}")
        if not errors:
            lines.append("Qiymatlar tekshirildi. Saqlash uchun tasdiqlang.")
        await message.answer("\n".join(lines)[:3900],
                             reply_markup=keys([REVIEW_ACCEPT, REVIEW_EDIT, NEEDS_REVIEW, MENU, BACK]))

    async def review_fields(self, message, session):
        session.mode = "import_review_fields"
        _, errors = data.parse_record(session.review_raw, self.store.custom(), positions=self.store.positions())
        fields = data.fields(self.store.custom())
        rows = [(f"{label} · {str(session.review_raw.get(key, '—'))[:40]}", key)
                for key, label, _, _ in fields if key in errors]
        if not rows:
            rows = [(label, key) for key, label, _, _ in fields]
        await self.paged(message, session, "Tuzatiladigan maydonni tanlang.", rows, (NEEDS_REVIEW,))

    async def review_value(self, message, session):
        session.mode = "import_review_value"
        key = session.review_field
        _, label, _, kind = next(entry for entry in data.fields(self.store.custom()) if entry[0] == key)
        record, _ = data.parse_record(session.review_raw, self.store.custom(), allow_original=True,
                                      positions=self.store.positions())
        heading = f"{label} · yangi qiymatni yuboring."
        if kind == "choice":
            choices = data.options(key, record, self.store.custom(), self.store.positions())
            await self.paged(message, session, heading,
                             [(display(value), value) for value in choices], (NEEDS_REVIEW,))
        else:
            session.choices = {}
            await message.answer(heading, reply_markup=keys([NEEDS_REVIEW, MENU, BACK]))

    async def upload(self, message, session):
        doc = message.document
        if not doc or not (doc.file_name or "").lower().endswith(".xlsx"):
            await message.answer("To‘ldirilgan .xlsx faylni yuboring.")
            return
        if doc.file_size is None or doc.file_size > 8 * 1024 * 1024:
            await message.answer("Excel hajmi 8 MB gacha bo‘lishi kerak.")
            return
        buffer = BytesIO()
        await message.bot.download(doc, destination=buffer)
        try:
            audit, valid, excel, reviews = [], [], {}, []
            resolved = {key: record for key, _, record in self.store.review_items() if record is not None}
            existing = [record for _, record in self.store.records()]
            positions = self.store.positions()
            _, issues, invalid, unknown = await asyncio.to_thread(
                data.read_import, buffer.getvalue(), self.store.custom(), existing, audit, valid, excel, reviews,
                resolved, positions, accept_new_positions=True)
            self.store.queue_reviews(reviews)
        except ValueError as exc:
            await message.answer(str(exc))
            return
        except Exception:
            await message.answer("Excel faylini o‘qib bo‘lmadi.")
            return
        replacements, rows = data.import_changes(valid, existing)
        has_changes = bool(rows or replacements)
        session.pending = valid if has_changes else None
        session.audit = audit
        projected = [replacements.get(index, record) for index, record in enumerate(existing)]
        projected = [record for record in projected if record is not None] + rows
        session.audit_summaries = [
            (index, excel.get(index), sum(count for _, count in data.calculate(existing, index)),
             sum(count for _, count in data.calculate(projected, index)))
            for index in range(len(data.REPORTS))
        ]
        updates = sum(record is not None for record in replacements.values())
        duplicates = len(replacements) - updates
        unchanged = len(valid) - len(rows) - updates
        information = f"Yangi yozuv: {len(rows)}\nMavjud yozuv yangilanadi: {updates}\nBotda mavjud: {unchanged}\nTekshirish kerak: {invalid}"
        known_positions = {data.norm(title) for title in (*data.CATALOG["position"], *positions)}
        new_titles = list(dict.fromkeys(display(record["position"]) for record in rows
                                        if data.norm(record["position"]) not in known_positions))
        if new_titles:
            information += "\nRo‘yxatga qo‘shiladigan lavozimlar: " + ", ".join(new_titles)
        if duplicates:
            information += f"\nEski lavozimdagi takroriy yozuv birlashtiriladi: {duplicates}"
        for index in (0, 6):
            _, cached, current, after = session.audit_summaries[index]
            label = data.REPORTS[index][1]
            source = f"Excel {cached} · " if cached is not None else ""
            information += f"\n{label}: {source}bot {current} → importdan keyin {after}"
        if unknown:
            information += "\nMoslanmagan ustunlar: " + ", ".join(unknown)
        if issues:
            information += "\n\n" + "\n".join(issues)
        await message.answer(information[:3500], reply_markup=keys(
            [*([IMPORT_SAVE] if has_changes else []), AUDIT_EXPORT, *([NEEDS_REVIEW] if invalid else []), IMPORT, MENU, BACK]))

    async def settings(self, message, session):
        session.mode = "settings"
        await message.answer("Mavjud qo‘shimcha maydonlar\n" +
                             ("\n".join(item["label"] for item in self.store.custom())[:3000] or "Hozircha yo‘q."),
                             reply_markup=keys([NEW_FIELD, NEW_POSITION, EXCEL_LAYOUT, MENU, BACK]))

    async def excel_layout(self, message, session):
        session.mode = "layout_select"
        names = ["Ro‘yxat", *[title for _, title, _ in data.REPORTS]]
        layout = self.store.layout()
        rows = [(layout.get(index, {}).get("name", title), index) for index, title in enumerate(names)]
        await self.paged(message, session, "Excel varag‘ini tanlang.", rows, (SETTINGS,))

    async def excel_layout_detail(self, message, session, prefix=""):
        session.mode = "layout_edit"
        index = session.layout_sheet
        title = "Ro‘yxat" if index == 0 else data.REPORTS[index - 1][1]
        settings = self.store.layout().get(index, {})
        name = settings.get("name", title)
        await message.answer(
            f"{prefix}{name} · Excel ko‘rinishi\n\n"
            "Buyruq va qiymatni yozing. Misollar\n"
            "nom Yangi sarlavha\njoy 2\n"
            "qator 7 yashir · qator 7 och · qator 7 24\n"
            "ustun G yashir · ustun G och · ustun G 18\n"
            "Varaqni yashirish yoki ochish: yashir / och\n"
            "Standart sozlamalarga qaytish: tikla",
            reply_markup=keys([EXCEL_LAYOUT, SETTINGS, MENU, BACK]),
        )

    async def custom_input(self, message, session, text):
        key = session.mode
        definition = session.custom_field
        if key == "custom_name":
            if not data.norm(text) or len(text.strip()) > 45:
                raise ValueError("Maydon nomi 1–45 belgidan iborat bo‘lsin")
            definition["label"] = text.strip()
            session.mode = "custom_type"
            await message.answer("Maydon turini tanlang.", reply_markup=keys([*FIELD_TYPES, MENU, BACK]))
        elif key == "custom_type":
            if text not in FIELD_TYPES:
                raise ValueError("Maydon turini tugmadan tanlang")
            definition["type"] = FIELD_TYPES[text]
            if definition["type"] == "choice":
                session.mode = "custom_choices"
                await message.answer("Variantlarni alohida qatorlarda yozing.")
            else:
                await self.custom_required(message, session)
        elif key == "custom_choices":
            choices = list(dict.fromkeys(line.strip() for line in text.splitlines() if line.strip()))
            if not 2 <= len(choices) <= 50 or any(len(label) > 60 for label in choices):
                raise ValueError("2–50 ta variant kiriting, har biri 60 belgigacha")
            definition["choices"] = choices
            await self.custom_required(message, session)
        elif key == "custom_required":
            if text not in ("Ha", "Yo‘q"):
                raise ValueError("Ha yoki Yo‘qni tanlang")
            definition["required"] = text == "Ha"
            if definition["type"] == "choice":
                session.mode = "custom_report"
                await message.answer("Bu maydon bo‘yicha hisobot ham kerakmi?", reply_markup=keys(["Ha", "Yo‘q", MENU, BACK]))
            else:
                await self.custom_review(message, session)
        elif key == "custom_report":
            if text not in ("Ha", "Yo‘q"):
                raise ValueError("Ha yoki Yo‘qni tanlang")
            definition["report"] = text == "Ha"
            await self.custom_review(message, session)
        elif key == "custom_confirm" and text == SAVE:
            self.store.add_field(definition)
            await message.answer("Yangi maydon qo‘shildi.")
            await self.settings(message, session)

    async def custom_required(self, message, session):
        session.mode = "custom_required"
        await message.answer("Maydon majburiy bo‘lsinmi?", reply_markup=keys(["Ha", "Yo‘q", MENU, BACK]))

    async def custom_review(self, message, session):
        session.mode = "custom_confirm"
        definition = session.custom_field
        kind = next(label for label, value in FIELD_TYPES.items() if value == definition["type"])
        await message.answer(f"{definition['label']} · {kind}\nMajburiy: {'Ha' if definition['required'] else 'Yo‘q'}"
                             f"\nHisobot: {'Ha' if definition['report'] else 'Yo‘q'}",
                             reply_markup=keys([SAVE, MENU, BACK]))

    async def handle(self, message, uid):
        session = self.sessions[uid]
        if session.mode == "script":
            script = SCRIPT_CHOICES.get(message.text)
            if script:
                await self.main(message, uid, script)
            return
        message = LocalizedMessage(message, session)
        text = message.text or ""
        if text == MENU:
            await self.main(message, uid, session.script)
            return
        if text == NEEDS_REVIEW:
            session.page = 0
            await self.review_queue(message, session)
            return
        if text == CHANGE_SCRIPT:
            await self.open(message.original, uid)
            return
        try:
            await self.action(message, session, text)
        except ValueError as exc:
            await message.answer(str(exc))

    async def action(self, message, session, text):
        mode = session.mode
        choice = session.choices.get(text)
        if mode == "menu":
            if text in (NEW, VACANT):
                session.is_vacant = text == VACANT
                await self.prompt(message, session)
            elif text == LIST:
                await self.list_records(message, session)
            elif text == REPORTS:
                await self.reports(message, session)
            elif text in {EXPORT, EXPORT_NEW}:
                await self.export(message, compact=text == EXPORT_NEW)
            elif text == SETTINGS:
                await self.settings(message, session)
            elif text in {IMPORT, IMPORT_NEW}:
                session.mode = "import"
                prompt = "Yangi shakldagi .xlsx faylni yuboring." if text == IMPORT_NEW else "To‘ldirilgan .xlsx faylni yuboring."
                await message.answer(prompt, reply_markup=keys([MENU, BACK]))
            return
        if mode in {"list", "list_search", "court_search"}:
            if text == SEARCH_STAFF:
                session.mode = "list_search"
                await message.answer("Xodimning ismi, familiyasi yoki to‘liq F.I.O.sini yozing.",
                                     reply_markup=keys([LIST, MENU, BACK]))
                return
            if text == SEARCH_COURT:
                session.mode = "court_search"
                await message.answer("Sud nomini yoki uning bir qismini yozing.",
                                     reply_markup=keys([LIST, MENU, BACK]))
                return
            if text == LIST or (mode in {"list_search", "court_search"} and text):
                session.page = 0
                await self.list_records(message, session, "" if text == LIST else text,
                                        by_court=mode == "court_search" and text != LIST)
                return
        if text in (NEXT, PREVIOUS):
            session.page += 1 if text == NEXT else -1
            if mode == "field":
                await self.prompt(message, session)
            elif mode == "review":
                await self.review(message, session)
            elif mode == "reports":
                await self.reports(message, session)
            elif mode == "list":
                await self.paged(message, session, "Xodimlar ro‘yxati", session.items, leading=ROSTER_SEARCH)
            elif mode == "import_review_list":
                await self.review_queue(message, session)
            elif mode == "import_review_fields":
                await self.review_fields(message, session)
            elif mode == "import_review_value":
                await self.review_value(message, session)
            elif mode.startswith("filter_"):
                await self.filter_options(message, session, mode[7:])
            return
        if mode == "field":
            key, label, _, kind = data.fields(self.store.custom())[session.index]
            if text == SKIP:
                value = None
            elif not text or (kind == "choice" and choice is None):
                raise ValueError("Qiymatni kiriting yoki tugmadan tanlang")
            else:
                value = data.clean_value(key, kind, choice if kind == "choice" else text,
                                         session.record, self.store.custom(), self.store.positions())
            previous = session.record.get(key)
            if value is None:
                session.record.pop(key, None)
            else:
                session.record[key] = value
            if key == "region" and value != previous:
                session.record.pop("court", None)
            if key == "card" and data.norm(value) == data.norm("ЙЎҚ"):
                session.record.pop("card_end", None)
            session.page = 0
            if session.key is not None or session.editing:
                await self.review(message, session)
            else:
                session.index += 1
                await self.prompt(message, session)
        elif mode == "review":
            if text == FILL_VACANCY and session.key is not None and session.is_vacant:
                custom = self.store.custom()
                rate = session.record["rate"].partition("(")[2].rstrip(")")
                session.record["rate"] = data.clean_value(
                    "rate", "choice", rate, session.record, custom, self.store.positions())
                session.is_vacant = False
                session.index = next(i for i, field in enumerate(data.fields(custom)) if field[0] == "name")
                session.page = 0
                await self.prompt(message, session)
            elif text == SAVE:
                self.store.save(session.record, session.key)
                await message.answer("Yozuv saqlandi.")
                await self.main(message, message.from_user.id, session.script)
            elif text == DELETE_RECORD and session.key is not None:
                session.mode = "delete_staff"
                name = session.record.get("name") or session.record.get("position", "Vakant yozuv")
                await message.answer(f"«{name}» yozuvi o‘chirilsinmi?",
                                     reply_markup=keys([CONFIRM_DELETE, KEEP_RECORD, MENU, BACK]))
            elif choice is not None:
                session.index = next(i for i, entry in enumerate(data.fields(self.store.custom())) if entry[0] == choice)
                session.editing = True
                session.page = 0
                await self.prompt(message, session)
        elif mode == "delete_staff":
            if text == KEEP_RECORD:
                await self.review(message, session)
            elif text == CONFIRM_DELETE and session.key is not None:
                removed = self.store.delete(session.key)
                session.key = None
                session.page = 0
                await message.answer("Yozuv o‘chirildi." if removed else "Yozuv topilmadi.")
                await self.list_records(message, session)
        elif mode == "list":
            if choice is not None:
                row = next((record for key, record in self.store.records() if key == choice), None)
                if row is None:
                    raise ValueError("Yozuv topilmadi")
                session.record, session.key = row, choice
                session.is_vacant = data.vacant(row)
                session.page = 0
                await self.review(message, session)
            elif text:
                session.page = 0
                await self.list_records(message, session, text)
        elif mode == "import_review_list":
            if choice is None:
                await self.review_queue(message, session)
                return
            body = next((body for key, body, _ in self.store.review_items(pending_only=True)
                         if key == choice), None)
            if body is None:
                await self.review_queue(message, session)
                return
            session.review_key, session.review_row = choice, body["row"]
            session.review_raw = body["raw"]
            await self.review_detail(message, session)
        elif mode == "import_review_detail":
            if text == REVIEW_ACCEPT:
                saved = self.store.resolve_review(session.review_key, session.review_raw)
                await message.answer("Yozuv tasdiqlandi va hisobotga qo‘shildi." if saved
                                     else "Bu yozuv allaqachon tekshirilgan.")
                session.page = 0
                await self.review_queue(message, session)
            elif text == REVIEW_EDIT:
                session.page = 0
                await self.review_fields(message, session)
        elif mode == "import_review_fields" and choice is not None:
            session.review_field = choice
            session.page = 0
            await self.review_value(message, session)
        elif mode == "import_review_value" and (choice is not None or text):
            session.review_raw[session.review_field] = choice if choice is not None else text[:300]
            await self.review_detail(message, session)
        elif mode == "import":
            if text == IMPORT_SAVE and session.pending is not None:
                count = self.store.import_rows(session.pending)
                session.pending = None
                await message.answer(f"{count} ta yozuvga import o‘zgarishi qo‘llandi.")
                await self.main(message, message.from_user.id, session.script)
            elif text == AUDIT_EXPORT and session.audit:
                payload = await asyncio.to_thread(data.import_audit_xlsx, session.audit, session.script, session.audit_summaries)
                name = convert("Import tekshiruvi", session.script) + ".xlsx"
                await message.answer_document(BufferedInputFile(payload, filename=name))
            elif text in {IMPORT, IMPORT_NEW}:
                session.pending = None
                session.audit.clear()
                session.audit_summaries.clear()
                await message.answer("To‘ldirilgan .xlsx faylni yuboring.")
            else:
                await self.upload(message, session)
        elif mode == "reports" and choice is not None:
            session.report, session.page = choice, 0
            session.filters.clear()
            await self.report_view(message, session)
        elif mode == "report":
            mapping = {"Hudud filtri": "region", "Sud filtri": "court", "Ixtisoslik filtri": "specialty"}
            if text in (REPORT_PNG, REPORT_PDF):
                await self.send_report_image(message, session, "PNG" if text == REPORT_PNG else "PDF")
            elif text == REPORT_EXPORT:
                await self.export(message, session)
            elif text == REPORTS:
                session.page = 0
                await self.reports(message, session)
            elif text in mapping:
                key = mapping[text]
                session.mode = "filter_" + key
                session.page = 0
                await self.filter_options(message, session, key)
        elif mode.startswith("filter_"):
            key = mode[7:]
            if text == ALL or choice is not None:
                if text == ALL:
                    session.filters.pop(key, None)
                else:
                    session.filters[key] = choice
                if key == "region":
                    session.filters.pop("court", None)
                session.page = 0
                await self.report_view(message, session)
        elif mode in ("settings", "layout_select", "layout_edit") and text == SETTINGS:
            await self.settings(message, session)
        elif mode in ("settings", "layout_edit") and text == EXCEL_LAYOUT:
            session.page = 0
            await self.excel_layout(message, session)
        elif mode == "layout_select" and choice is not None:
            session.layout_sheet = choice
            await self.excel_layout_detail(message, session)
        elif mode == "layout_edit" and text:
            self.store.edit_layout(session.layout_sheet, text)
            await self.excel_layout_detail(message, session, "Saqlandi. Keyingi eksportda qo‘llanadi.\n")
        elif mode == "settings" and text == NEW_POSITION:
            session.mode = "position_add"
            await message.answer("Yangi lavozimning to‘liq nomini yozing.", reply_markup=keys([MENU, BACK]))
        elif mode == "position_add" and text:
            self.store.add_position(text)
            await message.answer("Lavozim tanlov ro‘yxatiga qo‘shildi.")
            await self.settings(message, session)
        elif mode == "settings" and text == NEW_FIELD:
            session.custom_field = {"key": "custom_" + uuid4().hex, "report": False}
            session.mode = "custom_name"
            await message.answer("Yangi maydon nomini yozing.", reply_markup=keys([MENU, BACK]))
        elif mode.startswith("custom_"):
            await self.custom_input(message, session, text)
