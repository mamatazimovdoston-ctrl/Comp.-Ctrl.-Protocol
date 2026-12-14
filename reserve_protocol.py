"""Collect reserve commission minutes and fill their approved Word templates."""

import asyncio
import json
import sqlite3
from contextlib import closing
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
import re
from time import monotonic

from aiogram.types import BufferedInputFile
from docxtpl import DocxTemplate

from config import SESSION_SECONDS
from document_generator import MONTHS, initials, parse_date
from staff_menu import keys
from transliteration import convert, convert_person_name

ENTRY = "Zaxira bo‘yicha bayonnoma"
CANCEL = "Zaxira bayonnomasini bekor qilish"
GENERATE = "Bayonnomani shakllantirish"
HISTORY = "Bayonnomalarim"
EDIT = "Bayonnomani tahrirlash"
OPEN_PREFIX = "Bayonnoma #"
FIELD_PREFIX = "Maydon: "
PAGE_SIZE = 10
TYPES = {
    "Захирага киритиш": "reserve-include.docx",
    "Рад қилиш": "reserve-reject.docx",
    "Қайтариш": "reserve-return.docx",
}
COMMON = (
    ("number", "Bayonnoma raqami"),
    ("date", "Bayonnoma sanasi (KK.OO.YYYY)"),
    ("chair", "Raislik qiluvchi"),
    ("members", "Komissiya a’zolari"),
    ("secretary", "Mas’ul kotib"),
    ("address", "Nomzodning yashash manzili"),
    ("name", "Nomzodning F.I.O.si"),
    ("court", "Sud nomi"),
    ("position", "Lavozimi"),
)
QUESTIONS = tuple(field for number in range(1, 4)
                  for field in ((f"question_{number}", f"{number}-savol"),
                                (f"answer_{number}", f"{number}-savolga javob bahosi")))
ANSWERS = ("Жавоб қисман тўғри", "Жавоб тўғри", "Жавоб нотўғри")
DECISIONS = ("Лойиқ", "Нолойиқ")


def fields_for(kind):
    if kind == "Қайтариш":
        return COMMON + (("absence_reason", "Nomzodning suhbatga kelmagan sababi"),)
    return COMMON + QUESTIONS + (("decision", "Yakuniy xulosa"),)


def render(template, kind, values):
    fields = fields_for(kind)
    content = {key: convert(values[key], "cyrillic") for key, _ in fields}
    content["name"] = convert_person_name(values["name"], "cyrillic")
    date = parse_date(values["date"])
    content["date"] = f"{date.year} йил {date.day} {convert(MONTHS[date.month - 1], 'cyrillic')}"
    members = [name.strip() for name in re.split(r"[,;\n]+", content["members"]) if name.strip()]
    content["members"] = ", ".join(members)
    content["member_first"] = members[0] if members else ""
    content["member_second"] = members[1] if len(members) > 1 else content["chair"]
    content["members_rest"] = "\n".join(members[1:])
    content["short_name"] = initials(content["name"], "cyrillic") if len(content["name"].split()) > 1 else content["name"]
    if kind == "Қайтариш":
        content.update(attendance="Номзод суҳбатга келмади", decision="Қайтарилади")
    doc = DocxTemplate(template)
    required = {key for key, _ in fields if key != "decision"}
    markers = doc.get_undeclared_template_variables()
    if not required <= markers or not markers <= content.keys():
        raise ValueError("Word namunasi maydonlari tasdiqlangan shaklga mos emas.")
    doc.render(content, autoescape=True)
    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


@dataclass
class Draft:
    kind: str
    values: dict = field(default_factory=dict)
    touched: float = field(default_factory=monotonic)
    saved_id: int | None = None
    editing: str | None = None


class ReserveProtocol:
    def __init__(self, directory: Path):
        self.templates = {kind: directory / filename for kind, filename in TYPES.items()}
        self.drafts = {}
        self.history_path = None

    def enable_history(self, path):
        with closing(sqlite3.connect(path)) as db, db:
            db.execute("CREATE TABLE IF NOT EXISTS reserve_history (id INTEGER PRIMARY KEY, "
                       "owner INTEGER NOT NULL, kind TEXT NOT NULL, body TEXT NOT NULL)")
            db.execute("CREATE INDEX IF NOT EXISTS reserve_history_owner ON reserve_history(owner, id)")
        self.history_path = path

    def save(self, uid, draft):
        if self.history_path is None:
            return
        body = json.dumps(draft.values, ensure_ascii=False)
        with closing(sqlite3.connect(self.history_path)) as db, db:
            if draft.saved_id is None:
                draft.saved_id = db.execute("INSERT INTO reserve_history(owner, kind, body) VALUES (?, ?, ?)",
                                            (uid, draft.kind, body)).lastrowid
            elif not db.execute("UPDATE reserve_history SET kind=?, body=? WHERE id=? AND owner=?",
                                (draft.kind, body, draft.saved_id, uid)).rowcount:
                raise ValueError("Saqlangan bayonnoma topilmadi.")

    def load(self, uid, saved_id):
        if self.history_path is None:
            return None
        with closing(sqlite3.connect(self.history_path)) as db:
            row = db.execute("SELECT kind, body FROM reserve_history WHERE id=? AND owner=?",
                             (saved_id, uid)).fetchone()
        return Draft(row[0], json.loads(row[1]), saved_id=saved_id) if row else None

    async def history(self, message, uid, page):
        if self.history_path is None:
            await message.answer("Bayonnomalarni saqlash hozircha mavjud emas.")
            return
        self.drafts.pop(uid, None)
        with closing(sqlite3.connect(self.history_path)) as db:
            rows = db.execute("SELECT id, body FROM reserve_history WHERE owner=? ORDER BY id DESC LIMIT ? OFFSET ?",
                              (uid, PAGE_SIZE + 1, page * PAGE_SIZE)).fetchall()
        labels = []
        for saved_id, body in rows[:PAGE_SIZE]:
            values = json.loads(body)
            name = " ".join(values["name"].split())
            labels.append(f"{OPEN_PREFIX}{saved_id} · {values['date']} · {name[:45]}")
        if page:
            labels.append(f"{HISTORY} · {page}")
        if len(rows) > PAGE_SIZE:
            labels.append(f"{HISTORY} · {page + 2}")
        await message.answer("Bayonnomani tanlang." if rows else "Saqlangan bayonnomalar yo‘q.",
                             reply_markup=keys([*labels, CANCEL]))

    @property
    def ready(self):
        return all(path.is_file() for path in self.templates.values())

    def purge(self):
        now = monotonic()
        for uid, draft in list(self.drafts.items()):
            if now - draft.touched > SESSION_SECONDS:
                self.drafts.pop(uid, None)

    @staticmethod
    def options_for(key):
        return ANSWERS if key.startswith("answer_") else DECISIONS if key == "decision" else ()

    async def show(self, message, draft):
        fields = fields_for(draft.kind)
        count = len(draft.values)
        if count == len(fields):
            summary = "\n".join(f"{label}: {draft.values[key]}" for key, label in fields)
            if draft.kind != "Қайтариш":
                result = "Захирага киритиш" if draft.values["decision"] == "Лойиқ" else "Рад қилиш"
                summary = f"Shakllanadigan bayonnoma: {result}\n\n{summary}"
            if len(summary) > 3800:
                await message.answer(f"{draft.kind}\n\n{summary[:3800]}")
                summary = summary[3800:]
            await message.answer(summary, reply_markup=keys([GENERATE, EDIT, HISTORY, CANCEL]))
            return
        key, label = fields[count]
        choices = self.options_for(key)
        await message.answer(f"{count + 1}/{len(fields)} · {label}", reply_markup=keys([*choices, CANCEL]))

    async def handle(self, message, uid, text, main_menu):
        self.purge()
        if text == HISTORY or text.startswith(HISTORY + " · "):
            page = text.removeprefix(HISTORY + " · ")
            page = int(page) - 1 if page.isascii() and page.isdecimal() and len(page) < 8 else 0
            await self.history(message, uid, max(0, page))
            return True
        if text.startswith(OPEN_PREFIX):
            number = text.removeprefix(OPEN_PREFIX).partition(" · ")[0]
            draft = self.load(uid, int(number)) if number.isascii() and number.isdecimal() and len(number) < 19 else None
            if draft is None:
                await message.answer("Saqlangan bayonnoma topilmadi.")
            else:
                self.drafts[uid] = draft
                await self.show(message, draft)
            return True
        if text == ENTRY:
            self.drafts.pop(uid, None)
            if self.ready:
                await message.answer("Bayonnoma turini tanlang.", reply_markup=keys([*TYPES, *([HISTORY] if self.history_path else []), CANCEL]))
            else:
                await message.answer("Uchta Word namunasi biriktirilgach, ushbu bo‘lim ochiladi.")
            return True
        if text in TYPES and self.ready:
            self.drafts[uid] = Draft(text)
            await self.show(message, self.drafts[uid])
            return True
        draft = self.drafts.get(uid)
        if text == "/start":
            self.drafts.pop(uid, None)
            return False
        if text == CANCEL:
            self.drafts.pop(uid, None)
            await message.answer("Asosiy menyu", reply_markup=main_menu())
            return True
        if draft is None:
            return False
        draft.touched = monotonic()
        fields = fields_for(draft.kind)
        count = len(draft.values)
        if count == len(fields) and text == EDIT:
            draft.editing = ""
            await message.answer("Tuzatiladigan maydonni tanlang.",
                                 reply_markup=keys([*(FIELD_PREFIX + label for _, label in fields), CANCEL]))
            return True
        if draft.editing == "":
            choices = {FIELD_PREFIX + label: key for key, label in fields}
            if text in choices:
                draft.editing = choices[text]
                options = self.options_for(draft.editing)
                await message.answer(f"{text} · yangi qiymatni kiriting.", reply_markup=keys([*options, CANCEL]))
            return True
        if count == len(fields) and draft.editing is None:
            if text == GENERATE:
                kind = draft.kind
                if kind != "Қайтариш":
                    kind = "Захирага киритиш" if draft.values["decision"] == "Лойиқ" else "Рад қилиш"
                binary = await asyncio.to_thread(render, self.templates[kind], kind, draft.values)
                self.save(uid, draft)
                await message.answer_document(BufferedInputFile(binary, filename="Zaxira_bayonnomasi.docx"))
                self.drafts.pop(uid, None)
                await message.answer(f"{kind} · Bayonnoma tayyor.", reply_markup=main_menu())
                return True
        else:
            key = draft.editing or fields[count][0]
            options = self.options_for(key)
            if options and text not in options:
                await message.answer("Tugmalardan birini tanlang.", reply_markup=keys([*options, CANCEL]))
                return True
            if not text or len(text) > 350 or (key != "members" and "\n" in text):
                await message.answer("Ma’lumotni 1–350 belgida kiriting. Komissiya a’zolarini alohida qatorlarda yozish mumkin.")
                return True
            if key == "date":
                parse_date(text)
            draft.values[key] = text
            draft.editing = None
        await self.show(message, draft)
        return True
