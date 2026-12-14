"""Collect reserve commission minutes and fill their approved Word templates."""

import asyncio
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
RESTART = "Qaytadan to‘ldirish"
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


class ReserveProtocol:
    def __init__(self, directory: Path):
        self.templates = {kind: directory / filename for kind, filename in TYPES.items()}
        self.drafts = {}

    @property
    def ready(self):
        return all(path.is_file() for path in self.templates.values())

    def purge(self):
        now = monotonic()
        for uid, draft in list(self.drafts.items()):
            if now - draft.touched > SESSION_SECONDS:
                self.drafts.pop(uid, None)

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
            await message.answer(summary, reply_markup=keys([GENERATE, RESTART, CANCEL]))
            return
        key, label = fields[count]
        choices = ANSWERS if key.startswith("answer_") else DECISIONS if key == "decision" else ()
        await message.answer(f"{count + 1}/{len(fields)} · {label}", reply_markup=keys([*choices, CANCEL]))

    async def handle(self, message, uid, text, main_menu):
        self.purge()
        if text == ENTRY:
            self.drafts.pop(uid, None)
            if self.ready:
                await message.answer("Bayonnoma turini tanlang.", reply_markup=keys([*TYPES, CANCEL]))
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
        if text == RESTART:
            draft.values.clear()
        else:
            fields = fields_for(draft.kind)
            count = len(draft.values)
            if count == len(fields):
                if text == GENERATE:
                    kind = draft.kind
                    if kind != "Қайтариш":
                        kind = "Захирага киритиш" if draft.values["decision"] == "Лойиқ" else "Рад қилиш"
                    binary = await asyncio.to_thread(render, self.templates[kind], kind, draft.values)
                    await message.answer_document(BufferedInputFile(binary, filename="Zaxira_bayonnomasi.docx"))
                    self.drafts.pop(uid, None)
                    await message.answer(f"{kind} · Bayonnoma tayyor.", reply_markup=main_menu())
                    return True
            else:
                key, _ = fields[count]
                choices = ANSWERS if key.startswith("answer_") else DECISIONS if key == "decision" else ()
                if choices:
                    if text not in choices:
                        await self.show(message, draft)
                        return True
                elif not text or len(text) > 350 or (key != "members" and "\n" in text):
                    await message.answer("Ma’lumotni 1–350 belgida kiriting. Komissiya a’zolarini alohida qatorlarda yozish mumkin.")
                    return True
                if key == "date":
                    parse_date(text)
                draft.values[key] = text
        await self.show(message, draft)
        return True
