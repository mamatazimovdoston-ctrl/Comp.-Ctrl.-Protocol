"""Obyektivka intake, structural Word checks and the admin archive."""
import asyncio
from contextlib import closing
from io import BytesIO
import re
from zipfile import ZipFile

from aiogram.types import BufferedInputFile
from docx import Document

from staff_data import CATALOG, SAMARKAND_ECONOMIC_COURT, SAMARKAND_INTERDISTRICT_NAME, norm
from staff_menu import keys

ADMIN = "Obyektivka"
DESK = "Obyektivkalar"
SAMPLE = "Obyektivka namunasi"
UPLOAD = "Word namunasini yuklash"
SEND = "Asosiy adminga yuborish"
CANCEL = "Obyektivkani bekor qilish"
GROUPS = ("JIB", "FIB", "Iqtisod")
MAX_BYTES = 8 * 1024 * 1024


def read_word(data):
    try:
        with ZipFile(BytesIO(data)) as package:
            entries = package.infolist()
            if len(entries) > 2000 or sum(entry.file_size for entry in entries) > 48 * 1024**2:
                raise ValueError
            if any(entry.filename.lower().endswith("vbaproject.bin") for entry in entries):
                raise ValueError
        doc = Document(BytesIO(data))
        if not doc.tables and not any(p.text.strip() for p in doc.paragraphs):
            raise ValueError
        return doc
    except Exception as exc:
        raise ValueError("Word faylini o‘qib bo‘lmadi. Oddiy .docx fayl yuboring.") from exc


def review_word(sample_bytes, submitted_bytes):
    sample = read_word(sample_bytes)
    submitted = read_word(submitted_bytes)
    issues = []
    paragraphs = {norm(p.text) for p in submitted.paragraphs}
    for paragraph in sample.paragraphs:
        title = paragraph.text.strip()
        if title and paragraph.style.name.startswith("Heading") and norm(title) not in paragraphs:
            issues.append(f"«{title[:100]}» sarlavhasi topilmadi.")
    if len(sample.tables) != len(submitted.tables):
        issues.append(f"Jadvallar soni · namunada {len(sample.tables)}, faylda {len(submitted.tables)}.")
    for number, (expected, actual) in enumerate(zip(sample.tables, submitted.tables), 1):
        if len(expected.columns) != len(actual.columns):
            issues.append(f"{number}-jadval · ustunlar sonini tekshiring.")
            continue
        if len(actual.rows) < len(expected.rows):
            issues.append(f"{number}-jadval · namunaga qaraganda qatorlar kam.")
        for row_no, (source_row, target_row) in enumerate(zip(expected.rows, actual.rows), 1):
            for col_no, (source, target) in enumerate(zip(source_row.cells, target_row.cells), 1):
                label = source.text.strip()
                if label.endswith(":") and "\n" not in label and len(label) <= 80:
                    if not norm(target.text).startswith(norm(label)):
                        issues.append(f"{number}-jadval, {row_no}-qator, {col_no}-ustun · «{label}» maydoni topilmadi.")
                    elif (
                        col_no < len(source_row.cells) and col_no < len(target_row.cells)
                        and source_row.cells[col_no].text.strip()
                        and not target_row.cells[col_no].text.strip()
                    ):
                        issues.append(f"{number}-jadval, {row_no}-qator · «{label}» qiymati bo‘sh.")
    issues = list(dict.fromkeys(issues))
    if not issues:
        return "Avtomatik tuzilma tekshiruvida farq topilmadi. Mazmunni admin ko‘rib chiqadi."
    more = f"\nYana {len(issues)-15} ta farq." if len(issues)>15 else ""
    return "Tekshiring.\n" + "\n".join(f"• {issue}" for issue in issues[:15]) + more


class Objective:
    def __init__(self, study):
        self.study = study
        self.store = study.store
        self.drafts = {}
        self.admin_upload = False
        with closing(self.store.connect()) as db, db:
            db.execute("CREATE TABLE IF NOT EXISTS objective_sample (id INTEGER PRIMARY KEY, name TEXT, body BLOB)")
            db.execute("""CREATE TABLE IF NOT EXISTS objective_docs (
                id INTEGER PRIMARY KEY, sender INTEGER NOT NULL, category TEXT NOT NULL,
                court TEXT NOT NULL, name TEXT NOT NULL, file_id TEXT NOT NULL,
                result TEXT NOT NULL, sent_at TEXT DEFAULT CURRENT_TIMESTAMP)""")

    def sample(self):
        with closing(self.store.connect()) as db:
            return db.execute("SELECT name, body FROM objective_sample WHERE id=1").fetchone()

    async def word(self, message):
        doc = message.document
        if not doc or not (doc.file_name or "").lower().endswith(".docx") or not 0 < (doc.file_size or 0) <= MAX_BYTES:
            raise ValueError(".docx hujjatni fayl sifatida yuboring. Hajmi 8 MB gacha.")
        data = await message.bot.download(doc)
        return doc, data.getvalue()

    async def desk(self, message, uid):
        text = (message.text or "").strip()
        if text == DESK:
            self.study.drafts.pop((uid, True), None)
            self.drafts[uid] = {}
            await message.answer("Sud turini tanlang.", reply_markup=keys([*GROUPS, CANCEL]))
        elif uid not in self.drafts:
            return False
        elif text in {"/start", "/oqish", "Arizalarim", "O‘qish ma’lumotini yuborish",
                      "Хизмат текширувлар ва интизомий жавобгарлик"} or text.startswith("/start@"):
            self.drafts.pop(uid, None)
            return False
        elif text == CANCEL:
            self.drafts.pop(uid, None)
            await message.answer("Obyektivka bekor qilindi.", reply_markup=keys([DESK]))
        else:
            draft = self.drafts[uid]
            if "category" not in draft:
                if text not in GROUPS:
                    await message.answer("Sud turini tugmalardan tanlang.")
                    return True
                draft["category"] = text
                await message.answer("Sud nomini ro‘yxatdagi shaklda yozing.", reply_markup=keys([CANCEL]))
            elif "court" not in draft:
                courts = {norm(court): court for _, court in CATALOG["court_pairs"]}
                court_key = norm(text)
                court = courts.get(court_key)
                if draft["category"] == "Iqtisod" and court_key in {
                    norm(SAMARKAND_ECONOMIC_COURT), norm(SAMARKAND_INTERDISTRICT_NAME),
                }:
                    court = SAMARKAND_ECONOMIC_COURT
                if not court:
                    await message.answer("Sud nomi topilmadi. Masalan, «Bulung‘ur t.s» shaklida yozing.")
                    return True
                draft["court"] = court
                await message.answer("Tayyor .docx obyektivkani yuboring.")
            elif text == SEND and "file_id" in draft:
                with closing(self.store.connect()) as db, db:
                    record = db.execute(
                        "INSERT INTO objective_docs(sender,category,court,name,file_id,result) VALUES (?,?,?,?,?,?)",
                        (uid, *(draft[key] for key in ("category", "court", "name", "file_id", "result"))),
                    ).lastrowid
                self.drafts.pop(uid, None)
                await self.study.notify_admin(message, f"Yangi obyektivka №{record}.\n/obyektivka_och {record}", ADMIN)
                await message.answer(f"Obyektivka №{record} adminga yuborildi.", reply_markup=keys([DESK]))
            else:
                sample = self.sample()
                if not sample:
                    await message.answer(
                        "Word namunasi hozircha saqlanmagan. Admin asosiy botdagi «Obyektivka namunasi» "
                        "bo‘limiga namunani yuborgach, shu faylni bu yerga qayta yuboring."
                    )
                    return True
                try:
                    doc, data = await self.word(message)
                    report = await asyncio.to_thread(review_word, sample[1], data)
                except ValueError as exc:
                    await message.answer(str(exc))
                    return True
                draft.update(file_id=doc.file_id, name=doc.file_name[:180], result=report)
                await message.answer(report + "\nTuzatilgan .docx faylni qayta yuborishingiz mumkin.",
                                     reply_markup=keys([SEND, CANCEL]))
        return True

    async def admin(self, message, uid, text):
        if uid != self.study.admin:
            return False
        if self.admin_upload and message.document:
            try:
                doc, data = await self.word(message)
                await asyncio.to_thread(read_word, data)
            except ValueError as exc:
                await message.answer(str(exc))
                return True
            with closing(self.store.connect()) as db, db:
                db.execute("INSERT INTO objective_sample VALUES (1,?,?) ON CONFLICT(id) DO UPDATE "
                           "SET name=excluded.name,body=excluded.body", (doc.file_name[:180], data))
            self.admin_upload = False
            await message.answer(
                "Namuna saqlandi. Shakllantirish yo‘riqnomasini ochish uchun «Obyektivka namunasi»ni bosing.",
                reply_markup=keys([SAMPLE, ADMIN]),
            )
        elif text == UPLOAD:
            self.admin_upload = True
            await message.answer("Asl .docx namunani fayl sifatida yuboring.", reply_markup=keys([ADMIN]))
        elif text == ADMIN:
            self.admin_upload = False
            await message.answer("Namuna yoki sud turini tanlang.", reply_markup=keys([SAMPLE, UPLOAD, *GROUPS, "Xodimlar menyusi"]))
        elif text == SAMPLE:
            sample = self.sample()
            if sample:
                self.admin_upload = False
                await message.answer_document(
                    BufferedInputFile(sample[1], filename=sample[0]),
                    caption="Obyektivka namunasi va uni shakllantirish bo‘yicha yo‘riqnoma.",
                )
            else:
                self.admin_upload = True
                await message.answer("Namuna hali saqlanmagan. Asl .docx faylni shu yerga yuboring.",
                                     reply_markup=keys([ADMIN]))
        elif text in GROUPS:
            with closing(self.store.connect()) as db:
                courts = db.execute("SELECT DISTINCT court FROM objective_docs WHERE category=? ORDER BY court", (text,)).fetchall()
            await message.answer("Sudni tanlang." if courts else "Hujjatlar hali kelmagan.",
                                 reply_markup=keys([*(f"{text} · {row[0]}" for row in courts), ADMIN]))
        elif text.partition(" · ")[0] in GROUPS and " · " in text:
            group, _, selection = text.partition(" · ")
            court, _, page_label = selection.partition(" · Sahifa ")
            page = int(page_label) if re.fullmatch(r"[0-9]{1,6}", page_label) else 1
            page = max(1, page)
            with closing(self.store.connect()) as db:
                rows = db.execute("SELECT id,name FROM objective_docs WHERE category=? AND court=? "
                                  "ORDER BY id DESC LIMIT 31 OFFSET ?", (group, court, (page-1)*30)).fetchall()
            buttons = [f"Obyektivka №{record} · {name[:55]}" for record, name in rows[:30]]
            if page > 1:
                buttons.append(f"{group} · {court} · Sahifa {page-1}")
            if len(rows) > 30:
                buttons.append(f"{group} · {court} · Sahifa {page+1}")
            await message.answer(f"{group} · {court}" if rows else "Hujjat topilmadi.",
                                 reply_markup=keys([*buttons, group, ADMIN]))
        elif match := re.fullmatch(r"(?:Obyektivka №|/obyektivka_och\s+)([0-9]{1,18})(?: · .*)?", text):
            with closing(self.store.connect()) as db:
                row = db.execute("SELECT category,court,name,file_id,result,sent_at FROM objective_docs WHERE id=?",
                                 (int(match[1]),)).fetchone()
            if not row or not self.study.desk_bot:
                await message.answer("Hujjat topilmadi.")
                return True
            group, court, name, file_id, report, stamp = row
            payload = await self.study.desk_bot.download(file_id)
            await message.answer(f"{group} · {court}\n{stamp} UTC\n\n{report}")
            await message.answer_document(BufferedInputFile(payload.getvalue(), filename=name))
        else:
            if text.startswith("/") or text:
                self.admin_upload = False
            return False
        return True
