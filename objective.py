"""Obyektivka intake, structural Word checks and the admin archive."""
import asyncio
from contextlib import closing
from io import BytesIO
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from aiogram.exceptions import TelegramAPIError
from aiogram.types import BufferedInputFile
from docx import Document

from config import SOFFICE
from objective_rules import check_word
from pdf_documents import convert_word
from staff_data import CATALOG, norm
from staff_menu import keys

ADMIN = "Obyektivka"
CHECK = "Obyektivkani tekshirish"
RECHECK = "Qayta tekshirish"
HOME_MENU = "Bosh menyu"
DESK = "Obyektivkalar"
SAMPLE = "Obyektivka namunasi"
UPLOAD = "Word namunasini yuklash"
MINE = "Mening obyektivkalarim"
NEW = "Word obyektivka yuborish"
SEND = "Asosiy adminga yuborish"
CANCEL = "Obyektivkani bekor qilish"
GROUPS = ("JIB", "FIB", "Iqtisod")
GUIDE = "Yo‘riqnoma bandlari"
GUIDE_FILE = Path(__file__).with_name("templates") / "obyektivka-bandlari.md"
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


def review_word(submitted_bytes, *, personal=False, converted=False):
    document = read_word(submitted_bytes)
    issues, reminders = check_word(document, converted=converted)
    if personal:
        report = ["Obyektivka tekshiruvi"]
        if issues:
            report.append(f"🔴 {len(issues)} ta tuzatish")
        else:
            report.append("Avtomatik tekshiruvda xato topilmadi.")
        if reminders:
            report.append(f"🟡 {len(reminders)} ta eslatma")
        for index, issue in enumerate(issues, 1):
            report.append(f"\n{index}. {issue}")
        if reminders:
            report.extend(["", *(f"🟡 {note}" for note in reminders)])
        report.extend(["", "F.I.O., sanalar, diplom va ish tarixini asl hujjatlar bilan solishtiring. "
                       "Fotosurat mazmunini ham tekshiring."])
        return not issues, "\n".join(report)
    report = [
        "Obyektivka · bandlar bo‘yicha tekshiruv",
        f"Natija · {len(issues)} ta tuzatish kerak." if issues else "Natija · avtomatik qoidalardan xato topilmadi.",
        "",
        "Avtomatik tekshiruv doirasi",
        "• 1 va 1.1 · sarlavha, hoshiya va fotosurat o‘lchami.",
        "• 2–7 · ish boshlash va tug‘ilgan sana shakli, tug‘ilgan joy, millat maydoni, partiyaviylik va ta’lim darajasi.",
        "• 8–14 · ta’lim yozuvi, mutaxassislik, ilmiy daraja va unvon, til yozuvi, mukofot maydoni va deputatlik shakli.",
        "• 8.7 · faqat maktab bitirilgan bo‘lsa «Тамомлаган»ga «–» qo‘yiladi. "
        "Texnikum bitirilgan bo‘lsa, bitirgan yil va texnikum nomi yoziladi.",
        "• 15 · mehnat faoliyati sarlavhasi va ish davri shakllari.",
        "• 16–21 · qarindoshlar jadvali. Ustunlar soni, qarindoshlik shakli, tug‘ilgan yil, ayrim ish joyi va manzil yozuvlari.",
    ]
    if issues:
        report.extend(["", "Tuzatish kerak bo‘lgan joylar", *(f"• {issue}" for issue in issues)])
    if reminders:
        report.extend(["", "Eslatmalar", *(f"• {reminder}" for reminder in reminders)])
    report.extend(["", "Admin ko‘rigi · pasport, diplom va mehnat daftarchasiga moslik, foto mazmuni "
                   "hamda avtomatik qoida bilan qamralmagan talablar."])
    return not issues, "\n".join(report)


async def check_personal_word(message):
    attachment = message.document
    suffix = Path(attachment.file_name or "").suffix.lower()
    if suffix not in {".doc", ".docx"} or not 0 < (attachment.file_size or 0) <= MAX_BYTES:
        raise ValueError("8 MB gacha bo‘lgan .doc yoki .docx fayl yuboring.")
    payload = await message.bot.download(attachment)
    if payload is None or len(payload.getbuffer()) > MAX_BYTES:
        raise ValueError("Faylni yuklab bo‘lmadi. 8 MB gacha Word fayl yuboring.")
    data = payload.getvalue()
    if suffix == ".doc":
        with TemporaryDirectory(prefix="obyektivka-") as folder:
            source = Path(folder) / "input.doc"
            source.write_bytes(data)
            target = source.with_suffix(".docx")
            await convert_word(source, target, 60, SOFFICE)
            data = target.read_bytes()
    _, report = await asyncio.to_thread(review_word, data, personal=True, converted=suffix == ".doc")
    return report


async def send_review(message, report, reply_markup=None):
    if len(report.encode("utf-16-le")) <= 7800:
        await message.answer(report, reply_markup=reply_markup)
    else:
        await message.answer("\n".join(report.splitlines()[:2]),
                             reply_markup=reply_markup)
        await message.answer_document(
            BufferedInputFile(report.encode("utf-8"), filename="Obyektivka-tekshiruv.txt"),
            caption="Barcha topilgan xatolar va bandlar shu faylda.",
        )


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

    async def refresh_archived_review(self, record_id, file_id, report, bot, payload=None):
        if not any(marker in report for marker in (
            "Jadvallar soni · namunada", "namunaga qaraganda qatorlar kam",
            "Fotosurat · kengligi 3,5 sm, balandligi 4,5 sm bo‘lishi kerak.",
        )):
            return report

        try:
            if payload is None:
                payload = await bot.download(file_id)
            if payload is None:
                raise ValueError("Word fayli topilmadi.")
            _, current_report = await asyncio.to_thread(review_word, payload.getvalue())
        except (TelegramAPIError, ValueError):
            return ("Eski tekshiruv natijasi bekor qilingan. Joriy tekshiruv uchun "
                    "Word faylini qayta yuboring.")

        with closing(self.store.connect()) as db, db:
            db.execute("UPDATE objective_docs SET result=? WHERE id=? AND result=?",
                       (current_report, record_id, report))
        return current_report

    async def desk(self, message, uid):
        text = (message.text or "").strip()
        if text == DESK:
            self.study.drafts.pop((uid, True), None)
            self.drafts.pop(uid, None)
            await message.answer("Obyektivkalar", reply_markup=keys([NEW, MINE, GUIDE]))
        elif text == GUIDE:
            await message.answer_document(BufferedInputFile(GUIDE_FILE.read_bytes(), filename="Obyektivka-bandlari.md"))
        elif text == MINE:
            self.drafts.pop(uid, None)
            with closing(self.store.connect()) as db:
                rows = db.execute("SELECT id,name FROM objective_docs WHERE sender=? ORDER BY id DESC LIMIT 20",
                                  (uid,)).fetchall()
            await message.answer("So‘nggi yuborgan obyektivkalaringiz." if rows else "Hali obyektivka yubormagansiz.",
                                 reply_markup=keys([*(f"Mening faylim №{key} · {name[:55]}" for key, name in rows), DESK]))
        elif match := re.fullmatch(r"Mening faylim №([0-9]{1,18})(?: · .*)?", text):
            with closing(self.store.connect()) as db:
                row = db.execute("SELECT name,file_id,result FROM objective_docs WHERE id=? AND sender=?",
                                 (int(match[1]), uid)).fetchone()
            if row:
                report = await self.refresh_archived_review(int(match[1]), row[1], row[2], message.bot)
                await send_review(message, report)
                await message.answer_document(row[1])
            else:
                await message.answer("Obyektivka topilmadi.", reply_markup=keys([MINE, DESK]))
        elif text == NEW:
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
                court = courts.get(norm(text))
                if not court:
                    await message.answer("Sud nomi topilmadi. Masalan, «Bulung‘ur t.s» shaklida yozing.")
                    return True
                draft["court"] = court
                await message.answer("Tayyor .docx obyektivkani yuboring.")
            elif text == SEND and draft.get("ready"):
                with closing(self.store.connect()) as db, db:
                    record = db.execute(
                        "INSERT INTO objective_docs(sender,category,court,name,file_id,result) VALUES (?,?,?,?,?,?)",
                        (uid, *(draft[key] for key in ("category", "court", "name", "file_id", "result"))),
                    ).lastrowid
                self.drafts.pop(uid, None)
                await self.study.notify_admin(message, f"Yangi obyektivka №{record}.\n/obyektivka_och {record}", ADMIN)
                await message.answer(f"Obyektivka №{record} adminga yuborildi.", reply_markup=keys([DESK]))
            else:
                if message.document:
                    draft.pop("ready", None)
                try:
                    doc, data = await self.word(message)
                    ready, report = await asyncio.to_thread(review_word, data)
                except ValueError as exc:
                    await message.answer(str(exc))
                    return True
                draft.update(file_id=doc.file_id, name=doc.file_name[:180], result=report, ready=ready)
                next_step = "" if ready else "\nTuzatilgan .docx faylni qayta yuboring."
                await send_review(message, report + next_step,
                                     reply_markup=keys([SEND, CANCEL] if ready else [CANCEL]))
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
            await message.answer("Amal yoki sud turini tanlang.", reply_markup=keys([CHECK, SAMPLE, UPLOAD, GUIDE, *GROUPS, "Xodimlar menyusi"]))
        elif text == GUIDE:
            await message.answer_document(BufferedInputFile(GUIDE_FILE.read_bytes(), filename="Obyektivka-bandlari.md"))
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
            report = await self.refresh_archived_review(int(match[1]), file_id, report, self.study.desk_bot, payload)
            await send_review(message, f"{group} · {court}\n{stamp} UTC\n\n{report}")
            await message.answer_document(BufferedInputFile(payload.getvalue(), filename=name))
        else:
            if text.startswith("/") or text:
                self.admin_upload = False
            return False
        return True
