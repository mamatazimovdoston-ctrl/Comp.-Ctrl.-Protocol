import asyncio
import logging
import os
import re
from contextlib import suppress
from dataclasses import dataclass, field
from pathlib import Path
from time import monotonic
from uuid import uuid4

from aiogram.exceptions import TelegramAPIError
from aiogram.types import (
    FSInputFile, InlineKeyboardButton, InlineKeyboardMarkup, KeyboardButton, ReplyKeyboardMarkup,
)

from pdf_documents import (
    DocumentError, convert_word, merge_pdfs, parse_selection, pdf_count,
    select_pdf,
)

ENTRY = "📎 Word va PDF"
BACK = "Asosiy menyu"
WORD = "Word → PDF"
PDF = "PDF birlashtirish"
HELP = "Yordam"
ALL_BUTTON = "Barchasini"
CLEAR = "Navbatni tozalash"
MERGE = "Birlashtirish"
MERGE_ALL = "Barchasini birlashtirish"
ADD_MORE = "Yana fayl qo‘shish"
CANCEL = "Bekor qilish"
ADD = "Shu PDFga fayl qo‘shish"
BUSY = "Ishlanmoqda…"
CONTINUE = "Sahifalarni yozing yoki «Barchasini» tugmasini bosing."
HELP_TEXT = """Word → PDF
.doc va .docx fayllarini hujjat sifatida yuboring. Fayllarni yuborib bo‘lgach, «Barchasini» tugmasini bosing yoki sahifalarni yozing.

• 2, 4-6, 9 — har bir hujjatdan 2, 4, 5, 6 va 9-betlar.
• Har bir hujjat uchun raqam va sahifalarni alohida qatorlarda yozing:
1: 2-4, 7
2: barchasini
Ro‘yxatda ko‘rsatilmagan hujjatlar navbatda qoladi. Sahifa raqamlari PDFdagi birinchi jismoniy sahifadan boshlanadi.

PDF birlashtirish
Kamida ikkita PDFni kerakli tartibda yuboring va «Birlashtirish»ni bosing.

Tayyor PDFga qo‘shish
Natija ostida «Shu PDFga fayl qo‘shish»ni bosing va ilovalarni yuboring. Boshqa natija ostidagi shu tugmani bossangiz, avvalgi guruhlar navbatda qoladi. «Barchasini birlashtirish» har bir asosiy PDF va uning ilovalarini alohida fayl qilib yuboradi.

Faol navbatdan chiqish uchun «Bekor qilish»ni bosing yoki /bekor yozing."""
LOG = logging.getLogger(__name__)
MIB = 1024 * 1024
UPLOAD_LIMIT = 50_000_000


def keyboard(*rows):
    return ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text=label) for label in row] for row in rows],
        resize_keyboard=True,
    )


MAIN_KEYS = keyboard((WORD, PDF), (HELP, BACK))
WORD_KEYS = keyboard((ALL_BUTTON, CLEAR), (WORD, PDF), (HELP, CANCEL), (BACK,))
PDF_KEYS = keyboard((MERGE, CANCEL), (WORD, PDF), (HELP, BACK))
GROUP_KEYS = keyboard((ADD_MORE,), (MERGE_ALL,), (CANCEL, BACK))


def positive_env(name, default, maximum=None):
    value = int(os.environ.get(name, default))
    if value < 1 or (maximum is not None and value > maximum):
        raise ValueError(name)
    return value


@dataclass
class StoredFile:
    name: str
    path: Path
    expires: float
    pages: int = 0

    def remove(self):
        self.path.unlink(missing_ok=True)


@dataclass
class PdfGroup:
    name: str
    unique_id: str
    expires: float
    base: StoredFile | None = None
    additions: list[StoredFile] = field(default_factory=list)

    @property
    def items(self):
        return ([self.base] if self.base else []) + self.additions

    def remove(self):
        for item in self.items:
            item.remove()


@dataclass
class Session:
    directory: Path
    mode: str = ""
    active: bool = False
    words: dict[int, StoredFile] = field(default_factory=dict)
    next_word: int = 1
    pdfs: list[StoredFile] = field(default_factory=list)
    results: dict[str, StoredFile] = field(default_factory=dict)
    groups: dict[str, PdfGroup] = field(default_factory=dict)
    selected_group: str | None = None

    def clear_word(self):
        for item in self.words.values():
            item.remove()
        self.words.clear()
        self.next_word = 1

    def clear_merge(self, mode):
        if mode == "add":
            for group in self.groups.values():
                group.remove()
            self.groups.clear()
            self.selected_group = None
        else:
            for item in self.pdfs:
                item.remove()
            self.pdfs.clear()

    def expire(self):
        now = monotonic()
        for queue in (self.words, self.results):
            for key, item in list(queue.items()):
                if item.expires <= now:
                    item.remove()
                    del queue[key]
        for item in self.pdfs[:]:
            if item.expires <= now:
                item.remove()
                self.pdfs.remove(item)
        for key, group in list(self.groups.items()):
            if group.expires <= now:
                group.remove()
                del self.groups[key]
                if self.selected_group == key:
                    self.selected_group = None
        with suppress(OSError):
            self.directory.rmdir()


class PdfTools:
    def __init__(self, root, max_bytes, ttl, timeout, workers, office):
        self.root = root
        self.max_bytes = max_bytes
        self.ttl = ttl
        self.timeout = timeout
        self.workers = workers
        self.office = office
        self.sessions = {}

    def session_for(self, uid):
        if uid not in self.sessions:
            self.sessions[uid] = Session(self.root / str(uid))
        return self.sessions[uid]

    async def handle(self, message, session):
        text = message.text or ""
        command = text.split(maxsplit=1)[0].split("@", 1)[0] if text.startswith("/") else ""
        if text == WORD:
            await self.menu_word(message, session)
        elif text == PDF:
            await self.menu_pdf(message, session)
        elif text == HELP or command == "/yordam":
            await self.help(message)
        elif text == CLEAR:
            await self.clear_word(message, session)
        elif text == MERGE_ALL or (text == MERGE and session.mode == "add"):
            await self.merge_groups(message, session)
        elif text == MERGE:
            await self.merge(message, session)
        elif text == ADD_MORE:
            session.mode = "add"
            await self.group_queue(message, session)
        elif text == CANCEL or command == "/bekor":
            await self.cancel(message, session)
        elif message.document:
            await self.upload(message, session, message.bot)
        elif session.mode and text:
            await self.text(message, session)
        else:
            await message.answer("Menyudan amalni tanlang.", reply_markup=MAIN_KEYS)

    def stored(self, session, name, suffix):
        session.directory.mkdir(mode=0o700, exist_ok=True)
        return StoredFile(name, session.directory / (uuid4().hex + suffix), monotonic() + self.ttl)

    def purge(self, locks):
        for uid, session in list(self.sessions.items()):
            lock = locks.get(uid)
            if lock is not None and lock.locked():
                continue
            session.expire()
            if not session.directory.exists() and not session.active:
                del self.sessions[uid]

    @staticmethod
    async def start(message, session):
        session.active = True
        session.mode = ""
        await message.answer("Kerakli amalni tanlang.", reply_markup=MAIN_KEYS)

    @staticmethod
    async def help(message):
        await message.answer(HELP_TEXT)

    @staticmethod
    async def show_queue(message, heading, lines, tail, keys):
        text = heading
        for line in lines:
            if len(text) + len(line) > 1500:
                await message.answer(text)
                text = ""
            text += "\n" + line
        await message.answer(f"{text}\n\n{tail}", reply_markup=keys)

    async def word_queue(self, message, session, heading="Word navbati"):
        lines = [f"{number}. {item.name}" for number, item in session.words.items()]
        await self.show_queue(message, heading, lines or ["Navbat bo‘sh."],
                              CONTINUE if lines else ".doc yoki .docx yuboring.", WORD_KEYS)

    async def pdf_queue(self, message, session, prefix="", page=0):
        files = session.pdfs
        last = max(0, (len(files) - 1) // 8)
        page = min(page, last)
        lines = []
        rows = []
        for index, item in enumerate(files[page * 8:(page + 1) * 8], page * 8 + 1):
            lines.append(f"{index}. {item.name} · {item.pages} sahifa")
            rows.append([InlineKeyboardButton(
                text=f"{index}. O‘chirish · {item.name[:30]}", callback_data=f"pq:remove:{item.path.stem}",
            )])
        rows.extend(self.page_buttons(page, last, lambda number: f"pq:list:{number}"))
        rows.extend([
            [InlineKeyboardButton(text="Yana PDF qo‘shish", callback_data="pq:more")],
            [InlineKeyboardButton(text=MERGE, callback_data="pq:merge")],
            [InlineKeyboardButton(text=CANCEL, callback_data="pq:cancel"),
             InlineKeyboardButton(text="Word va PDF menyusi", callback_data="pq:menu")],
        ])
        file_list = "\n".join(lines) if lines else "Navbat bo‘sh."
        total = f"Jami: {len(files)} fayl · {sum(item.pages for item in files)} sahifa"
        await message.answer(f"PDF birlashtirish\n\n{prefix}{file_list}\n\n{total}",
                             reply_markup=InlineKeyboardMarkup(inline_keyboard=rows))

    async def pdf_action(self, callback, session):
        message = callback.message
        parts = callback.data.split(":")
        action = parts[1]
        if action == "remove" and len(parts) == 3:
            for index, item in enumerate(session.pdfs):
                if item.path.stem == parts[2]:
                    item.remove()
                    del session.pdfs[index]
                    session.active = True
                    session.mode = "pdf"
                    await callback.answer("PDF navbatdan o‘chirildi.")
                    await self.pdf_queue(message, session, f"«{item.name}» navbatdan o‘chirildi.\n\n", index // 8)
                    return
        elif action == "list" and len(parts) == 3 and parts[2].isascii() and parts[2].isdigit():
            session.active = True
            session.mode = "pdf"
            await callback.answer()
            await self.pdf_queue(message, session, page=int(parts[2]))
            return
        elif action in ("more", "merge", "cancel", "menu") and len(parts) == 2:
            session.active = True
            session.mode = "pdf"
            await callback.answer()
            if action == "merge":
                await self.merge(message, session)
            elif action == "cancel":
                await self.cancel(message, session)
            elif action == "menu":
                await self.start(message, session)
            else:
                await self.pdf_queue(message, session, "Qo‘shimcha PDF fayllarni yuboring.\n\n")
            return
        await callback.answer("Bu PDF navbatda yo‘q.", show_alert=True)

    @staticmethod
    def group_totals(session):
        files = [item for group in session.groups.values() for item in group.items]
        return f"Jami: {len(session.groups)} guruh · {len(files)} fayl · {sum(item.pages for item in files)} sahifa"

    @staticmethod
    def page_buttons(page, last, data):
        buttons = []
        if page > 0:
            buttons.append(InlineKeyboardButton(text="‹ Oldingi", callback_data=data(page - 1)))
        if page < last:
            buttons.append(InlineKeyboardButton(text="Keyingi ›", callback_data=data(page + 1)))
        return [buttons] if buttons else []

    async def group_queue(self, message, session, prefix="", page=0):
        groups = list(session.groups.items())
        last = max(0, (len(groups) - 1) // 10)
        page = min(page, last)
        rows = []
        for index, (key, group) in enumerate(groups[page * 10:(page + 1) * 10], page * 10 + 1):
            pages = sum(item.pages for item in group.items)
            rows.append([InlineKeyboardButton(
                text=f"{index}. {group.name[:32]} · {pages} sahifa",
                callback_data=f"pg:open:{key}:0",
            )])
        rows.extend(self.page_buttons(page, last, lambda number: f"pg:list:{number}"))
        group = session.groups.get(session.selected_group)
        if group is None:
            help_text = "Guruhni tanlang yoki PDF ostidagi «Shu PDFga fayl qo‘shish» tugmasini bosing."
        elif group.base is None:
            help_text = f"Avval «{group.name}» faylini Telegramdan qayta jo‘nating."
        else:
            help_text = f"«{group.name}» tanlangan. Ilova yuboring yoki boshqa guruhni tanlang."
        rows.extend([
            [InlineKeyboardButton(text=MERGE_ALL, callback_data="pg:merge")],
            [InlineKeyboardButton(text=CANCEL, callback_data="pg:cancel"),
             InlineKeyboardButton(text="Word va PDF menyusi", callback_data="pg:menu")],
        ])
        await message.answer(
            f"PDF birlashtirish navbati\n\n{prefix}{self.group_totals(session)}\n{help_text}",
            reply_markup=InlineKeyboardMarkup(inline_keyboard=rows),
        )

    async def group_detail(self, message, session, key, page=0, prefix=""):
        group = session.groups[key]
        number = list(session.groups).index(key) + 1
        last = max(0, (len(group.additions) - 1) // 8)
        page = min(page, last)
        base = f"{group.base.pages} sahifa" if group.base else "Telegramdan qayta jo‘natish kerak"
        lines = [f"{number}-guruh · {group.name}", f"Asosiy PDF · {base}"]
        rows = []
        for index, item in enumerate(group.additions[page * 8:(page + 1) * 8], page * 8 + 1):
            lines.append(f"{index}. {item.name} · {item.pages} sahifa")
            rows.append([InlineKeyboardButton(
                text=f"{index}. O‘chirish · {item.name[:30]}", callback_data=f"pg:remove:{item.path.stem}",
            )])
        rows.extend(self.page_buttons(page, last, lambda number: f"pg:open:{key}:{number}"))
        rows.extend([
            [InlineKeyboardButton(text=ADD_MORE, callback_data=f"pg:more:{key}")],
            [InlineKeyboardButton(text="Navbatga qaytish", callback_data="pg:list:0")],
        ])
        lines.extend([f"Guruh jami: {sum(item.pages for item in group.items)} sahifa", self.group_totals(session)])
        await message.answer(prefix + "\n".join(lines), reply_markup=InlineKeyboardMarkup(inline_keyboard=rows))

    async def group_action(self, callback, session):
        message = callback.message
        parts = callback.data.split(":")
        action = parts[1]
        if action == "list" and len(parts) == 3 and parts[2].isascii() and parts[2].isdigit():
            session.active = True
            session.mode = "add"
            await callback.answer()
            await self.group_queue(message, session, page=int(parts[2]))
            return
        if action in ("merge", "cancel", "menu") and len(parts) == 2:
            session.active = True
            session.mode = "add"
            await callback.answer()
            if action == "merge":
                await self.merge_groups(message, session)
            elif action == "cancel":
                await self.cancel(message, session)
            else:
                await self.start(message, session)
            return
        if action in ("open", "more") and len(parts) in (3, 4) and parts[2] in session.groups:
            key = parts[2]
            session.active = True
            session.mode = "add"
            session.selected_group = key
            await callback.answer()
            if action == "more":
                group = session.groups[key]
                prefix = (f"«{group.name}» uchun ilovalarni yuboring.\n"
                          if group.base else f"Avval «{group.name}» faylini Telegramdan qayta jo‘nating.\n")
                await self.group_detail(message, session, key, prefix=prefix)
            else:
                page = int(parts[3]) if len(parts) == 4 and parts[3].isascii() and parts[3].isdigit() else 0
                await self.group_detail(message, session, key, page=page)
            return
        if action == "remove" and len(parts) == 3:
            for key, group in session.groups.items():
                for index, item in enumerate(group.additions):
                    if item.path.stem == parts[2]:
                        item.remove()
                        del group.additions[index]
                        session.active = True
                        session.mode = "add"
                        session.selected_group = key
                        await callback.answer("Ilova navbatdan o‘chirildi.")
                        await self.group_detail(message, session, key, page=index // 8,
                                                prefix=f"«{item.name}» navbatdan o‘chirildi.\n\n")
                        return
        await callback.answer("Bu guruh yoki ilova navbatda yo‘q.", show_alert=True)

    async def menu_word(self, message, session):
        session.mode = "word"
        await self.word_queue(message, session)

    async def menu_pdf(self, message, session):
        session.mode = "pdf"
        await self.pdf_queue(message, session, "Kamida ikkita PDF fayl yuboring.\n\n")

    async def clear_word(self, message, session):
        session.clear_word()
        session.mode = "word"
        await message.answer("Word navbati tozalandi. .doc yoki .docx yuboring.", reply_markup=WORD_KEYS)

    @staticmethod
    async def cancel(message, session):
        if session.mode == "word":
            session.clear_word()
        elif session.mode in ("pdf", "add"):
            session.clear_merge(session.mode)
        session.mode = ""
        await message.answer("Amal bekor qilindi.", reply_markup=MAIN_KEYS)

    async def upload(self, message, session, bot):
        mode = session.mode
        if not mode:
            await message.answer("Faylni yuborishdan oldin menyudan amalni tanlang.", reply_markup=MAIN_KEYS)
            return
        document = message.document
        raw_name = (document.file_name or "Hujjat").replace("\\", "/").split("/")[-1]
        suffix = Path(raw_name).suffix.lower()
        name = "".join(char if char.isprintable() else "_" for char in raw_name)
        if len(name) > 120:
            name = name[:110] + "…" + suffix[:8]
        allowed = (".doc", ".docx") if mode == "word" else (".pdf",)
        if suffix not in allowed:
            await message.answer(f"«{name}» formati qo‘llab-quvvatlanmaydi. Qabul qilinadigan formatlar: {', '.join(allowed)}.")
            return
        group = session.groups.get(session.selected_group) if mode == "add" else None
        if mode == "add" and group is None:
            await self.group_queue(message, session)
            return
        if group and group.base is None and document.file_unique_id != group.unique_id:
            await message.answer(f"Avval «{group.name}» faylini Telegramdan qayta jo‘nating.")
            return
        if document.file_size is not None and document.file_size > self.max_bytes:
            await message.answer(f"«{name}» fayli juda katta. Chegara: {self.max_bytes / MIB:g} MiB.")
            return
        item = self.stored(session, name, suffix)
        accepted = False
        try:
            with item.path.open("wb") as stream:
                size = 0
                async for chunk in self.download_chunks(bot, document.file_id):
                    size += len(chunk)
                    if size > self.max_bytes:
                        raise DocumentError(f"Fayl juda katta. Chegara: {self.max_bytes / MIB:g} MiB.")
                    stream.write(chunk)
            if mode != "word":
                async with self.workers:
                    item.pages = await asyncio.to_thread(pdf_count, item.path)
            item.expires = monotonic() + self.ttl
            if mode == "word":
                session.words[session.next_word] = item
                session.next_word += 1
            elif group:
                if group.base is None:
                    group.base = item
                else:
                    group.additions.append(item)
                group.expires = item.expires
            else:
                session.pdfs.append(item)
            accepted = True
        except DocumentError as error:
            await message.answer(f"«{name}». {error}")
            return
        except (TelegramAPIError, OSError, TimeoutError):
            await message.answer(f"«{name}» faylini yuklab bo‘lmadi. Qayta yuboring.")
            return
        finally:
            if not accepted:
                item.remove()
        if mode == "word":
            await self.word_queue(message, session)
        elif mode == "add":
            await self.group_queue(message, session)
        else:
            await self.pdf_queue(message, session)

    @staticmethod
    async def download_chunks(bot, file_id):
        descriptor = await bot.get_file(file_id)
        if not descriptor.file_path:
            raise DocumentError("Telegram faylni yuklash manzilini bermadi.")
        url = bot.session.api.file_url(bot.token, descriptor.file_path)
        async for chunk in bot.session.stream_content(url=url, timeout=30, chunk_size=65536):
            yield chunk

    async def text(self, message, session):
        if session.mode == "add":
            await self.group_queue(message, session)
            return
        if session.mode != "word":
            keys = PDF_KEYS if session.mode == "pdf" else MAIN_KEYS
            await message.answer("Menyudan amalni tanlang yoki fayl yuboring.", reply_markup=keys)
            return
        if not session.words:
            await self.word_queue(message, session)
            return
        try:
            selections = parse_selection(message.text, session.words)
        except DocumentError as error:
            await message.answer(str(error))
            return
        await message.answer(BUSY)
        completed = 0
        for number, item in list(session.words.items()):
            if number in selections and await self.word_result(message, session, item, selections[number]):
                del session.words[number]
                completed += 1
        if not session.words:
            session.next_word = 1
        await self.word_queue(message, session, f"Tayyor PDFlar soni: {completed}. Qolgan Word navbati")

    async def word_result(self, message, session, item, selection):
        result_id = uuid4().hex
        result = self.stored(session, Path(item.name).stem + ".pdf", ".pdf")
        full = self.stored(session, "", ".pdf")
        sent = False
        try:
            async with self.workers:
                await convert_word(item.path, full.path, self.timeout, self.office)
                result.pages = await asyncio.to_thread(select_pdf, full.path, result.path, selection)
            await self.send_pdf(message, result, result_id)
            result.expires = monotonic() + self.ttl
            session.results[result_id] = result
            sent = True
            item.remove()
        except DocumentError as error:
            await message.answer(f"«{item.name}». {error}")
        except TelegramAPIError:
            await message.answer(f"«{item.name}» natijasini Telegramga yuborib bo‘lmadi. Hujjat navbatda.")
        except Exception as error:
            LOG.warning("Word amali bajarilmadi (%s).", type(error).__name__)
            await message.answer(f"«{item.name}» hujjatini aylantirib bo‘lmadi. Hujjat navbatda.")
        finally:
            full.remove()
            if not sent:
                result.remove()
        return sent

    @staticmethod
    async def send_pdf(message, result, result_id=None):
        if result.path.stat().st_size > UPLOAD_LIMIT:
            raise DocumentError("Natija Telegram yuklash chegarasidan katta (50 MB).")
        markup = None
        if result_id:
            markup = InlineKeyboardMarkup(inline_keyboard=[[
                InlineKeyboardButton(text=ADD, callback_data="add:" + result_id),
            ]])
        await message.answer_document(FSInputFile(result.path, filename=result.name),
                                      caption=f"Jami {result.pages} sahifa.", reply_markup=markup)

    async def add_to_result(self, callback, session):
        message = callback.message
        if not re.fullmatch(r"add:[a-f0-9]{32}", callback.data) or not message.document:
            await callback.answer("Tayyor PDF topilmadi.")
            return
        key = callback.data[4:]
        session.active = True
        session.mode = "add"
        session.selected_group = key
        result = session.results.get(key)
        group = session.groups.get(key)
        if group is None:
            group = PdfGroup(result.name if result else (message.document.file_name or "Tayyor PDF")[:120],
                             message.document.file_unique_id, monotonic() + self.ttl)
            session.groups[key] = group
        if group.base is None and result:
            base = self.stored(session, result.name, ".pdf")
            try:
                os.link(result.path, base.path)
            except OSError:
                pass
            else:
                base.pages = result.pages
                group.base = base
        await callback.answer()
        await self.group_queue(message, session)

    async def merge_groups(self, message, session):
        ready = [(key, group) for key, group in session.groups.items() if group.base and group.additions]
        if not ready:
            await self.group_queue(message, session, "Birlashtirish uchun ilova yuboring.\n")
            return
        await message.answer(BUSY)
        completed = pages = 0
        for key, group in ready:
            output = self.stored(session, f"{Path(group.name).stem}_ilovali.pdf", ".pdf")
            if await self.send_merged(message, group.items, output, GROUP_KEYS):
                completed += 1
                pages += output.pages
                group.remove()
                del session.groups[key]
                if session.selected_group == key:
                    session.selected_group = None
        summary = f"{completed} ta PDF tayyor. Jami {pages} sahifa."
        if session.groups:
            await self.group_queue(message, session, summary + "\n")
        else:
            session.mode = ""
            await message.answer(summary, reply_markup=MAIN_KEYS)

    async def merge(self, message, session):
        if session.mode != "pdf":
            await message.answer("Menyudan «PDF birlashtirish» amalini tanlang.")
            return
        if len(session.pdfs) < 2:
            await self.pdf_queue(message, session, "Birlashtirish uchun kamida ikkita PDF kerak.\n\n")
            return
        await message.answer(BUSY)
        result = self.stored(session, "Birlashtirilgan.pdf", ".pdf")
        if await self.send_merged(message, session.pdfs, result, PDF_KEYS):
            lines = []
            start = 1
            for item in session.pdfs:
                end = start + item.pages - 1
                span = str(start) if start == end else f"{start}–{end}"
                lines.append(f"{span} · {item.name}")
                start = end + 1
            session.clear_merge("pdf")
            session.mode = ""
            await self.show_queue(message, "Yakuniy PDFdagi sahifalar", lines,
                                  f"Jami {result.pages} sahifa.", MAIN_KEYS)

    async def send_merged(self, message, items, result, keys):
        try:
            async with self.workers:
                result.pages = await asyncio.to_thread(merge_pdfs, [item.path for item in items], result.path)
            await self.send_pdf(message, result)
            return True
        except DocumentError as error:
            await message.answer(f"«{result.name}». {error}", reply_markup=keys)
        except TelegramAPIError:
            await message.answer(f"«{result.name}» yuborilmadi. Fayllar navbatda.", reply_markup=keys)
        except Exception as error:
            LOG.warning("PDF amali bajarilmadi (%s).", type(error).__name__)
            await message.answer(f"«{result.name}» tayyorlanmadi. Fayllar navbatda.", reply_markup=keys)
        finally:
            result.remove()
        return False
