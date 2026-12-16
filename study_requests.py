"""Study requests with restricted submission and explicit review."""
import json
import logging
from difflib import SequenceMatcher
from contextlib import closing

from aiogram.exceptions import TelegramAPIError

import staff_data as data
from staff_menu import keys
from transliteration import convert, convert_person_name

ENTRY = "O‘qish ma’lumotini yuborish"
QUEUE = "O‘qish arizalari"
STATUS = "Arizalarim"
CANCEL = "Bekor qilish"
DESK_LINK = "Desk bot havolasi"
OLD_INVITE = "Desk botga taklif havolasi"
SEND = "Adminga yuborish"
APPROVE = "O‘qish ma’lumotini tasdiqlash"
RENAME = "Yuborilgan F.I.O. to‘g‘ri"
SELECT_ROW = "Xodim qatori #"
CONFIRM_RENAME = "Ha, jadvaldagi F.I.O.ni yangilash"
RETURN = "Tuzatishga qaytarish"
FIELDS = (
    ("name", "Xodimning familiyasi, ismi va otasining ismini yozing.", "text"),
    ("region", "B · Xodim hududini tanlang.", "choice"),
    ("court", "C · Xodim ishlaydigan sudni tanlang.", "choice"),
    ("specialty", "D · Sud ixtisosligini tanlang.", "choice"),
    ("study_institution", "O‘quv muassasasi nomini yozing.", "text"),
    ("study_entry_year", "O‘qishga kirgan yilni yozing.", "whole"),
    ("study_year", "Hozirgi kurs raqamini yozing.", "whole"),
    ("study_program", "O‘qish yo‘nalishini yozing.", "text"),
    ("study_institution_type", "Muassasa turini tanlang.", "choice"),
    ("study_recommendation", "Oliy sud tavsiyanomasi asosida kirganmi?", "choice"),
    ("study_recommendation_year", "Tavsiyanoma berilgan yilni yozing.", "whole"),
)
LOG = logging.getLogger(__name__)


def name_key(value):
    return data.norm(convert_person_name(value or ""))


def record_label(record):
    return " · ".join(convert(record.get(key) or "—", "latin") for key in
                      ("name", "court", "specialty", "position", "birth"))


def review_request(store, request_id, admin, *, target=None, updated_name=None, note=None):
    """Update the selected staff row and close the request in one transaction."""
    with closing(store.connect()) as db, db:
        db.execute("BEGIN IMMEDIATE")
        request = db.execute("SELECT sender, body FROM study_requests WHERE id=? AND status='pending'",
                             (request_id,)).fetchone()
        if not request:
            raise ValueError("Ariza topilmadi yoki avval ko‘rib chiqilgan.")
        sender, body = request
        if note is None:
            if target is None:
                raise ValueError("Xodimning mavjud yozuvini tanlang.")
            key, previous = target
            row = db.execute("SELECT body FROM records WHERE id=?", (key,)).fetchone()
            if not row or json.loads(row[0]) != previous or data.vacant(previous):
                raise ValueError("Xodim yozuvi o‘zgargan. Arizani qayta oching.")
            values = json.loads(body)
            refreshed = previous | {field[0]: values[field[0]] for field in data.STUDY_FIELDS
                                    if field[0] in values}
            if values["study_recommendation"] == "Йўқ":
                refreshed.pop("study_recommendation_year", None)
            if updated_name is not None:
                refreshed["name"] = updated_name
            db.execute("UPDATE records SET body=? WHERE id=?", (json.dumps(refreshed, ensure_ascii=False), key))
        db.execute("UPDATE study_requests SET status=?, note=?, reviewer=? WHERE id=?",
                   ("returned" if note is not None else "approved", note, admin, request_id))
        return sender


class StudyRequests:
    def __init__(self, store, admin):
        self.store = store
        self.admin = admin
        self.drafts = {}
        self.reviews = {}
        self.main_bot = None
        self.desk_bot = None
        self.desk_username = None

    def allowed(self, uid):
        with closing(self.store.connect()) as db:
            return uid == self.admin or db.execute("SELECT 1 FROM study_submitters WHERE id=?", (uid,)).fetchone()

    async def notify(self, message, target, text, *, desk=False):
        bot = self.desk_bot if desk else message.bot
        if bot is None:
            return
        try:
            await bot.send_message(target, text)
        except TelegramAPIError:
            LOG.warning("Study request notification failed")

    async def notify_admin(self, message, text, label):
        try:
            await (self.main_bot or message.bot).send_message(self.admin, text, reply_markup=keys([label, QUEUE]))
        except TelegramAPIError:
            LOG.warning("Study request admin notification failed")

    def summary(self, values):
        return "\n".join(f"{label}: {convert(str(values[key]), 'latin')}" for key, label in
                          [("name", "Xodim"), ("region", "Hudud"), ("court", "Sud"), ("specialty", "Sud ixtisosligi"), *((key, title) for key, title, _, _ in data.STUDY_FIELDS)]
                          if key in values)

    async def prompt(self, message, draft):
        index, values = draft
        if index == len(FIELDS):
            await message.answer(self.summary(values), reply_markup=keys([SEND, CANCEL]))
            return
        key, prompt, kind = FIELDS[index]
        choices = [convert(value, "latin") for value in data.options(key, values, [])] if kind == "choice" else []
        await message.answer(prompt, reply_markup=keys([*choices, CANCEL]))

    def matches(self, values, records):
        court = data.norm(values.get("court"))
        region = data.norm(values.get("region"))
        # Legacy requests stored a free-text court name.
        if not region and court == data.norm("Самарқанд вилоят суди"):
            court = data.norm("Самарқанд В.С")
        specialty = data.norm(values.get("specialty"))
        name = name_key(values["name"])
        return [(key, record) for key, record in records
                if not data.vacant(record) and name_key(record.get("name")) == name
                and data.norm(record.get("court")) == court
                and (not region or data.norm(record.get("region")) == region)
                and (not specialty or data.norm(record.get("specialty")) == specialty)]

    def show_candidates(self, state, query):
        key_name = name_key(query)
        matches = []
        for key, record in self.store.records():
            candidate = name_key(record.get("name"))
            if data.vacant(record) or not candidate:
                continue
            score = 1 if key_name in candidate else SequenceMatcher(None, key_name, candidate).ratio()
            if score >= 0.78:
                matches.append((score, key, record))
        matches.sort(key=lambda entry: -entry[0])
        state["matches"] = {key: record for _, key, record in matches[:10]}
        return "\n".join(f"/oqish_tanla {key} · {record_label(record)}"
                         for key, record in state["matches"].items())

    async def open_review(self, message, request_id):
        with closing(self.store.connect()) as db:
            row = db.execute("SELECT sender, body FROM study_requests WHERE id=? AND status='pending'",
                             (request_id,)).fetchone()
        if not row:
            raise ValueError("Ko‘rib chiqiladigan ariza topilmadi.")
        sender, body = row
        values = json.loads(body)
        candidates = self.matches(values, self.store.records())
        state = {"id": request_id, "values": values, "target": candidates[0] if len(candidates) == 1 else None}
        self.reviews[self.admin] = state
        heading = f"Ariza #{request_id} · Yuborgan Telegram ID: {sender}\n{self.summary(values)}"
        if state["target"] is None:
            heading += "\n\n⚠️ TEKSHIRISH KERAK. Aniq bitta mos xodim topilmadi."
        await message.answer(heading)
        await self.review_actions(message, state)

    async def review_actions(self, message, state):
        target = state.get("target")
        if target is None:
            candidates = self.show_candidates(state, state["values"]["name"])
            hint = "Mavjud qatorni topish uchun /oqish_top F.I.O. deb yozing."
            if candidates:
                hint = f"Tekshirish uchun o‘xshash yozuvlar:\n{candidates}\n\n{hint}"
            await message.answer(hint, reply_markup=self.candidate_keyboard(state))
            return
        record = target[1]
        previous = self.summary({key: record[key] for key, *_ in data.STUDY_FIELDS if key in record})
        await message.answer(f"Tanlangan qator: {record_label(record)}\n\nJadvaldagi o‘qish ma’lumotlari:\n"
                             f"{previous or 'Kiritilmagan'}\n\n"
                             "Arizada ism xato bo‘lsa, shu qatorni tanlab o‘qish ma’lumotini tasdiqlang.",
                             reply_markup=keys([APPROVE, RENAME, RETURN, QUEUE, CANCEL]))

    def candidate_keyboard(self, state):
        matches = state["matches"]
        buttons = [f"{SELECT_ROW}{key} · {convert(record['name'], 'latin')[:55]}"
                   for key, record in matches.items()]
        if len(matches) == 1:
            buttons.append(RENAME)
        return keys([*buttons, RETURN, QUEUE, CANCEL])

    async def handle(self, message, uid, text, *, desk=False):
        command, _, arg = text.partition(" ")
        command = command.split("@", 1)[0]
        is_admin = not desk and uid == self.admin
        desk_start = desk and command == "/start"
        if desk_start:
            text = "/start"
        menu = [ENTRY, STATUS, *(getattr(self, "desk_extra", ()) if desk else ())]
        draft_key = (uid, desk)
        if is_admin and (command.startswith("/oqish_") or text in {QUEUE, DESK_LINK, OLD_INVITE} or text.startswith("Ariza #")
                         or uid in self.reviews):
            return await self.admin_action(message, command, arg.strip(), text)
        if text not in {ENTRY, STATUS, "/oqish"} and draft_key not in self.drafts:
            if desk:
                text = "/start"
            elif text != "/start" or is_admin or not self.allowed(uid):
                return False
        if not desk and not self.allowed(uid):
            self.drafts.pop(draft_key, None)
            await message.answer(f"Ariza yuborish ruxsati uchun asosiy adminga Telegram ID raqamingizni bering: {uid}")
            return True
        if text in {"/start", "/oqish", CANCEL}:
            self.drafts.pop(draft_key, None)
            greeting = ("Bot yangilandi. Endi o‘qish arizasini maxsus taklif havolasisiz yuborishingiz mumkin."
                        if desk_start else "O‘qish arizalari")
            await message.answer(greeting, reply_markup=keys(menu))
        elif text == STATUS:
            self.drafts.pop(draft_key, None)
            with closing(self.store.connect()) as db:
                rows = db.execute("SELECT id, status, note FROM study_requests WHERE sender=? ORDER BY id DESC LIMIT 10",
                                  (uid,)).fetchall()
            labels = {"pending": "Tasdiq kutilmoqda", "approved": "Tasdiqlandi", "returned": "Tuzatishga qaytarildi"}
            await message.answer("\n".join(f"#{key} · {labels[status]}" + (f" · {note}" if note else "")
                                            for key, status, note in rows) or "Arizalar yo‘q.",
                                 reply_markup=keys(menu))
        elif text == ENTRY:
            self.drafts[draft_key] = (0, {"study_status": data.STUDY_STATUSES[0], "desk": desk})
            await self.prompt(message, self.drafts[draft_key])
        else:
            index, values = self.drafts[draft_key]
            if index == len(FIELDS):
                if text == SEND:
                    with closing(self.store.connect()) as db, db:
                        request_id = db.execute("INSERT INTO study_requests(sender,body) VALUES (?,?)",
                                                (uid, json.dumps(values, ensure_ascii=False))).lastrowid
                    self.drafts.pop(draft_key)
                    needs_review = len(self.matches(values, self.store.records())) != 1
                    label = f"Ariza #{request_id}" + (" · ⚠️ Tekshirish kerak" if needs_review else "")
                    await self.notify_admin(message, f"Yangi o‘qish arizasi #{request_id}.", label)
                    await message.answer(f"Ariza #{request_id} yuborildi. Tasdiq kutilmoqda.",
                                         reply_markup=keys(menu))
                else:
                    await self.prompt(message, self.drafts[draft_key])
                return True
            key, _, kind = FIELDS[index]
            try:
                value = data.clean_value(key, kind, text, values, [])
                if value is None or (key == "name" and len(value.split()) < 2):
                    raise ValueError("So‘ralgan ma’lumotni to‘liq kiriting.")
                if key == "study_recommendation_year" and value > values["study_entry_year"]:
                    raise ValueError("Tavsiyanoma yili o‘qishga kirgan yildan keyin bo‘lishi mumkin emas.")
            except ValueError as exc:
                await message.answer(str(exc))
                return True
            values[key] = value
            index += 2 if key == "study_recommendation" and value == "Йўқ" else 1
            self.drafts[draft_key] = (index, values)
            await self.prompt(message, self.drafts[draft_key])
        return True

    async def admin_action(self, message, command, arg, text):
        state = self.reviews.get(self.admin)
        try:
            if text in {DESK_LINK, OLD_INVITE} or command == "/oqish_taklif":
                if not self.desk_username:
                    raise ValueError("Desk bot hozir ulanmagan.")
                await message.answer(f"Desk botiga kirish havolasi:\nhttps://t.me/{self.desk_username}")
            elif command in {"/oqish_ruxsat", "/oqish_bekor"}:
                if not arg.isascii() or not arg.isdecimal() or not 0 < int(arg) < 2**63:
                    raise ValueError(f"Foydalanish: {command} TELEGRAM_ID")
                with closing(self.store.connect()) as db, db:
                    sql = ("INSERT OR IGNORE INTO study_submitters(id) VALUES (?)" if command == "/oqish_ruxsat"
                           else "DELETE FROM study_submitters WHERE id=?")
                    db.execute(sql, (int(arg),))
                await message.answer("Ruxsat ro‘yxati yangilandi. Xodim /oqish orqali ariza menyusini ochadi.")
            elif text == QUEUE or command == "/oqish_arizalar":
                self.reviews.pop(self.admin, None)
                with closing(self.store.connect()) as db:
                    rows = db.execute("SELECT id, body FROM study_requests WHERE status='pending' ORDER BY id LIMIT 20").fetchall()
                records = self.store.records()
                labels = [f"Ariza #{key}" + (" · ⚠️ Tekshirish kerak" if len(self.matches(json.loads(body), records)) != 1 else "")
                          for key, body in rows]
                await message.answer("Ko‘rib chiqiladigan arizani tanlang." if rows else "Kutilayotgan arizalar yo‘q.",
                                     reply_markup=keys([*labels, *([DESK_LINK] if self.desk_username else []), "Xodimlar menyusi"]))
            elif command == "/oqish_ariza" or text.startswith("Ariza #"):
                request_id = arg if command == "/oqish_ariza" else text.removeprefix("Ariza #").split()[0]
                await self.open_review(message, int(request_id))
            elif text == "Xodimlar menyusi" or text == "/start":
                self.reviews.pop(self.admin, None)
                return False
            elif text == CANCEL:
                self.reviews.pop(self.admin, None)
                await message.answer("Ariza o‘zgarishsiz qoldi.", reply_markup=keys([QUEUE, "Xodimlar menyusi"]))
            elif state and command == "/oqish_top":
                if len(name_key(arg)) < 2:
                    raise ValueError("F.I.O. yoki uning bir qismini yozing.")
                candidates = self.show_candidates(state, arg)
                await message.answer(candidates or "Mos xodim topilmadi.", reply_markup=self.candidate_keyboard(state))
            elif state and (command == "/oqish_tanla" or text.startswith(SELECT_ROW)):
                key = int(arg if command == "/oqish_tanla" else text.removeprefix(SELECT_ROW).partition(" · ")[0])
                if key not in state.get("matches", {}):
                    raise ValueError("Qidiruv natijasidagi yozuvni tanlang.")
                state["target"] = (key, state["matches"][key])
                state.pop("phase", None)
                await self.review_actions(message, state)
            elif state and text == RENAME:
                if state.get("target") is None:
                    matches = state.get("matches", {})
                    if len(matches) != 1:
                        raise ValueError("Avval mavjud xodim qatorini tanlang.")
                    state["target"] = next(iter(matches.items()))
                state["phase"] = "rename"
                await message.answer(f"Tanlangan qator: {record_label(state['target'][1])}\n\n"
                                     f"Eski F.I.O.: {state['target'][1]['name']}\n"
                                     f"Yangi F.I.O.: {state['values']['name']}",
                                     reply_markup=keys([CONFIRM_RENAME, CANCEL]))
            elif state and text == RETURN:
                state["phase"] = "reason"
                await message.answer("Qaytarish sababini yozing.", reply_markup=keys([CANCEL]))
            elif state and (text == APPROVE or (text == CONFIRM_RENAME and state.get("phase") == "rename")
                            or state.get("phase") == "reason"):
                note = None
                if state.get("phase") == "reason":
                    if not 1 <= len(text.strip()) <= 300:
                        raise ValueError("Sababni 1–300 belgida yozing.")
                    note = text.strip()
                new_name = state["values"]["name"] if text == CONFIRM_RENAME and note is None else None
                sender = review_request(self.store, state["id"], self.admin, target=state["target"],
                                        updated_name=new_name, note=note)
                self.reviews.pop(self.admin, None)
                result = f"Ariza #{state['id']} " + (f"tuzatishga qaytarildi: {note}" if note else "tasdiqlandi.")
                if new_name is not None:
                    result += " Jadvaldagi F.I.O. va o‘qish ma’lumotlari yangilandi."
                await self.notify(message, sender, result, desk=state["values"].get("desk", False))
                await message.answer(result, reply_markup=keys([QUEUE, "Xodimlar menyusi"]))
            else:
                return False
        except (ValueError, OverflowError) as exc:
            await message.answer(str(exc) or "Ariza raqamini tekshiring.")
        return True
