"""Study requests with restricted submission and explicit review."""
import json
import logging
from difflib import SequenceMatcher
import time
from hashlib import sha256
from secrets import token_urlsafe
from contextlib import closing

from aiogram.exceptions import TelegramAPIError

import staff_data as data
from staff_menu import keys
from transliteration import convert, convert_person_name

ENTRY = "O‘qish ma’lumotini yuborish"
QUEUE = "O‘qish arizalari"
STATUS = "Arizalarim"
CANCEL = "Bekor qilish"
INVITE = "Desk botga taklif havolasi"
SEND = "Adminga yuborish"
APPROVE = "O‘qish ma’lumotini tasdiqlash"
RENAME = "Jadvaldagi F.I.O.ni yangilash"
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

    def create_invite(self):
        token = token_urlsafe(24)
        digest = sha256(token.encode()).hexdigest()
        now = int(time.time())
        with closing(self.store.connect()) as db, db:
            db.execute("DELETE FROM desk_invites WHERE expires <= ?", (now,))
            db.execute("INSERT INTO desk_invites VALUES (?, ?)", (digest, now + 86400))
        return f"https://t.me/{self.desk_username}?start=desk_{token}"

    def redeem_invite(self, token, uid):
        digest = sha256(token.encode()).hexdigest()
        with closing(self.store.connect()) as db, db:
            if not db.execute("DELETE FROM desk_invites WHERE digest=? AND expires>?",
                              (digest, int(time.time()))).rowcount:
                return False
            db.execute("INSERT OR IGNORE INTO study_submitters(id) VALUES (?)", (uid,))
            return True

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
            await message.answer(hint,
                                 reply_markup=keys([RETURN, QUEUE, CANCEL]))
            return
        record = target[1]
        previous = self.summary({key: record[key] for key, *_ in data.STUDY_FIELDS if key in record})
        await message.answer(f"Tanlangan qator: {record_label(record)}\n\nJadvaldagi o‘qish ma’lumotlari:\n"
                             f"{previous or 'Kiritilmagan'}\n\n"
                             "Arizada ism xato bo‘lsa, shu qatorni tanlab o‘qish ma’lumotini tasdiqlang.",
                             reply_markup=keys([APPROVE, RENAME, RETURN, QUEUE, CANCEL]))

    async def handle(self, message, uid, text, *, desk=False):
        command, _, arg = text.partition(" ")
        command = command.split("@", 1)[0]
        is_admin = not desk and uid == self.admin
        if desk and command == "/start":
            if arg.startswith("desk_") and not self.allowed(uid):
                if not self.redeem_invite(arg.removeprefix("desk_"), uid):
                    await message.answer("Taklif havolasi ishlatilgan yoki muddati tugagan. Admindan yangisini oling.")
                    return True
            text = "/start"
        draft_key = (uid, desk)
        if is_admin and (command.startswith("/oqish_") or text in {QUEUE, INVITE} or text.startswith("Ariza #")
                         or uid in self.reviews):
            return await self.admin_action(message, command, arg.strip(), text)
        if text not in {ENTRY, STATUS, "/oqish"} and draft_key not in self.drafts:
            if desk:
                text = "/start"
            elif text != "/start" or is_admin or not self.allowed(uid):
                return False
        if not self.allowed(uid):
            self.drafts.pop(draft_key, None)
            if desk:
                await message.answer("Desk botiga kirish uchun asosiy admin yuborgan taklif havolasini oching.")
                return True
            await message.answer(f"Ariza yuborish ruxsati uchun asosiy adminga Telegram ID raqamingizni bering: {uid}")
            return True
        if text in {"/start", "/oqish", CANCEL}:
            self.drafts.pop(draft_key, None)
            await message.answer("O‘qish arizalari", reply_markup=keys([ENTRY, STATUS]))
        elif text == STATUS:
            self.drafts.pop(draft_key, None)
            with closing(self.store.connect()) as db:
                rows = db.execute("SELECT id, status, note FROM study_requests WHERE sender=? ORDER BY id DESC LIMIT 10",
                                  (uid,)).fetchall()
            labels = {"pending": "Tasdiq kutilmoqda", "approved": "Tasdiqlandi", "returned": "Tuzatishga qaytarildi"}
            await message.answer("\n".join(f"#{key} · {labels[status]}" + (f" · {note}" if note else "")
                                            for key, status, note in rows) or "Arizalar yo‘q.",
                                 reply_markup=keys([ENTRY, STATUS]))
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
                                         reply_markup=keys([ENTRY, STATUS]))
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
            if text == INVITE or command == "/oqish_taklif":
                if not self.desk_username:
                    raise ValueError("Desk bot hozir ulanmagan.")
                link = self.create_invite()
                await message.answer(f"Devonxona mudiriga yuboring. Havola bir marta ishlaydi, muddati 24 soat.\n{link}")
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
                                     reply_markup=keys([*labels, *([INVITE] if self.desk_username else []), "Xodimlar menyusi"]))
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
                await message.answer(self.show_candidates(state, arg) or "Mos xodim topilmadi.")
            elif state and command == "/oqish_tanla":
                key = int(arg)
                if key not in state.get("matches", {}):
                    raise ValueError("Qidiruv natijasidagi yozuvni tanlang.")
                state["target"] = (key, state["matches"][key])
                state.pop("phase", None)
                await self.review_actions(message, state)
            elif state and text == RENAME:
                if state.get("target") is None:
                    raise ValueError("Avval mavjud xodim qatorini tanlang.")
                state["phase"] = "rename"
                await message.answer(f"Eski F.I.O.: {state['target'][1]['name']}\n"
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
                await self.notify(message, sender, result, desk=state["values"].get("desk", False))
                await message.answer(result, reply_markup=keys([QUEUE, "Xodimlar menyusi"]))
            else:
                return False
        except (ValueError, OverflowError) as exc:
            await message.answer(str(exc) or "Ariza raqamini tekshiring.")
        return True
