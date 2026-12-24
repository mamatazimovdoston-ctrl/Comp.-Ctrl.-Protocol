import asyncio
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import AsyncMock

from docx import Document

import bot
from objective import review_word
from tests.test_bot import message


def sample_file():
    document = Document()
    document.add_paragraph("Маълумоти: Ўрта-махсус")
    document.add_paragraph("Тамомлаган: 2024 й. Юридик техникумини (кундузги)")
    document.add_paragraph("МЕҲНАТ ФАОЛИЯТИ")
    document.add_paragraph("2020-2020 йй.")
    document.add_paragraph("2021 й.-ҳ.қ.")
    table = document.add_table(rows=3, cols=5)
    table.cell(0, 0).text = "Қариндош-лиги"
    table.cell(1, 0).text = "Онаси"
    table.cell(1, 2).text = "1974 йил, Самарқанд вилояти Пастдарғом тумани"
    table.cell(1, 3).text = "Вақтинча ишсиз"
    payload = BytesIO()
    document.save(payload)
    return payload.getvalue()


def test_personal_check_and_retry(monkeypatch):
    monkeypatch.setattr(bot, "ALLOWED_USER_IDS", {1})
    monkeypatch.setattr(bot, "sessions", {})

    async def run():
        payload = sample_file()
        upload = message(None)
        upload.document = SimpleNamespace(file_name="sample.docx", file_size=len(payload))
        upload.bot = SimpleNamespace(download=AsyncMock(return_value=BytesIO(payload)))
        await bot.handle(upload)
        report = upload.answer.await_args.args[0]
        assert "✅ 1974 йил, Пастдарғом тумани" in report
        assert "20.5-band · Онаси" in report and "✅ Уй бекаси" in report
        assert "15.6-band" in report and "8.6-band" not in report
        assert "3-qatori" not in report
        await bot.handle(message(bot.RECHECK))
        await bot.handle(upload)
        assert upload.answer.await_args.args[0] == report
        await bot.handle(message(bot.HOME_MENU))
        assert not bot.sessions
        await bot.handle(message(bot.CHECK, 2))
        assert not bot.sessions

    asyncio.run(run())


def test_converted_margins_are_advisory():
    _, report = review_word(sample_file(), personal=True, converted=True)
    assert "🟡 1.1 va 16.4-bandlar" in report
    assert "Ma’lumotnoma sahifasi, yuqori hoshiya" not in report
