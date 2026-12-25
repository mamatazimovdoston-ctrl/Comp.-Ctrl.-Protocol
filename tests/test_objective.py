import asyncio
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import AsyncMock

from docx import Document

import bot
from objective import review_word
from objective_rules import check_word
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


def test_sample_career_and_family_formatting():
    doc = Document(BytesIO(sample_file()))
    doc.paragraphs[3].text = "2018-2021 йй.\nТуман адлия бошқармасининг иш юритувчиси"
    doc.paragraphs[4].text = "2021 й.-ҳ.қ.\nТуман адлия бошқармасининг бош маслаҳатчиси"
    heading = doc.add_paragraph()
    heading.add_run("Алиев Али Валиевич")
    heading.add_run("нинг яқин қариндошлари ҳақида").bold = False
    kin = doc.tables[0].cell(1, 0)
    kin.text = "Қайнсинглиси"

    def relevant_rules():
        return {issue.split("-band")[0] for issue in check_word(doc)[0]
                if issue.startswith(("15.4-", "16.5-", "17.3-"))}

    assert relevant_rules() == {"15.4", "16.5", "17.3"}
    doc.paragraphs[4].text = "2021 й.-ҳ.қ.\nВилоят адлия бошқармасининг бош маслаҳатчиси"
    heading.style.font.bold = True
    for text in ("Қайнсинг-лиси", "Қайнсинг-\nлиси"):
        kin.text = text
        assert not relevant_rules()
    heading.runs[1].bold = True
    assert relevant_rules() == {"16.5"}
