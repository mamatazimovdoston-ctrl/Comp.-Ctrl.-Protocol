import asyncio
from datetime import date
from decimal import Decimal
from io import BytesIO
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook

import staff_data as data
from staff_menu import NEW, SAVE, StaffMenu


def records():
    active = dict(region="Самарқанд", court="Самарқанд В.С", specialty="Жиноят",
                  name="Sinov Xodim", position=data.CATALOG["position"][0], kind=data.CATALOG["kind"][0],
                  rate="1", birth="1996-12-11", gender="Аёл", nationality="Ўзбек",
                  education=data.CATALOG["education"][0], phones="+998900000000")
    vacant = {key: active[key] for key in data.CORE}
    vacant["rate"] = "Вакант (0,25)"
    return active, vacant


def test_persistence_and_export_import(tmp_path):
    staff = data.StaffStore(tmp_path / "staff.sqlite3")
    active, vacant = records()
    field = dict(key="custom_schedule", label="Ish jadvali", type="choice", required=False,
                 choices=["Smenali", "To‘liq"], report=True)
    staff.add_field(field)
    active[field["key"]] = "Smenali"
    assert staff.import_rows([active, vacant, active]) == 2
    staff = data.StaffStore(tmp_path / "staff.sqlite3")
    assert len(staff.records()) == 2
    workbook = data.export_xlsx([value for _, value in staff.records()], staff.custom())
    exported = load_workbook(BytesIO(workbook))
    assert exported.sheetnames == ["РЎЙХАТ", *[report[0] for report in data.REPORTS], "база"]
    assert exported["РЎЙХАТ"]["T8"].value == "+998900000000"
    assert exported["база"].sheet_state == "hidden"
    exported.close()
    candidates, errors, count, unknown = data.read_import(workbook, staff.custom(), [])
    assert candidates == [active, vacant]
    assert not errors and not count and not unknown
    assert staff.import_rows(candidates) == 0


def test_report_dimensions_counts_and_age():
    active, vacant = records()
    second = active | {"name": "Ikkinchi xodim", "birth": "1995-12-11", "specialty": "ВС Бўлим"}
    rows = [active, vacant, second]
    on = date(2026, 12, 11)
    assert [sum(count for _, count in data.calculate(rows, i, on=on)) for i in range(8)] == [
        2, 1, 2, 2, 2, 2, Decimal("0.25"), Decimal("0.25")]
    groups = {values[1] for values, _ in data.calculate(rows, 5, on=on)}
    assert groups == {"30 yoshgacha (30 ham kiradi)", "31 yoshdan boshlab"}


def test_import_aliases_bad_rows_and_literal_text():
    active, _ = records()
    book = Workbook()
    sheet = book.active
    sheet.append(["Lavozim", "Hudud", "Sud nomi", "Stavka", "Sud ixtisosligi",
                  "Ф.И.О.", "Дата рождения", "Xodim turi", "Boshqa ustun"])
    values = [active["position"], "Samarqand", active["court"], "1,0", active["specialty"],
              active["name"], "11.12.1996", active["kind"]]
    sheet.append(values)
    sheet.append(values)
    values[6] = "41.12.1996"
    sheet.append(values)
    stream = BytesIO()
    book.save(stream)
    rows, errors, count, unknown = data.read_import(stream.getvalue(), [], [])
    assert len(rows) == 1 and count == 2
    assert "takror" in errors[0] and "sanani" in errors[1]
    assert unknown == ["Boshqa ustun"]
    safe = data.export_xlsx([active | {"name": "=1+2"}], [])
    output = load_workbook(BytesIO(safe))
    assert output.active["E8"].data_type == "s"


def test_bot_staff_entry_edit_save(tmp_path):
    async def run():
        staff = data.StaffStore(tmp_path / "staff.sqlite3")
        menu = StaffMenu(staff)
        sent = []

        async def answer(text, **kwargs):
            sent.append((text, kwargs))

        message = SimpleNamespace(answer=answer, from_user=SimpleNamespace(id=9), text="")
        await menu.open(message, 9)
        message.text = NEW
        await menu.handle(message, 9)
        session = menu.sessions[9]
        # Select the workbook's Samarqand region via the same paged keyboard as Telegram.
        selected = next(label for label, value in session.choices.items() if value == "Самарқанд")
        message.text = selected
        await menu.handle(message, 9)
        assert session.record["region"] == "Самарқанд"
        assert set(session.choices.values()) <= set(data.options("court", session.record, []))
        session.record, _ = records()
        await menu.review(message, session)
        message.text = SAVE
        await menu.handle(message, 9)
        assert staff.records()[0][1]["name"] == "Sinov Xodim"
        assert sent[-1][0] == "Xodimlar boshqaruvi"

    asyncio.run(run())
