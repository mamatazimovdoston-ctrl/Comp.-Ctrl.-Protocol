import asyncio
from datetime import date
from decimal import Decimal
from io import BytesIO
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook

import staff_data as data
from staff_menu import NEW, SAVE, SCRIPT_CHOICES, LocalizedMessage, StaffMenu
from transliteration import convert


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
    assert staff.import_rows([active, vacant]) == 2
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
    audit = []
    rows, errors, count, unknown = data.read_import(stream.getvalue(), [], [], audit)
    assert len(rows) == 2 and count == 1
    assert "sanani" in errors[0] and "Qabul qilinmadi" in audit[-1][-1]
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
        message.text = next(label for label, script in SCRIPT_CHOICES.items() if script == "cyrillic")
        await menu.handle(message, 9)
        assert sent[-1][0] == convert("Xodimlar boshqaruvi", "cyrillic")
        message.text = convert(NEW, "cyrillic")
        await menu.handle(message, 9)
        session = menu.sessions[9]
        # Select the workbook's Samarqand region via the same paged keyboard as Telegram.
        selected = next(label for label, value in session.choices.items() if value == "Самарқанд")
        message.text = selected
        await menu.handle(message, 9)
        assert session.record["region"] == "Самарқанд"
        assert set(session.choices.values()) <= set(data.options("court", session.record, []))
        session.record, _ = records()
        await menu.review(LocalizedMessage(message, session), session)
        message.text = convert(SAVE, "cyrillic")
        await menu.handle(message, 9)
        assert staff.records()[0][1]["name"] == "Sinov Xodim"
        assert sent[-1][0] == convert("Xodimlar boshqaruvi", "cyrillic")

    asyncio.run(run())


def test_reimport_recovers_identical_vacancies_without_adding_rows_twice(tmp_path):
    active, vacant = records()
    staff = data.StaffStore(tmp_path / "staff.sqlite3")
    staff.import_rows([active, vacant])
    source = data.export_xlsx([active, active, vacant, vacant], [])
    audit, valid = [], []
    pending, issues, invalid, _ = data.read_import(source, [], [active, vacant], audit, valid)
    assert len(pending) == 2 and not issues and not invalid
    assert [item[-1] for item in audit] == ["Botda mavjud", "Importga tayyor"] * 2
    assert staff.import_rows(valid) == 2
    assert staff.import_rows(valid) == 0
    assert sum(value for _, value in data.calculate([r for _, r in staff.records()], 6)) == Decimal("0.50")


def test_export_script_preserves_numbers_and_allows_reimport():
    active, _ = records()
    for script in ("latin", "cyrillic", "new_latin"):
        output = data.export_xlsx([active], [], script=script)
        book = load_workbook(BytesIO(output))
        assert book.sheetnames[0] == convert("РЎЙХАТ", script)
        assert book.active["T8"].value == active["phones"]
        assert book.active["J8"].value == 1
        rows, _, errors, _ = data.read_import(output, [], [])
        assert len(rows) == 1 and errors == 0


def test_review_resolves_three_unlisted_values_and_does_not_reopen(tmp_path):
    active, _ = records()
    staff = data.StaffStore(tmp_path / "staff.sqlite3")
    staff.import_rows([active | {"name": f"Sinov {index}"} for index in range(367)])
    source = data.export_xlsx([
        active | {"position": "Yangi lavozim", "rate": "0.25"},
        active | {"position": "Yangi lavozim", "rate": "0.5"},
        active | {"gender": "Ayol xodim"},
    ], [])
    pending = []
    ready, _, invalid, _ = data.read_import(source, [], [], reviews=pending)
    assert not ready and invalid == 3
    staff.queue_reviews(pending)
    staff.queue_reviews(pending)
    queue = staff.review_items(pending_only=True)
    assert len(queue) == 3
    assert not [r for _, row, _ in queue for r in row["errors"] if r not in {"position", "gender"}]
    for key, row, _ in queue:
        raw = row["raw"].copy()
        if "gender" in row["errors"]:
            raw["gender"] = "Аёл"
        assert staff.resolve_review(key, raw)
        assert not staff.resolve_review(key, raw)
    staff = data.StaffStore(tmp_path / "staff.sqlite3")
    assert not staff.review_items(pending_only=True)
    assert sum(count for _, count in data.calculate([r for _, r in staff.records()], 0)) == 370
    assert sorted(r["rate"] for _, r in staff.records()[-3:]) == ["0.25", "0.5", "1"]
    assert data.read_import(source, [], [], resolved={key: record for key, _, record in staff.review_items()})[:3] == ([], [], 0)


def test_review_opens_next_row_from_localized_keyboard(tmp_path):
    from staff_menu import NEEDS_REVIEW, REVIEW_ACCEPT

    async def run():
        store = data.StaffStore(tmp_path / "staff.sqlite3")
        active, _ = records()
        store.queue_reviews([
            ("first", {"row": 17, "raw": active | {"position": "Yangi lavozim"}}),
            ("next", {"row": 18, "raw": active | {"name": "Синов\u200e Ходим", "position": "Yangi lavozim"}}),
        ])
        sent = []

        async def answer(text, **kwargs):
            sent.append((text, kwargs))

        message = SimpleNamespace(answer=answer, from_user=SimpleNamespace(id=9), text="")
        menu = StaffMenu(store)
        await menu.main(message, 9, "cyrillic")

        async def press(label):
            message.text = label
            await menu.handle(message, 9)

        await press(convert(NEEDS_REVIEW, "cyrillic"))
        await press(sent[-1][1]["reply_markup"].keyboard[0][0].text)
        await press(convert(REVIEW_ACCEPT, "cyrillic"))
        assert len(store.review_items(pending_only=True)) == 1
        next_button = sent[-1][1]["reply_markup"].keyboard[0][0].text
        await press(next_button + "\u200e ")
        assert menu.sessions[9].review_row == 18
        assert "18-қатор" in sent[-1][0]
        assert len(store.records()) == 1

    asyncio.run(run())


def test_approved_position_is_available_for_import_export_and_reports(tmp_path):
    active, _ = records()
    store = data.StaffStore(tmp_path / "staff.sqlite3")
    title = "Birinchi bo‘lim boshlig‘i"
    store.queue_reviews([("new-title", {"row": 17, "raw": active | {"position": title}})])
    assert store.resolve_review("new-title", active | {"position": title})
    store = data.StaffStore(tmp_path / "staff.sqlite3")
    positions = store.positions()
    assert positions == ["АКТ Бош мутахассиси", title]
    assert title in data.options("position", {}, [], positions)
    second = active | {"position": title, "name": "Yangi Sinov"}
    workbook = data.export_xlsx([second], [], script="cyrillic", positions=positions)
    parsed, _, errors, _ = data.read_import(workbook, [], [], positions=positions)
    assert errors == 0 and parsed[0]["position"] == title
    book = load_workbook(BytesIO(workbook))
    translated_title = convert(title, "cyrillic")
    rule = next(rule for rule in book.active.data_validations.dataValidation if "F8" in rule)
    source_name = book.defined_names[rule.formula1]
    tab, address = next(source_name.destinations)
    assert translated_title in {cell.value for row in book[tab][address] for cell in row}
    report = book[data.REPORTS[0][0]]
    assert report["C12"].data_type == "f"
    other = next(cell for cell in report[5] if cell.value == "Бошқа")
    assert report.cell(7, other.column).value.startswith("=MAX(0,")


def test_vakant_2_shows_samarkand_interdistrict_economic_court(tmp_path):
    active, vacant = records()
    court = data.SAMARKAND_ECONOMIC_COURT
    specialty = data.SAMARKAND_ECONOMIC_SPECIALTY
    on = date(2026, 12, 11)
    assigned = active | {"court": court, "specialty": specialty}
    quarter = vacant | {"court": court, "specialty": specialty}
    half = quarter | {"rate": "Вакант (0,50)"}
    other = assigned | {"position": data.CATALOG["position"][1]}
    criminal = vacant | {"court": court}
    filters = {"court": court, "specialty": specialty}
    entries = data.calculate([assigned, quarter, half, other, criminal], 7, filters, on=on)
    assert [key[1] for key, _ in entries] == [court] * 2
    assert {key[-1]: total for key, total in entries} == {
        assigned["position"]: Decimal("0.75"), other["position"]: Decimal(0),
    }
    assert data.calculate([assigned], 7, filters, on=on)[0][1] == 0
    assert data.calculate([criminal], 7, {"specialty": criminal["specialty"]}, on=on)[0][0][1] == court
    assert data.calculate([quarter], 7, filters, on=date(2025, 12, 31))[0][0][1] == court
    excel = load_workbook(BytesIO(data.export_xlsx([assigned, quarter, half], [], report=7, filters=filters)))
    assert excel.active["B36"].value == "Самарқанд т.с"
    assert excel.active["D36"].data_type == "f"

def test_export_retains_template_layout_and_editing_rules(tmp_path):
    active, vacant = records()
    store = data.StaffStore(tmp_path / "staff.sqlite3")
    store.import_rows([active, vacant])
    key, record = store.records()[0]
    store.save(record | {"name": "Tahrirlangan xodim"}, key)
    assert store.delete(store.records()[1][0])
    assert not store.delete(9999)
    binary = data.export_xlsx([record for _, record in store.records()], [])
    book = load_workbook(BytesIO(binary))
    template = load_workbook(data.TEMPLATE)
    register = book.worksheets[0]
    assert register["E8"].value == "Tahrirlangan xodim"
    assert register["J9"].value is None
    assert register.protection.sheet and book.security.lockStructure
    assert not register.protection.autoFilter
    assert register.auto_filter.ref == "A7:AK5048"
    assert register.auto_filter.ref.startswith("A7:")
    rules = register.conditional_formatting[f"E8:E{data.REGISTER_LAST_ROW}"]
    assert rules[0].formula == [f'AND($E8<>"",COUNTIF($E$8:$E${data.REGISTER_LAST_ROW},$E8)>1)']
    assert not register["E213"].protection.locked

    assert all(tab.protection.sheet for tab in book.worksheets[1:])
    for i, (tab, original) in enumerate(zip(book, template)):
        if i == 2:
            continue
        expected = {str(region) for region in original.merged_cells.ranges}
        if i == 0:
            expected.update(("AA6:AC6", "AD2:AK2"))
        assert {str(region) for region in tab.merged_cells.ranges} == expected
    assert register["X212"].value.startswith("=IF(") and "#REF!" not in register["X212"].value
    assert book["Ёши"]["F6"].data_type == "f"
    assert book.calculation.calcMode == "auto"


def test_staff_menu_delete_requires_confirmation(tmp_path):
    from staff_menu import CONFIRM_DELETE, DELETE_RECORD, KEEP_RECORD, LIST

    async def run():
        store = data.StaffStore(tmp_path / "staff.sqlite3")
        store.import_rows(list(records()))
        menu = StaffMenu(store)
        sent = []

        async def answer(text, **kwargs):
            sent.append((text, kwargs))

        message = SimpleNamespace(answer=answer, from_user=SimpleNamespace(id=1), text="")
        await menu.main(message, 1, "cyrillic")

        async def press(label):
            message.text = convert(label, "cyrillic")
            await menu.handle(message, 1)

        await press(LIST)
        first = sent[-1][1]["reply_markup"].keyboard[0][0].text
        await press(first)
        await press(DELETE_RECORD)
        assert len(store.records()) == 2
        await press(KEEP_RECORD)
        assert len(store.records()) == 2
        await press(DELETE_RECORD)
        await press(CONFIRM_DELETE)
        assert len(store.records()) == 1
        assert data.vacant(store.records()[0][1])

    asyncio.run(run())


def test_dynamic_positions_and_export_layout(tmp_path):
    store = data.StaffStore(tmp_path / "staff.sqlite3")
    store.add_position("Katta mutaxassis")
    assert "АКТ Бош мутахассиси" in store.positions()
    store.edit_layout(1, "nom Shtat hisoboti")
    store.edit_layout(1, "ustun B 24")
    store.edit_layout(2, "qator 7 och")
    store.edit_layout(3, "yashir")
    active, vacancy = records()
    new = active | {"position": "АКТ Бош мутахассиси", "specialty": "ВС Бўлим"}
    only_vacant = vacancy | {"position": "Katta mutaxassis", "specialty": "ВС Бўлим"}
    out = data.export_xlsx([new, only_vacant], [], script="cyrillic",
                          positions=store.positions(), layout=store.layout())
    book = load_workbook(BytesIO(out))
    tab = book["Штат ҳисоботи"]
    region = book["Вилоят бўлим ходим сони"]
    assert tab.column_dimensions["B"].width == 24
    assert book["Жинси"].sheet_state == "hidden"
    assert tab.row_dimensions[7].hidden and not tab.row_dimensions[10].hidden
    assert not region.row_dimensions[7].hidden
    for title in ("Бош мутахассис", "Катта мутахассис"):
        header = next(c for c in tab[5] if c.value == title)
        assert "COUNTIFS" in tab.cell(10, header.column + 3).value
        assert not tab.column_dimensions[header.column_letter].hidden
    assert "COUNTIFS" in region["G7"].value
    vacancy_tab = book["Вакант (2)"]
    assert vacancy_tab.row_dimensions[37].hidden
    assert book.security.lockStructure and all(sheet.protection.sheet for sheet in book)


def test_roster_uses_requested_regional_court_and_position_order():
    active, _ = records()
    def item(name, court, specialty, position):
        return active | dict(name=name, court=court, specialty=specialty, position=position)
    rows = [
        item("Iqtisodiy", "Самарқанд т.с", "Иқтисодий", "Девонхона мудири"),
        item("Fuqarolik Jomboy", "Жомбой т.с", "Фуқаролик", "Архив мудири"),
        item("Jinoyat haydovchi", "Самарқанд ш.с", "Жиноят", "Хайдовчи"),
        item("Viloyat arxiv", "Самарқанд В.С", "ВС Бўлим", "Архив мудири"),
        item("Jinoyat Qoshrabot", "Қўшработ т.с", "Жиноят", "Фаррош"),
        item("Viloyat birinchi", "Самарқанд В.С", "ВС Бўлим", "Биринчи бўлим бошлиғи"),
        item("Fuqarolik Ishtixon", "Иштихон т.с", "Фуқаролик", "Архив мудири"),
        item("Jinoyat kadr", "Самарқанд ш.с", "Жиноят", "Кадр Бош консультант"),
        item("Viloyat kadr", "Самарқанд В.С", "ВС Бўлим", "Кадр Бош консультант"),
        item("Jinoyat Narpay", "Нарпай т.с", "Жиноят", "Фаррош"),
    ]
    expected = ["Viloyat kadr", "Viloyat birinchi", "Viloyat arxiv", "Jinoyat haydovchi",
                "Jinoyat kadr", "Jinoyat Qoshrabot", "Jinoyat Narpay",
                "Fuqarolik Ishtixon", "Fuqarolik Jomboy", "Iqtisodiy"]
    assert [row["name"] for row in sorted(rows, key=data.roster_order)] == expected
    book = load_workbook(BytesIO(data.export_xlsx(rows, [])))
    assert [book.active.cell(i, 5).value for i in range(8, 18)] == expected


def test_position_reports_follow_roster_order():
    active, vacant = records()
    titles = ("Кадр Бош консультант", "Биринчи бўлим бошлиғи", "Девонхона мудири",
              "Катта мутахассис", "Архив мудири")
    regional = {"court": "Самарқанд В.С", "specialty": "ВС Бўлим"}
    rows = [record | {"position": title, "name": f"Test {index}"} | where
            for index, title in enumerate(reversed(titles))
            for record, where in ((active, regional), (vacant, {}))]
    binary = data.export_xlsx(rows, [], positions=titles)
    book = load_workbook(BytesIO(binary))
    for index in (1, 7, 8):
        tab = book.worksheets[index]
        expected = titles[1:] if index != 1 else ("Бўлим бошлиғи", *titles[2:])
        columns = [next(cell.column for cell in tab[5] if cell.value == title)
                   for title in expected]
        assert columns == sorted(columns)
        row = {1: 10, 2: 7, 7: 7, 8: 7}[index]
        for col in columns:
            assert tab.cell(row, col).data_type == "f"
            assert not tab.column_dimensions[tab.cell(5, col).column_letter].hidden



def test_district_positions_and_appointment_dates_in_roster():
    active, _ = records()
    titles = ("Девонхона мудири", "Архив мудири", "Архивариус", "Судья ёрдамчиси",
              "Тизимни бошқариш мухандиси", "Бино ишчиси", "Хайдовчи", "Фаррош",
              "Боғбон", "Ховли супурувчи", "Иситиш тизими оператори")
    district = [active | {"court": "Самарқанд ш.с", "position": title, "name": title} for title in titles]
    regional = active | {"court": "Самарқанд В.С", "specialty": "Жиноят", "position": "Судья катта ёрдамчиси"}
    older = district[3] | {"name": "District older", "appointed": "2019-03-02"}
    newer = district[3] | {"name": "District newer", "appointed": "2022-01-01"}
    rows = list(reversed(district)) + [
        newer, regional | {"name": "Regional newer", "appointed": "2024-01-01"},
        regional | {"name": "Regional older", "appointed": "2018-02-01"},
        regional | {"name": "Regional civil", "appointed": "2017-01-01", "specialty": "Фуқаролик"},
        older,
    ]
    expected = ["Regional older", "Regional newer", "Regional civil", *titles[:3],
                "District older", "District newer", *titles[3:]]
    assert [record["name"] for record in sorted(rows, key=data.roster_order)] == expected
    book = load_workbook(BytesIO(data.export_xlsx(rows, [])))
    assert [book.active.cell(i, 5).value for i in range(8, 8 + len(rows))] == expected


def test_reports_open_as_images_and_download_selected_report(tmp_path, monkeypatch):
    import staff_menu

    rendered = []
    def render(workbook, *, single_page):
        assert single_page
        book = load_workbook(BytesIO(workbook))
        rendered.append(book.active.title)
        assert [sheet.title for sheet in book if sheet.sheet_state == "visible"] == [book.active.title]
        assert book.active.print_area and book.active.page_setup.fitToWidth == 1
        return b"png", b"pdf", b"photo"

    monkeypatch.setattr(staff_menu, "render_report", render)

    async def run():
        store = data.StaffStore(tmp_path / "staff.sqlite3")
        store.import_rows([records()[0]])
        menu = StaffMenu(store)
        replies = []

        async def answer(text, **kwargs):
            replies.append(text)

        async def receive_file(file):
            replies.append(file)

        message = SimpleNamespace(text="", answer=answer, answer_photo=receive_file,
                                  answer_document=receive_file)
        await menu.main(message, 9, "cyrillic")
        for command in ("Hisobotlar", "1. Xodimlar soni", "PNG yuklash", "PDF yuklash",
                        "Hisobotlar", "2. Viloyat bo‘limi xodimlari soni"):
            message.text = convert(command, "cyrillic")
            await menu.handle(message, 9)
        assert rendered == [data.REPORTS[i][0] for i in (0, 1)]
        assert [item.data for item in replies if not isinstance(item, str)] == [b"photo", b"png", b"pdf", b"photo"]

    asyncio.run(run())


def test_import_recovers_duplicate_rate_that_shifted_employee_fields():
    active, _ = records()
    active |= {"gender": "Эркак", "nationality": "Ўзбек", "rank": "Даражаси йўқ", "card": "ЙЎҚ"}
    book = load_workbook(BytesIO(data.export_xlsx([active], [])))
    sheet = book.active
    for column in range(19, 10, -1):
        sheet.cell(8, column).value = sheet.cell(8, column - 1).value
    sheet["K8"] = sheet["J8"].value
    stream = BytesIO()
    book.save(stream)

    rows, issues, invalid, _ = data.read_import(stream.getvalue(), [], [])
    assert not issues and invalid == 0
    assert rows == [active]
    assert data.read_import(stream.getvalue(), [], rows)[:3] == ([], [], 0)

    sheet["K8"] = 0.5
    stream = BytesIO()
    book.save(stream)
    assert data.read_import(stream.getvalue(), [], [])[2] == 1


def test_staff_count_and_vacancy_columns_follow_custom_report_order():
    active, vacant = records()
    titles = (
        "Малака ҳайъати котиби", "Биринчи бўлим бошлиғи", "Девонхона мудири",
        "Катта консультант", "Бош мутахассис", "Катта мутахассис",
        "Судья катта ёрдамчиси", "Судья ёрдамчиси", "Архив мудири", "Архивариус",
        "Тизимни бошқариш мухандиси", "Иш юритувчи", "Хўжалик мудири", "Бино ишчиси",
        "Хайдовчи", "Фаррош", "Ховли супурувчи", "Боғбон", "Иситиш тизими оператори",
    )
    rows = [record | {"court": "Самарқанд ш.с", "position": title}
            for title in reversed(("Кадр Бош консультант", *titles))
            for record in (active, vacant)]
    book = load_workbook(BytesIO(data.export_xlsx(rows, [], positions=titles)))
    for index, first, total in ((1, "Бош консультант", 12),
                                (7, "Кадр Бош консультант", 11),
                                (8, "Кадр Бош консультант", 43)):
        sheet = book.worksheets[index]
        expected = (first, *titles)
        if index == 1:
            expected = ("Бўлим бошлиғи", first, titles[4], titles[0], *titles[2:4], *titles[5:])
        ranks = [data.norm(name) for name in expected]
        visible = [cell for cell in sheet[5] if isinstance(cell.value, str)
                   and not sheet.column_dimensions[cell.column_letter].hidden
                   and data.norm(cell.value) in ranks]
        assert [data.norm(cell.value) for cell in visible] == ranks
        assert all(sheet.cell(total, cell.column).data_type == "f" for cell in visible)


def test_staff_exports_correct_name_transliteration_and_reimport():
    active, _ = records()
    examples = {
        "Нуруллоевич Рузибоев Турсунболтаев": (
            "Nurulloyevich Ruziboyev Tursunboltayev", "Nurulloyeviç Ruziboyev Tursunboltayev",
        ),
        "Набиев Худоеров Бобоев Оллуев": ("Nabiyev Xudoyerov Boboyev Olluyev",) * 2,
        "Тўраев Ергашев Ёқубов Юсупов Якубов": (
            "To‘rayev Yergashev Yoqubov Yusupov Yakubov",
            "Tŏrayev Yergaşev Yoqubov Yusupov Yakubov",
        ),
        "Ҳайдаров Ўктамов Ғаниев Қодиров": (
            "Haydarov O‘ktamov G‘aniyev Qodirov", "Haydarov Ŏktamov Ğaniyev Qodirov",
        ),
        "Ҳамидов Холиқов Жўраев Аъзамов Шарипов Чориев": (
            "Hamidov Xoliqov Jo‘rayev A’zamov Sharipov Choriyev",
            "Hamidov Xoliqov Jŏrayev A’zamov Şaripov Çoriyev",
        ),
        "NABIEV Xudoerov To‘raev Tursunboltaeva Olluev Ahmadievna Oleksii": (
            "NABIYEV Xudoyerov To‘rayev Tursunboltayeva Olluyev Ahmadiyevna Oleksii",
            "NABIYEV Xudoyerov Tŏrayev Tursunboltayeva Olluyev Ahmadiyevna Oleksii",
        ),
    }
    rows = [active | {"name": name} for name in examples]
    for index, script in enumerate(("latin", "new_latin")):
        binary = data.export_xlsx(rows, [], script=script)
        register = load_workbook(BytesIO(binary)).active
        assert [register.cell(row, 5).value for row in range(8, 8 + len(rows))] == [
            spelling[index] for spelling in examples.values()
        ]
        assert data.read_import(binary, [], rows)[:3] == ([], [], 0)


def test_import_akt_title_change_updates_existing_row_and_reports(tmp_path):
    store = data.StaffStore(tmp_path / "staff.sqlite3")
    employee, _ = records()
    employee |= {"specialty": "ВС Бўлим", "position": "АКТ Бош консультант"}
    second_assignment = employee | {"rate": "0.5"}
    assert store.import_rows([employee, second_assignment]) == 2
    original_id = store.records()[0][0]
    workbook = load_workbook(BytesIO(data.export_xlsx([employee], [], positions=store.positions())))
    assert any(cell.value == "Бош мутахассис" for cell in workbook.worksheets[1][5])
    assert "INDEX" in workbook.worksheets[2]["G5"].value
    workbook.active["F8"] = "АКТ Бош мутахассиси"
    workbook.active["T8"] = "+998900000001"
    stream = BytesIO()
    workbook.save(stream)
    incoming, _, invalid, _ = data.read_import(stream.getvalue(), [], [employee, second_assignment],
                                               positions=store.positions())
    assert not invalid and len(incoming) == 1
    assert store.import_rows(incoming) == 1
    assert store.records()[0] == (original_id, incoming[0])
    assert store.records()[1][1] == second_assignment
    assert store.import_rows(incoming) == 0

    rows = [record for _, record in store.records()]
    for report in (0, 1):
        assert any(key[2] == "АКТ Бош мутахассиси" and total == 1
                   for key, total in data.calculate(rows, report))
    book = load_workbook(BytesIO(data.export_xlsx(rows, [], positions=store.positions())))
    assert any(book.active.cell(row, 6).value == "АКТ Бош мутахассиси" for row in (8, 9))
    assert any(cell.value == "Бош мутахассис" for cell in book.worksheets[1][5])
    assert "INDEX" in book.worksheets[2]["G5"].value

    # Older imports could already have stored both copies.
    old_copy = incoming[0] | {"position": "АКТ Бош консультант"}
    store.save(old_copy)
    assert store.import_rows([old_copy, incoming[0]]) == 0
    assert store.import_rows(incoming) == 1
    assert len(store.records()) == 2


def test_approved_position_automatically_has_staff_columns_and_counts_vacancies(tmp_path):
    store = data.StaffStore(tmp_path / "staff.sqlite3")
    active, vacant = records()
    title = "Янги штат мутахассиси"
    store.add_position(title)
    binary = data.export_xlsx([active], [], positions=store.positions())
    book = load_workbook(BytesIO(binary))
    sheet = book.worksheets[1]
    header = next(cell for cell in sheet[5] if cell.value == title)
    assert not sheet.column_dimensions[header.column_letter].hidden
    assert "COUNTIFS" in sheet.cell(7, header.column).value
    assert "COUNTIFS" in book.worksheets[2]["G7"].value
    assert all(title not in [cell.value for cell in book.worksheets[i][5]] for i in (7, 8))

    binary = data.export_xlsx([active, vacant | {"position": title, "court": "Самарқанд ш.с"}],
                              [], positions=store.positions())
    book = load_workbook(BytesIO(binary))
    for i in (7, 8):
        sheet = book.worksheets[i]
        header = next(cell for cell in sheet[5] if cell.value == title)
        assert not sheet.column_dimensions[header.column_letter].hidden


def test_confirming_excel_import_registers_new_position_for_reports(tmp_path):
    store = data.StaffStore(tmp_path / "staff.sqlite3")
    employee, vacant = records()
    role = "Ариза назорати мутахассиси"
    rows = [employee | {"specialty": "ВС Бўлим"}, vacant | {"court": "Самарқанд ш.с"}]
    book = load_workbook(BytesIO(data.export_xlsx(rows, [], positions=store.positions())))
    register = book.active
    rule = next(rule for rule in register.data_validations.dataValidation if "F8" in rule)
    assert not rule.showErrorMessage
    register["F8"] = register["F9"] = role
    stream = BytesIO()
    book.save(stream)

    ready, issues, errors, _ = data.read_import(
        stream.getvalue(), [], [], positions=store.positions(), accept_new_positions=True)
    assert not issues and not errors and len(ready) == 2
    assert role not in store.positions()
    assert store.import_rows(ready) == 2
    assert role in store.positions()
    assert store.import_rows(ready) == 0

    output = data.export_xlsx([record for _, record in store.records()], [], positions=store.positions())
    exported = load_workbook(BytesIO(output))
    for i in (1, 7, 8):
        sheet = exported.worksheets[i]
        header = next(cell for cell in sheet[5] if cell.value == role)
        assert not sheet.column_dimensions[header.column_letter].hidden
    assert role in [cell.value for cell in exported["база"]["G"]]


def test_regional_template_recalculates_slots_from_register():
    active, _ = records()
    book = load_workbook(BytesIO(data.export_xlsx([active | {"specialty": "ВС Бўлим"}], [], script="latin")))
    report = book.worksheets[2]
    roster = book.worksheets[0]
    assert not roster["F8"].protection.locked
    assert report.row_dimensions[13].hidden and not report.column_dimensions["G"].hidden
    assert "SMALL(" in report["G13"].value
    assert all(report.cell(6, col).number_format == "General" for col in range(3, 11))
    order = ["Кадр Бош консультант", "ОАВ Бош консультант", "Статистика Бош консультант",
             "Ижро мониторинги Бош консультант", "АКТ Бош консультант"]
    assert sorted(reversed(order), key=data.regional_position_rank) == order
    heads = ["Биринчи бўлим бошлиғи", "Ижро мониторинги Бўлим бошлиғи", "АКТ Бўлим бошлиғи"]
    assert sorted([*order, "Малака ҳайъати котиби", *heads[1:], heads[0]],
                  key=data.regional_position_rank) == [*heads, *order, "Малака ҳайъати котиби"]
    assert "INDEX(" in report["G5"].value
    assert "StaffReportRowsF" in report["G7"].value
    assert f"'{roster.title}'!$F$8:INDEX(" in book.defined_names["StaffReportRowsF"].attr_text
    assert "LOOKUP(2" in book.worksheets[-1]["W1"].value
    assert any("'база'!$G$5" in cell.value and "'база'!$E$9" in cell.value
               for cell in report._cells.values() if cell.data_type == "f")
    rules = report.conditional_formatting["G8:J9"]
    assert report["G8"].fill.patternType is None
    assert rules[0].formula == ["$G$13>0"]
    assert rules[0].dxf.fill.bgColor.rgb == "00DAE3F3"
    assert "SUMPRODUCT" in report["K3"].value
    headings = report.conditional_formatting["K3:N4"]
    inside = next(rule for rule in headings if rule.formula == ["AND($K$14=0,$G$14=$K$14,$O$14=$K$14)"])
    assert inside.dxf.border.left is None and inside.dxf.border.right is None


def test_hidden_rank_reminders_leave_register_print_area_and_custom_fields_intact():
    active, _ = records()
    custom = [{"key": "schedule", "label": "Smena", "type": "choice", "choices": ["Kunduz"], "required": False}]
    active |= {"rank": "Даражаси йўқ", "attestation": "Лойиқ", "schedule": "Kunduz"}
    with_service = active | {"prior_court_days": 0, "prior_court_months": 8, "prior_court_years": 1}
    with_study = with_service | {"study_institution": "Samarqand davlat universiteti", "study_year": 2,
                                 "study_status": "Ўқияпти", "study_program": "Iqtisodiyot",
                                 "study_institution_type": "Нодавлат", "study_entry_year": 2023,
                                 "study_recommendation": "Ҳа", "study_recommendation_year": 2022}
    ref = data.export_xlsx([with_study], custom, script="latin")
    register = load_workbook(BytesIO(ref)).active
    assert register["Y6"].value == "Mansab darajasi berish muddati kelganlar"
    assert register.column_dimensions["Y"].hidden and register["Y8"].protection.locked
    assert not register.protection.formatColumns
    assert "$A$1:$V$" in register.print_area
    assert "(INT($C$5)-INT(I8)+1)" in register["Y8"].value
    assert "EDATE(P8,30)" in register["Y8"].value
    formula = register["Y8"].value
    assert all(part in formula for part in ('TRIM(O8)=""', 'TRIM(P8)=""', 'TRIM(Q8)<>""', 'TRIM(Q8)=""'))
    assert "MAʼLUMOTLARNI TO‘LDIRING" in formula
    assert "DARAJA BERISH KERAK" in formula
    assert register["Y8"].font.name == "Calibri" and register["Y8"].border.bottom.style == "thin"
    assert "Devonxona mudiri" in register["Y8"].value and "Malaka hayʼati kotibi" in register["Y8"].value
    assert "CHAR(10)" in register["Y8"].value and register["Y8"].alignment.wrap_text
    assert register["U8"].value is None
    assert register["Z6"].value == "Attestatsiyadan o‘tish muddati kelganlar"
    assert register.column_dimensions["Z"].hidden and register["Z8"].protection.locked
    assert register["Z8"].font.name == "Calibri" and not register["Z8"].font.bold
    assert all(getattr(register["Z8"].border, side).style == "thin"
               for side in ("left", "right", "top", "bottom"))
    rules = register.conditional_formatting[f"Z8:Z{data.REGISTER_LAST_ROW}"]
    assert {rule.dxf.fill.bgColor.rgb for rule in rules} == {"FFFCE5E8", "FFFFF2CF"}
    assert all(not rule.dxf.font.bold for rule in rules)
    assert "ARIZA ASOSIDA" in register["Z8"].value and "CHAR(10)" in register["Z8"].value
    assert register["Z8"].alignment.wrap_text and "'база'!" in register["Z8"].value
    assert all(f'" {unit}' in register["Z8"].value for unit in ("yil", "oy", "kun"))
    assert "AA6:AC6" in {str(region) for region in register.merged_cells.ranges}
    assert [register.cell(7, col).value for col in range(27, 30)] == ["Kun", "Oy", "Yil"]
    assert not register["AA8"].protection.locked
    assert register["AD8"].value == "Samarqand davlat universiteti"
    assert register["AE8"].value == 2 and register["AG8"].value == "Iqtisodiyot"
    assert not register["AG8"].protection.locked and register.auto_filter.ref.startswith("A7:AL")
    assert "COUNTIFS" in register["AD4"].value and register["AG4"].value == "=AD4-SUM(AE4:AF4)"
    for cell in ("AD4", "AE4", "AF4"):
        assert '"<>Oliy yuridik bakalavr"' in register[cell].value
        assert '"<>Oliy yuridik MAGISTR"' in register[cell].value
    assert register["AH8"].value == "Nodavlat" and not register["AH8"].protection.locked
    assert any("AH8" in rule and rule.formula1 == '"Davlat,Nodavlat,Xorijiy"'
               for rule in register.data_validations.dataValidation)
    for column, institution_type in zip(("AH", "AI", "AJ"), ("Davlat", "Nodavlat", "Xorijiy")):
        assert register[f"{column}3"].value == institution_type
        formula = register[f"{column}4"].value
        assert f'$AH$8:$AH${data.REGISTER_LAST_ROW},"{institution_type}"' in formula
        assert '"<>Oliy yuridik MAGISTR"' in formula
    assert [register[f"{col}8"].value for col in ("AI", "AJ", "AK")] == [2023, "Ha", 2022]
    assert register["AL6"].value == "Smena" and register["AL8"].value == "Kunduz"
    assert any("AL8" in rule for rule in register.data_validations.dataValidation)
    parsed, issues, errors, unknown = data.read_import(ref, custom, [])
    assert not issues and not errors and not unknown and parsed == [with_study]
    assert data.import_changes(parsed, [active]) == ({0: with_study}, [])
    assert data.import_changes([active], [with_service]) == ({}, [])


def test_study_request_requires_explicit_review_and_updates_only_selected_row(tmp_path):
    import json
    from contextlib import closing
    from unittest.mock import AsyncMock

    from study_requests import CONFIRM_RENAME, ENTRY, RENAME, SEND, StudyRequests, review_request

    store = data.StaffStore(tmp_path / "staff.sqlite3")
    employee, _ = records()
    store.save(employee)
    original = store.records()[0]
    menu = StudyRequests(store, 100)
    message = AsyncMock()

    async def submit():
        await menu.handle(message, 100, "/oqish_ruxsat 200")
        assert menu.allowed(200) and not menu.allowed(300)
        await menu.handle(message, 200, ENTRY)
        for value in ("Tuzatilgan Anvar Akmal", employee["region"], employee["court"], employee["specialty"], "Sinov universiteti", "2023", "4",
                      "Huquq", "Davlat", "Ha", "2022", SEND):
            await menu.handle(message, 200, value)
        await menu.open_review(message, 1)
        assert menu.reviews[100]["target"] is None

    asyncio.run(submit())
    assert store.records() == [original]
    with closing(store.connect()) as db:
        sender, body, status = db.execute("SELECT sender, body, status FROM study_requests").fetchone()
        assert (sender, status) == (200, "pending")
        assert json.loads(body)["study_recommendation_year"] == 2022
    async def confirm():
        menu.reviews[100]["matches"] = dict([original])
        assert RENAME in [b.text for row in menu.candidate_keyboard(menu.reviews[100]).keyboard for b in row]
        await menu.handle(message, 100, RENAME)
        assert store.records() == [original]
        assert "Yangi F.I.O.: Tuzatilgan Anvar Akmal" in message.answer.await_args.args[0]
        await menu.handle(message, 100, CONFIRM_RENAME)

    asyncio.run(confirm())
    [(identifier, updated)] = store.records()
    assert identifier == original[0] and updated["name"] == "Tuzatilgan Anvar Akmal"
    assert updated["study_entry_year"] == 2023 and updated["study_recommendation_year"] == 2022
    import pytest
    with pytest.raises(ValueError, match="avval ko‘rib"):
        review_request(store, 1, 100, target=original)


def test_desk_is_open_and_routes_notifications(tmp_path):
    from unittest.mock import AsyncMock

    from study_requests import ENTRY, SEND, StudyRequests

    store = data.StaffStore(tmp_path / "desk.sqlite3")
    menu = StudyRequests(store, 100)
    menu.desk_username = "CourtHRDesk_bot"
    menu.main_bot = AsyncMock()
    menu.desk_bot = AsyncMock()
    desk_message = AsyncMock()
    admin_message = AsyncMock()

    async def flow():
        assert not menu.allowed(200)
        await menu.handle(desk_message, 200, "/start", desk=True)
        assert desk_message.answer.await_args.args[0].startswith("Bot yangilandi.")
        await menu.handle(desk_message, 200, ENTRY, desk=True)
        for value in ("Sinov Xodim", "Samarqand", "Samarqand V.S", "Jinoyat", "Sinov universiteti", "2023", "2", "Huquq", "Davlat", "Yo‘q", SEND):
            await menu.handle(desk_message, 200, value, desk=True)
        menu.main_bot.send_message.assert_awaited_once()
        await menu.handle(desk_message, 300, "Arizalarim", desk=True)
        assert desk_message.answer.await_args.args[0] == "Arizalar yo‘q."
        assert not await menu.handle(desk_message, 300, "/oqish_arizalar")
        await menu.handle(desk_message, 200, "Arizalarim", desk=True)
        assert "#1" in desk_message.answer.await_args.args[0]
        await menu.open_review(admin_message, 1)
        await menu.handle(admin_message, 100, "Tuzatishga qaytarish")
        await menu.handle(admin_message, 100, "Sud nomini tekshiring")
        menu.desk_bot.send_message.assert_awaited_once_with(200, "Ariza #1 tuzatishga qaytarildi: Sud nomini tekshiring")

    asyncio.run(flow())



def test_study_matching_is_script_independent_and_checks_court_specialty(tmp_path):
    from study_requests import StudyRequests

    menu = StudyRequests(data.StaffStore(tmp_path / "matching.sqlite3"), 100)
    employee, _ = records()
    employee["name"] = "Маматазимов Достон Шунқор ўғли"
    other = employee | {"specialty": "Фуқаролик"}
    rows = [(1, employee), (2, other)]
    values = {"name": "Mamatazimov Doston Shunqor o‘g‘li", "region": "Samarqand",
              "court": "Samarqand V.S", "specialty": "Jinoyat"}
    assert menu.matches(values, rows) == [(1, employee)]
    assert not menu.matches(values | {"name": "Mamatazimov Doston Shunkor o‘g‘li"}, rows)
    assert menu.matches({"name": values["name"], "court": "Samarqand viloyat sudi"}, rows) == rows
    menu.store.save(employee)
    state = {}
    assert "/oqish_tanla" in menu.show_candidates(state, "Mamatazimov Doston Shunkor o‘g‘li")
