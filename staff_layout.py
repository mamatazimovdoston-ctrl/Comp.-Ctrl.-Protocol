"""Template-preserving controls for position columns and report visibility."""
from copy import copy
import re

from openpyxl.formula import Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter


# sheet index -> first data row, last data row, category start, last category start, stride
POSITION_GRIDS = {1: (7, 10, 7, 87, 4), 2: (7, 7, 7, 55, 4),
                  7: (7, 10, 4, 30, 1), 8: (7, 42, 5, 31, 1)}


def filter_matches(index, tab, row, record, norm):
    if index == 8:
        return all(norm(record.get(key)) == norm(tab.cell(row, col).value)
                   for col, key in enumerate(("region", "court", "specialty"), 1))
    if index in (1, 2) and norm(record.get("region")) != norm(tab.cell(row, 1).value):
        return False
    return norm(record.get("specialty")) == norm(tab.cell(row, 2).value)


def column_widths(tab):
    widths = {}
    for dim in tab.column_dimensions.values():
        if dim.min is not None:
            for index in range(dim.min, dim.max + 1):
                widths[index] = copy(dim)
    return widths


def hide_column(tab, index, widths, hidden):
    name = get_column_letter(index)
    dim = copy(widths[index]) if index in widths else tab.column_dimensions[name]
    dim.index, dim.min, dim.max = name, index, index
    dim.hidden = hidden
    tab.column_dimensions[name] = dim


def position_count_formula(index, row, column, lookup_row):
    position = f"база!$G${lookup_row}"
    source = "РЎЙХАТ!"
    def rng(letter):
        return f"{source}${letter}$8:${letter}$5040"
    conditions = [rng("D"), f"${'C' if index == 8 else 'B'}{row}", rng("F"), position]
    if index in (1, 2, 8):
        conditions.extend([rng("B"), f"$A{row}"])
    if index == 8:
        conditions.extend([rng("C"), f"$B{row}"])
    if index in (1, 2):
        values = [*conditions, rng("M"), '">0"', rng("J"), f"{get_column_letter(column)}$6"]
        return "COUNTIFS(" + ",".join(values) + ")"
    return "+".join("COUNTIFS(" + ",".join([*conditions, rng("J"), f"база!$E${offset+4}"]) +
                    f")*база!$E${offset}" for offset in range(5, 9))


CELL_REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?\d+)")


def remap_formula(formula, tab, mapping):
    tokens = Tokenizer(formula).items
    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        prefix, delimiter, address = token.value.rpartition("!")
        if delimiter and prefix.strip("'") != tab.title:
            continue
        pieces = address.split(":")
        matches = [CELL_REF.fullmatch(piece) for piece in pieces]
        if not all(matches):
            continue
        positions = [column_index_from_string(match[2]) for match in matches]
        if len(matches) == 2 and positions[0] != positions[1]:
            # The template uses local cross-column ranges as SUM arguments.
            mapped = [mapping.get(col, col) for col in range(positions[0], positions[1]+1)]
            if mapped != list(range(mapped[0], mapped[0]+len(mapped))):
                token.value = ",".join(
                    f"{prefix}{delimiter}{matches[0][1]}{get_column_letter(col)}{matches[0][3]}"
                    for col in mapped
                )
                continue
        token.value = prefix + delimiter + ":".join(
            match[1] + get_column_letter(mapping.get(col, col)) + match[3]
            for match, col in zip(matches, positions)
        )
    return "=" + "".join(token.value for token in tokens)


def place_position_columns(tab, start, stride, bottom, groups, rank):
    ordered = sorted(groups, key=lambda col: (tab.column_dimensions[get_column_letter(col)].hidden,
                                               groups[col] == "Бошқа", rank(groups[col])))
    mapping = {source + offset: start + index * stride + offset
               for index, source in enumerate(ordered) for offset in range(stride)}
    if all(source == dest for source, dest in mapping.items()):
        return

    merges = [region for region in tab.merged_cells.ranges
              if region.min_row >= 5 and region.max_row <= bottom and region.min_col in mapping]
    for region in merges:
        tab.unmerge_cells(str(region))
    cells = {(row, col): (tab.cell(row, col).value, tab.cell(row, col).data_type, copy(tab.cell(row, col)._style))
             for row in range(5, bottom + 1) for col in mapping}
    widths = {col: copy(tab.column_dimensions[get_column_letter(col)]) for col in mapping}
    for (row, col), (value, kind, style) in cells.items():
        dest = tab.cell(row, mapping[col])
        dest.value, dest.data_type, dest._style = value, kind, style
    for source, dest in mapping.items():
        letter = get_column_letter(dest)
        dim = widths[source]
        dim.index, dim.min, dim.max = letter, dest, dest
        tab.column_dimensions[letter] = dim
    for region in merges:
        tab.merge_cells(start_row=region.min_row, start_column=mapping[region.min_col],
                        end_row=region.max_row, end_column=mapping[region.max_col])
    for cell in tab._cells.values():
        if cell.data_type == "f":
            cell.value = remap_formula(cell.value, tab, mapping)


def apply_position_layout(book, records, norm, report_rank, regional_rank, approved_positions=()):
    lookup = book["база"]
    lookup_rows = {norm(c.value): c.row for c in lookup["G"] if c.row >= 5 and c.value}
    for index, tab in enumerate(book.worksheets[1:9], 1):
        grid = POSITION_GRIDS.get(index)
        first, last = grid[:2] if grid else (6, 9)
        relevant = {row: [record for record in records if filter_matches(index, tab, row, record, norm)]
                    for row in range(first, last + 1)}
        for row, matching in relevant.items():
            tab.row_dimensions[row].hidden = not matching
        if not grid:
            continue
        heads = norm("Бўлим бошлиғи")
        first_positions = {heads: 0, norm("Бош консультант"): 1, norm("Бош мутахассис"): 2}

        def rank(title):
            if index == 1:
                name = norm(title)
                priority = first_positions.get(name, 2 if report_rank(title) == report_rank("Бош мутахассис") else 3)
                return priority, report_rank(title)
            return 0, (regional_rank if index == 2 else report_rank)(title)
        _, _, start, last_col, stride = grid
        widths = column_widths(tab)
        populated = {norm(r.get("position")): r.get("position") for rows in relevant.values() for r in rows
                     if r.get("position")}
        if index in (1, 2):
            for title in approved_positions:
                key = norm(title)
                if key in lookup_rows:
                    populated.setdefault(key, lookup.cell(lookup_rows[key], 7).value)
        covered = set()
        other_column = last_col if index != 2 else None
        dynamic = []
        group_names = {}
        for col in range(start, last_col + 1, stride):
            if col == other_column:
                continue
            formula = tab.cell(first, col).value or ""
            keys = {norm(lookup[f"G{n}"].value) for n in re.findall(r"база!\$G\$(\d+)", str(formula))}
            header = norm(tab.cell(5, col).value)
            extra_keys = {header} if header in populated and header in lookup_rows else set()
            grouped_heads = index == 1 and header == heads
            if grouped_heads:
                extra_keys.update(key for key in lookup_rows if key.endswith(heads))
            extra_keys -= keys
            if extra_keys:
                for row in range(first, last + 1):
                    for offset in range(stride):
                        cell = tab.cell(row, col + offset)
                        additions = [position_count_formula(index, row, col + offset, lookup_rows[key])
                                     for key in sorted(extra_keys)]
                        cell.value = "+".join([cell.value or "=0", *additions])
                keys.update(extra_keys)
            covered.update(keys)
            header_title = tab.cell(5, col).value or ""
            visible_titles = [populated[key] for key in keys if key in populated]
            if index == 1 and header in first_positions:
                group_names[col] = header_title
            else:
                group_names[col] = min(visible_titles, key=rank) if visible_titles else header_title
            for offset in range(stride):
                hide_column(tab, col + offset, widths, not keys.intersection(populated))
        specialist_title = "Бош мутахассис"
        specialist_suffixes = (norm(specialist_title), norm("Бош мутахассиси"))
        specialist_keys = set()
        if index == 1:
            specialist_keys = {key for key in lookup_rows.keys() - covered if key.endswith(specialist_suffixes)}
        excluded = covered | specialist_keys | {norm("Бошқа")}
        groups = [(title, [lookup_rows[key]]) for key, title in populated.items()
                  if key in lookup_rows and key not in excluded]
        if specialist_keys.intersection(populated):
            groups.append((specialist_title, [lookup_rows[key] for key in sorted(specialist_keys)]))
        for title, lookup_indexes in groups:
            col = last_col + stride * (len(dynamic) + 1)
            dynamic.append(col)
            group_names[col] = title
            for offset in range(stride):
                for row in range(3, last + (3 if stride == 4 else 2)):
                    tab.cell(row, col + offset)._style = copy(tab.cell(row, start + offset)._style)
                dim = tab.column_dimensions[get_column_letter(col + offset)]
                dim.width = 15 if stride == 1 else 6
                tab.cell(6, col + offset).value = tab.cell(6, start + offset).value
            tab.cell(5, col).value = title
            tab.cell(5, col).data_type = "s"
            if stride == 4:
                tab.merge_cells(start_row=5, end_row=5, start_column=col, end_column=col + 3)
            for offset in range(stride):
                letter = get_column_letter(col + offset)
                for row in range(first, last + 1):
                    tab.cell(row, col + offset).value = "=" + "+".join(
                        position_count_formula(index, row, col + offset, lookup_row) for lookup_row in lookup_indexes
                    )
                tab.cell(last + 1, col + offset).value = f"=SUM({letter}{first}:{letter}{last})"
            if stride == 4:
                tab.merge_cells(start_row=last + 2, end_row=last + 2, start_column=col, end_column=col + 3)
                right = get_column_letter(col + 3)
                tab.cell(last + 2, col).value = f"=SUM({get_column_letter(col)}{last+1}:{right}{last+1})"
        if other_column:
            group_names[other_column] = "Бошқа"
            remaining = populated.keys() - covered - {key for key in populated if key in lookup_rows and key != norm("Бошқа")}
            for offset in range(stride):
                hide_column(tab, other_column + offset, widths, not remaining)
                for row in range(first, last + 1):
                    total = get_column_letter((4 if index == 8 else 3) + (offset if stride == 4 else 0))
                    cols = list(range(start, other_column, stride)) + dynamic
                    parts = ",".join(f"{get_column_letter(col+offset)}{row}" for col in cols)
                    tab.cell(row, other_column + offset).value = f"=MAX(0,{total}{row}-SUM({parts}))"
        place_position_columns(tab, start, stride, last + (2 if stride == 4 else 1), group_names, rank)
        if stride == 4:
            for cell in tab[6][2:]:
                if isinstance(cell.value, (int, float)) or cell.data_type == "f":
                    cell.number_format = "General"


def make_regional_report_live(sheet, roster, lookup, position_cells, regional_rank, last_row, *,
                              technical_kind, management_kind, technical_label, management_label, technical_rows):
    """Pack positions with staff or vacancies into the leftmost report columns."""
    from openpyxl.styles import Alignment
    from openpyxl.utils.cell import quote_sheetname

    ranks = sorted(position_cells, key=lambda cell: regional_rank(cell.value))
    first_col, stride = 7, 4
    last_col = first_col + stride * len(ranks) - 1
    selection_row = 13
    lookup_name = quote_sheetname(lookup.title)
    roster_name = quote_sheetname(roster.title)

    def register_range(letter):
        return f"{roster_name}!${letter}$8:${letter}${last_row}"

    styles = {(row, offset): copy(sheet.cell(row, first_col + offset)._style)
              for row in range(5, 10) for offset in range(stride)}
    widths = column_widths(sheet)
    for region in list(sheet.merged_cells.ranges):
        if region.min_col >= first_col:
            sheet.unmerge_cells(str(region))
    sheet["G3"] = None
    sheet.row_dimensions[14].hidden = True
    sheet.row_dimensions[7].hidden = False
    sheet.row_dimensions[selection_row].hidden = True
    sheet.sheet_view.showGridLines = False
    sheet.auto_filter.ref = None

    # Duplicated position labels are kept out of the lookup by template_book.
    helper = get_column_letter(last_col + 2)
    lookup_index = get_column_letter(last_col + 3)
    for slot, position in enumerate(ranks, 1):
        base = [register_range("B"), "$A$7", register_range("D"), "$B$7",
                register_range("F"), f"{lookup_name}!$G${position.row}"]
        employed = "COUNTIFS(" + ",".join([*base, register_range("M"), '">0"', register_range("J"), '">0"']) + ")"
        vacancies = ["COUNTIFS(" + ",".join([*base, register_range("J"), f"{lookup_name}!$E${row}"]) + ")"
                     for row in range(9, 13)]
        kind_range = register_range("G")
        technical = "COUNTIFS(" + ",".join([*base, kind_range, f'"{technical_kind}"', register_range("J"), '"<>"']) + ")"
        management = "COUNTIFS(" + ",".join([*base, kind_range, f'"{management_kind}"', register_range("J"), '"<>"']) + ")"
        fallback = 1 if position.row in technical_rows else 0
        section = f"IF({management}>0,0,IF({technical}>0,1,{fallback}))"
        sheet[f"{helper}{slot}"] = f'=IF({"+".join([employed, *vacancies])}>0,{slot}+{len(ranks)}*{section},"")'
        sheet[f"{lookup_index}{slot}"] = position.row
    sheet.column_dimensions[helper].hidden = True
    sheet.column_dimensions[lookup_index].hidden = True
    active_positions = f"${helper}$1:${helper}${len(ranks)}"
    position_rows = f"${lookup_index}$1:${lookup_index}${len(ranks)}"
    last_section = get_column_letter(last_col - stride + 1)
    sections = f"$G$14:${last_section}$14"
    management_center = f'ROUNDUP(SUMPRODUCT(--ISNUMBER({sections}),--({sections}=0))/2,0)'

    for slot in range(1, len(ranks) + 1):
        column = first_col + stride * (slot - 1)
        start = get_column_letter(column)
        end = get_column_letter(column + stride - 1)
        identifier = f"${start}${selection_row}"
        section_cell = f"{start}14"
        selected = f"SMALL({active_positions},{slot})"
        sheet.cell(selection_row, column).value = f"=IFERROR(INDEX({position_rows},MOD({selected}-1,{len(ranks)})+1),0)"
        sheet[section_cell] = f"=IFERROR(INT(({selected}-1)/{len(ranks)}),-1)"
        previous = get_column_letter(column - stride) + "14" if slot > 1 else "-1"
        sheet.merge_cells(f"{start}3:{end}4")
        sheet[f"{start}3"] = (
            f'=IF({section_cell}=0,IF({slot}={management_center},"{management_label}",""),'
            f'IF(AND({section_cell}=1,{previous}<>1),"{technical_label}",""))'
        )
        sheet[f"{start}3"].alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
        sheet[f"{start}3"].font = copy(sheet[f"{start}5"].font)
        for offset in range(stride):
            idx = column + offset
            letter = get_column_letter(idx)
            hide_column(sheet, idx, widths, False)
            for row in range(5, 10):
                sheet.cell(row, idx).value = None
                sheet.cell(row, idx)._style = copy(styles[row, offset])
            sheet[f"{letter}6"] = f'=IF({identifier}=0,"",{lookup_name}!$E${5 + offset})'
            sheet[f"{letter}6"].number_format = "General"
            criteria = [register_range("B"), "$A7", register_range("D"), "$B7",
                        register_range("F"), f"INDEX({lookup_name}!$G:$G,{identifier})",
                        register_range("M"), '">0"', register_range("J"), f"{letter}$6"]
            count = "COUNTIFS(" + ",".join(criteria) + ")"
            sheet[f"{letter}7"] = f'=IF({identifier}=0,"",{count})'
            sheet[f"{letter}8"] = f'=IF({identifier}=0,"",{letter}7)'
        sheet.merge_cells(f"{start}5:{end}5")
        sheet.merge_cells(f"{start}9:{end}9")
        sheet[f"{start}5"] = f'=IF({identifier}=0,"",INDEX({lookup_name}!$G:$G,{identifier}))'
        sheet[f"{start}9"] = f'=IF({identifier}=0,"",SUM({start}8:{end}8))'
    style_regional_position_slots(sheet)


def style_regional_position_slots(sheet):
    """Only active positions receive a table background and borders."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Border, Font, PatternFill, Side

    last_col = max(region.max_col for region in sheet.merged_cells.ranges
                   if region.min_row == 3 and region.min_col >= 7)
    blank_fill = PatternFill()
    blank_border = Border()
    line = Side(style="thin", color="000000")
    table_border = Border(left=line, right=line, top=line, bottom=line)
    for row in sheet.iter_rows(min_row=3, max_row=9, min_col=7, max_col=last_col):
        for cell in row:
            cell.fill = blank_fill
            cell.border = blank_border

    for column in range(7, last_col + 1, 4):
        start = get_column_letter(column)
        end = get_column_letter(column + 3)
        old_rule = f"{start}5:{end}9"
        if old_rule in sheet.conditional_formatting:
            del sheet.conditional_formatting[old_rule]
        active = [f"${start}$13>0"]
        heading_area = f"{start}3:{end}4"
        if heading_area in sheet.conditional_formatting:
            del sheet.conditional_formatting[heading_area]
        heading_fill = PatternFill(patternType="solid", fgColor="F2F2F2", bgColor="F2F2F2")
        current = f"${start}$14"
        previous = f"${get_column_letter(column - 4)}$14" if column > 7 else "-1"
        following = f"${get_column_letter(column + 4)}$14" if column + 4 <= last_col else "-1"
        for section in (0, 1):
            font = Font(bold=True, color="C00000" if section else "000000")
            for left, right in ((False, False), (True, False), (False, True), (True, True)):
                left_op = "<>" if left else "="
                right_op = "<>" if right else "="
                edge = Border(left=line if left else None, right=line if right else None, top=line, bottom=line)
                formula = f"AND({current}={section},{previous}{left_op}{current},{following}{right_op}{current})"
                sheet.conditional_formatting.add(heading_area, FormulaRule(
                    formula=[formula], fill=heading_fill, border=edge, font=font))
        for top, bottom, color in ((5, 6, "F2F2F2"), (7, 7, "FFFFFF"), (8, 9, "DAE3F3")):
            area = f"{start}{top}:{end}{bottom}"
            if area in sheet.conditional_formatting:
                del sheet.conditional_formatting[area]
            fill = PatternFill(patternType="solid", fgColor=color, bgColor=color)
            sheet.conditional_formatting.add(area, FormulaRule(formula=active, fill=fill, border=table_border))
