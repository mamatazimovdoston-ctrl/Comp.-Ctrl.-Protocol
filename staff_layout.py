"""Template-preserving controls for position columns and report visibility."""
from copy import copy
import re

from openpyxl.utils import get_column_letter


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


def apply_position_layout(book, records, norm):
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
        _, _, start, last_col, stride = grid
        widths = column_widths(tab)
        populated = {norm(r.get("position")): r.get("position") for rows in relevant.values() for r in rows
                     if r.get("position")}
        covered = set()
        other_column = last_col if index != 2 else None
        dynamic = []
        for col in range(start, last_col + 1, stride):
            if col == other_column:
                continue
            formula = tab.cell(first, col).value or ""
            keys = {norm(lookup[f"G{n}"].value) for n in re.findall(r"база!\$G\$(\d+)", str(formula))}
            header = norm(tab.cell(5, col).value)
            if header in populated and header not in keys and header in lookup_rows:
                for row in range(first, last + 1):
                    for offset in range(stride):
                        cell = tab.cell(row, col + offset)
                        addition = position_count_formula(index, row, col + offset, lookup_rows[header])
                        cell.value = (cell.value or "=0") + "+" + addition
                keys.add(header)
            covered.update(keys)
            for offset in range(stride):
                hide_column(tab, col + offset, widths, not keys.intersection(populated))
        for key, title in populated.items():
            if key in covered or key == norm("Бошқа") or key not in lookup_rows:
                continue
            col = last_col + stride * (len(dynamic) + 1)
            dynamic.append(col)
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
                    tab.cell(row, col + offset).value = "=" + position_count_formula(index, row, col + offset, lookup_rows[key])
                tab.cell(last + 1, col + offset).value = f"=SUM({letter}{first}:{letter}{last})"
            if stride == 4:
                tab.merge_cells(start_row=last + 2, end_row=last + 2, start_column=col, end_column=col + 3)
                right = get_column_letter(col + 3)
                tab.cell(last + 2, col).value = f"=SUM({get_column_letter(col)}{last+1}:{right}{last+1})"
        if other_column:
            remaining = populated.keys() - covered - {key for key in populated if key in lookup_rows and key != norm("Бошқа")}
            for offset in range(stride):
                hide_column(tab, other_column + offset, widths, not remaining)
                for row in range(first, last + 1):
                    total = get_column_letter((4 if index == 8 else 3) + (offset if stride == 4 else 0))
                    cols = list(range(start, other_column, stride)) + dynamic
                    parts = ",".join(f"{get_column_letter(col+offset)}{row}" for col in cols)
                    tab.cell(row, other_column + offset).value = f"=MAX(0,{total}{row}-SUM({parts}))"
