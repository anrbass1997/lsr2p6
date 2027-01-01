"""Convert one Russian estimate worksheet into a planning workbook, offline."""
import argparse
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEAD = ("Титул WBS / ID", "Название операции", "Ед. изм.", "Проектный объем",
        "ТЗ рабочих", "ТЗ механизаторов", "Итого ТЗ")
ZERO = Decimal(0)


def key(value):
    return re.sub(r"[^а-яёa-z0-9]", "", str(value or "").lower())


def columns(sheet):
    """Match the two *total* columns, ignoring per-unit labour and prices."""
    for row in sheet.iter_rows(max_row=min(150, sheet.max_row)):
        labels = [key(c.value) for c in row]
        if "пп" not in labels or "обоснование" not in labels:
            continue
        tests = [
            lambda s: s == "пп", lambda s: s == "обоснование",
            lambda s: s.startswith("наименование"), lambda s: s.startswith("едизм"),
            lambda s: s in ("кол", "колво", "количество"),
            lambda s: s.startswith(("тзосн", "тзраб")) and "всего" in s,
            lambda s: s.startswith("тзмех") and "всего" in s,
        ]
        groups = [[i for i, label in enumerate(labels) if match(label)] for match in tests]
        if all(len(group) == 1 for group in groups):
            return row[0].row, [group[0] for group in groups]
    raise ValueError("Не найдена однозначная шапка ЛСР. Проверьте столбцы Т/з ... Всего.")


def number(value, where, optional=False):
    if optional and str(value or "").strip() in ("", "-", "–", "—"):
        return ZERO
    try:
        # Some exports append the calculation as a second line. Never evaluate it.
        line = str(value).strip().splitlines()[0]
        n = Decimal("".join(line.split()).replace(",", ".").replace("−", "-"))
        if not n.is_finite() or abs(n) > Decimal("1e20"):
            raise ValueError
        return n
    except (IndexError, ValueError, InvalidOperation):
        raise ValueError(f"{where}: ожидается число") from None


def units(unit, quantity):
    unit = " ".join(str(unit or "").split())
    match = re.fullmatch(r"(10|100|1000|10000)\s+(.+)", unit)
    if match:
        quantity *= int(match[1])
        unit = match[2]
    if unit.lower() == "км":
        return "м", quantity * 1000
    return unit, quantity


def append(sheet, values, section=False):
    sheet.append(values)
    i = sheet.max_row
    for cell in sheet[i]:
        if isinstance(cell.value, str):
            cell.data_type = "s"  # Text such as '=1+2' must stay text.
        if i == 1 or section:
            cell.fill = PatternFill("solid", fgColor="193451" if i == 1 else "CDECE9")
            cell.font = Font(bold=True, color="FFFFFF" if i == 1 else "153557")
        if isinstance(cell.value, Decimal):
            cell.number_format = "#,##0.00######"
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[i].height = 34 if i == 1 else 44


def convert(source, target, sheet=None, include_zero=False):
    source, target = Path(source), Path(target)
    if any(p.suffix.lower() != ".xlsx" for p in (source, target)):
        raise ValueError("Нужны файлы .xlsx")
    if target.exists():
        raise FileExistsError(f"Файл уже существует: {target}")
    book = load_workbook(source, data_only=True)
    if sheet is not None and sheet not in book.sheetnames:
        raise ValueError("Нет такого листа. Доступны: " + ", ".join(book.sheetnames))
    ws = book[sheet] if sheet is not None else book.active
    start, idx = columns(ws)
    formulas = load_workbook(source, data_only=False)[ws.title]
    result = Workbook()
    plan = result.active
    plan.title = "Plan"
    audit = result.create_sheet("Audit")
    append(plan, HEAD)
    append(audit, ("Строка ЛСР", "№ п/п", "Действие", "Код", "Обоснование",
                   "ТЗ рабочих", "ТЗ мех.", "WBS"))
    count = skipped = 0
    total = [ZERO, ZERO]
    declared = None
    section = group = previous = ""
    for row in ws.iter_rows(min_row=start + 1):
        cells = [row[i] for i in idx]
        line = cells[0].row
        for c in cells:
            if c.data_type == "e" or (c.value is None and formulas[c.coordinate].data_type == "f"):
                raise ValueError(f"{c.coordinate}: ошибка или нет результата формулы. Пересчитайте XLSX.")
        pos, ref, name, unit, qty, work, mech = [c.value for c in cells]
        label = str(pos or name or ref or "").strip()
        if re.match(r"^(всего|итого) по смете\b", label, re.I):
            if work is not None and mech is not None:
                declared = [number(c.value, c.coordinate) for c in cells[-2:]]
            continue
        if key(pos) == "пп" or key(label).startswith(("итого", "всего", "втомчисле")):
            continue
        if [str(c.value) for c in cells[:5]] == list("12345"):
            continue
        if not re.fullmatch(r"\d+(?:[.,]\d+)*", str(pos).strip()):
            if work is not None or mech is not None:
                raise ValueError(f"Строка {line}: часы без распознанного номера позиции")
            if label and not any((unit, qty)) and not label.startswith(("[", "Составил", "Проверил")):
                if re.match(r"^раздел\b", label, re.I):
                    section, group = label, ""
                else:
                    group = label
            continue
        if not name or not str(name).strip():
            raise ValueError(f"Строка {line}: пустое название")
        hours = [number(c.value, c.coordinate, True) for c in cells[-2:]]
        path = " / ".join(filter(None, (section, group))) or "Без раздела"
        if not any(hours) and not include_zero:
            skipped += 1
            append(audit, (line, str(pos), "Без часов", None, ref, *hours, path))
            continue
        unit, qty = units(unit, number(qty, cells[4].coordinate))
        if path != previous:
            append(plan, (path, None, None, None, None, None, None), True)
            plan.merge_cells(start_row=plan.max_row, end_row=plan.max_row, start_column=1, end_column=7)
            previous = path
        count += 1
        identifier = f"ACT-{count:05d}"
        append(plan, (identifier, name, unit, qty, *hours, sum(hours)))
        append(audit, (line, str(pos), "В плане", identifier, ref, *hours, path))
        total = [a + b for a, b in zip(total, hours)]
    if not count:
        raise ValueError("Нет операций. Для позиций без часов используйте --include-zero.")
    append(audit, (None, None, "В плане, ч", count, None, *total), True)
    if declared is not None:
        append(audit, (None, None, "По смете, ч", None, None, *declared))
        append(audit, (None, None, "Разница, ч", None, None, *(a-b for a,b in zip(total, declared))), True)
    for page, widths in [(plan, (21, 64, 13, 19, 17, 20, 17)), (audit, (13, 12, 21, 16, 33, 17, 17, 58))]:
        page.freeze_panes = "B2"
        page.sheet_view.showGridLines = False
        for col, width in enumerate(widths, 1):
            page.column_dimensions[get_column_letter(col)].width = width
    audit.auto_filter.ref = f"A1:H{count+skipped+1}"
    with target.open("xb") as stream:
        try:
            result.save(stream)
        except Exception:
            stream.close()
            target.unlink(missing_ok=True)
            raise
    return count, skipped, total, declared


def demo(path):
    book = Workbook()
    ws = book.active
    ws.append(["№ п/п", "Обоснование", "Наименование", "Ед. изм.", "Кол-во",
               "Т/з осн. на ед.", "Т/з осн. Всего", "Т/з мех. на ед.", "Т/з мех. Всего"])
    ws.append(["Раздел 1. Учебная площадка"])
    ws.append([1, "EX-01", "Разметка дорожки", "км", "0,025", 100, 2.5, 0, 0])
    ws.append([2, "EX-02", "Установка стоек", "10 шт", "0,4", 10, 4, 2, 0.8])
    ws.append([3, "EX-03", "Стойки", "шт", 4])
    ws.append(["Итого по разделу", None, None, None, None, None, 6.5, None, 0.8])
    ws.append(["Всего по смете", None, None, None, None, None, 6.5, None, 0.8])
    for col in "ABCDEFGHI":
        ws.column_dimensions[col].width = 28
    with Path(path).open("xb") as stream:
        book.save(stream)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", nargs="?")
    parser.add_argument("output", nargs="?")
    parser.add_argument("--sheet")
    parser.add_argument("--include-zero", action="store_true")
    parser.add_argument("--demo", metavar="NEW.xlsx")
    args = parser.parse_args()
    try:
        if args.demo:
            if args.input or args.output or not args.demo.lower().endswith(".xlsx"):
                parser.error("Use --demo NEW.xlsx on its own")
            demo(args.demo)
            return
        if not args.input or not args.output:
            parser.error("Specify input.xlsx output.xlsx or --demo NEW.xlsx")
        count, skipped, hours, declared = convert(args.input, args.output, args.sheet, args.include_zero)
        print(f"Операций: {count}. Пропущено без часов: {skipped}. Часы: {hours[0]} + {hours[1]}")
        if declared is None:
            print("Нет итогов для сверки. Проверьте Audit вручную.")
        elif hours != declared:
            print("Расхождение с итогом сметы. Проверьте Audit.", file=sys.stderr)
            return 2
    except (ValueError, OSError, BadZipFile) as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    sys.exit(main())
