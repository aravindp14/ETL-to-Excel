"""Convert numeric values, extend formulas, refresh Excel and roll weekly values."""
from copy import copy
from decimal import Decimal, InvalidOperation
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import range_boundaries, column_index_from_string
from automation_common import settings, excel_workbook, refresh, copy_file


def parse_number(value):
    if not isinstance(value, str) or not value.strip() or value.startswith('='):
        return value
    text = value.strip().replace(',', '').replace('$', '')
    if text.startswith('(') and text.endswith(')'):
        text = '-' + text[1:-1].strip()
    try:
        number = Decimal(text)
        if not number.is_finite():
            return value
        return int(number) if number == number.to_integral_value() else float(number)
    except (InvalidOperation, ValueError):
        return value


def prepare(cfg):
    with open(cfg['working'], 'rb') as stream:
        workbook = load_workbook(stream)
    try:
        sheet = workbook[cfg['sheet']]
        first, header, last, bottom = range_boundaries(sheet.tables[cfg['table']].ref)
        text_columns = {name.strip().upper() for name in cfg['text_columns']}
        for col in range(first, last + 1):
            name = str(sheet.cell(header, col).value).strip().upper()
            if name in text_columns:
                continue
            for row in range(header + 1, bottom + 1):
                cell = sheet.cell(row, col)
                cell.value = parse_number(cell.value)
        start = column_index_from_string(cfg['formula_start'])
        end = column_index_from_string(cfg['formula_end'])
        if not first <= start <= end <= last:
            raise ValueError('Formula columns must be inside the table.')
        for col in range(start, end + 1):
            seeds = [sheet.cell(row, col) for row in range(header + 1, min(bottom, header + 26) + 1)
                     if sheet.cell(row, col).data_type == 'f']
            if not seeds:
                raise ValueError(f'Missing formula seed in column {col}.')
            seed = seeds[0]
            for row in range(seed.row + 1, bottom + 1):
                target = sheet.cell(row, col)
                target.value = Translator(seed.value, origin=seed.coordinate).translate_formula(target.coordinate)
                target._style = copy(seed._style)
        workbook.save(cfg['working'])
    finally:
        workbook.close()


def main():
    cfg = settings('forecast')
    prepare(cfg)
    with excel_workbook(cfg['working']) as (excel, workbook):
        refresh(excel, workbook)
        summary = workbook.Worksheets(cfg['summary_sheet'])
        summary.Range(cfg['current_week']).Copy(summary.Range(cfg['previous_week']))
        values = summary.Range(cfg['weekly_source']).Value
        destination = summary.Range(cfg['current_week'])
        if not values or len(values) != 1 or len(values[0]) != destination.Rows.Count:
            raise ValueError('Weekly source width must match destination height.')
        destination.Value = tuple((value,) for value in values[0])
        workbook.Save()
    copy_file(cfg['working'], cfg['output'])


if __name__ == '__main__':
    main()
