"""Copy a forecast template, load CSV rows, resize its table and clear stale rows."""
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries, get_column_letter
from automation_common import settings, read_csv, copy_file


def main():
    cfg = settings('forecast')
    frame = read_csv(cfg)
    copy_file(cfg['template'], cfg['working'])
    with open(cfg['working'], 'rb') as stream:
        workbook = load_workbook(stream)
    try:
        sheet = workbook[cfg['sheet']]
        table = sheet.tables[cfg['table']]
        first_col, header_row, last_col, old_last_row = range_boundaries(table.ref)
        if header_row != cfg['data_start_row'] - 1:
            raise ValueError('The table header row does not match configuration.')
        # A CSV may occupy only the imported part of a table with formula columns.
        if first_col + len(frame.columns) - 1 > last_col:
            raise ValueError('CSV columns extend past the table.')
        headers = [sheet.cell(header_row, first_col + i).value for i in range(len(frame.columns))]
        if headers != list(frame.columns):
            raise ValueError('CSV headers must match the imported table columns in order.')
        for row_idx, values in enumerate(frame.itertuples(index=False, name=None), header_row + 1):
            for col_idx, value in enumerate(values, first_col):
                cell = sheet.cell(row_idx, col_idx)
                cell.value = value
                cell.data_type = 's'
        new_last_row = header_row + len(frame)
        for row in sheet.iter_rows(min_row=new_last_row + 1, max_row=old_last_row,
                                   min_col=first_col, max_col=last_col):
            for cell in row:
                cell.value = None
        table.ref = f'{get_column_letter(first_col)}{header_row}:{get_column_letter(last_col)}{new_last_row}'
        if table.autoFilter is not None:
            table.autoFilter.ref = table.ref
        workbook.save(cfg['working'])
    finally:
        workbook.close()


if __name__ == '__main__':
    main()
