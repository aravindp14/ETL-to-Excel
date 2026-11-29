"""Populate a purchase-order table and filter PivotTables by action."""
from automation_common import (settings, copy_file, read_csv, excel_workbook,
                               write_table, refresh, update_pivots, pivots)


def main():
    cfg = settings('purchase_orders')
    frame = read_csv(cfg)
    copy_file(cfg['template'], cfg['working'])
    with excel_workbook(cfg['working']) as (excel, workbook):
        write_table(workbook.Worksheets(cfg['sheet']), frame, cfg)
        refresh(excel, workbook)
        update_pivots(workbook, cfg['table'])
        for pivot in pivots(workbook):
            field = pivot.PivotFields(cfg['filter_field'])
            field.ClearAllFilters()
            field.EnableMultiplePageItems = True
            items = list(field.PivotItems())
            selected = set(cfg['filter_values'])
            if not any(item.Name in selected for item in items):
                raise ValueError('No configured action exists in the PivotTable.')
            for item in items:
                item.Visible = True
            for item in items:
                if item.Name not in selected:
                    item.Visible = False
        workbook.Save()
    copy_file(cfg['working'], cfg['output'])


if __name__ == '__main__':
    main()
