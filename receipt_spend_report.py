"""Populate a receipts report and apply a top-N supplier PivotTable filter."""
from automation_common import (settings, copy_file, read_csv, excel_workbook,
                               write_table, refresh, update_pivots, pivots)


def main():
    cfg = settings('receipt_spend')
    frame = read_csv(cfg)
    copy_file(cfg['template'], cfg['working'])
    with excel_workbook(cfg['working']) as (excel, workbook):
        write_table(workbook.Worksheets(cfg['sheet']), frame, cfg)
        refresh(excel, workbook)
        update_pivots(workbook, cfg['table'])
        for pivot in pivots(workbook):
            field = pivot.PivotFields(cfg['supplier_field'])
            field.ClearAllFilters()
            field.PivotFilters.Add2(Type=1, DataField=pivot.DataFields(cfg['value_field']),
                                   Value1=cfg['top_n'])
            pivot.RefreshTable()
        workbook.Save()
    copy_file(cfg['working'], cfg['output'])


if __name__ == '__main__':
    main()
