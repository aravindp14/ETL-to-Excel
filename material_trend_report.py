"""Load a split-layout workbook and append summary values to a dated trend column."""
from datetime import date
from automation_common import (settings, copy_file, read_csv, excel_workbook,
                               write_table, refresh, update_pivots)


def main():
    cfg = settings('material_trend')
    frame = read_csv(cfg)
    copy_file(cfg['template'], cfg['working'])
    with excel_workbook(cfg['working']) as (excel, workbook):
        write_table(workbook.Worksheets(cfg['sheet']), frame, cfg, split=True)
        refresh(excel, workbook)
        update_pivots(workbook, cfg['table'])
        summary = workbook.Worksheets(cfg['summary_sheet'])
        trend = workbook.Worksheets(cfg['trend_sheet'])
        last_column = trend.Cells(1, trend.Columns.Count).End(-4159).Column
        new_column = last_column + 1
        trend.Columns(last_column).Copy()
        trend.Columns(new_column).PasteSpecial(-4122)
        excel.CutCopyMode = False
        trend.Cells(1, new_column).Value = date.today().isoformat()
        for block in cfg['trend_blocks']:
            source = summary.Range(block['source_range'])
            first = block['target_row']
            trend.Range(trend.Cells(first, new_column),
                        trend.Cells(first + source.Rows.Count - 1, new_column)).Value = source.Value
        workbook.Save()
    copy_file(cfg['working'], cfg['output'])


if __name__ == '__main__':
    main()
