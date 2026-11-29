"""Shared helpers for anonymized Excel automation examples."""
import argparse
import json
import logging
import shutil
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent


def settings(project):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', type=Path, default=ROOT / 'config.local.json')
    args = parser.parse_args()
    with args.config.open(encoding='utf-8') as stream:
        cfg = json.load(stream)[project]
    for key in ('csv', 'template', 'working', 'output'):
        if key in cfg:
            path = Path(cfg[key])
            cfg[key] = path if path.is_absolute() else ROOT / path
    log_dir = ROOT / 'logs'
    log_dir.mkdir(exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s | %(levelname)s | %(message)s',
                        handlers=[logging.StreamHandler(), logging.FileHandler(
                            log_dir / f'{project}_{datetime.now():%Y%m%d_%H%M%S}.log',
                            encoding='utf-8')])
    return cfg


def copy_file(source, destination):
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, destination)


def read_csv(cfg):
    # Read identifiers as strings before Excel can discard leading zeros.
    frame = pd.read_csv(cfg['csv'], dtype=str, keep_default_na=False)
    if frame.empty:
        raise ValueError('The input CSV is empty.')
    logging.info('Loaded %s rows and %s columns', *frame.shape)
    return frame


@contextmanager
def excel_workbook(path):
    # Each run owns a separate Excel instance; never terminate unrelated sessions.
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    excel = workbook = None
    try:
        excel = win32com.client.DispatchEx('Excel.Application')
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        workbook = excel.Workbooks.Open(str(path.resolve()), UpdateLinks=0, ReadOnly=False)
        if workbook.ReadOnly:
            raise PermissionError('The working workbook is read-only.')
        yield excel, workbook
    finally:
        try:
            if workbook is not None:
                workbook.Close(SaveChanges=False)
        finally:
            try:
                if excel is not None:
                    excel.Quit()
            finally:
                pythoncom.CoUninitialize()


def refresh(excel, workbook):
    workbook.RefreshAll()
    excel.CalculateUntilAsyncQueriesDone()
    excel.CalculateFull()


def pivots(workbook):
    for sheet in workbook.Worksheets:
        for pivot in sheet.PivotTables():
            yield pivot


def update_pivots(workbook, table_name):
    for pivot in pivots(workbook):
        pivot.ChangePivotCache(workbook.PivotCaches().Create(SourceType=1, SourceData=table_name))
        pivot.PreserveFormatting = True
        pivot.RefreshTable()


def write_table(ws, frame, cfg, split=False):
    start = cfg['data_start_row']
    rows, columns = frame.shape
    last = start + rows - 1
    table = ws.ListObjects(cfg['table'])
    # Clear imported columns only, preserving formula seeds in the template.
    old_last = table.Range.Row + table.Range.Rows.Count - 1
    mapping = list(range(1, columns + 1))
    if split:
        imported = cfg['primary_columns']
        if columns != imported + 1:
            raise ValueError('Split-layout CSV must contain primary_columns + 1 columns.')
        mapping = list(range(1, imported + 1)) + [cfg['extra_target_column']]
    text = set(cfg.get('text_columns', []))
    for index, target in enumerate(mapping):
        if old_last >= start:
            ws.Range(ws.Cells(start, target), ws.Cells(old_last, target)).ClearContents()
        if frame.columns[index] in text:
            ws.Range(ws.Cells(start, target), ws.Cells(last, target)).NumberFormat = '@'
        values = []
        for value in frame.iloc[:, index]:
            if frame.columns[index] not in text:
                from decimal import Decimal, InvalidOperation
                try:
                    number = Decimal(value.replace(',', '').replace('$', ''))
                    if number.is_finite():
                        value = float(number)
                except (InvalidOperation, ValueError):
                    pass
            values.append((value,))
        target_range = ws.Range(ws.Cells(start, target), ws.Cells(last, target))
        target_range.Value = tuple(values)
    width = cfg.get('table_width', columns + cfg.get('formula_columns', 0))
    if width < max(mapping):
        raise ValueError('The configured table width is too small.')
    table.Resize(ws.Range(ws.Cells(start - 1, 1), ws.Cells(last, width)))
    formula_start = cfg.get('formula_start_column', columns + 1)
    count = cfg.get('formula_columns', 0)
    for column in range(formula_start, formula_start + count):
        if not ws.Cells(start, column).HasFormula:
            raise ValueError(f'Missing formula seed in column {column}.')
        ws.Range(ws.Cells(start, column), ws.Cells(last, column)).FillDown()
    logging.info('Updated table and formula rows')
