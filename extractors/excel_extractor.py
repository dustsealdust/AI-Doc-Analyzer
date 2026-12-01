# -*- coding: utf-8 -*-
"""Excel 抽取器：遍历所有 Sheet，自动定位表头行，每行一条记录。

source 既可以是本地路径，也可以是 Streamlit 上传的内存文件（bytes / BytesIO）。
"""
import openpyxl

from .base import guess_name, open_stream, rows_to_records


def extract(source, name: str | None = None) -> list:
    name = guess_name(source, name)
    wb = openpyxl.load_workbook(open_stream(source), data_only=True, read_only=False)

    records = []
    multi_sheet = len(wb.worksheets) > 1
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if multi_sheet:
            where = lambda row_no, title=ws.title: f"{title} 第{row_no}行"
        else:
            where = lambda row_no: f"第{row_no}行"
        records.extend(rows_to_records(rows, name=name, location=where))
    return records