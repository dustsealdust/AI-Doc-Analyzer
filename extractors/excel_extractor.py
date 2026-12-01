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
