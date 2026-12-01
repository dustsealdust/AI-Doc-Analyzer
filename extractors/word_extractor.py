# -*- coding: utf-8 -*-
"""Word 抽取器：优先抽表格；没有表格就退化成「键：值」段落解析。

source 支持本地路径或上传的内存文件（bytes / BytesIO）。
"""
import re

import docx

from .base import (
    Record,
    canonical,
    clean_value,
    guess_name,
    open_stream,
    rows_to_records,
)

_KV = re.compile(r"^\s*([^:：]{1,12})\s*[:：]\s*(.+?)\s*$")


def _extract_tables(document, name) -> list:
    records = []
    for t_idx, table in enumerate(document.tables, start=1):
        rows = [[cell.text for cell in row.cells] for row in table.rows]
        records.extend(rows_to_records(rows, name=name, location=f"表{t_idx}"))
    return records


def _extract_paragraphs(document, name) -> list:
    """退化模式：连续几行「姓名：张三」这样的键值对，凑成一条记录。"""
    records, current = [], {}
    for para in document.paragraphs:
        m = _KV.match(para.text)
        if m:
            current[canonical(m.group(1))] = clean_value(m.group(2))
        elif current and not para.text.strip():
            records.append(Record(data=current, source=name, location="段落"))
            current = {}
    if current:
        records.append(Record(data=current, source=name, location="段落"))
    return records


def extract(source, name: str | None = None) -> list:
    name = guess_name(source, name)
    document = docx.Document(open_stream(source))
    records = _extract_tables(document, name)
    return records if records else _extract_paragraphs(document, name)