# -*- coding: utf-8 -*-
"""PDF 抽取器（电子文字型）。

依赖 PyMuPDF：既能判断页面有没有文字层（区分扫描件），也能抽表格。
扫描件目前只做告警，不做 OCR（config.ENABLE_OCR 先关着）。

source 支持本地路径或上传的内存文件（bytes / BytesIO）。
"""
import re

import config
from .base import Record, canonical, clean_value, guess_name, open_stream, rows_to_records

_KV = re.compile(r"^\s*([^:：\s]{1,12})\s*[:：]\s*(.+?)\s*$")


def _pymupdf():
    """延迟导入：没装 PyMuPDF 时，Excel / Word 依旧能用，只有 PDF 报错。"""
    try:
        import pymupdf
    except ImportError as exc:  # pragma: no cover - 环境问题
        raise RuntimeError(
            "处理 PDF 需要 PyMuPDF，请先运行：pip install pymupdf"
        ) from exc
    return pymupdf


def _open(source):
    stream = open_stream(source)
    pymupdf = _pymupdf()
    if hasattr(stream, "read"):
        return pymupdf.open(stream=stream.read(), filetype="pdf")
    return pymupdf.open(stream)


def _records_from_page(page, name, page_no) -> list:
    records = []
    location = f"第{page_no}页 表"

    # 1) 先试表格
    try:
        tables = page.find_tables().tables
    except Exception:
        tables = []

    for t_idx, table in enumerate(tables, start=1):
        records.extend(
            rows_to_records(
                table.extract(),
                name=name,
                location=f"{location}{t_idx}",
                skip_repeat_header=True,   # 跨页重复的表头行
            )
        )
    if records:
        return records

    # 2) 没有表格 → 按「键：值」文本行解析
    current = {}
    for line in page.get_text().splitlines():
        m = _KV.match(line)
        if m:
            current[canonical(m.group(1))] = clean_value(m.group(2))
        elif current and line.strip() == "":
            records.append(Record(data=current, source=name, location=f"第{page_no}页 文本"))
            current = {}
    if current:
        records.append(Record(data=current, source=name, location=f"第{page_no}页 文本"))
    return records


def extract(source, name: str | None = None) -> list:
    name = guess_name(source, name)
    records = []
    with _open(source) as doc:
        for page_no, page in enumerate(doc, start=1):
            if not page.get_text().strip():
                print(f"  ⚠ {name} 第{page_no}页 没有文字层（疑似扫描件），"
                      f"OCR 开关为 {config.ENABLE_OCR}，已跳过")
                continue
            records.extend(_records_from_page(page, name, page_no))
    return records