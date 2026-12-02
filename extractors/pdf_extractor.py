import re

import config
from .base import Record, canonical, cleanvalue, guessname, openstream, hangzhuanJilu

_KV = re.compile(r"^\s*([^:：\s]{1,12})\s*[:：]\s*(.+?)\s*$")


def naPymupdf():
    try:
        import pymupdf
    except ImportError as exc:
        raise RuntimeError(
            "处理 PDF 需要 PyMuPDF，请先运行：pip install pymupdf"
        ) from exc
    return pymupdf


def openPdf(source):
    stream = openstream(source)
    pymupdf = naPymupdf()
    if hasattr(stream, "read"):
        return pymupdf.open(stream=stream.read(), filetype="pdf")
    return pymupdf.open(stream)


def yemianJilu(page, name, page_no) -> list:
    records = []
    location = f"第{page_no}页 表"

    try:
        tables = page.find_tables().tables
    except Exception:
        tables = []

    for t_idx, table in enumerate(tables, start=1):
        records.extend(
            hangzhuanJilu(
                table.extract(),
                name=name,
                location=f"{location}{t_idx}",
                skip_repeat_header=True,
            )
        )
    if records:
        return records

    current = {}
    for line in page.get_text().splitlines():
        m = _KV.match(line)
        if m:
            current[canonical(m.group(1))] = cleanvalue(m.group(2))
        elif current and line.strip() == "":
            records.append(Record(data=current, source=name, location=f"第{page_no}页 文本"))
            current = {}
    if current:
        records.append(Record(data=current, source=name, location=f"第{page_no}页 文本"))
    return records


def extract(source, name: str | None = None) -> list:
    name = guessname(source, name)
    records = []
    with openPdf(source) as doc:
        for page_no, page in enumerate(doc, start=1):
            if not page.get_text().strip():
                print(f"  ⚠ {name} 第{page_no}页 没有文字层（疑似扫描件），"
                      f"OCR 开关为 {config.ENABLE_OCR}，已跳过")
                continue
            records.extend(yemianJilu(page, name, page_no))
    return records
