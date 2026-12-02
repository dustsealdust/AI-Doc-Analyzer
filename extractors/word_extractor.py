import re

import docx

from .base import (
    Record,
    canonical,
    cleanvalue,
    guessname,
    openstream,
    hangzhuanJilu,
)

_KV = re.compile(r"^\s*([^:：]{1,12})\s*[:：]\s*(.+?)\s*$")


def quBiaoge(document, name) -> list:
    records = []
    for t_idx, table in enumerate(document.tables, start=1):
        rows = [[cell.text for cell in row.cells] for row in table.rows]
        records.extend(hangzhuanJilu(rows, name=name, location=f"表{t_idx}"))
    return records


def quDuanluo(document, name) -> list:
    records, current = [], {}
    for para in document.paragraphs:
        m = _KV.match(para.text)
        if m:
            current[canonical(m.group(1))] = cleanvalue(m.group(2))
        elif current and not para.text.strip():
            records.append(Record(data=current, source=name, location="段落"))
            current = {}
    if current:
        records.append(Record(data=current, source=name, location="段落"))
    return records


def extract(source, name: str | None = None) -> list:
    name = guessname(source, name)
    document = docx.Document(openstream(source))
    records = quBiaoge(document, name)
    return records if records else quDuanluo(document, name)
