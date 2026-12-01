import io
import sys
from dataclasses import dataclass, field
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import config


@dataclass
class Record:
    data: dict = field(default_factory=dict)
    source: str = ""
    location: str = ""


def open_stream(source):
    if isinstance(source, (bytes, bytearray)):
        return io.BytesIO(source)
    if isinstance(source, Path):
        return str(source)
    return source


def guess_name(source, name: str | None = None) -> str:
    return name or getattr(source, "name", None) or str(source)


def clean_key(name) -> str:
    if name is None:
        return ""
    s = str(name).replace("\n", "").replace("\r", "").replace(" ", "")
    s = s.replace("　", "").strip(":：*")
    return s


def clean_value(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).replace("\n", "").replace("\r", "").strip()


_ALIAS_LOOKUP = {}
for _canon, _aliases in config.FIELD_ALIASES.items():
    for _a in _aliases:
        _ALIAS_LOOKUP[clean_key(_a).lower()] = _canon


def canonical(name) -> str:
    key = clean_key(name)
    return _ALIAS_LOOKUP.get(key.lower(), key)


SUMMARY_WORDS = ("合计", "总计", "小计", "共计", "汇总", "总人数", "总数", "平均")


def find_header_index(rows, scan_limit: int = 10) -> int:
    for index, row in enumerate(rows[:scan_limit]):
        hits = 0
        for cell in row:
            key = clean_key(cell)
            if key and canonical(key) in config.FIELD_ALIASES:
                hits += 1
        if hits >= 1:
            return index
    return 0


def is_summary_row(data: dict) -> bool:
    for field_name in config.PRIMARY_KEY_FIELDS:
        value = clean_value(data.get(field_name, "")).strip(":： ")
        if value and any(word in value for word in SUMMARY_WORDS):
            return True
    return False


def rows_to_records(rows, *, name: str, location, skip_repeat_header: bool = False) -> list:
    rows = [[clean_value(cell) for cell in row] for row in rows if row]
    if len(rows) < 2:
        return []

    header_row = find_header_index(rows)
    header = [
        clean_key(cell) if cell else f"列{i + 1}"
        for i, cell in enumerate(rows[header_row])
    ]
    first_header_cell = rows[header_row][0] if rows[header_row] else ""

    records = []
    for row_no, row in enumerate(rows[header_row + 1:], start=header_row + 2):
        data = {}
        for idx, value in enumerate(row):
            if idx >= len(header) or value == "":
                continue
            if skip_repeat_header and idx == 0 and header[idx] == header[0] and value == first_header_cell:
                continue
            data[canonical(header[idx])] = value
        if not data or is_summary_row(data):
            continue
        where = location(row_no) if callable(location) else f"{location} 第{row_no}行"
        records.append(Record(data=data, source=name, location=where))
    return records
