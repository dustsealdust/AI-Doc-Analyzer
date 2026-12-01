# -*- coding: utf-8 -*-
"""抽取器公共结构：Record + 字段归一化 + 表格转记录。

三个格式（Excel / Word / PDF）共用这里的一套规则，新增格式只要写「怎么拿到二维表格」。
"""
import io
import sys
from dataclasses import dataclass, field
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import config


@dataclass
class Record:
    """一条记录 = 文件里的一行/一行文字。"""
    data: dict = field(default_factory=dict)   # 已归一化的字段
    source: str = ""                           # 文件名
    location: str = ""                         # 第几行 / 第几页


def open_stream(source):
    """统一入口：bytes 包成 BytesIO，路径和已有的文件对象原样返回。"""
    if isinstance(source, (bytes, bytearray)):
        return io.BytesIO(source)
    if isinstance(source, Path):
        return str(source)
    return source


def guess_name(source, name: str | None = None) -> str:
    """文件名：调用方给的优先，其次上传流自带的名字，最后退回路径本身。"""
    return name or getattr(source, "name", None) or str(source)


def clean_key(name) -> str:
    """去掉表头里的空格、换行、全角冒号等噪音。"""
    if name is None:
        return ""
    s = str(name).replace("\n", "").replace("\r", "").replace(" ", "")
    s = s.replace("　", "").strip(":：*")
    return s


def clean_value(value) -> str:
    """统一把值转成字符串。"""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).replace("\n", "").replace("\r", "").strip()


# 比对的字典：把从文件提取出来的数据和标准字段名做映射
_ALIAS_LOOKUP = {}
for _canon, _aliases in config.FIELD_ALIASES.items():
    for _a in _aliases:
        _ALIAS_LOOKUP[clean_key(_a).lower()] = _canon


def canonical(name) -> str:
    """把任意写法映射成标准字段名；认不出来就保留原样（不丢数据）。"""
    key = clean_key(name)
    return _ALIAS_LOOKUP.get(key.lower(), key)


# 汇总行关键词：合计/总计 这类行不是实体，直接丢掉
SUMMARY_WORDS = ("合计", "总计", "小计", "共计", "汇总", "总人数", "总数", "平均")


def find_header_index(rows, scan_limit: int = 10) -> int:
    """在前几行里找真正的表头行（真实表格上面常压着一行合并的大标题）。"""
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
    """这一行是不是「合计/总计」这种汇总行。"""
    for field_name in config.PRIMARY_KEY_FIELDS:
        value = clean_value(data.get(field_name, "")).strip(":： ")
        if value and any(word in value for word in SUMMARY_WORDS):
            return True
    return False


def rows_to_records(rows, *, name: str, location, skip_repeat_header: bool = False) -> list:
    """二维表格 → 记录列表。表头定位、空行、汇总行、跨页重复表头都在这里统一处理。

    location 可以是一段文字（自动补「 第N行」），也可以是 callable(行号) -> 文字。
    """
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
            # PDF 换页时整行表头会重复出现，别把它当数据
            if skip_repeat_header and idx == 0 and header[idx] == header[0] and value == first_header_cell:
                continue
            data[canonical(header[idx])] = value
        if not data or is_summary_row(data):
            continue
        where = location(row_no) if callable(location) else f"{location} 第{row_no}行"
        records.append(Record(data=data, source=name, location=where))
    return records