from pathlib import Path

import config
from extractors import excel_extractor, pdf_extractor, word_extractor
from extractors.base import Record, canonical, cleanvalue

EXTRACTORS = {
    ".xlsx": excel_extractor.extract,
    ".xlsm": excel_extractor.extract,
    ".docx": word_extractor.extract,
    ".pdf": pdf_extractor.extract,
}


class Entity:

    def __init__(self, key_field: str, key_value: str):
        self.key_field = key_field
        self.key_value = key_value
        self.data = {key_field: key_value}
        self.sources = []
        self.conflicts = {}

    def guashang(self, record: Record):
        src = f"{record.source} · {record.location}"
        self.sources.append(src)  
        for f, v in record.data.items():
            if f == self.key_field:
                continue
            v = cleanvalue(v)
            if not v:
                continue

            if f not in self.data:
                self.data[f] = v
                continue

            if self.data[f] == v:
                continue

            bucket = self.conflicts.setdefault(
                f,
                [{"value": self.data[f], "source": self.sources[0]}],
            )
            if not any(i["value"] == v for i in bucket):
                bucket.append({"value": v, "source": src})

    def zhuanDict(self):
        return {
            **self.data,
            "_meta": {
                "key_field": self.key_field,
                "sources": self.sources,
                "conflicts": [
                    {"field": k, "candidates": v} for k, v in self.conflicts.items()
                ],
            },
        }


class EntityStore:
    def __init__(self, key_fields=None):
        self.key_fields = [
            str(name).strip() for name in (key_fields or config.PRIMARY_KEY_FIELDS)
            if str(name).strip()
        ]
        self.entities: dict[str, Entity] = {}
        self.unmatched: list[Record] = []
    def zhaoZhujian(self, record: Record):
        for field_name in self.key_fields:
            value = cleanvalue(record.data.get(field_name, ""))
            if value:
                return field_name, value
        return None, None
    def guazai(self, record: Record):
        key_field, key_value = self.zhaoZhujian(record)
        if key_value is None:
            self.unmatched.append(record)
            return
        entity = self.entities.get(key_value)
        if entity is None:
            entity = Entity(key_field, key_value)
            self.entities[key_value] = entity
        entity.guashang(record)
def guiyiJilu(records: list[Record]) -> list[Record]:
    for record in records:
        data = {}
        for key, value in record.data.items():
            canon = canonical(key)
            value = cleanvalue(value)
            if value:
                data[canon] = value
        record.data = data
    return records


def chouWenjian(name: str, source) -> list[Record]:
    suffix = Path(name).suffix.lower()
    extractor = EXTRACTORS.get(suffix)
    if extractor is None:
        raise ValueError(f"不支持的文件类型：{name}（支持 xlsx / xlsm / docx / pdf）")
    return guiyiJilu(extractor(source, name))


def jianCangku(records: list[Record], key_fields=None) -> EntityStore:
    store = EntityStore(key_fields)
    for record in records:
        store.guazai(record)
    return store


def suanTongji(records: list[Record], store: EntityStore) -> dict:
    return {
        "files": len({r.source for r in records}),
        "records": len(records),
        "entities": len(store.entities),
        "unmatched": len(store.unmatched),
        "conflict_fields": sum(len(e.conflicts) for e in store.entities.values()),
    }


def daoChu(records: list[Record], store: EntityStore) -> dict:
    return {
        "summary": suanTongji(records, store),
        "entities": {k: e.zhuanDict() for k, e in store.entities.items()},
        "unmatched_records": [
            {"source": r.source, "location": r.location, "data": r.data}
            for r in store.unmatched
        ],
    }


def chongtuBaogao(payload: dict) -> str:
    stats = payload["summary"]
    lines = ["# 合并冲突报告", ""]
    lines.append(f"- 输入文件：{stats['files']} 个")
    lines.append(f"- 抽取记录：{stats['records']} 条")
    lines.append(f"- 合并实体：{stats['entities']} 个")
    lines.append(f"- 无主键挂置：{stats['unmatched']} 条")
    lines.append("")

    conflict_entities = {
        k: e for k, e in payload["entities"].items() if e["_meta"]["conflicts"]
    }
    if not conflict_entities:
        lines.append("✅ 没有字段冲突。")
    else:
        lines.append(f"⚠ {len(conflict_entities)} 个实体存在冲突（保留第一个值，其余列出待裁决）：")
        lines.append("")
        for key, entity in conflict_entities.items():
            lines.append(f"## {key}")
            for item in entity["_meta"]["conflicts"]:
                lines.append(f"- **{item['field']}**")
                for candidate in item["candidates"]:
                    lines.append(f"  - `{candidate['value']}`  ← {candidate['source']}")
            lines.append("")

    if payload["unmatched_records"]:
        lines.append("## 没有匹配到主键的记录")
        for record in payload["unmatched_records"]:
            lines.append(f"- {record['source']} {record['location']}：{record['data']}")
    return "\n".join(lines)
