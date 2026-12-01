# -*- coding: utf-8 -*-
"""
生成两份交付文档（Word）：
  1) 教学文档：从零手写这个项目的完整思路与代码讲解
  2) 复盘文档：这次踩过的坑 + 面试问答准备

用法：python tools/make_docs.py
依赖：python-docx
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "docs"

FONT_CJK = "微软雅黑"
FONT_LATIN = "Calibri"
FONT_CODE = "Consolas"
ACCENT = RGBColor(0x1F, 0x4E, 0x8C)
ACCENT2 = RGBColor(0x2E, 0x6D, 0xA4)
GREY = RGBColor(0x59, 0x59, 0x59)


# ---------------------------------------------------------------- 基础构件
def new_doc() -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.4)
    sec.top_margin = Cm(2.3)
    sec.bottom_margin = Cm(2.1)

    normal = doc.styles["Normal"]
    normal.font.name = FONT_LATIN
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)
    normal.paragraph_format.line_spacing = 1.45
    normal.paragraph_format.space_after = Pt(6)
    rpr = normal.element.get_or_add_rPr()
    rpr.rFonts.set(qn("w:eastAsia"), FONT_CJK)
    return doc


def _shade(el_pr, fill: str) -> None:
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    el_pr.append(shd)


def _left_bar(par, color: str = "1F4E8C", size: int = 18) -> None:
    pPr = par._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    left.set(qn("w:val"), "single")
    left.set(qn("w:sz"), str(size))
    left.set(qn("w:space"), "8")
    left.set(qn("w:color"), color)
    bdr.append(left)
    pPr.append(bdr)


def _run_code_style(run) -> None:
    run.font.name = FONT_CODE
    run.font.size = Pt(9.5)
    rpr = run.element.get_or_add_rPr()
    rpr.rFonts.set(qn("w:eastAsia"), FONT_CODE)
    _shade(rpr, "EDEFF2")


INLINE = re.compile(r"(\*\*.+?\*\*|`[^`]+`)")


def rich(par, text: str) -> None:
    """支持 **加粗** 与 `行内代码`。"""
    for seg in INLINE.split(text):
        if not seg:
            continue
        if seg.startswith("**") and seg.endswith("**") and len(seg) > 4:
            par.add_run(seg[2:-2]).bold = True
        elif seg.startswith("`") and seg.endswith("`") and len(seg) > 2:
            _run_code_style(par.add_run(seg[1:-1]))
        else:
            par.add_run(seg)


def h1(doc: Document, text: str) -> None:
    par = doc.add_paragraph()
    par.paragraph_format.space_before = Pt(20)
    par.paragraph_format.space_after = Pt(10)
    par.paragraph_format.keep_with_next = True
    r = par.add_run(text)
    r.font.size = Pt(17)
    r.bold = True
    r.font.color.rgb = ACCENT
    r.font.name = FONT_CJK
    r.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT_CJK)
    _left_bar(par, "1F4E8C", 24)


def h2(doc: Document, text: str) -> None:
    par = doc.add_paragraph()
    par.paragraph_format.space_before = Pt(14)
    par.paragraph_format.space_after = Pt(5)
    par.paragraph_format.keep_with_next = True
    r = par.add_run(text.replace("`", ""))
    r.font.size = Pt(13)
    r.bold = True
    r.font.color.rgb = ACCENT2
    r.font.name = FONT_CJK
    r.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT_CJK)


def h3(doc: Document, text: str) -> None:
    par = doc.add_paragraph()
    par.paragraph_format.space_before = Pt(10)
    par.paragraph_format.space_after = Pt(3)
    par.paragraph_format.keep_with_next = True
    r = par.add_run(text.replace("`", ""))
    r.font.size = Pt(11)
    r.bold = True
    r.font.color.rgb = RGBColor(0x33, 0x33, 0x33)


def p(doc: Document, text: str, indent: bool = True) -> None:
    par = doc.add_paragraph()
    par.paragraph_format.first_line_indent = Cm(0.74) if indent else None
    rich(par, text)


def bullet(doc: Document, text: str, level: int = 0) -> None:
    par = doc.add_paragraph(style="List Bullet" if level == 0 else "List Bullet 2")
    par.paragraph_format.space_after = Pt(3)
    par.paragraph_format.line_spacing = 1.4
    rich(par, text)


def step(doc: Document, text: str) -> None:
    par = doc.add_paragraph(style="List Number")
    par.paragraph_format.space_after = Pt(3)
    par.paragraph_format.line_spacing = 1.4
    rich(par, text)


def code(doc: Document, text: str, caption: str | None = None) -> None:
    if caption:
        cp = doc.add_paragraph()
        cp.paragraph_format.space_before = Pt(6)
        cp.paragraph_format.space_after = Pt(2)
        r = cp.add_run(caption)
        r.font.size = Pt(9)
        r.font.color.rgb = GREY
    lines = text.strip("\n").split("\n")
    par = doc.add_paragraph()
    pf = par.paragraph_format
    pf.left_indent = Cm(0.35)
    pf.space_before = Pt(2)
    pf.space_after = Pt(8)
    pf.line_spacing = 1.15
    pf.keep_together = True          # 代码块/示意图不跨页断开
    _shade(par._p.get_or_add_pPr(), "F6F7F9")
    _left_bar(par, "C9D2DC", 12)
    for i, line in enumerate(lines):
        r = par.add_run(line)
        r.font.name = FONT_CODE
        r.font.size = Pt(9)
        r.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT_CODE)
        if i < len(lines) - 1:
            r.add_break(WD_BREAK.LINE)


def note(doc: Document, text: str, kind: str = "提示") -> None:
    par = doc.add_paragraph()
    pf = par.paragraph_format
    pf.left_indent = Cm(0.2)
    pf.space_before = Pt(4)
    pf.space_after = Pt(8)
    pf.line_spacing = 1.4
    _shade(par._p.get_or_add_pPr(), "F2F6FB")
    _left_bar(par, "2E6DA4", 20)
    label = par.add_run(f"【{kind}】")
    label.bold = True
    label.font.size = Pt(10)
    label.font.color.rgb = ACCENT
    rich(par, text)


def table(doc: Document, headers: list[str], rows: list[list[str]], widths=None) -> None:
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.style = "Table Grid"
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = tbl.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        par = hdr[i].paragraphs[0]
        par.paragraph_format.space_after = Pt(2)
        r = par.add_run(h)
        r.bold = True
        r.font.size = Pt(9.5)
        _shade(hdr[i]._tc.get_or_add_tcPr(), "E7EDF5")
    for row in rows:
        cells = tbl.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            par = cells[i].paragraphs[0]
            par.paragraph_format.space_after = Pt(2)
            par.paragraph_format.line_spacing = 1.25
            rich(par, str(val))
            for r in par.runs:
                if r.font.size is None:
                    r.font.size = Pt(9.5)
    if widths:
        for i, w in enumerate(widths):
            for row in tbl.rows:
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_footer(doc: Document, text: str) -> None:
    sec = doc.sections[0]
    par = sec.footer.paragraphs[0]
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = par.add_run(text + "　·　第 ")
    r.font.size = Pt(8.5)
    r.font.color.rgb = GREY
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    inner = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = "1"
    inner.append(t)
    fld.append(inner)
    par._p.append(fld)
    r2 = par.add_run(" 页")
    r2.font.size = Pt(8.5)
    r2.font.color.rgb = GREY


def cover(doc: Document, title: str, subtitle: str, meta: list[str], tagline: str) -> None:
    for _ in range(3):
        doc.add_paragraph()
    par = doc.add_paragraph()
    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = par.add_run(title)
    r.font.size = Pt(28)
    r.bold = True
    r.font.color.rgb = ACCENT
    r.font.name = FONT_CJK
    r.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), FONT_CJK)

    par2 = doc.add_paragraph()
    par2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par2.paragraph_format.space_before = Pt(10)
    r2 = par2.add_run(subtitle)
    r2.font.size = Pt(13)
    r2.font.color.rgb = ACCENT2

    line = doc.add_paragraph()
    line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    line.paragraph_format.space_before = Pt(18)
    lr = line.add_run("─" * 28)
    lr.font.color.rgb = RGBColor(0xC9, 0xD2, 0xDC)

    par3 = doc.add_paragraph()
    par3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    par3.paragraph_format.space_before = Pt(14)
    r3 = par3.add_run(tagline)
    r3.font.size = Pt(11)
    r3.italic = True
    r3.font.color.rgb = GREY

    for _ in range(6):
        doc.add_paragraph()
    for m in meta:
        mp = doc.add_paragraph()
        mp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        mp.paragraph_format.space_after = Pt(3)
        mr = mp.add_run(m)
        mr.font.size = Pt(10.5)
        mr.font.color.rgb = GREY
    doc.add_page_break()


def toc(doc: Document, items: list[tuple[str, str]]) -> None:
    par = doc.add_paragraph()
    par.paragraph_format.space_after = Pt(12)
    r = par.add_run("目　录")
    r.font.size = Pt(16)
    r.bold = True
    r.font.color.rgb = ACCENT
    for num, name in items:
        row = doc.add_paragraph()
        row.paragraph_format.space_after = Pt(4)
        row.paragraph_format.left_indent = Cm(0.4)
        rn = row.add_run(f"{num}　")
        rn.bold = True
        rn.font.color.rgb = ACCENT2
        rn.font.size = Pt(10.5)
        rt = row.add_run(name)
        rt.font.size = Pt(10.5)
    doc.add_page_break()


# ================================================================ 文档一：教学
def build_tutorial() -> Path:
    doc = new_doc()
    add_footer(doc, "从零手写多格式数据合并系统")
    cover(
        doc,
        "从零手写一个\n多格式数据合并系统",
        "PDF / Word / Excel 自动抽取 · 主键合并 · 大模型总结",
        [
            "作者：大肥鱼（dustsealdust）",
            "邮箱：chen2604329@qq.com",
            "版本：v1.0.1　　日期：2026-10-31",
        ],
        "把散落在几十个文件里的同一个人，拼成一个完整的档案。",
    )

    toc(doc, [
        ("第 1 章", "先想清楚要做什么"),
        ("第 2 章", "环境与项目骨架"),
        ("第 3 章", "最小的数据单位：Record"),
        ("第 4 章", "字段归一化：别名表"),
        ("第 5 章", "Excel 抽取器"),
        ("第 6 章", "Word 抽取器"),
        ("第 7 章", "PDF 抽取器"),
        ("第 8 章", "核心：实体合并"),
        ("第 9 章", "界面：Streamlit"),
        ("第 10 章", "接入大模型"),
        ("第 11 章", "打包与部署"),
        ("第 12 章", "自己动手"),
    ])

    # ---------------- 第1章
    h1(doc, "第 1 章　先想清楚要做什么")
    h2(doc, "1.1　一个真实的小麻烦")
    p(doc, "公司里有四份文件：员工花名册在 Excel 里，项目成员在 Word 的表格里，客户名单是 PDF，合同台账又是一个 Excel。"
           "同一个人可能同时出现在两三份文件里，每份文件只记得他的部分信息——花名册有手机号，合同台账有签约金额，"
           "项目成员表里有他在项目里的角色。想知道「张三这个人全部的档案」，只能自己一份份翻。")
    p(doc, "这个脚本要解决的就是这件事：**把同一个人的信息，从多个不同格式的文件里拼到一起**。")
    note(doc, "这里的主键不一定叫“姓名”。学号、身份证号、合同编号、设备编号都可以当主键，"
              "只要它在各份文件里指向同一个对象。代码里把它抽象成 `PRIMARY_KEY_FIELDS` 配置项。")

    h2(doc, "1.2　用 C 的思维建模")
    p(doc, "这个需求最自然的实现方式，其实是 C 语言里最常见的一套操作：**先分配一块结构体内存，再拿指针往里填数据**。")
    p(doc, "换成 Python 的说法就是三步：")
    step(doc, "准备一个空字典 `entities = {}`，它就是那块内存池；")
    step(doc, "拿到一条记录，先看它的主键值在不在池子里；不在就 `entities[key] = {...}`，相当于 `malloc` 一块结构体；")
    step(doc, "在池子里的话，就把这条记录的其它字段一个个写进去，相当于拿到结构体指针 `p->name = ...` 逐字段赋值。")
    code(doc, r"""
entities = {}                 # 内存池：主键值 -> 实体

for rec in records:
    key = rec.get("姓名")
    if not key:
        continue
    if key not in entities:   # 第一次见到这个人：分配内存
        entities[key] = {"姓名": key, "__sources__": []}
    ent = entities[key]       # 拿到指针
    for field, value in rec.items():   # 逐字段填
        if field == "姓名":
            continue
        if field not in ent:
            ent[field] = value
""", "对照 C 语言的三步：申请 → 取指针 → 填字段")
    p(doc, "差别只有一个：C 的结构体字段是编译期定死的，而这里各份文件的列名并不统一，所以填之前必须先解决“这一列到底算哪个字段”的问题。"
           "这就是第 4 章的字段归一化。")

    h2(doc, "1.3　三个决定了成败的设计选择")
    p(doc, "回头复盘，这个项目能不能用，就取决于下面三个选择。")
    h3(doc, "选择一：先建实体，后挂字段")
    p(doc, "不要做“先把所有记录读进一个大表，再用 pandas 按姓名 groupby”的写法。原因是大表要求所有文件的列必须先对齐，"
           "而现实里的文件列名千奇百怪，对齐这一步就会把你拖死。反过来做——一条一条读，见到新主键就新建实体，"
           "见到老主键就挂字段——列名不一致完全不影响，因为没人要求它们对齐。")
    h3(doc, "选择二：字段名先归一，再合并")
    p(doc, "Excel 里叫「姓名」，Word 里叫「负责人」，PDF 里叫「客户名称」。如果不先映射成同一个规范名，"
           "同一个人会被拆成三条记录，或者同一条记录里出现 `姓名`、`负责人`、`客户名称` 三个字段各存一半信息。")
    h3(doc, "选择三：冲突不覆盖，保留候选")
    p(doc, "两份文件给了不同的手机号怎么办？直接覆盖，你会悄悄丢掉一个可能是真的号码；直接报错，整个流程就断了。"
           "正确做法是**保留第一个值当主值，把其它值连同来源记进候选列表**，最后生成一份冲突清单交给人判断。")

    h2(doc, "1.4　整体数据流")
    code(doc, r"""
   ┌──────────┐   ┌──────────┐   ┌──────────┐
   │  .xlsx   │   │  .docx   │   │  .pdf    │
   └────┬─────┘   └────┬─────┘   └────┬─────┘
        │              │              │
        ▼              ▼              ▼
   ┌─────────────────────────────────────────┐
   │  extractors/  每种格式一个抽取器        │
   │  统一输出：list[Record]                 │
   │  Record = {字段: 值} + 来源(文件/行/页) │
   └───────────────────┬─────────────────────┘
                       ▼
   ┌─────────────────────────────────────────┐
   │  canonical()  字段别名归一               │
   │  「负责人」「客户名称」 → 「姓名」       │
   └───────────────────┬─────────────────────┘
                       ▼
   ┌─────────────────────────────────────────┐
   │  EntityStore  主键合并（结构体+指针）    │
   │   命中 → 挂字段 / 冲突 → 记候选          │
   └───────────────────┬─────────────────────┘
                       ▼
        ┌──────────────┴──────────────┐
        ▼                             ▼
   实体列表 + 冲突清单           JSON / Excel 导出
        │
        ▼
   大模型生成自然语言分析报告
""", "整个系统的骨架，只有四个环节")

    # ---------------- 第2章
    h1(doc, "第 2 章　环境与项目骨架")
    h2(doc, "2.1　Python 版本")
    p(doc, "要求 **Python 3.10 及以上**。原因很具体：代码里用了 `str | None` 这种新式类型标注写法，"
           "3.10 之前会直接抛 `TypeError`。这也是别人拿到你代码跑不起来最常见的原因之一。")
    code(doc, "python --version    # 需要 >= 3.10", "先确认版本")

    h2(doc, "2.2　五个依赖，各管一件事")
    table(doc,
          ["依赖", "作用", "为什么是它"],
          [
              ["`python-docx`", "读写 .docx", "纯 Python，不需要装 Office；表格能按行列取"],
              ["`openpyxl`", "读写 .xlsx", "支持只读模式 `read_only=True`，大文件省内存"],
              ["`PyMuPDF`", "读写 .pdf", "解析速度比 pdfplumber 快，且自带文字层判断"],
              ["`streamlit`", "网页界面", "不用写前端，几十行就是一个上传页"],
              ["`openai`", "调大模型", "官方 SDK，换任何兼容接口只改 base_url"],
          ],
          widths=[3.2, 3.6, 9.6])
    code(doc, "pip install -r requirements.txt", "一条命令装齐")

    h2(doc, "2.3　目录结构")
    code(doc, r"""
data-merge/
├─ app.py                  Streamlit 界面（用户看到的）
├─ core.py                 引擎：抽取调度 + 合并 + 统计 + 导出
├─ merge.py                命令行入口（不打开网页也能跑）
├─ config.py               主键、字段别名、字体、OCR 开关
├─ extractors/
│   ├─ base.py             Record 定义、字段归一、表头探测、合计行过滤
│   ├─ excel_extractor.py
│   ├─ word_extractor.py
│   └─ pdf_extractor.py
├─ ai_agent.py             把合并结果交给大模型写分析报告
├─ generate_demo.py        一键生成演示用的四份文件
├─ idle_guard.py           没人用来自动关服务
├─ 启动.vbs / 停止.vbs     双击即用，不露黑框
├─ requirements.txt
└─ input/  output/  demo/
""", "分层的目的：换界面不动引擎，加格式不动界面")

    h2(doc, "2.4　先跑起来，再回头读原理")
    p(doc, "顺序建议：先 `python generate_demo.py` 生成四份演示文件，再 `streamlit run app.py` 打开页面，"
           "把 `demo/` 里的文件全拖进去点一次按钮。**先看到结果，再读代码**，理解会快很多。")

    # ---------------- 第3章
    h1(doc, "第 3 章　最小的数据单位：Record")
    h2(doc, "3.1　为什么不用裸字典")
    p(doc, "抽取器内部当然可以用 `dict`，但跨模块传递时用一个 `dataclass` 更清楚：字段名固定、来源可追溯、"
           "IDE 能补全，出问题时打得出来。")
    code(doc, r"""
@dataclass
class Record:
    data: dict[str, str]      # 归一化之后的字段
    source_file: str          # 来自哪个文件
    source_loc: str           # 第几个 sheet / 第几行 / 第几页
    raw: dict[str, str] = field(default_factory=dict)   # 归一化之前的原始列名
""", "extractors/base.py")
    h2(doc, "3.2　source 字段不是装饰")
    p(doc, "合并阶段一旦发现冲突，你必须能回答「这个值是哪份文件哪一行写的」。没有来源信息，冲突清单就是一堆无头案，"
           "用户根本没法判断该信谁。所以从抽取的第一行起，就要把来源一路带下去，不能等到最后再补。")

    h2(doc, "3.3　canonical()：把别名压成规范名")
    p(doc, "抽取器每次拿到一个列名，都过一遍这个函数：")
    code(doc, r"""
def canonical(name: str) -> str:
    key = clean_key(name)                    # 去空格、全角转半角、去冒号
    if key in FIELD_ALIASES:                 # 别名表里查得到
        return FIELD_ALIASES[key]
    for alias, std in FIELD_ALIASES.items(): # 退一步：包含匹配
        if alias in key:
            return std
    return key                               # 查不到就原样保留
""", "查不到不等于丢掉——原样保留，数据才不会消失")

    # ---------------- 第4章
    h1(doc, "第 4 章　字段归一化：别名表")
    p(doc, "别名表是整个项目里最“土”但最重要的一张表，长这样：")
    code(doc, r"""
FIELD_ALIASES = {
    "姓名": "姓名", "名字": "姓名", "name": "姓名",
    "负责人": "姓名", "客户名称": "姓名", "户主": "姓名",
    "手机": "手机号", "电话": "手机号", "联系方式": "手机号",
    "所在城市": "城市", "地区": "城市",
    "部门": "部门", "所属部门": "部门",
    "岗位": "职位", "职务": "职位",
}
""", "config.py")
    p(doc, "三个经验：")
    bullet(doc, "**键写全，值写规范名**。值必须是唯一的“标准答案”，键可以有一堆同义词。")
    bullet(doc, "**先精确匹配，再包含匹配**。`客户名称` 精确命中；`客户名称（甲方）` 靠包含匹配也能命中。")
    bullet(doc, "**英文统一小写再比**。否则 `Name` 和 `name` 会被当成两个字段。")
    note(doc, "别名表永远不可能穷举。所以设计上留了后路：匹配不到就原样保留字段名，"
              "这些“野字段”会出现在结果里，你看到之后往表里补一行就修好了。这比强行丢弃安全得多。", "设计取舍")

    # ---------------- 第5章
    h1(doc, "第 5 章　Excel 抽取器")
    p(doc, "Excel 看起来最好处理，实际是坑最多的一个。三个坑都是实测踩出来的。")
    h2(doc, "5.1　坑一：只读了活动工作表")
    p(doc, "最初版本写的是 `wb = load_workbook(path); ws = wb.active`。结果一份有 3 个 sheet 的花名册，"
           "只抽到了第一个 sheet 的数据，**另外两页静默丢失**——不报错，最危险的那种 bug。")
    code(doc, r"""
for ws in wb.worksheets:            # 遍历全部工作表
    for row in ws.iter_rows(values_only=True):
        ...
""", "修复只要一行，但前提是你想到要检查")
    h2(doc, "5.2　坑二：表头不在第一行")
    p(doc, "很多报表第一行是一句合并单元格的大标题「XX公司2026年员工花名册」，第二行才是真正的表头。"
           "如果直接把第 1 行当表头，整张表会整体错位一列，字段全乱。")
    p(doc, "解决办法不是硬编码“表头在第 2 行”，而是**在前 10 行里找出“命中已知字段最多”的那一行**当表头：")
    code(doc, r"""
def find_header_index(rows, scan_limit=10):
    best, best_hits = 0, -1
    for i, row in enumerate(rows[:scan_limit]):
        hits = sum(1 for c in row if c and canonical(c) in KNOWN_FIELDS)
        if hits > best_hits:          # 命中数最多 = 最像表头
            best, best_hits = i, hits
    return best
""", "打分法选表头，比穷举规则稳")
    h2(doc, "5.3　坑三：合计行被当成人")
    p(doc, "表格最后一行往往是「合计 / 总计 / 小计」，第一格可能是空的，也可能是“合计”两个字。"
           "过滤不严，结果里就会凭空多出一个叫「合计」的实体，指标全错。")
    code(doc, r"""
SUMMARY_WORDS = ("合计", "总计", "小计", "共计", "汇总")

def is_summary_row(data: dict) -> bool:
    joined = " ".join(str(v) for v in data.values() if v)
    return any(w in joined[:20] for w in SUMMARY_WORDS)
""", "三种格式共用同一个过滤器")
    note(doc, "只检查前 20 个字符：真正的数据行里偶尔也会出现“合计”字样（比如备注列写“合计三人”），"
              "只看开头能避免误杀。", "细节")

    # ---------------- 第6章
    h1(doc, "第 6 章　Word 抽取器")
    h2(doc, "6.1　表格优先，段落兜底")
    p(doc, "Word 里的结构化数据几乎都在表格里，所以第一优先级是把每个 `table` 当一张小表读，"
           "复用和 Excel 一样的“找表头”逻辑：")
    code(doc, r"""
for table in doc.tables:
    rows = [[cell.text.strip() for cell in r.cells] for r in table.rows]
    hi = find_header_index(rows)        # 同样打分选表头
    headers = [canonical(c) for c in rows[hi]]
    for row in rows[hi + 1:]:
        data = dict(zip(headers, row))
        ...
""", "word_extractor.py")
    h2(doc, "6.2　段落里的键值行")
    p(doc, "有些文档很随意，一段一行写着「姓名：张三」。这类用正则兜底：")
    code(doc, r"""
KV = re.compile(r"^\s*([^\s:：]{2,8})\s*[:：]\s*(.+?)\s*$")

for para in doc.paragraphs:
    m = KV.match(para.text)
    if m:
        kv[canonical(m.group(1))] = m.group(2)
""", "一段里命中多个键值就攒成一条记录")
    note(doc, "表格单元格合并时，python-docx 会把同一段文字在多个 cell 里重复返回，"
              "所以读出来要做一次去重，否则会出现“张三 张三 张三”这种脏值。", "坑")

    # ---------------- 第7章
    h1(doc, "第 7 章　PDF 抽取器")
    h2(doc, "7.1　先判断是文字还是图片")
    p(doc, "PDF 分两类：电子生成的（有文字层，能选能复制）和扫描件/照片（纯图片，没有文字层）。"
           "两者的处理方式完全不同，所以第一件事是判断：")
    code(doc, r"""
page = doc[0]
text = page.get_text().strip()
if len(text) < 10:
    # 没有文字层 → 扫描件，需要 OCR
    if not ENABLE_OCR:
        raise SkipFile("疑似扫描件，未开启 OCR")
""", "先探测，再决定走哪条路")
    h2(doc, "7.2　表格与跨页表头")
    p(doc, "PyMuPDF 的 `page.find_tables()` 能识别表格线。麻烦在于**跨页表格会在每一页重复表头**，"
           "如果每页都当新表处理，第 2 页的表头会被当成一条数据行，凭空多出一个名叫「姓名」的实体。")
    p(doc, "处理办法：识别出的第一行如果和上一页表头一致，就跳过。")
    h2(doc, "7.3　为什么 OCR 做成开关")
    p(doc, "OCR 要装额外引擎（Tesseract 或 PaddleOCR），安装包几百 MB，识别还慢。"
           "对一个“先能跑起来”的项目，把它做成 `ENABLE_OCR = False` 的配置项更实际："
           "遇到扫描件就明确告诉你“这份跳过了，需要 OCR”，而不是静默返回空结果。")
    h2(doc, "7.4　内存字节流")
    p(doc, "网页上传的文件不会落在磁盘上，PyMuPDF 支持直接从内存字节打开，这也是云端部署能跑的前提：")
    code(doc, 'doc = pymupdf.open(stream=file_bytes, filetype="pdf")  # 不写临时文件', "内存直读")

    # ---------------- 第8章
    h1(doc, "第 8 章　核心：实体合并")
    h2(doc, "8.1　数据结构")
    code(doc, r"""
class Entity:
    def __init__(self, key_value: str):
        self.key_value = key_value
        self.fields: dict[str, str] = {}        # 主值
        self.conflicts: dict[str, list] = {}    # 字段 -> [(值, 来源)]
        self.sources: list[str] = []            # 这个实体来自哪些文件

class EntityStore:
    def __init__(self):
        self.entities: dict[str, Entity] = {}   # 主键值 -> 实体
        self.unmatched: list[Record] = []       # 没有主键的记录
""", "core.py")
    h2(doc, "8.2　挂载逻辑")
    code(doc, r"""
def add(self, rec: Record):
    key = rec.data.get(self.primary_key)
    if not key:
        self.unmatched.append(rec)     # 没主键也要留着
        return
    ent = self.entities.get(key)
    if ent is None:
        ent = self.entities[key] = Entity(key)
    if rec.source_file not in ent.sources:
        ent.sources.append(rec.source_file)
    for field, value in rec.data.items():
        if field == self.primary_key or not value:
            continue
        if field not in ent.fields:
            ent.fields[field] = value                     # 第一次：直接写
        elif ent.fields[field] != value:
            ent.conflicts.setdefault(field, []).append(   # 不一致：记候选
                (value, rec.source_file))
""", "实体合并的全部逻辑，不超过 20 行")
    h2(doc, "8.3　冲突策略为什么是“保留首个 + 记候选”")
    p(doc, "试过三种策略，最后选了这一种：")
    table(doc,
          ["策略", "问题"],
          [
              ["后写覆盖", "谁最后读谁赢，结果取决于文件顺序，不可复现，还会静默丢数据"],
              ["发现冲突就报错", "真实数据里冲突很常见（换过手机号、写过错别字），一报错整个流程卡死"],
              ["**保留首个 + 记候选**", "流程不断，且人能看到全部候选和来源，自己判断——**选它**"],
          ],
          widths=[4.2, 12.0])
    h2(doc, "8.4　unmatched 为什么不能丢")
    p(doc, "没有主键的记录（比如一份没有姓名列的价格表）如果直接丢弃，用户会以为“文件读完了”，"
           "但其实数据没进来。所以单独存一份 `unmatched`，界面上显示条数，让人自己决定要不要处理。"
           "**宁可多显示，也不静默丢数据**——这是整个项目反复出现的一条原则。")
    h2(doc, "8.5　复杂度")
    p(doc, "合并是 O(N)：N 条记录，每条只做一次字典查找和一次字段遍历，没有嵌套循环，"
           "所以十万条记录也只是一次线性扫描。真正慢的永远是文件解析（尤其是 PDF），不是合并。")

    # ---------------- 第9章
    h1(doc, "第 9 章　界面：Streamlit")
    h2(doc, "9.1　为什么不用 Flask + 前端")
    p(doc, "这个工具的核心价值是“上传文件 → 看结果”，交互只有一次点击。用 Flask 要自己写 HTML、"
           "处理文件上传、做前后端传参；Streamlit 把这些全省了：脚本从上往下执行一遍，就是一个页面。")
    h2(doc, "9.2　上传到内存，不落盘")
    code(doc, r"""
files = st.file_uploader("拖入文件", type=["xlsx", "xlsm", "docx", "pdf"],
                         accept_multiple_files=True)
for f in files:
    recs = extract_file(f.name, f.getvalue())   # bytes 直接进解析器
""", "app.py")
    p(doc, "这样做有两个好处：服务器不产生临时文件（云端磁盘是只读/临时的），"
           "也不会有“用户传了敏感文件、结果留在服务器上”的隐私问题。")
    h2(doc, "9.3　三个页签")
    bullet(doc, "**合并结果**：一个实体一行，用 `st.dataframe` 显示，可排序筛选")
    bullet(doc, "**冲突明细**：按字段列出所有候选值和来源")
    bullet(doc, "**原始 JSON**：`st.json` 直接看结构，方便调试")
    h2(doc, "9.4　视觉上的几个小手段")
    p(doc, "默认的 Streamlit 长得像内部工具。改观感不需要写 CSS 框架，几行注入就够："
           "页头用渐变背景卡片、正文宽度限制在 1180px、指标卡加描边、章节标题加左侧竖线、"
           "再用 `st.set_page_config` 隐藏右上角工具条和页脚水印。")

    # ---------------- 第10章
    h1(doc, "第 10 章　接入大模型")
    h2(doc, "10.1　OpenAI 兼容协议是事实标准")
    p(doc, "现在几乎所有国内模型服务都提供 OpenAI 兼容接口，所以代码里只认三个变量：`base_url`、`api_key`、`model`。"
           "换供应商只改这三个值，业务代码一行不动。")
    code(doc, r"""
client = OpenAI(api_key=key, base_url=base)
resp = client.chat.completions.create(
    model=model,
    messages=[
        {"role": "system", "content": "你是数据分析师，只依据给定 JSON 回答。"},
        {"role": "user", "content": f"这是合并结果：\n{json_text}"},
    ],
    temperature=0.3,
)
""", "ai_agent.py")
    note(doc, "把 JSON 直接塞进 prompt 比“我先总结成一段话再喂给模型”效果好得多："
              "模型能看到原始结构，不会在你总结的那一步就丢掉细节。", "经验")
    h2(doc, "10.2　密钥的三个来源")
    p(doc, "优先级从高到低：界面上手填 → 云端 Secrets → 本地 `.env`。这样同一份代码在三种场景下都能用："
           "本地调试读 `.env`，云端读 Secrets，临时换 key 就在界面上填。")
    h2(doc, "10.3　别做假绿灯")
    p(doc, "踩过一个很难受的坑：界面上显示「密钥已就绪」，但实际那个值是空的/占位符，一点按钮就报错。"
           "原因是判断条件写成了 `if key:`——空字符串以外的一切都算真。正确的校验要更严格：")
    code(doc, r"""
def is_valid_key(key: str) -> bool:
    key = (key or "").strip()
    return len(key) >= 20 and key.startswith("sk-")
""", "长度 + 前缀，两条都要")
    p(doc, "校验不通过就明确告诉用户“未检测到有效 API Key”，点按钮时直接拦截，不要让用户等到超时才看到报错。")

    # ---------------- 第11章
    h1(doc, "第 11 章　打包与部署")
    h2(doc, "11.1　双击即用，不露黑框")
    p(doc, "用 `pythonw.exe` 启动可以没有控制台窗口，但直接 `Exec` 调用有时端口起不来（进程在、监听不在）。"
           "稳定做法是用 `WScript.Shell.Run(cmd, 0, False)`，再用 `netstat` 反查端口确认服务真的起来了。")
    code(doc, r"""
Set sh = CreateObject("WScript.Shell")
sh.Run "pythonw.exe -m streamlit run app.py --server.port 8501", 0, False
' 等 2~3 秒后用 netstat -ano | findstr :8501 反查 PID，写进 .streamlit.pid
""", "启动.vbs 的核心三行")
    note(doc, "VBS 文件里有中文时，必须存成 **UTF-16 LE + BOM**，否则 Windows 脚本宿主会报“无效字符”。"
              "这是编码问题，不是语法问题——排查时容易走弯路。", "坑")
    h2(doc, "11.2　没人用就自己关掉")
    p(doc, "网页版最烦的是“关掉浏览器，后台 python 还在跑”。用每 3 秒统计一次端口 ESTABLISHED 连接数的办法，"
           "连续 60 秒没有连接就自动退出。简单、跨平台，不需要装任何额外东西。")
    h2(doc, "11.3　部署到 Streamlit Cloud")
    p(doc, "流程只有三步：代码推到 GitHub → Cloud 里选仓库和入口文件 `app.py` → 在 `Settings → Secrets` 里填密钥。"
           "注意 **不要** 把 `.env` 提交进仓库（`.gitignore` 里要有），云端靠 Secrets 注入。")
    h2(doc, "11.4　之后怎么更新")
    code(doc, r"""
cd D:\ai\data-merge
git add -A && git commit -m "改了什么"
git push
""", "推完 30~60 秒自动重新构建；不生效就去 Manage app → Reboot")

    # ---------------- 第12章
    h1(doc, "第 12 章　自己动手")
    p(doc, "按顺序做，每一条都能独立验证，做完你就真会了。")
    step(doc, "**跑通**：`generate_demo.py` 生成四份文件，用 `merge.py` 跑一遍，看看 `output/merged.json` 长什么样。")
    step(doc, "**加一个别名**：让 Word 里叫「负责人」的列也能合并进「姓名」，验证同一个人来源数从 1 变多。")
    step(doc, "**制造一次冲突**：把某份文件里的手机号改一位，重跑，看冲突清单里两条候选和各自来源。")
    step(doc, "**加一种格式**：写一个 `csv_extractor.py`，在 `core.extract_file()` 里按后缀分派，其余代码不改。")
    step(doc, "**换个主键**：把 `PRIMARY_KEY_FIELDS` 改成「合同编号」，看看原来按人合并的结果变成按合同合并。")
    step(doc, "**加一个新页签**：把冲突清单按文件来源分组统计，做成一张表。")
    note(doc, "判断自己是否真懂了的标准：**能不能在不说“我改了几行”的情况下，讲清楚数据从硬盘到屏幕经过了哪几个函数**。"
              "能讲清楚，这个项目就是你的了。", "自测")

    doc.add_page_break()
    h1(doc, "附录 A　常见报错速查")
    table(doc,
          ["报错 / 现象", "原因", "处理"],
          [
              ["`TypeError: unsupported operand type(s) for |`", "Python 低于 3.10", "升级到 3.10+"],
              ["`ModuleNotFoundError: watchdog`", "自己的文件名叫 watchdog.py，遮蔽了依赖包", "改名（本项目改成 idle_guard.py）"],
              ["Word 里读出的单元格是“张三 张三”", "合并单元格重复返回", "读出来先做一次去重"],
              ["结果里多出一个叫「合计」的人", "汇总行被当成数据行", "用 is_summary_row 过滤"],
              ["某份 Excel 数据少了几页", "只读了 active sheet", "遍历 wb.worksheets"],
              ["PDF 抽出来是空的", "扫描件没有文字层", "开 OCR，或告知用户不支持"],
              ["VBS 双击报“无效字符”", "文件不是 UTF-16 BOM", "另存为 UTF-16 LE"],
              ["界面显示密钥就绪但一用就报错", "校验条件太宽松", "长度 + 前缀双检查"],
          ],
          widths=[6.4, 5.6, 4.4])

    h1(doc, "附录 B　术语表")
    table(doc,
          ["术语", "本文含义"],
          [
              ["实体（Entity）", "一个主键值对应的完整档案，相当于 C 里的一个结构体实例"],
              ["主键（Primary Key）", "用来判断“两条记录是不是同一个人/物”的字段，如姓名、学号"],
              ["归一化（canonical）", "把各种别名统一成规范字段名"],
              ["挂载", "把一条记录的非主键字段写进已存在的实体"],
              ["冲突", "同一个实体的同一字段，被两份文件给了不同的值"],
              ["unmatched", "没有主键值、无法归入任何实体的记录"],
          ],
          widths=[4.4, 12.0])

    path = OUT / "教学文档_从零手写多格式数据合并系统.docx"
    doc.save(path)
    return path


# ================================================================ 文档二：复盘与面试
def build_review() -> Path:
    doc = new_doc()
    add_footer(doc, "项目复盘与面试问答")
    cover(
        doc,
        "项目复盘：\n踩过的坑与面试问答",
        "一个多格式数据合并系统的 12 个真实故障与 20 道高频提问",
        [
            "作者：大肥鱼（dustsealdust）",
            "邮箱：chen2604329@qq.com",
            "版本：v1.0.1　　日期：2026-10-31",
        ],
        "面试官不关心你写了多少行，只关心你判断过错在哪。",
    )

    toc(doc, [
        ("第 1 章", "怎么讲这个项目（30 秒 / 2 分钟）"),
        ("第 2 章", "12 个真实踩坑"),
        ("第 3 章", "面试高频 20 问"),
        ("第 4 章", "可能被追问的深水区"),
        ("第 5 章", "如果重做，我会改什么"),
        ("第 6 章", "一页速记卡"),
    ])

    # ---------------- 第1章
    h1(doc, "第 1 章　怎么讲这个项目")
    h2(doc, "1.1　30 秒版（电梯陈述）")
    p(doc, "「我做了一个把 Excel、Word、PDF 里同一主体的信息自动合并的工具。核心是以姓名这类公共字段作主键，"
           "在内存里建实体，边读文件边把字段挂上去，冲突不覆盖而是留候选和来源。"
           "外面套了 Streamlit 网页，支持拖拽上传、在线预览和三格式导出，也接了兼容 OpenAI 的模型自动写分析报告。」")

    h2(doc, "1.2　2 分钟版（STAR）")
    table(doc,
          ["", "内容"],
          [
              ["**S 情境**", "同一批对象的信息散落在不同格式的文件里（花名册在 Excel、项目成员在 Word 表格、客户名单是 PDF），人工核对一个人要翻三四份文件。"],
              ["**T 任务**", "做一个能自动抽取、按主键合并、并能被非技术同事直接使用的工具。"],
              ["**A 行动**", "①按“记录 → 归一化 → 实体合并”三层拆分；②每种格式写独立抽取器，统一产出结构化记录；③用别名表解决列名不一致；④冲突保留候选并记录来源；⑤Streamlit 做界面，内存解析不落盘；⑥接大模型自动生成分析报告。"],
              ["**R 结果**", "4 份演示文件 17 条记录合并成 9 个实体、识别出 1 处冲突；7 个脏数据文件回归测试 0 失败；已在 Streamlit Cloud 上线。"],
          ],
          widths=[2.6, 14.0])
    note(doc, "讲结果时给**具体数字**比说“效果很好”有力得多。上面的 17 / 9 / 1 就是你的弹药。", "技巧")

    # ---------------- 第2章
    h1(doc, "第 2 章　12 个真实踩坑")
    p(doc, "每一条都是这次真遇到并修掉的。格式统一为：现象 → 根因 → 修复 → 一句话总结。")

    pitfalls = [
        ("坑 1　多 Sheet 的 Excel 只抽到了第一页",
         "一份有 3 个 sheet 的花名册，合并结果里少了三分之二的人，而且**没有任何报错**。",
         "`openpyxl` 的 `wb.active` 只返回当前活动工作表，其它 sheet 从来没被遍历过。",
         "改成 `for ws in wb.worksheets` 逐页处理。",
         "静默丢数据是最危险的 bug——它不报错，你永远不知道少了什么。凡是“读全部”的地方，都要显式遍历集合。"),

        ("坑 2　表头上方有合并大标题，整张表错位一列",
         "抽出来的记录里，姓名字段存的是部门，部门里存的是职位，全部右移一位。",
         "报表第 1 行是「XX公司2026年员工花名册」这种合并单元格标题，第 2 行才是表头。代码却把第 1 行当表头。",
         "新增 `find_header_index()`：在前 10 行里，选“命中已知字段最多”的那一行作为表头。",
         "**不要硬编码“表头在第 N 行”**，用打分/匹配的方式去猜，才能同时兼容有标题和无标题两种文件。"),

        ("坑 3　结果里凭空多出一个叫「合计」的人",
         "实体数量比预期多 1，且那个实体的名字是“合计”。",
         "表格最后一行是汇总行，被当成普通数据行读入了。",
         "新增 `is_summary_row()`，用关键词（合计/总计/小计/共计/汇总）判断并跳过。",
         "数据清洗要放在**抽取层**统一做，三种格式共用一套规则，而不是在每个抽取器里各写一遍。"),

        ("坑 4　同一个人在两份文件里手机号不同",
         "合并后手机号只有一个值，另一个值凭空消失，用户以为系统读漏了。",
         "最初的策略是“后写覆盖”，谁后读谁赢，结果不可复现。",
         "改成**保留首个值为主值，其余值连同来源记进冲突列表**，界面上单独一页签展示。",
         "冲突不是异常，是**需要人来判断的业务事实**。系统的职责是把候选摆出来，而不是替人做决定。"),

        ("坑 5　扫描版 PDF 抽出来是空的",
         "一份看起来很正常的 PDF，抽取结果 0 条记录。",
         "扫描件是纯图片，没有文字层，`get_text()` 返回空字符串。",
         "先探测首页文字长度，小于阈值判定为扫描件；未开 OCR 时明确报“跳过 + 原因”，而不是返回空。",
         "**要有能力区分“文件里没有数据”和“我读不出来”**，否则用户会一直以为是自己文件坏了。"),

        ("坑 6　生成的演示 PDF 有 19 MB",
         "一份 4 页、几百字的 PDF，体积 19MB，发邮件都费劲。",
         "用中文字体（微软雅黑）生成 PDF 时，默认把**整个字体文件**嵌入文档。",
         "调用 `doc.subset_fonts()` 只嵌入用到的字形，体积降到 278KB。",
         "处理 PDF 时，体积问题十有八九是字体/图片嵌入策略，不是内容太多。"),

        ("坑 7　自己的文件名叫 watchdog.py，把 Streamlit 依赖的包顶掉了",
         "Streamlit 启动直接报错，提示找不到某个 watchdog 内部模块。",
         "项目根目录下的 `watchdog.py` 优先级高于 site-packages 里的同名包，**依赖被本地文件遮蔽**。",
         "把自己的文件改名为 `idle_guard.py`。",
         "**永远不要用第三方库的名字给本地文件命名**。这类报错信息通常出现在库内部，极难联想到是自己文件名的问题。"),

        ("坑 8　`str | None` 在别人电脑上直接报 TypeError",
         "本机跑得好好的，换台机器就崩。",
         "该语法需要 Python 3.10+，对方是 3.9。",
         "在 README 和 requirements 里明确写死最低版本，代码里也尽量避免不必要的联合类型标注。",
         "「在我机器上能跑」的本质是**环境差异没有被记录**。版本要求要写进文档，不能只存在你脑子里。"),

        ("坑 9　VBS 启动脚本报“无效字符”",
         "双击 `启动.vbs`，弹出 Windows 脚本宿主错误：无效字符。",
         "文件保存为 UTF-8，而脚本里有中文，WSH 按 ANSI 解析。",
         "另存为 **UTF-16 LE + BOM**。",
         "Windows 老组件的编码假设和现代编辑器默认值不一致，遇到“无效字符”先怀疑编码，别先怀疑语法。"),

        ("坑 10　用 Exec 启动 pythonw，进程在但端口不监听",
         "VBS 执行后任务管理器里能看到 pythonw，浏览器却打不开。",
         "`WScript.Shell.Exec` 的用法在这个场景下不可靠，子进程没有被正确托管。",
         "改用 `Run(cmd, 0, False)`，随后用 `netstat -ano | findstr :8501` 反查 PID 确认监听。",
         "**“启动成功”不等于“服务可用”**。判断服务是否就绪，要探测端口，不能只看进程在不在。"),

        ("坑 11　密钥写进了代码和 .env，还差点提交到仓库",
         "审查时发现 API Key 明文出现在源码和一个本地文件里。",
         "开发阶段图省事直接硬编码，`.env` 也没有被忽略。",
         "①`.gitignore` 加 `.env`；②代码改成从环境变量/Secrets 读取；③清掉已写入的明文；④建议去平台**轮换密钥**（已经泄漏过的 key 必须视为失效）。",
         "密钥泄漏的补救顺序是：**先轮换，再清理**。只清理文件而不换 key，等于没修。"),

        ("坑 12　界面显示“密钥已就绪”，实际却是空的",
         "侧边栏绿字提示配置好了，一点按钮就报 401。",
         "校验写成了 `if key:`，占位符、空格、短字符串全都算“有值”。",
         "改成 `len(key) >= 20 and key.startswith('sk-')`，不通过就黄色警告，点按钮时直接拦截。",
         "**不要做假绿灯**。状态提示的意义是提前暴露问题，如果它比真实情况乐观，那就是负资产。"),
    ]

    for title, symptom, cause, fix, lesson in pitfalls:
        h2(doc, title)
        p(doc, "**现象**：" + symptom, indent=False)
        p(doc, "**根因**：" + cause, indent=False)
        p(doc, "**修复**：" + fix, indent=False)
        note(doc, lesson, "教训")

    h2(doc, "2.1　这 12 个坑的共同点")
    p(doc, "回头看，它们几乎都能归成三类：")
    table(doc,
          ["类别", "典型代表", "防御手段"],
          [
              ["**静默丢数据**", "只读 active sheet、扫描件返回空、unmatched 被丢弃", "宁可多报，不可少报；每层都留“没处理”的出口"],
              ["**环境与命名**", "watchdog 撞名、Python 版本、VBS 编码", "依赖与版本写进文档；不用库名命名本地文件"],
              ["**状态与现实不符**", "密钥假绿灯、进程在但端口没起", "所有“就绪”判断都要基于真实探测结果"],
          ],
          widths=[3.8, 7.4, 7.4])

    # ---------------- 第3章
    h1(doc, "第 3 章　面试高频 20 问")
    p(doc, "每题给出“参考回答”，长度控制在面试时 30~60 秒能说完。")

    qa = [
        ("Q1　这个项目解决什么问题？为什么不用现成工具？",
         "解决“同一主体的信息散落在多种格式文件里、无法自动汇总”的问题。现成的 ETL 工具（如 Power Query、Kettle）"
         "要么只吃结构化数据，要么需要先配好固定的表结构；而这里的输入列名不统一、格式混杂，"
         "所以更合适的做法是“按记录流式读取 + 主键合并”，对输入格式的约束最小。"),

        ("Q2　为什么选“姓名”当主键？主键选错会怎样？",
         "姓名只是演示场景里最直观的公共字段，代码里做成了配置项 `PRIMARY_KEY_FIELDS`。"
         "主键选错有两个后果：选得太宽（如“城市”），会把大量不相关的人合并成一个；选得太窄（如“姓名+手机号”），"
         "会因为手机号缺失而全部匹配失败。真实业务里更稳的主键是工号、身份证号、合同编号这类唯一标识。"),

        ("Q3　怎么处理字段名不一致？",
         "维护一张别名表，把「负责人」「客户名称」这类写法映射到规范名「姓名」。匹配策略是先精确、再包含。"
         "匹配不到的字段原样保留，不丢弃——这样既不会因为表不全而漏数据，也能从结果里发现需要补充的别名。"),

        ("Q4　两份文件的数据冲突了怎么办？",
         "既不覆盖也不报错，而是保留第一个值作为主值，把其它值连同来源文件记进候选列表，最后生成冲突清单给人判断。"
         "理由是冲突往往反映真实业务状态（改过手机号、录错一位），机器没有依据判断谁对，但人一眼能看出来。"),

        ("Q5　如果记录没有主键值呢？",
         "放进 `unmatched` 列表，界面上显示条数，而不是丢弃。因为“文件里没有主键列”和“数据读完了”是两件事，"
         "静默丢弃会让用户误以为处理成功。"),

        ("Q6　PDF 里是扫描件怎么处理？",
         "先探测首页文字层长度，低于阈值判定为图片型 PDF。当前版本把 OCR 做成开关（默认关），"
         "遇到扫描件会明确提示“已跳过，需要 OCR”，而不是返回空结果让人误判。"),

        ("Q7　性能怎么样？十万条记录会卡吗？",
         "合并阶段是 O(N) 线性扫描，十万条只是一次遍历，瓶颈不在合并而在解析——尤其 PDF 的表格识别。"
         "如果要优化，方向是：Excel 用 `read_only=True` 流式读、PDF 只解析需要的页、大文件拆批处理。"),

        ("Q8　为什么用 Streamlit 而不是 Flask / Django？",
         "这个工具只有“上传 → 处理 → 展示”一次交互，Streamlit 用几十行就能实现，不需要写 HTML 和前后端接口，"
         "开发成本极低。代价是定制能力弱、并发表现一般，所以它适合内部工具和演示，不适合高并发的生产服务。"),

        ("Q9　上传的文件会留在服务器上吗？",
         "不会。`st.file_uploader` 返回的是内存对象，抽取器直接吃 `bytes`，全程不写临时文件。"
         "这既避免了云端磁盘不可写的问题，也降低了敏感文件残留在服务器的风险。"),

        ("Q10　API Key 是怎么管的？",
         "三级来源：界面手填 → 云端 Secrets → 本地 `.env`，代码只从环境读，绝不硬编码。"
         "`.env` 写进 `.gitignore`。如果密钥曾经泄漏过，正确做法是**先去平台轮换**，再清理文件里的明文。"),

        ("Q11　怎么保证密钥状态提示是准确的？",
         "用严格校验：非空、长度 ≥ 20、`sk-` 开头，三条都满足才显示绿色就绪；否则黄色警告，"
         "点按钮时直接拦截。之前的版本用 `if key:` 判断，占位符也会被当成有效值，导致“假绿灯”。"),

        ("Q12　你做了哪些测试？",
         "三层：①单元层，对表头探测、合计行过滤、别名归一分别造用例；②集成层，构造 7 个脏数据文件"
         "（多 sheet、标题行、空行、纯段落 docx、跨页表头 pdf、无主键文件、无文字层 pdf）跑全流程，"
         "校验记录数、实体数、冲突数；③端到端，用 Playwright 驱动真实浏览器走完上传和下载。"),

        ("Q13　测试里最有价值的一个用例是什么？",
         "“无文字层的 PDF”。它验证的不是解析能力，而是**系统对失败的表达能力**——"
         "它应该明确告诉你“我读不了”，而不是安静地返回 0 条。这类用例最能暴露设计的薄弱点。"),

        ("Q14　怎么加一种新格式？改动大吗？",
         "很小。新写一个 `xxx_extractor.py`，实现 `extract(path_or_bytes) -> list[Record]`，"
         "在 `core.extract_file()` 里按后缀加一个分支即可，合并、界面、导出完全不用动。这就是分层的收益。"),

        ("Q15　这个项目最难的地方是什么？",
         "不是合并算法，而是**输入的不确定性**：表头可能不在第一行、可能有多张 sheet、可能有合计行、"
         "PDF 可能是扫描件。所以大部分工作量花在“识别异常输入”上，而不是核心逻辑上。"),

        ("Q16　如果数据量到百万级，你怎么改？",
         "三条：①解析层改成流式/分批（openpyxl read_only、PDF 逐页、生成器产出记录）；"
         "②合并层仍然内存里做，但实体只存必要字段，或落 SQLite 用主键索引；③界面改成任务队列 + 进度条，"
         "不再同步等待。"),

        ("Q17　为什么冲突只保留第一个值，而不是给个“置信度”自动选？",
         "因为没有可靠的置信度来源。文件没有优先级元数据，模型判断又不可解释。与其编一个看起来聪明的规则，"
         "不如把候选和来源摆出来让人判断——这在内部工具里是更诚实的设计。"),

        ("Q18　你怎么保证不丢数据？",
         "贯穿三层：抽取层不因为列名不认识就丢列（原样保留）；合并层不因为没主键就丢记录（进 unmatched）；"
         "展示层把 unmatched 条数和冲突数都显示出来。原则是**宁可多报，不可少报**。"),

        ("Q19　部署和更新流程是怎样的？",
         "代码在 GitHub，Streamlit Cloud 直接连仓库自动构建；更新就是 `git push`，30~60 秒自动重新部署，"
         "不生效就在面板里 Reboot。密钥不走代码，走平台的 Secrets 配置。"),

        ("Q20　这个项目你最大的收获是什么？",
         "两个。一是**输入永远比你想的脏**，所以异常识别要和核心逻辑同等对待；"
         "二是**状态提示不能说谎**——假绿灯比没有提示更糟，因为它让人失去对系统的信任。"),
    ]
    for q, a in qa:
        h2(doc, q)
        p(doc, a, indent=False)

    # ---------------- 第4章
    h1(doc, "第 4 章　可能被追问的深水区")
    p(doc, "这些问题没有标准答案，但面试官常用来看你有没有真的想过。给出思路即可，别硬编。")

    deep = [
        ("追问 1：别名表怎么维护？几百个字段怎么办？",
         "短期靠人工维护 + 从结果里的“野字段”反推补充；中期可以自动聚类列名（编辑距离 + 共现），"
         "把候选别名推给人确认；长期应该让业务方维护一份字段字典，代码只读。"),
        ("追问 2：同名不同人怎么区分？",
         "这是主键选择的经典问题。做法是允许复合主键（姓名 + 手机号 / 姓名 + 部门），"
         "或在发现同名但其它字段完全不重叠时提示“可能是两个人”。当前版本只做了简单的主键匹配，这是已知限制。"),
        ("追问 3：PDF 表格识别不准怎么办？",
         "`find_tables()` 依赖表格线，无线表格（用空格对齐的）会失败。退路是按 x 坐标聚类文本块自行重建列。"
         "准确率不够时，正确做法是标注一批样本量化准确率，而不是凭感觉调参。"),
        ("追问 4：合并结果怎么保证可复现？",
         "文件处理顺序会影响“谁是主值”，所以要固定顺序（按文件名排序）并把顺序记录在输出里。"
         "更彻底的做法是输出所有候选而不选主值，让下游自己决定。"),
        ("追问 5：多用户同时用会怎样？",
         "Streamlit 每个会话独立执行脚本，内存里的实体不共享，所以不会互相污染；"
         "但单进程并发能力有限，多人同时传大文件会互相拖慢。生产化需要换异步任务 + 队列。"),
        ("追问 6：为什么不用 pandas 直接 concat？",
         "pandas 要求先对齐列，而这里各文件列名不统一、表头位置不固定，对齐阶段就会大量丢列。"
         "流式逐条挂载对输入的要求最低。当然，如果输入规范，pandas 会更简洁。"),
        ("追问 7：大模型那一步会不会泄漏数据？",
         "会，取决于服务商。所以设计上把大模型做成**可选步骤**：不填密钥也能完成合并和导出，"
         "报告只是附加功能。真要上生产，应该先脱敏（去手机号、身份证）再送模型。"),
        ("追问 8：怎么判断这个工具“能用”了？",
         "给三个可量化判据：①脏数据回归集 0 失败；②合并结果人工抽查 20 条全部正确；"
         "③非技术同事在不看文档的情况下能独立完成一次上传和分析。"),
    ]
    for q, a in deep:
        h3(doc, q)
        p(doc, a, indent=False)

    # ---------------- 第5章
    h1(doc, "第 5 章　如果重做，我会改什么")
    bullet(doc, "**复合主键**：支持「姓名 + 手机号」这类组合，解决同名问题。")
    bullet(doc, "**抽取器插件化**：用注册表 + 后缀分派替代 if/elif，新增格式不用改核心文件。")
    bullet(doc, "**字段字典外置**：别名表从代码挪到 YAML，业务方能自己维护。")
    bullet(doc, "**任务化**：大文件走后台任务 + 进度条，而不是同步阻塞界面。")
    bullet(doc, "**可观测**：每次处理输出一份“诊断报告”——读了多少条、跳过多少、为什么跳过。")
    bullet(doc, "**测试前移**：脏数据样本集应该在写第一行代码前就准备好，而不是事后补。")

    # ---------------- 第6章
    h1(doc, "第 6 章　一页速记卡")
    p(doc, "面试前十分钟看这一页就够。", indent=False)
    table(doc,
          ["要点", "一句话"],
          [
              ["核心模型", "主键在内存建实体，逐文件把字段挂上去（struct + 指针）"],
              ["三层架构", "抽取器 → 归一化 → 实体合并，界面和引擎分离"],
              ["冲突策略", "保留首个值 + 记录候选与来源，交给人判断"],
              ["不丢数据", "野字段原样保留、无主键进 unmatched、界面显示跳过原因"],
              ["脏输入防御", "表头打分探测、合计行过滤、遍历全部 sheet、扫描件显式报错"],
              ["安全", "密钥只从环境/Secrets 读，.env 入 gitignore，泄漏先轮换"],
              ["状态诚实", "就绪判断基于真实探测（长度/前缀/端口），不做假绿灯"],
              ["测试", "7 个脏文件回归 + Playwright 端到端"],
              ["演示数字", "4 文件 17 记录 → 9 实体 1 冲突"],
              ["最大收获", "输入比想象脏；提示不能说谎"],
          ],
          widths=[3.6, 13.0])

    path = OUT / "复盘文档_踩坑记录与面试问答.docx"
    doc.save(path)
    return path


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    files = [build_tutorial(), build_review()]
    for f in files:
        print(f"{f.name}  {f.stat().st_size / 1024:.1f} KB")


if __name__ == "__main__":
    main()