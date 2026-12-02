import json
import os
import sys
from pathlib import Path

import streamlit as st

sys.path.insert(0, str(Path(__file__).resolve().parent))
import config
import ui
from core import chongtuBaogao, daoChu, jianCangku, chouWenjian

BASE_DIR = Path(__file__).resolve().parent
DOTENV = BASE_DIR / ".env"

DEVELOPER_EMAIL = "chen2604329@qq.com"
APP_NAME = "多源文件数据合并助手"
APP_VERSION = "v1.0.2"
COPYRIGHT = f"© 2026 {APP_NAME} · 保留所有权利"
SUBTITLE = "Excel / Word / PDF 跨源数据按主键合并为统一实体，并调用大模型生成结构化分析报告。"

DEFAULT_BASE_URL = "https://api.deepseek.com/v1"
DEFAULT_MODEL = "deepseek-chat"

SYSTEM_PROMPT = """
你是一个专业的企业数据分析员。
请阅读我提供的 JSON 数据，并完成以下任务：
1. 【内容总结】：用一句话总结这批数据的核心内容。
2. 【关联分析】：列出数据中关联最多（出现频率最高）的实体（如人名或项目名），并说明理由。
3. 【核心提取】：整理出最关键的业务信息（如人员名单、对应的合同与手机号等），请用 Markdown 表格形式展示。
"""


def duEnv(path: Path) -> None:
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ.setdefault(key.strip(), value.strip())


def secret_or_env(name: str, default: str = "") -> str:
    try:
        if name in st.secrets:
            value = str(st.secrets[name]).strip()
            if value:
                return value
    except Exception:
        pass
    return (os.getenv(name) or default).strip()


def is_valid_key(key: str) -> bool:
    key = (key or "").strip()
    return len(key) >= 20 and key.startswith("sk-")


def resolve_api_key(typed: str) -> str:
    return (typed or "").strip() or secret_or_env("OPENAI_API_KEY")


def run_llm(api_key: str, base_url: str, model: str, payload: dict) -> str:
    from openai import OpenAI

    client = OpenAI(api_key=api_key, base_url=base_url)
    data_str = json.dumps(payload, ensure_ascii=False, indent=2)
    response = client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": f"以下是合并后的多源异构文件数据：\n{data_str}"},
        ],
        temperature=0.3,
        max_tokens=1500,
    )
    return response.choices[0].message.content


st.set_page_config(
    page_title=APP_NAME,
    page_icon="▦",
    layout="wide",
    initial_sidebar_state="expanded",
)

duEnv(DOTENV)
ui.injectcss()

with st.sidebar:
    st.subheader("合并设置")
    _options = list(config.FIELD_ALIASES) + ["自定义"]
    _default = _options.index("姓名") if "姓名" in _options else 0
    _choice = st.selectbox("主键字段", _options, index=_default)
    if _choice == "自定义":
        key_field = st.text_input("主键名", value="姓名").strip() or "姓名"
    else:
        key_field = _choice
    st.caption("按这个字段把不同文件里的同一条记录合并成一个实体")
    st.divider()

    st.subheader("模型配置")
    st.caption("留空则读取项目根目录 `.env` 中的配置")

    api_key_input = st.text_input(
        "API Key", value="", type="password",
        placeholder="留空 = 使用 .env 中的 OPENAI_API_KEY",
    )
    base_url_input = st.text_input(
        "Base URL", value=secret_or_env("OPENAI_BASE_URL", DEFAULT_BASE_URL)
    )
    model_input = st.text_input(
        "Model", value=secret_or_env("OPENAI_MODEL", DEFAULT_MODEL)
    )

    effective_key = resolve_api_key(api_key_input)
    valid_key = is_valid_key(effective_key)

    if valid_key:
        st.success("✅ 密钥已就绪，随时可以开始分析。")
    else:
        st.warning("⚠️ 未检测到有效 API Key，请在左侧输入或检查云端 Secrets 配置。")

    if st.button("测试连接", use_container_width=True):
        if not valid_key:
            st.error("请先配置有效的 API Key")
        else:
            try:
                with st.spinner("正在测试连接……"):
                    run_llm(effective_key, base_url_input.strip(),
                            model_input.strip(), {"ping": 1})
                st.success("连接成功")
            except Exception as exc:
                st.error(f"连接失败：{exc}")

    st.divider()
    ui.about(DEVELOPER_EMAIL, APP_VERSION, COPYRIGHT)

ui.header(APP_NAME, [key_field], SUBTITLE)
ui.section("文件上传")

with st.container(border=True):
    uploaded = st.file_uploader(
        "拖拽文件到此处，或点击选择（支持多选）",
        type=["xlsx", "xlsm", "docx", "pdf"],
        accept_multiple_files=True,
        help="文件仅在内存中解析，不会保存到本地 input/ 目录",
    )

    if uploaded:
        st.dataframe(
            [
                {"文件名": f.name, "类型": Path(f.name).suffix.lower(),
                 "大小(KB)": round(f.size / 1024, 1)}
                for f in uploaded
            ],
            use_container_width=True,
            hide_index=True,
        )

col_run, col_clear, _ = st.columns([1.2, 1, 2.4])
run_clicked = col_run.button("开始合并并分析", type="primary", use_container_width=True)
if col_clear.button("清空结果", use_container_width=True):
    for key in ("payload", "report", "errors"):
        st.session_state.pop(key, None)


def merge_uploaded(files, errors: list, key_fields=None) -> dict:
    records = []
    progress = st.progress(0.0, text="正在解析文件……")
    for index, file in enumerate(files, start=1):
        try:
            records.extend(chouWenjian(file.name, file.getvalue()))
        except Exception as exc:
            errors.append(f"{file.name}：{exc}")
        progress.progress(index / len(files), text=f"已解析 {index}/{len(files)} 个文件")
    progress.empty()

    store = jianCangku(records, key_fields)
    return daoChu(records, store)


if run_clicked:
    if not uploaded:
        st.warning("请先上传至少一个文件")
    elif not valid_key:
        st.error("请先配置有效的 API Key")
        st.stop()
    else:
        errors = []
        payload = merge_uploaded(uploaded, errors, [key_field])

        report = ""
        try:
            with st.spinner(f"正在调用 {model_input.strip()} 进行分析……"):
                report = run_llm(effective_key, base_url_input.strip(),
                                 model_input.strip(), payload)
        except Exception as exc:
            errors.append(f"AI 分析失败：{exc}")

        st.session_state.update(payload=payload, report=report, errors=errors)

for message in st.session_state.get("errors") or []:
    st.error(message)

payload = st.session_state.get("payload")
report = st.session_state.get("report", "")

if payload:
    stats = payload["summary"]
    left, middle, right, last = st.columns(4)
    left.metric("输入文件", stats["files"])
    middle.metric("抽取记录", stats["records"])
    right.metric("合并实体", stats["entities"])
    last.metric("冲突字段", stats["conflict_fields"])

    tab_data, tab_conflict, tab_report = st.tabs(
        ["结构化数据", "冲突报告", "AI 分析报告"]
    )

    with tab_data:
        st.caption("按主键合并后的完整实体，包含字段来源与冲突信息")
        st.json(payload, expanded=False)
        st.download_button(
            "下载合并结果 JSON",
            data=json.dumps(payload, ensure_ascii=False, indent=2),
            file_name="merged.json",
            mime="application/json",
        )

    with tab_conflict:
        conflict_md = chongtuBaogao(payload)
        st.markdown(conflict_md)
        st.download_button(
            "下载冲突报告",
            data=conflict_md,
            file_name="conflicts.md",
            mime="text/markdown",
        )

    with tab_report:
        if report:
            st.markdown(report)
            st.download_button(
                "下载 Markdown 报告",
                data=report,
                file_name="ai_analysis_report.md",
                mime="text/markdown",
            )
        else:
            st.info("暂无 AI 报告。配置 API Key 后重新点击「开始合并并分析」。")
else:
    st.info("上传文件后点击「开始合并并分析」。支持 .xlsx / .xlsm / .docx / .pdf，多个文件会按主键自动合并。")

ui.footer(APP_NAME, APP_VERSION, DEVELOPER_EMAIL, COPYRIGHT)
