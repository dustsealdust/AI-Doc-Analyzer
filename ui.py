# -*- coding: utf-8 -*-
"""展示层：CSS、页头、章节标题、侧边栏「关于」、页脚。

只放排版，不放业务逻辑——app.py 里剩下的应该全是流程。
"""
import streamlit as st

CSS = """
  .block-container {padding-top: 1.8rem; padding-bottom: 1rem; max-width: 1180px;}
  #MainMenu, footer {visibility: hidden;}
  [data-testid="stToolbar"], [data-testid="stDecoration"] {display: none;}

  .app-header {
    padding: 26px 30px;
    border-radius: 14px;
    background: linear-gradient(120deg, #0f172a 0%, #1d4ed8 100%);
    color: #ffffff;
    margin-bottom: 18px;
  }
  .app-header .title {font-size: 26px; font-weight: 700; letter-spacing: .5px;}
  .app-header .subtitle {font-size: 13.5px; opacity: .82; margin-top: 8px; line-height: 1.7;}
  .app-header .tag {
    display: inline-block; margin-top: 14px; padding: 3px 10px;
    font-size: 12px; border-radius: 999px;
    background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.22);
  }

  .section-title {
    font-size: 15px; font-weight: 600; color: #0f172a;
    margin: 6px 0 10px 0; padding-left: 9px; border-left: 3px solid #1d4ed8;
  }

  div[data-testid="stMetric"] {
    background: #f8fafc; border: 1px solid #e6eaf2;
    border-radius: 10px; padding: 12px 14px;
  }
  div[data-testid="stMetricValue"] {font-size: 22px;}

  .app-footer {
    margin-top: 26px; padding-top: 14px; border-top: 1px solid #e6eaf2;
    font-size: 12.5px; color: #6b7280; line-height: 1.9;
  }
  .app-footer strong {color: #374151;}
  .stButton > button {border-radius: 8px;}
"""


def inject_css() -> None:
    st.markdown(f"<style>{CSS}</style>", unsafe_allow_html=True)


def header(app_name: str, key_fields, subtitle: str) -> None:
    st.markdown(
        f"""
    <div class="app-header">
      <div class="title">{app_name}</div>
      <div class="subtitle">{subtitle}</div>
      <div class="tag">当前主键：{'、'.join(key_fields)}</div>
      <div class="tag">支持格式：.xlsx / .xlsm / .docx / .pdf</div>
    </div>
    """,
        unsafe_allow_html=True,
    )


def section(title: str) -> None:
    st.markdown(f'<div class="section-title">{title}</div>', unsafe_allow_html=True)


def about(email: str, version: str, copyright_text: str) -> None:
    """侧边栏底部的署名区。"""
    st.subheader("关于")
    st.markdown(
        f"""
        <div style="font-size:13px;line-height:2;color:#374151;">
          <div><strong>开发者</strong>：{email}</div>
          <div><strong>版本</strong>：{version}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.caption("本工具为原创软件，受著作权法保护。未经许可，禁止复制、二次分发或商业使用。")
    st.caption(copyright_text)


def footer(app_name: str, version: str, email: str, copyright_text: str) -> None:
    st.markdown(
        f"""
    <div class="app-footer">
      <div><strong>{app_name}</strong> {version} · 开发者 <strong>{email}</strong></div>
      <div>{copyright_text}。本软件为原创作品，未经开发者书面许可，不得复制、修改、二次分发或用于商业用途。</div>
    </div>
    """,
        unsafe_allow_html=True,
    )