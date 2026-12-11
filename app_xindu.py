"""成都市新都区第三人民医院体检报告 —— 独立部署入口。

这个文件只服务新都三院，和第二人民医院的 app.py 互不影响。
单独部署：streamlit run app_xindu.py --server.port $PORT
"""
import streamlit as st

from report_templates import REPORT_TEMPLATES, XINDU_THIRD
from xindu_page import render_xindu_batch, render_xindu_review

TEMPLATE = REPORT_TEMPLATES[XINDU_THIRD]

st.set_page_config(page_title="新都三院体检报告", page_icon="📋", layout="centered")
st.title("📋 新都区第三人民医院 体检报告")

if not TEMPLATE.path.is_file():
    st.error(f"找不到模板文件：{TEMPLATE.path.name}，请确认它和本文件放在一起。")
    st.stop()

mode = st.radio(
    "选择模式",
    ["📝 单人生成", "📦 批量生成（上传 Excel）"],
    horizontal=True,
    key="xindu:mode",
)
if mode == "📦 批量生成（上传 Excel）":
    render_xindu_batch(TEMPLATE)
else:
    render_xindu_review(TEMPLATE)
