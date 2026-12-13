"""成都市第一人民医院体检报告生成器（独立入口）。"""
import streamlit as st

from first_people_page import render_first_people_batch, render_first_people_review

st.set_page_config(
    page_title="成都市第一人民医院体检报告",
    page_icon="🏥",
    layout="wide",
)

st.title("成都市第一人民医院体检报告")
st.caption("成都市中西医结合医院 · 健康管理中心")

mode = st.radio(
    "模式",
    ["批量生成", "单人生成"],
    horizontal=True,
    label_visibility="collapsed",
)

if mode == "批量生成":
    render_first_people_batch()
else:
    render_first_people_review()
