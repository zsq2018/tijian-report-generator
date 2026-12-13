"""成都市第三人民医院体检报告生成器（独立入口）。"""
import streamlit as st

from chengdu_third_page import render_chengdu_third_batch, render_chengdu_third_review

st.set_page_config(page_title="成都市第三人民医院体检报告", page_icon="🏥", layout="wide")

st.title("成都市第三人民医院体检报告")

mode = st.radio(
    "模式",
    ["批量生成", "单人生成"],
    horizontal=True,
    label_visibility="collapsed",
)

if mode == "批量生成":
    render_chengdu_third_batch()
else:
    render_chengdu_third_review()
