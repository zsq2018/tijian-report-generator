"""成都市第三人民医院体检报告的网页界面。"""
from datetime import date
from pathlib import Path

import streamlit as st

from chengdu_third_batch import (
    SIMPLE_COLUMNS, bundle, generate, read_workbook, template_bytes,
)
from report_templates import CHENGDU_THIRD, REPORT_TEMPLATES
from chengdu_third import render_chengdu_third


def _template():
    template = REPORT_TEMPLATES[CHENGDU_THIRD]
    if not template.path.is_file():
        st.error("找不到这份 Word 模板，请检查模板目录。")
        return None
    return template


def render_chengdu_third_review() -> None:
    """单人生成。"""
    st.subheader("成都市第三人民医院体检报告")
    st.caption("标红的字段全部替换；未标红的内容（结论、图片、签章）保持原样。")
    template = _template()
    if template is None:
        return

    with st.form("chengdu_third_single"):
        st.markdown("#### 基本信息")
        left, right = st.columns(2)
        name = left.text_input("姓名", key="c3:name")
        idcard = right.text_input("身份证号", key="c3:idcard", max_chars=18)
        col1, col2, col3 = st.columns(3)
        gender = col1.selectbox("性别", ["", "男", "女"], key="c3:gender")
        age = col2.text_input("年龄（留空自动算）", key="c3:age")
        exam_day = col3.date_input("体检日期", value=date.today(), key="c3:day")

        st.markdown("#### 体检数据")
        col1, col2, col3 = st.columns(3)
        height = col1.text_input("身高（cm）", key="c3:height")
        weight = col2.text_input("体重（kg）", key="c3:weight")
        bmi = col3.text_input("体重指数（留空自动算）", key="c3:bmi")
        col1, col2, col3 = st.columns(3)
        sbp = col1.text_input("收缩压", key="c3:sbp")
        dbp = col2.text_input("舒张压", key="c3:dbp")
        col1, col2 = st.columns(2)
        vision_left = col1.text_input("左眼视力", key="c3:vleft")
        vision_right = col2.text_input("右眼视力", key="c3:vright")

        st.markdown("#### 编号（留空自动生成）")
        col1, col2 = st.columns(2)
        archive_no = col1.text_input("健康档案号", key="c3:archive")
        exam_no = col2.text_input("体检编号", key="c3:examno")

        submitted = st.form_submit_button("生成报告", type="primary")

    if not submitted:
        return
    if not name.strip():
        st.error("请填写姓名")
        return
    if not idcard.strip():
        st.error("请填写身份证号")
        return

    data = {
        "name": name.strip(),
        "idcard": idcard.strip().upper(),
        "gender": gender,
        "age": age.strip(),
        "height": height.strip(),
        "weight": weight.strip(),
        "bmi": bmi.strip(),
        "sbp": sbp.strip(),
        "dbp": dbp.strip(),
        "vision_left": vision_left.strip(),
        "vision_right": vision_right.strip(),
        "archive_no": archive_no.strip(),
        "exam_no": exam_no.strip(),
        "exam_day": exam_day,
    }
    # 留空的年龄、编号等按同一套规则补全，与批量生成保持一致。
    from chengdu_third_batch import Person, build_person

    person = Person(1, {k: ("" if v is None else str(v)) for k, v in data.items()})
    try:
        filled = build_person(person)
    except ValueError as error:
        st.error(str(error))
        return
    filled["exam_day"] = exam_day

    try:
        content = render_chengdu_third(template.path, filled, seed=None)
    except ValueError as error:
        st.error(f"生成失败：{error}")
        return

    st.success("报告已生成。")
    st.download_button(
        "下载报告",
        data=content,
        file_name=f"{filled['name']}_{exam_day:%Y-%m-%d}_体检报告.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
    )


def render_chengdu_third_batch() -> None:
    """批量生成。"""
    st.subheader("成都市第三人民医院：批量生成")
    st.caption("上传填好的名单，一次生成多份报告。化验值由系统按参考范围自动生成正常值。")
    template = _template()
    if template is None:
        return

    st.download_button(
        "下载空白名单模板",
        data=template_bytes(),
        file_name="成都三院_人员信息模板.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    upload = st.file_uploader("上传填好的名单（.xlsx）", type=["xlsx"])
    if upload is None:
        return

    try:
        people = read_workbook(upload.getvalue())
    except ValueError as error:
        st.error(str(error))
        return

    st.write(f"共 {len(people)} 人")
    preview = [
        {"行号": p.row, "姓名": p.data.get("name", ""), "身份证号": p.data.get("idcard", "")}
        for p in people
    ]
    st.dataframe(preview, use_container_width=True, hide_index=True)

    if st.button("批量生成全部报告", type="primary"):
        with st.spinner("正在生成…"):
            reports, errors, notes = generate(upload.getvalue())
        if errors:
            st.error("以下人员未生成：")
            for line in errors:
                st.write("- " + line)
        if notes:
            st.warning("以下数据本身前后对不上，已按你填写的原样保留，请核对：")
            for line in notes:
                st.write("- " + line)
        if reports:
            st.session_state["c3_reports"] = reports
            st.success(f"已生成 {len(reports)} 份报告。")

    reports = st.session_state.get("c3_reports")
    if reports:
        st.download_button(
            "下载全部报告（ZIP）",
            data=bundle(reports),
            file_name="成都三院体检报告.zip",
            mime="application/zip",
            type="primary",
        )
        st.write("单独下载：")
        for name, content in reports:
            st.download_button(
                name,
                data=content,
                file_name=name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key=f"c3_dl:{name}",
            )
