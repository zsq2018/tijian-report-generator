"""成都市第一人民医院体检报告的网页界面。"""
from datetime import date

import streamlit as st

from first_people import render_first_people
from first_people_batch import (
    SIMPLE_COLUMNS, TEMPLATE, Person, build_person, bundle, generate,
    read_workbook, template_bytes,
)


def _template():
    if not TEMPLATE.is_file():
        st.error("找不到这份 Word 模板，请检查模板目录。")
        return None
    return TEMPLATE


def render_first_people_review() -> None:
    """单人生成。"""
    st.subheader("成都市第一人民医院体检报告")
    st.caption("标红的字段全部替换；未标红的内容（结论、图片、签章）保持原样。")
    template = _template()
    if template is None:
        return

    with st.form("c1_single"):
        st.markdown("#### 基本信息")
        left, right = st.columns(2)
        name = left.text_input("姓名", key="c1:name")
        idcard = right.text_input("身份证号", key="c1:idcard", max_chars=18)
        exam_day = st.date_input("体检日期", value=date.today(), key="c1:day")

        st.markdown("#### 体检数据")
        col1, col2, col3 = st.columns(3)
        height = col1.text_input("身高（cm）", key="c1:height")
        weight = col2.text_input("体重（kg）", key="c1:weight")
        bmi = col3.text_input("体重指数（留空自动算）", key="c1:bmi")
        col1, col2 = st.columns(2)
        sbp = col1.text_input("收缩压", key="c1:sbp")
        dbp = col2.text_input("舒张压", key="c1:dbp")
        st.caption("性别、年龄由身份证算出；视力、心率、各项化验值自动生成正常值。")

        st.markdown("#### 体检编号（留空自动生成）")
        exam_no = st.text_input("体检编号", key="c1:examno")

        submitted = st.form_submit_button("生成报告", type="primary")

    if not submitted:
        return
    if not name.strip():
        st.error("请填写姓名")
        return
    if not idcard.strip():
        st.error("请填写身份证号")
        return

    raw = {
        "name": name.strip(),
        "idcard": idcard.strip().upper(),
        "height": height.strip(),
        "weight": weight.strip(),
        "bmi": bmi.strip(),
        "sbp": sbp.strip(),
        "dbp": dbp.strip(),
        "exam_no": exam_no.strip(),
        "exam_day": exam_day.isoformat(),
    }
    person = Person(1, raw)
    try:
        filled = build_person(person)
    except ValueError as error:
        st.error(str(error))
        return
    filled["exam_day"] = exam_day

    try:
        content = render_first_people(template, filled, seed=None)
    except ValueError as error:
        st.error(f"生成失败：{error}")
        return

    for note in person.notes:
        st.warning(note)
    st.success("报告已生成。")
    st.download_button(
        "下载报告",
        data=content,
        file_name=f"{filled['name']}_{exam_day:%Y-%m-%d}_体检报告.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
    )


def render_first_people_batch() -> None:
    """批量生成。"""
    st.subheader("成都市第一人民医院：批量生成")
    st.caption("上传填好的名单，一次生成多份报告。化验值由系统按参考范围自动生成正常值。")
    template = _template()
    if template is None:
        return

    st.download_button(
        "下载空白名单模板",
        data=template_bytes(),
        file_name="成都一院_人员信息模板.xlsx",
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
            st.session_state["c1_reports"] = reports
            st.success(f"已生成 {len(reports)} 份报告。")

    reports = st.session_state.get("c1_reports")
    if reports:
        st.download_button(
            "下载全部报告（ZIP）",
            data=bundle(reports),
            file_name="成都一院体检报告.zip",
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
                key=f"c1_dl:{name}",
            )
