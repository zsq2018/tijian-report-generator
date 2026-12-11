"""Streamlit form for the red-marked Xindu template fields."""
import random
from datetime import date

import streamlit as st

import xindu_batch
from report_templates import ReportTemplate
from xindu_draft import render_xindu_draft
from xindu_review import (
    INVALID, MEASUREMENTS, OUTSIDE, PENDING,
    read_marked_labs, review_fields, shanghai_today,
)
from xindu_schedule import check_plan, plan_visit


def _plan_fields(exam_date, sequence, start, seed):
    """按流水和开始时间排一个人的项目时间，返回可直接填进表单的字段。"""
    plan = plan_visit(exam_date, sequence, start, random.Random(seed))
    check_plan(plan)
    return plan.as_fields()


def render_xindu_review(template: ReportTemplate) -> None:
    st.subheader(template.title)
    st.caption("只改红色字段。非红文字、图片、签章和表格保留原样。")
    st.info("样稿仅供核对，不是医院重新签发的报告。未提供的实测值标为 —，编号缺位标为 ?；未录入的时分不猜填。")
    if not template.path.is_file():
        st.error("找不到这份 Word 模板，请检查模板目录。")
        return
    try:
        panels = read_marked_labs(template.path)
    except ValueError as exc:
        st.error(f"无法读取模板的标红项目：{exc}")
        return

    raw = {}

    def field(key, label, *, parent=st, **kwargs):
        raw[key] = parent.text_input(label, key=f"xindu:{key}", **kwargs)

    with st.form("xindu_marked_fields"):
        st.markdown("#### 体检表")
        exam_date = st.date_input("体检日期（北京时间）", value=shanghai_today())
        same_day = st.checkbox(
            "待填日期先按体检日显示",
            help="只影响未录入的总检和检查日期；已输入的日期优先，不自动生成时分。",
        )
        first, second = st.columns(2)
        field("name", "姓名", parent=first, max_chars=50)
        field("idcard", "身份证号", parent=second, max_chars=18, help="按体检日计算周岁，并读取身份证号的性别位。")
        field("phone", "电话（手机号）", parent=first, max_chars=11)
        field("summary_date", "总检日期", parent=second, placeholder="YYYY-MM-DD")
        first, second, third = st.columns(3)
        field("height", "身高（cm）", parent=first)
        field("weight", "体重", parent=second)
        raw["weight_unit"] = third.selectbox(
            "体重单位", ["请选择", "kg", "斤"],
            format_func=lambda value: "公斤（kg）" if value == "kg" else value,
        )
        first, second = st.columns(2)
        for index, (key, label, unit) in enumerate(MEASUREMENTS):
            field(key, f"{label}（{unit}）" if unit else label, parent=(first, second)[index % 2])
        st.caption("BMI 根据录入的身高和体重计算；未确认体重单位时不计算。")

        field(
            "case_sequence", "病员号当日流水（两张检验单共用）", placeholder="例如 11",
            help="填写 1–99。病员号 = YYMMDD + 00 + 两位流水，生化检验和血常规使用同一病员号；心电图病历号也用这个流水。",
        )
        for panel, items in panels.items():
            with st.expander(f"{panel}（{len(items)} 项标红结果）"):
                field(f"{panel}:number", "编号（No.）", max_chars=2, help="照录本张检验单的两位短编号，保留前导零。")
                st.caption("采集与接收时间一致；报告时间约晚 2 小时；打印时间比报告时间晚 3–6 分钟。")
                columns = st.columns(3)
                for col, (key, label) in zip(columns, (("collected", "采集时间"), ("reported", "报告时间"), ("printed", "打印时间"))):
                    field(f"{panel}:{key}", label, parent=col, placeholder="HH:MM", help="同日只填 HH:MM；跨日填 YYYY-MM-DD HH:MM。")
                columns = st.columns(2)
                for index, item in enumerate(items):
                    caption = f"参考范围 {item.reference}"
                    if item.unit:
                        caption += f" {item.unit}"
                    field(f"{panel}:lab:{item.code}", f"{item.label} ({item.code})", parent=columns[index % 2], help=caption)

        with st.expander("心电图"):
            first, second, third = st.columns(3)
            field("ecg_record", "病历号", parent=first, max_chars=12, help="与病员号同一流水，年份写四位。")
            field("ecg_hr", "平均心率（bpm）", parent=second)
            field("ecg_time", "检查时间", parent=third, placeholder="HH:MM:SS", help="须晚于采集时间；同日只填 HH:MM:SS，跨日填 YYYY-MM-DD HH:MM:SS。")
        submitted = st.form_submit_button("只替换红字并生成 Word")

    if submitted:
        rows = review_fields(exam_date, raw, panels)
        draft = None
        draft_error = ""
        if not raw["name"].strip():
            draft_error = "请填写姓名后生成样稿。"
        elif not any(row.status == INVALID for row in rows):
            try:
                draft = render_xindu_draft(template.path, rows, assume_exam_day=same_day)
            except (OSError, ValueError) as exc:
                draft_error = f"无法生成 Word 样稿：{exc}"
        st.session_state["xindu:red_only_checked"] = rows, draft, draft_error
    result = st.session_state.get("xindu:red_only_checked")
    if result is None:
        return

    rows, draft, draft_error = result
    if draft_error:
        st.error(draft_error)
    invalid = [row for row in rows if row.status == INVALID]
    outside = [row for row in rows if row.status == OUTSIDE]
    pending = [row for row in rows if row.status == PENDING]
    if invalid:
        st.error(f"有 {len(invalid)} 处需更正，请查看下方的核对状态。")
    if outside:
        st.warning(f"有 {len(outside)} 项超出模板参考范围，录入值已原样保留，请按实测结果核对。")
    if pending:
        st.info(f"有 {len(pending)} 处红字待确认。导出时，未知的时分、编号和实测值用占位符标记。")
    if draft:
        st.download_button(
            "下载仅替换红字的 Word 样稿",
            data=draft,
            file_name="新都区第三人民医院_红字替换样稿.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    with st.expander("查看上次提交的字段核对结果", expanded=bool(invalid)):
        st.table([row.display() for row in rows])


def render_xindu_batch(template: ReportTemplate) -> None:
    """上传 Excel 批量生成，和之前第二人民医院那套一样。"""
    st.subheader(f"{template.title} · 批量生成")
    st.caption("上传 Excel，一次生成全批人的体检报告，打包成 ZIP 下载。")
    if not template.path.is_file():
        st.error("找不到这份 Word 模板，请检查模板目录。")
        return

    st.download_button(
        "下载 Excel 模板（含表头与填写说明）",
        data=xindu_batch.template_bytes(),
        file_name="新都三院_人员信息模板.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    st.caption("只有「姓名」「身份证号」「身高」必填；体重、流水、时间、编号、化验结果留空时按规则自动生成。")

    uploaded = st.file_uploader("选择 Excel 文件", type=["xlsx"], key="xindu:batch:file")
    first, second, third = st.columns(3)
    exam_date = first.date_input("体检日期（北京时间）", value=shanghai_today(), key="xindu:batch:date")
    start = second.text_input("第一位开始时间", value="08:00", key="xindu:batch:start", placeholder="HH:MM")
    base = third.number_input("起始流水", min_value=1, max_value=99, value=11, key="xindu:batch:base")

    if uploaded is None:
        return
    payload = uploaded.getvalue()
    try:
        people = xindu_batch.read_workbook(payload)
    except ValueError as exc:
        st.error(f"无法读取表格：{exc}")
        return
    st.success(f"共读到 {len(people)} 人：{'、'.join(person.name for person in people)}")
    st.table([{"行号": person.row, "姓名": person.name,
               "身份证号": person.data.get("idcard", ""),
               "身高": person.data.get("height", ""),
               "体重": person.data.get("weight", "")} for person in people])

    if not st.button("批量生成全部报告", key="xindu:batch:go", use_container_width=True):
        return
    with st.spinner("正在生成…"):
        try:
            reports, errors = xindu_batch.generate(
                payload, exam_date=exam_date, start_sequence=int(base), start_time=start,
            )
        except ValueError as exc:
            st.error(f"生成失败：{exc}")
            return
    for message in errors:
        st.error(message)
    if not reports:
        st.warning("没有生成任何报告，请先修正上面的问题。")
        return
    st.success(f"已生成 {len(reports)} 份报告。")
    st.download_button(
        "下载全部报告（ZIP）",
        data=xindu_batch.bundle(reports),
        file_name=f"新都三院体检报告_{exam_date.isoformat()}.zip",
        mime="application/zip",
        use_container_width=True,
    )
