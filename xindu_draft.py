"""Update red fields in a copy, marking missing inputs rather than copying old values."""
from copy import copy
from datetime import date
from hashlib import sha256
from io import BytesIO
from itertools import groupby
from pathlib import Path
import re
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

from xindu_review import INVALID, LAB_HEADERS, RED, ReviewRow

# Fixed field positions for this specific template version.
SOURCE_SHA256 = "9dd76a7249a7799b292f6c64e3deb2de11667806fb7bfc271db581694024ffa2"
DECIMAL = r"[0-9]+(?:\.[0-9]+)?"
DAY = r"[0-9]{4}-[0-9]{2}-[0-9]{2}"
CLOCK = r"[0-9]{2}:[0-9]{2}"
PERSON = r"\S+"
CASE = r"[0-9]{10}"
UNFILLED = "—"
UNFILLED_CLOCK = "--:--"
UNFILLED_DAY = "????-??-??"
MEASUREMENTS = (
    (0, 3, 1, "体检日期", DAY),
    (0, 8, 0, "姓名", PERSON),
    (0, 13, 0, "性别", r"[男女]"),
    (1, 13, 0, "年龄", r"[0-9]+"),
    (2, 5, 0, "身份证号", r"[0-9]{17}[0-9Xx]"),
    (3, 5, 0, "电话", r"[0-9]{11}"),
    (5, 5, 0, "左眼裸眼视力", DECIMAL),
    (6, 5, 0, "右眼裸眼视力", DECIMAL),
    (9, 4, 0, "身高", DECIMAL),
    (9, 8, 1, "体重指数 BMI", DECIMAL),
    (9, 13, 0, "收缩压", DECIMAL),
    (10, 4, 0, "体重", DECIMAL),
    (10, 13, 0, "舒张压", DECIMAL),
    (21, 0, 8, "总检日期", DAY),
)


def _red_groups(paragraph):
    return [tuple(runs) for is_red, runs in groupby(paragraph.runs, lambda r: r.font.color.rgb == RED) if is_red]


def _get_run_text(run_element):
    return "".join(node.text or "" for node in run_element.findall(qn("w:t")))


def _replace_red_span(nodes, start, end, value):
    """Write only the matched value, keeping existing run and text elements."""
    spans = []
    offset = 0
    for node in nodes:
        text = node.text or ""
        cursor = offset + len(text)
        if offset < end and start < cursor:
            spans.append((node, max(0, start - offset), min(len(text), end - offset)))
        offset = cursor
    changed = False
    for index, (node, left, right) in enumerate(spans):
        text = node.text or ""
        if index == len(spans) - 1:
            fragment = value
        else:
            width = right - left
            fragment, value = value[:width], value[width:]
        updated = text[:left] + fragment + text[right:]
        if text != updated:
            node.text = updated
            changed = True
    return changed


def _replace_document_part(source, member_name, contents):
    """Keep every unrelated package member byte-for-byte, including embedded pictures."""
    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = contents if info.filename == member_name else before.read(info)
            after.writestr(copy(info), data)
    return output.getvalue()


def _blacken(run_element):
    """Drop the red marker so the filled value prints as ordinary black text."""
    properties = run_element.find(qn("w:rPr"))
    if properties is None:
        return
    for color in properties.findall(qn("w:color")):
        properties.remove(color)


def render_xindu_draft(path: Path, rows: tuple[ReviewRow, ...], *, assume_exam_day: bool = False) -> bytes:
    """Fill red values and mark unknown ones without touching non-target content."""
    if any(row.status == INVALID for row in rows):
        raise ValueError("请先更正核对结果中标记为「请核对」的字段")
    source = path.read_bytes()
    if sha256(source).hexdigest() != SOURCE_SHA256:
        raise ValueError("这份样例与已适配的模板版本不同，暂不自动替换")
    doc = Document(BytesIO(source))
    paragraphs = doc.paragraphs
    values = {(row.section, row.label): row.value for row in rows}
    keys = tuple(LAB_HEADERS)
    color_path = f"{qn('w:rPr')}/{qn('w:color')}"
    body_red = {
        element for element in doc._element.body.iter(qn("w:r"))
        if (color := element.find(color_path)) is not None
        and color.get(qn("w:val")) == "FF0000"
        and _get_run_text(element)
    }
    mapped = set()
    changed = False

    def entered(section, label):
        if (section, label) not in values:
            raise ValueError(f"缺少字段映射：{section}／{label}")
        return values[section, label]

    def value(section, label):
        return entered(section, label) or UNFILLED

    exam_day = date.fromisoformat(entered("体检表", "体检日期"))
    fallback_day = exam_day.isoformat() if assume_exam_day else UNFILLED_DAY
    case_numbers = {entered(panel, "病员号（Case No.）") for panel in keys}
    if len(case_numbers) != 1:
        raise ValueError("两张检验单的病员号必须一致")
    shared_case = case_numbers.pop() or f"{exam_day:%y%m%d}00??"

    def fill(paragraph, *specs):
        nonlocal changed
        groups = _red_groups(paragraph)
        if len(groups) != len(specs):
            raise ValueError("标红字段的分组与模板定义不一致")
        for runs, (pattern, replacement) in zip(groups, specs):
            nodes = [node for run in runs for node in run._r.findall(qn("w:t"))]
            match = re.fullmatch(pattern, "".join(node.text or "" for node in nodes))
            if not match or any(run._r in mapped for run in runs):
                raise ValueError("标红字段的内容与模板定义不一致")
            mapped.update(run._r for run in runs)
            new_value = replacement(match) if callable(replacement) else replacement
            if new_value:
                group = "value" if "value" in match.groupdict() else 0
                changed |= _replace_red_span(nodes, *match.span(group), new_value)

    def age_pattern(age):
        return r"(?P<value>[0-9]+) *岁", age

    def date_and_time(timestamp):
        def combined(match):
            day, time = split_time(timestamp)
            return day + match["gap"] + time

        return rf"{DAY}(?P<gap> +){CLOCK}", combined

    def split_time(timestamp, *, seconds=False):
        if timestamp:
            return tuple(timestamp.split(" ", 1))
        return fallback_day, UNFILLED_CLOCK + (":--" if seconds else "")

    def restore_dept_label(paragraph):
        """模板把「科别」的「科」误并进了红色性别片段，这里把「科」还给「科别」。

        红字里只留性别，紧跟其后的空格留空、「别」补成「科别」，
        因此显示为「男科别(Dept.)」，中间不加空格，与原件同一行的排法一致。
        """
        nonlocal changed
        runs = paragraph.runs
        for index in range(len(runs) - 2):
            # 红字性别 run → 空格 run → 「别」run：空格去掉，把「科」并回「别」。
            if runs[index].font.color.rgb != RED:
                continue
            if runs[index + 1].text != " " or runs[index + 2].text != "别":
                continue
            space = runs[index + 1]._r.find(qn("w:t"))
            label = runs[index + 2]._r.find(qn("w:t"))
            if space is None or space.text != " " or label is None or label.text != "别":
                raise ValueError("性别栏的「科别」标签与模板定义不一致")
            space.text = ""
            label.text = "科别"
            changed = True
            return
        raise ValueError("性别栏的「科别」标签与模板定义不一致")

    exam = doc.tables[0]
    for row, col, para, label, pattern in MEASUREMENTS:
        replacement = entered("体检表", label) or (fallback_day if label == "总检日期" else UNFILLED)
        fill(exam.cell(row, col).paragraphs[para], (pattern, replacement))
    name, gender, age = (value("体检表", label) for label in ("姓名", "性别", "年龄"))
    # 模板误把「科别」的首字「科」并入了红色的性别片段，直接替换会显示成「男科」。
    # 这里把性别写进红字，并把那个「科」还给「科别」标签，整行字数不变，不会换行。
    fill(paragraphs[7], (PERSON, name), (r"[男女]科", gender))
    restore_dept_label(paragraphs[7])
    fill(paragraphs[10], age_pattern(age))
    fill(paragraphs[60], (PERSON, name))
    fill(paragraphs[62], (r"[男女]", gender))
    fill(paragraphs[65], age_pattern(age), (r"[0-9]{2}", entered(keys[1], "编号（No.）") or "??"))
    fill(paragraphs[12], (r"[0-9]{2}", entered(keys[0], "编号（No.）") or "??"))
    for p in (13, 66):
        fill(paragraphs[p], (CASE, shared_case))

    for p, first, second in ((45, "采集时间", "接收时间"), (46, "报告时间", "打印时间")):
        day, time = split_time(entered(keys[0], first))
        fill(paragraphs[p], (DAY, day), (CLOCK, time), date_and_time(entered(keys[0], second)))
    for row, first, second in ((0, "采集时间", "接收时间"), (1, "报告时间", "打印时间")):
        table = doc.tables[3]
        fill(table.cell(row, 0).paragraphs[0], date_and_time(entered(keys[1], first)))
        day, time = split_time(entered(keys[1], second))
        fill(table.cell(row, 1).paragraphs[0], (DAY, day))
        fill(table.cell(row, 2).paragraphs[0], (CLOCK, time))

    for panel, table in zip(keys, doc.tables[1:3]):
        headers = [cell.text.strip() for cell in table.rows[0].cells]
        for row in table.rows[1:]:
            cells = row.cells
            code = cells[headers.index("英文名称")].text.strip()
            label = cells[headers.index("中文名称")].text.strip().lstrip("*")
            for paragraph in cells[headers.index(LAB_HEADERS[panel][0])].paragraphs:
                if _red_groups(paragraph):
                    fill(paragraph, (DECIMAL, value(panel, f"{label} ({code})")))

    fill(paragraphs[86], (r"[0-9]{12}", entered("心电图", "病历号") or "?" * 12))
    fill(paragraphs[87], (DECIMAL, value("心电图", "平均心率")))
    fill(paragraphs[89], (PERSON, name))
    fill(paragraphs[92], (r"[男女]", gender))
    fill(paragraphs[95], age_pattern(age))
    day, time = split_time(entered("心电图", "检查时间"), seconds=True)
    fill(paragraphs[146], (DAY, day), (rf"{CLOCK}:[0-9]{{2}}", time))
    if body_red != mapped:
        raise ValueError("有标红内容未映射，停止导出以免替换错位")
    # 红色只是提示哪些字段要替换；填好后恢复成正常黑色，报告上看不出标记痕迹。
    for run_element in mapped:
        _blacken(run_element)
    if not changed:
        return source
    return _replace_document_part(source, doc.part.partname.membername, doc.part.blob)
