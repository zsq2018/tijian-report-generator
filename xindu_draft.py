"""把录入值写进体检报告模板的指定位置。

模板里没有红色标记：要替换哪些字、在哪个位置，都由下面这张位置表决定
（段落号 + run 号，或表格行列）。红色只是开发时用来对齐位置的提示。
"""
from copy import copy
from datetime import date
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import re
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

from xindu_review import INVALID, LAB_HEADERS, ReviewRow

# 这份模板的指纹；换模板时同步更新，避免位置表对不上还硬替换。
SOURCE_SHA256 = "82d1de5e9932eeb162ce1c86d8f8cf0f062c08ede72ef9c9754b3d04e983c24b"
DECIMAL = r"[0-9]+(?:\.[0-9]+)?"
DAY = r"[0-9]{4}-[0-9]{2}-[0-9]{2}"
CLOCK = r"[0-9]{2}:[0-9]{2}"
PERSON = r"\S+"
# 姓名后面紧跟的标签，用来界定姓名到哪里结束。
NAME_STOP = r"(?=[\u4e00-\u9fa5]*\s*(?:性别|科别|床号|送检))"
CASE = r"[0-9]{10}"
UNFILLED = "—"
UNFILLED_CLOCK = "--:--"
UNFILLED_DAY = "????-??-??"

# 体检表主表：行、列、段号、字段名、内容格式。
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


def _replace_span(nodes, start, end, value):
    """只改匹配到的那几个字，保留原有 run 和格式。"""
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
    """除正文外，其余包内文件逐字节保留，图片和签章不受影响。"""
    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = contents if info.filename == member_name else before.read(info)
            after.writestr(copy(info), data)
    return output.getvalue()


def render_xindu_draft(path: Path, rows: tuple[ReviewRow, ...], *, assume_exam_day: bool = False) -> bytes:
    """按位置把值写进模板，未提供的内容写占位符，不动其他任何文字。"""
    if any(row.status == INVALID for row in rows):
        raise ValueError("请先更正核对结果中标记为「请核对」的字段")
    source = path.read_bytes()
    if sha256(source).hexdigest() != SOURCE_SHA256:
        raise ValueError("这份样例与已适配的模板版本不同，暂不自动替换")
    doc = Document(BytesIO(source))
    paragraphs = doc.paragraphs
    values = {(row.section, row.label): row.value for row in rows}
    keys = tuple(LAB_HEADERS)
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
    shared_case = case_numbers.pop() or f"{exam_day:%Y%m%d}00??"

    def write_run(paragraph, index, new_text):
        """直接替换指定 run 的文字，用于位置固定的字段（姓名等）。"""
        nonlocal changed
        runs = paragraph.runs
        if index >= len(runs):
            raise ValueError("模板里的字段位置与预期不一致")
        node = runs[index]._r.find(qn("w:t"))
        if node is None:
            raise ValueError("模板里的字段位置与预期不一致")
        if node.text != new_text:
            node.text = new_text
            changed = True

    def write(paragraph, pattern, replacement, *, skip: int = 0):
        """在段落里找匹配 pattern 的片段，就地替换；skip 表示跳过前几个。"""
        nonlocal changed
        nodes = [node for run in paragraph.runs for node in run._r.findall(qn("w:t"))]
        text = "".join(node.text or "" for node in nodes)
        matches = list(re.finditer(pattern, text))
        if len(matches) <= skip:
            raise ValueError(f"模板里找不到要替换的位置：{pattern}")
        match = matches[skip]
        new_value = replacement(match) if callable(replacement) else replacement
        if new_value:
            group = "value" if "value" in match.groupdict() else 0
            changed |= _replace_span(nodes, *match.span(group), new_value)

    def age_pattern(age):
        return r"(?P<value>[0-9]+) *岁", age

    def date_and_time(timestamp):
        def combined(match):
            day, clock = split_time(timestamp)
            return day + match["gap"] + clock

        return rf"{DAY}(?P<gap> +){CLOCK}", combined

    def split_time(timestamp, *, seconds=False):
        if timestamp:
            return tuple(timestamp.split(" ", 1))
        return fallback_day, UNFILLED_CLOCK + (":--" if seconds else "")

    def restore_dept_label(paragraph):
        """模板把「科别」的「科」并进了性别字段，这里把「科」还给「别」。

        改完后那个 run 里只剩性别一个字（男／女），接着再写性别即可。
        """
        nonlocal changed
        runs = paragraph.runs
        for index in range(len(runs) - 2):
            if runs[index].text not in ("男科", "女科"):
                continue
            if runs[index + 1].text != " " or runs[index + 2].text != "别":
                continue
            gender_run = runs[index]._r.find(qn("w:t"))
            space = runs[index + 1]._r.find(qn("w:t"))
            label = runs[index + 2]._r.find(qn("w:t"))
            if gender_run is None or space is None or label is None:
                raise ValueError("性别栏的「科别」标签与模板定义不一致")
            gender_run.text = gender_run.text[:1]
            space.text = ""
            label.text = "科别"
            changed = True
            return
        raise ValueError("性别栏的「科别」标签与模板定义不一致")

    exam = doc.tables[0]
    for row, col, para, label, pattern in MEASUREMENTS:
        replacement = entered("体检表", label) or (fallback_day if label == "总检日期" else UNFILLED)
        write(exam.cell(row, col).paragraphs[para], pattern, replacement)
    name, gender, age = (value("体检表", label) for label in ("姓名", "性别", "年龄"))
    # 姓名在固定位置，直接按 run 序号写，避免把后面的标签一起吃掉。
    write_run(paragraphs[7], 1, name)
    write_run(paragraphs[60], 1, name)
    write_run(paragraphs[89], 2, name)
    # 先把「男科」里的「科」还给「科别」，那个 run 里就只剩性别一个字。
    restore_dept_label(paragraphs[7])
    write(paragraphs[7], r"[男女]", gender)
    write(paragraphs[10], *age_pattern(age))
    write(paragraphs[62], r"[男女]", gender)
    write(paragraphs[65], *age_pattern(age))
    write(paragraphs[65], r"(?P<value>[0-9]{2})(?=\s*$)", entered(keys[1], "编号（No.）") or "??")
    write(paragraphs[12], r"(?P<value>[0-9]{2})(?=\s*$)", entered(keys[0], "编号（No.）") or "??")
    for p in (13, 66):
        write(paragraphs[p], CASE, shared_case)

    # 一行里有两组日期时间（采集/接收、报告/打印）。
    # 先改后面那一组，再改前面那一组，避免改完前一组后序号错位。
    for p, first, second in ((45, "采集时间", "接收时间"), (46, "报告时间", "打印时间")):
        day2, clock2 = split_time(entered(keys[0], second))
        write(paragraphs[p], DAY, day2, skip=1)
        write(paragraphs[p], CLOCK, clock2, skip=1)
        day, clock = split_time(entered(keys[0], first))
        write(paragraphs[p], DAY, day, skip=0)
        write(paragraphs[p], CLOCK, clock, skip=0)
    for row, first, second in ((0, "采集时间", "接收时间"), (1, "报告时间", "打印时间")):
        table = doc.tables[3]
        write(table.cell(row, 0).paragraphs[0], *date_and_time(entered(keys[1], first)))
        day, clock = split_time(entered(keys[1], second))
        write(table.cell(row, 1).paragraphs[0], DAY, day)
        write(table.cell(row, 2).paragraphs[0], CLOCK, clock)

    for panel, table in zip(keys, doc.tables[1:3]):
        headers = [cell.text.strip() for cell in table.rows[0].cells]
        for row in table.rows[1:]:
            cells = row.cells
            code = cells[headers.index("英文名称")].text.strip()
            label = cells[headers.index("中文名称")].text.strip().lstrip("*")
            target = cells[headers.index(LAB_HEADERS[panel][0])]
            for paragraph in target.paragraphs:
                if paragraph.text.strip():
                    write(paragraph, DECIMAL, value(panel, f"{label} ({code})"))

    write(paragraphs[86], r"[0-9]{12}", entered("心电图", "病历号") or "?" * 12)
    write(paragraphs[87], DECIMAL, value("心电图", "平均心率"))
    write(paragraphs[92], r"[男女]", gender)
    write(paragraphs[95], *age_pattern(age))
    day, clock = split_time(entered("心电图", "检查时间"), seconds=True)
    write(paragraphs[146], DAY, day)
    write(paragraphs[146], rf"{CLOCK}:[0-9]{{2}}", clock)
    if not changed:
        return source
    return _replace_document_part(source, doc.part.partname.membername, doc.part.blob)
