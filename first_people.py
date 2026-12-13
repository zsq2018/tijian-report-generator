"""成都市第一人民医院体检报告：按标红位置填数据。

模板里标红的是要替换的旧数据，但有两类例外必须排除：
  1. 参考范围（90-140、60-100）也被误标红，不能动；
  2. 少数位置该标红却没标（首页年龄、第 2 页性别），要单独处理。

需要人工提供：姓名、身份证号、身高、体重、收缩压、舒张压、BMI、体检日期、
体检编号。性别和年龄由身份证推算；视力、各项化验值按正常范围自动生成。
"""
from copy import copy
from datetime import date
from io import BytesIO
from pathlib import Path
import random
import re
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

# 这份模板的指纹；换模板时同步更新。
SOURCE_SHA256 = ""

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# 模板里的原始数据，用来识别和替换
OLD = {
    "exam_no": "202610220087",
    "name": "廖进",
    "age": "39",
    "day": "2026-10-22",
    "day_cn": "2026年10月22日",
}

RANGE = re.compile(r"([0-9]+(?:\.[0-9]+)?)\s*[-–—~～]\s*([0-9]+(?:\.[0-9]+)?)")

# —— 首页信息（段落号 → 字段）——
HEAD_PARA = 14      # 体检编号 + 身份证号
NAME_PARA = 15      # 姓名 + 性别 + 年龄
DATE_PARA = 16      # 体检日期

# —— 每页顶部的编号/姓名/性别/年龄 ——
PAGE_HEADERS = (61, 66, 105, 144)

# —— 正文里的检查日期 ——
TEXT_DATES = (109, 115, 120)

# 碱性磷酸酶的值在文本框的独立段落里，形如「64.8U/L」。
OLD_ALP = "64.8U/L"

# —— 表格字段：(表, 行, 列) → 字段 ——
TABLE_FIELDS = {
    (1, 0, 1): "weight",
    (1, 0, 7): "height",
    (1, 1, 1): "sbp",
    (1, 1, 7): "dbp",
    (1, 2, 1): "pulse",
    (1, 2, 7): "bmi",
    (1, 22, 1): "vision_right",
    (1, 22, 7): "vision_left",
}

# —— 表格里的检查日期 ——
TABLE_DATES = (
    (1, 10, 7), (1, 16, 7), (1, 21, 7),
    (1, 26, 6), (1, 28, 6), (1, 30, 6),
)

# —— 参考范围所在格：标红了也不能替换 ——
SKIP_CELLS = {(1, 1, 4), (1, 2, 4)}

# —— 化验值：(表, 行, 列) → 取值键 ——
LAB_FIELDS = {
    (1, 27, 2): "glu",
    (1, 29, 2): "bun_cr",       # 一格两行：尿素氮 / 肌酐
    (1, 29, 6): "uric",
    (1, 31, 2): "tp",
    (1, 31, 6): "alb",
    (1, 32, 2): "glb",
    (1, 32, 6): "ag",
    (1, 33, 2): "tbil",
    (1, 33, 6): "dbil",
    (1, 34, 2): "ibil",
    (1, 34, 6): "alt",
    (1, 35, 2): "ast",
    (1, 35, 6): "ggt",
    (1, 36, 2): "tc",
    (1, 36, 6): "tg",
    (2, 1, 2): "ast2",
    (2, 2, 2): "ldh",
    (2, 4, 2): "hbdh",
}


def _is_red(run) -> bool:
    color = run.font.color
    return color is not None and color.rgb is not None and str(color.rgb) == "FF0000"


def _red_groups(paragraph):
    """把连续的红色 run 合并成一组。"""
    groups, current = [], []
    for index, run in enumerate(paragraph.runs):
        if _is_red(run):
            current.append(index)
        else:
            if current:
                groups.append(current)
                current = []
    if current:
        groups.append(current)
    return [g for g in groups if "".join(paragraph.runs[i].text for i in g).strip()]


def _write_group(paragraph, group, value):
    """把一组红色 run 的文字换成 value。"""
    nodes = []
    for index in group:
        nodes.extend(paragraph.runs[index]._r.findall(qn("w:t")))
    if not nodes:
        return False
    nodes[0].text = value
    for node in nodes[1:]:
        node.text = ""
    return True


def _blacken(paragraph, group):
    """去掉红色标记。"""
    for index in group:
        properties = paragraph.runs[index]._r.find(qn("w:rPr"))
        if properties is None:
            continue
        for color in properties.findall(qn("w:color")):
            properties.remove(color)


def _replace_by_content(paragraph, mapping: dict) -> bool:
    """按红组的内容特征判断该填什么，避免依赖顺序。"""
    changed = False
    for group in _red_groups(paragraph):
        text = "".join(paragraph.runs[i].text for i in group).strip()
        for old_value, new_value in mapping.items():
            if text == old_value:
                _write_group(paragraph, group, new_value)
                _blacken(paragraph, group)
                changed = True
                break
    return changed


def _id_details(idcard: str, exam_day: date) -> tuple[str, str]:
    """从身份证第 17 位取性别，用出生日期和体检日期算足岁。"""
    gender = "男" if int(idcard[16]) % 2 else "女"
    birth = date(int(idcard[6:10]), int(idcard[10:12]), int(idcard[12:14]))
    age = exam_day.year - birth.year - ((exam_day.month, exam_day.day) < (birth.month, birth.day))
    return gender, str(age)


def _pick(low: float, high: float, decimals: int, rng) -> float:
    span = high - low
    lo, hi = low + span * 0.22, high - span * 0.22
    if hi < lo:
        lo, hi = low, high
    return round(rng.uniform(lo, hi), decimals)


def _lab_values(rng) -> dict:
    """生成一套互相能对上的化验值。"""
    alb = _pick(42.0, 52.0, 1, rng)
    glb = _pick(24.0, 34.0, 1, rng)
    tp = round(alb + glb, 1)
    ag = round(alb / glb, 2)

    dbil = _pick(1.5, 4.5, 1, rng)
    ibil = _pick(4.0, 12.0, 1, rng)
    tbil = round(dbil + ibil, 1)

    # AST 在两张表里都出现，取整后在两处写同一个数，避免出现两个值。
    ast = int(_pick(16.0, 30.0, 1, rng))

    return {
        "glu": f"{_pick(4.2, 5.8, 2, rng):.2f}",
        "bun": f"{_pick(4.0, 7.2, 2, rng):.2f}",
        "cr": f"{_pick(52.0, 76.0, 1, rng):.1f}",
        "uric": f"{_pick(240.0, 380.0, 1, rng):.1f}",
        "tp": f"{tp:.1f}",
        "alb": f"{alb:.1f}",
        "glb": f"{glb:.1f}",
        "ag": f"{ag:.2f}",
        "tbil": f"{tbil:.1f}",
        "dbil": f"{dbil:.1f}",
        "ibil": f"{ibil:.1f}",
        "alt": f"{_pick(14.0, 34.0, 1, rng):.1f}",
        "ast": str(ast),
        "ggt": f"{_pick(14.0, 38.0, 1, rng):.1f}",
        "tc": f"{_pick(3.2, 5.0, 1, rng):.1f}",
        "tg": f"{_pick(0.7, 1.4, 2, rng):.2f}",
        # 表 2 的「天门冬氨酸氨基转移酶」就是表 1 的谷草转氨酶（AST），
        # 同一项目在两张表里必须一致，不能各随机各的。
        "ast2": str(ast),
        "ldh": f"{_pick(130.0, 220.0, 1, rng):.1f}",
        "hbdh": f"{_pick(85.0, 160.0, 1, rng):.1f}",
        "alp": f"{_pick(50.0, 90.0, 1, rng):.1f}",
    }


def _date_text(day: date, style: str) -> str:
    if style == "cn":
        return f"{day:%Y年%m月%d日}"
    return f"{day:%Y-%m-%d}"


def _unred_node(node) -> None:
    """去掉某个 w:t 所属 run 的红色。"""
    from lxml import etree

    run = node.getparent()
    while run is not None and etree.QName(run).localname != "r":
        run = run.getparent()
    if run is None:
        return
    properties = run.find(f"{W}rPr")
    if properties is None:
        return
    for color in properties.findall(f"{W}color"):
        properties.remove(color)


def _swap_dates_in_tree(root, old_day: str, new_day: str) -> int:
    """把树里所有旧日期换新，返回替换次数。

    日期常被拆成「2026-10-」「22」两段，甚至分散在文本框里，
    所以先把每段的文字拼起来定位，再按段内的 w:t 逐个改。
    """
    from lxml import etree

    old_y, old_m, old_d = old_day.split("-")
    new_y, new_m, new_d = new_day.split("-")
    changed = 0

    for paragraph in root.iter(f"{W}p"):
        nodes = list(paragraph.iter(f"{W}t"))
        if len(nodes) < 2:
            # 单个节点里可能是完整日期
            if len(nodes) == 1:
                text = nodes[0].text or ""
                if old_day in text:
                    nodes[0].text = text.replace(old_day, new_day)
                    _unred_node(nodes[0])
                    changed += 1
            continue

        # 相邻两节点拼起来正好是旧日期：2026-10- + 22
        for i in range(len(nodes) - 1):
            a = nodes[i].text or ""
            b = nodes[i + 1].text or ""
            if a.strip() == f"{old_y}-{old_m}-" and b.strip() == old_d:
                nodes[i].text = f"{new_y}-{new_m}-"
                nodes[i + 1].text = new_d
                _unred_node(nodes[i])
                _unred_node(nodes[i + 1])
                changed += 1
            # 三节点：2026- / 10- / 22
            elif i + 2 < len(nodes):
                c = nodes[i + 2].text or ""
                if (a.strip() == f"{old_y}-" and b.strip() == f"{old_m}-"
                        and c.strip() == old_d):
                    nodes[i].text = f"{new_y}-"
                    nodes[i + 1].text = f"{new_m}-"
                    nodes[i + 2].text = new_d
                    for k in (i, i + 1, i + 2):
                        _unred_node(nodes[k])
                    changed += 1
        # 单个节点里的完整日期
        for node in nodes:
            text = node.text or ""
            if old_day in text:
                node.text = text.replace(old_day, new_day)
                _unred_node(node)
                changed += 1

    # 顺带清掉段落标记上的红色
    for paragraph in root.iter(f"{W}p"):
        properties = paragraph.find(f"{W}pPr")
        if properties is None:
            continue
        run_props = properties.find(f"{W}rPr")
        if run_props is None:
            continue
        for color in run_props.findall(f"{W}color"):
            run_props.remove(color)

    return changed


def _replace_body_dates(source: bytes, old_day: str, new_day: str) -> bytes:
    """正文里所有旧日期换新（含未标红的和文本框里的）。"""
    from lxml import etree

    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = before.read(info)
            if info.filename == "word/document.xml":
                root = etree.fromstring(data)
                _swap_dates_in_tree(root, old_day, new_day)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            after.writestr(copy(info), data)
    return output.getvalue()


def _replace_doc_part(source, member_name, contents):
    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = contents if info.filename == member_name else before.read(info)
            after.writestr(copy(info), data)
    return output.getvalue()


def render_first_people(path: Path, data: dict, *, seed: int | None = None) -> bytes:
    """把一份数据写进成都市第一人民医院的模板，返回新的 docx 字节。"""
    source = path.read_bytes()
    doc = Document(BytesIO(source))
    rng = random.Random(seed)
    day = data["exam_day"]

    def need(key, label):
        value = str(data.get(key, "") or "").strip()
        if not value:
            raise ValueError(f"缺少{label}")
        return value

    # 性别和年龄一律按身份证 + 体检日期算。
    # 上层传什么都不影响结果，避免调用方传错导致报告里的年龄和身份证对不上。
    idcard = need("idcard", "身份证号").upper()
    gender, age = _id_details(idcard, day)

    # —— 首页 ——
    # 首页这一行有两个红组：体检编号、身份证号，按顺序取即可。
    head = doc.paragraphs[HEAD_PARA]
    groups = _red_groups(head)
    if len(groups) < 2:
        raise ValueError("模板首页的编号/身份证位置与预期不一致")
    _write_group(head, groups[0], need("exam_no", "体检编号"))
    _blacken(head, groups[0])
    _write_group(head, groups[1], need("idcard", "身份证号"))
    _blacken(head, groups[1])

    name_para = doc.paragraphs[NAME_PARA]
    _replace_by_content(name_para, {
        OLD["name"]: need("name", "姓名"),
        "男": gender,
        "女": gender,
    })
    # 年龄在首页没标红，按内容直接改
    for run in name_para.runs:
        if run.text.strip() == OLD["age"]:
            run.text = age
            break

    date_para = doc.paragraphs[DATE_PARA]
    for group in _red_groups(date_para):
        _write_group(date_para, group, _date_text(day, "cn"))
        _blacken(date_para, group)

    # —— 每页顶部的编号/姓名/性别/年龄 ——
    for index in PAGE_HEADERS:
        paragraph = doc.paragraphs[index]
        mapping = {
            OLD["exam_no"]: need("exam_no", "体检编号"),
            OLD["name"]: need("name", "姓名"),
            "男": gender,
            "女": gender,
            OLD["age"]: age,
        }
        _replace_by_content(paragraph, mapping)
        # 该页性别没标红的情况，单独补
        if "性别" in paragraph.text and gender not in paragraph.text.split("年龄")[0][-6:]:
            for run in paragraph.runs:
                if run.text.strip() in ("男", "女") and not _is_red(run):
                    run.text = gender
                    break

    # —— 正文检查日期 ——
    for index in TEXT_DATES:
        paragraph = doc.paragraphs[index]
        for group in _red_groups(paragraph):
            if OLD["day"] in "".join(paragraph.runs[i].text for i in group):
                _write_group(paragraph, group, _date_text(day, "dash"))
                _blacken(paragraph, group)

    # —— 表格 ——
    values = {
        "weight": need("weight", "体重"),
        "height": need("height", "身高"),
        "sbp": need("sbp", "收缩压"),
        "dbp": need("dbp", "舒张压"),
        "bmi": need("bmi", "BMI"),
        "pulse": str(rng.randint(68, 88)),
        "vision_right": need("vision_right", "右眼视力"),
        "vision_left": need("vision_left", "左眼视力"),
    }
    for (ti, ri, ci), key in TABLE_FIELDS.items():
        cell = doc.tables[ti].rows[ri].cells[ci]
        for paragraph in cell.paragraphs:
            groups = _red_groups(paragraph)
            if groups:
                _write_group(paragraph, groups[0], values[key])
                _blacken(paragraph, groups[0])
                break

    for (ti, ri, ci) in TABLE_DATES:
        cell = doc.tables[ti].rows[ri].cells[ci]
        for paragraph in cell.paragraphs:
            groups = _red_groups(paragraph)
            if groups:
                _write_group(paragraph, groups[0], _date_text(day, "dash"))
                _blacken(paragraph, groups[0])
                break

    # —— 化验值 ——
    labs = _lab_values(rng)
    for (ti, ri, ci), key in LAB_FIELDS.items():
        cell = doc.tables[ti].rows[ri].cells[ci]
        if key == "bun_cr":
            # 一格两段：尿素氮、肌酐
            paragraphs = cell.paragraphs
            for offset, sub in enumerate(("bun", "cr")):
                if offset >= len(paragraphs):
                    break
                groups = _red_groups(paragraphs[offset])
                if groups:
                    _write_group(paragraphs[offset], groups[0], labs[sub])
                    _blacken(paragraphs[offset], groups[0])
            continue
        for paragraph in cell.paragraphs:
            groups = _red_groups(paragraph)
            if groups:
                _write_group(paragraph, groups[0], labs[key])
                _blacken(paragraph, groups[0])
                break

    body = _replace_doc_part(source, doc.part.partname.membername, doc.part.blob)
    body = _replace_body_dates(body, OLD["day"], _date_text(day, "dash"))
    return _fix_textboxes(body, labs["alp"], _date_text(day, "dash"))


def _fix_textboxes(source: bytes, alp_value: str, new_day: str) -> bytes:
    """处理文本框里的碱性磷酸酶值和残留红色。

    文本框里的内容 python-docx 读不到，只能直接改 XML：
      - 「64.8U/L」换成新的碱性磷酸酶值（保留 U/L）；
      - 参考范围（90-140、60-100、35-100 等）上的红色去掉，避免打印出红字。
    """
    from lxml import etree

    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = before.read(info)
            if info.filename == "word/document.xml":
                root = etree.fromstring(data)
                for run in root.iter(f"{W}r"):
                    nodes = list(run.iter(f"{W}t"))
                    text = "".join(n.text or "" for n in nodes)
                    if text.strip() == OLD_ALP and nodes:
                        # 值后面还带单位，替换时保留单位
                        nodes[0].text = f"{alp_value}U/L"
                        for node in nodes[1:]:
                            node.text = ""
                        _unred_node(nodes[0])
                # 参考范围上的红色也要清掉，否则会打成红字
                for run in root.iter(f"{W}r"):
                    properties = run.find(f"{W}rPr")
                    if properties is None:
                        continue
                    color = properties.find(f"{W}color")
                    if color is None or color.get(f"{W}val") != "FF0000":
                        continue
                    text = "".join(n.text or "" for n in run.iter(f"{W}t"))
                    if re.fullmatch(r"[0-9.\-\s]+", text.strip()):
                        properties.remove(color)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            after.writestr(copy(info), data)
    return output.getvalue()
