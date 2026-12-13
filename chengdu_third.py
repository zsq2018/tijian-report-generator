"""成都市第三人民医院体检报告：按标红位置填数据。

标红是开发时给的提示，运行时靠固定位置定位（段落号 + run 号 / 表格行列）。
用户提供：健康档案号、体检编号、姓名、年龄、体重、身高、血压、BMI、检查日期。
其余标红的化验项按各自参考范围随机生成正常值。
"""
from copy import copy
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import random
import re
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

# 这份模板的指纹；换模板时同步更新。
SOURCE_SHA256 = "9a36646522faa89537e8053c1e8b05e06b47ac1c6059cffef66bae72ac0341a7"

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
# 模板里的原始体检日期，用来找出所有需要换掉的旧日期。
OLD_DAY = "2026-10-26"
UNFILLED = "—"
RANGE = re.compile(r"([0-9]+(?:\.[0-9]+)?)\s*[-–—~～]\s*([0-9]+(?:\.[0-9]+)?)")

# —— 用户提供的字段（正文段落）——
# 段落号 → (字段名, 校验用正则)
PARAGRAPH_FIELDS = {
    0: ("archive_no", r"[A-Z][0-9]{9}"),
    26: ("exam_no", r"[0-9]{12}"),
    28: ("idcard", r"[0-9]{17}[0-9Xx]"),
    30: ("name", r"\S+"),
    31: ("gender", r"[男女]"),
    32: ("age", r"[0-9]+"),
    33: ("exam_date_cn", r"[0-9]{4} *年 *[0-9]+ *月 *[0-9]+ *日"),
    38: ("bmi", r"[0-9]+(?:\.[0-9]+)?"),
}

# —— 用户提供的字段（表格）——
# (表, 行, 列) → (字段名, 校验用正则)
TABLE_FIELDS = {
    (1, 0, 1): ("weight", r"[0-9]+(?:\.[0-9]+)?"),
    (1, 0, 7): ("height", r"[0-9]+(?:\.[0-9]+)?cm"),
    (1, 1, 1): ("sbp", r"[0-9]+"),
    (1, 1, 7): ("dbp", r"[0-9]+"),
    (1, 2, 7): ("bmi", r"[0-9]+(?:\.[0-9]+)"),  # 单元格里还有参考范围，只换数字
    (1, 23, 0): ("vision_right", r"[0-9]+(?:\.[0-9]+)?"),
    (1, 23, 7): ("vision_left", r"[0-9]+(?:\.[0-9]+)?"),
}

# —— 检查日期所在位置（统一用体检日期填）——
DATE_SLOTS = (
    (0, 0, 2),
    (1, 3, 7), (1, 10, 7), (1, 16, 7), (1, 21, 7),
    (1, 27, 7), (1, 29, 7), (1, 32, 7),
    (2, 0, 4),
)

# —— 随机生成的化验项：(表, 行, 列, 参考范围所在单元格, 小数位) ——
# 参考范围直接从模板同一行的相邻单元格读取，避免抄错。
LAB_SLOTS = (
    (1, 2, 1, 4, 0),    # 心率（参考范围在同行第 4 列）
    (1, 28, 0, 3, 2),   # 葡萄糖
    (1, 30, 0, 3, 2),   # 尿素氮
    (1, 31, 0, 3, 1),   # 肌酐
    (1, 33, 2, 4, 1),   # 总蛋白
    (1, 33, 8, 10, 1),  # 白蛋白
    (1, 34, 2, 4, 1),   # 球蛋白
    (1, 34, 8, 10, 2),  # 白/球比值
    (1, 35, 2, 4, 1),   # 总胆红素
    (1, 36, 2, 4, 1),   # 间接胆红素
    (1, 37, 2, 4, 1),   # 谷草转氨酶
    (1, 37, 8, 10, 1),  # 谷氨酰转肽酶
    (1, 38, 2, 4, 1),   # 总胆固醇
    (2, 1, 1, 2, 1),    # 白细胞
    (2, 1, 5, 7, 1),    # 中性粒细胞百分比
    (2, 2, 1, 3, 1),    # 淋巴细胞百分比
    (2, 2, 5, 7, 1),    # 单核细胞百分比
    (2, 3, 1, 3, 1),    # 嗜酸粒细胞比值
    (2, 4, 1, 3, 1),    # 中性粒细胞绝对值
)

# —— 段落里的化验项：段落号 → (参考范围所在段落, 小数位) ——
PARAGRAPH_LABS = {
    80: (81, 1),   # 碱性磷酸酶
}


def _is_red(run) -> bool:
    color = run.font.color
    return color is not None and color.rgb is not None and str(color.rgb) == "FF0000"


def _red_groups(paragraph):
    """把连续的红色 run 合并成一组，返回 [[run序号...], ...]。"""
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
    """把一组红色 run 的文字换成 value，写进第一个 w:t，其余清空。"""
    nodes = []
    for index in group:
        nodes.extend(paragraph.runs[index]._r.findall(qn("w:t")))
    if not nodes:
        raise ValueError("模板里的字段位置与预期不一致")
    nodes[0].text = value
    for node in nodes[1:]:
        node.text = ""
    return True


def _blacken(paragraph, group):
    """去掉红色标记，让填进去的值打印成正常黑字。"""
    for index in group:
        properties = paragraph.runs[index]._r.find(qn("w:rPr"))
        if properties is None:
            continue
        for color in properties.findall(qn("w:color")):
            properties.remove(color)


def _normal_value(lower: Decimal, upper: Decimal, decimals: int, rng: random.Random) -> str:
    """在参考范围中间段取一个正常值，避免贴边。"""
    span = upper - lower
    low = lower + span * Decimal("0.22")
    high = upper - span * Decimal("0.22")
    if high < low:
        low, high = lower, upper
    point = Decimal(str(rng.uniform(float(low), float(high))))
    quant = Decimal(1).scaleb(-decimals)
    return str(point.quantize(quant, rounding=ROUND_HALF_UP))


def _replace_body_dates(source: bytes, old_day: str, new_day: str) -> bytes:
    """替换正文 XML 里的旧日期（含文本框里的重复内容）。"""
    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = before.read(info)
            if info.filename == "word/document.xml":
                data = _swap_all_dates(data, old_day, new_day)
            after.writestr(copy(info), data)
    return output.getvalue()


def _replace_footers(source, values: dict) -> bytes:
    """替换页脚里的编号、姓名、性别、年龄、档案号。

    页脚没有标红，只能按文字内容定位；模板里的旧值集中出现，
    逐条替换成新值即可，格式和位置都不动。
    """
    old = {
        "exam_no": "202610260039",
        "name": "林玉龙",
        "gender": "男",
        "age": "37",
        "archive_no": "D274146914",
    }
    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = before.read(info)
            if info.filename.startswith("word/footer") and info.filename.endswith(".xml"):
                data = _swap_footer_text(data, old, values)
            after.writestr(copy(info), data)
    return output.getvalue()


def _swap_all_dates(data: bytes, old_day: str, new_day: str) -> bytes:
    """把正文里的旧日期换成新日期。

    日期在模板里只有两种拆法：
        「2026-」「10」「- 」「26」
        「2026-」「10-」「 」「26」
    按这两种模式逐个节点改，标签、空格、段落结构全部保留。
    """
    root = etree.fromstring(data)
    old_y, old_m, old_d = old_day.split("-")
    new_y, new_m, new_d = new_day.split("-")

    for paragraph in root.iter(f"{W}p"):
        nodes = list(paragraph.iter(f"{W}t"))
        if len(nodes) < 4:
            continue
        for index in range(len(nodes) - 3):
            a, b, c, d = (nodes[index + k].text or "" for k in range(4))
            # 模式一：2026- / 10 / -  / 26
            if a.strip() == f"{old_y}-" and b.strip() == old_m and c.strip().startswith("-") and d.strip() == old_d:
                nodes[index].text = f"{new_y}-"
                nodes[index + 1].text = new_m
                nodes[index + 3].text = new_d
            # 模式二：2026- / 10- /  / 26
            elif a.strip() == f"{old_y}-" and b.strip() == f"{old_m}-" and not c.strip() and d.strip() == old_d:
                nodes[index].text = f"{new_y}-"
                nodes[index + 1].text = f"{new_m}-"
                nodes[index + 3].text = new_d
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _swap_footer_text(data: bytes, old: dict, values: dict) -> bytes:
    """在页脚 XML 里按文字替换旧值，保留 run 属性。"""
    root = etree.fromstring(data)
    # 长的先换，避免「：37」被「37」抢先替换后剩个冒号。
    pairs = [
        (old["exam_no"], values["exam_no"]),
        (old["archive_no"], values["archive_no"]),
        (old["name"], values["name"]),
        (f"：{old['age']}", f"：{values['age']}"),
        (f"性别：{old['gender']}", f"性别：{values['gender']}"),
        (old["age"], values["age"]),
        (old["gender"], values["gender"]),
    ]
    for node in root.iter(f"{W}t"):
        text = node.text or ""
        updated = text
        for before, after in pairs:
            if before and before != after and before in updated:
                updated = updated.replace(before, after)
        if updated != text:
            node.text = updated
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _replace_document_part(source, member_name, contents):
    """除正文外，其余包内文件逐字节保留，图片和签章不受影响。"""
    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = contents if info.filename == member_name else before.read(info)
            after.writestr(copy(info), data)
    return output.getvalue()


def _date_text(exam_day: date, style: str) -> str:
    if style == "dash":
        return f"{exam_day:%Y-%m-%d}"
    return f"{exam_day:%Y} 年 {exam_day.month}月{exam_day.day}日"


def render_chengdu_third(path: Path, data: dict, *, seed: int | None = None) -> bytes:
    """把一份数据写进模板，返回新的 docx 字节。"""
    source = path.read_bytes()
    if sha256(source).hexdigest() != SOURCE_SHA256:
        raise ValueError("这份样例与已适配的模板版本不同，暂不自动替换")
    doc = Document(BytesIO(source))
    rng = random.Random(seed)
    changed = False

    def need(key, label):
        value = str(data.get(key, "") or "").strip()
        if not value:
            raise ValueError(f"缺少{label}")
        return value

    exam_day = data["exam_day"]
    values = {
        "archive_no": need("archive_no", "健康档案号"),
        "exam_no": need("exam_no", "体检编号"),
        "idcard": need("idcard", "身份证号"),
        "name": need("name", "姓名"),
        "gender": need("gender", "性别"),
        "age": need("age", "年龄"),
        "bmi": need("bmi", "BMI"),
        "weight": need("weight", "体重"),
        "height": f"{need('height', '身高')}cm",
        "sbp": need("sbp", "收缩压"),
        "dbp": need("dbp", "舒张压"),
        "vision_right": need("vision_right", "右眼视力"),
        "vision_left": need("vision_left", "左眼视力"),
        "exam_date_cn": _date_text(exam_day, "cn"),
    }

    # 正文段落
    for index, (key, pattern) in PARAGRAPH_FIELDS.items():
        paragraph = doc.paragraphs[index]
        groups = _red_groups(paragraph)
        if not groups:
            raise ValueError(f"模板第 {index} 段没有标红字段")
        original = "".join(paragraph.runs[i].text for i in groups[0])
        if not re.fullmatch(pattern, original):
            raise ValueError(f"模板第 {index} 段的内容与预期不一致：{original!r}")
        _write_group(paragraph, groups[0], values[key])
        _blacken(paragraph, groups[0])
        changed = True

    # 检查日期（多处）
    for ti, ri, ci in DATE_SLOTS:
        cell = doc.tables[ti].rows[ri].cells[ci]
        for paragraph in cell.paragraphs:
            groups = _red_groups(paragraph)
            if not groups:
                continue
            _write_group(paragraph, groups[0], _date_text(exam_day, "dash"))
            _blacken(paragraph, groups[0])
            changed = True
            break

    # 用户提供的表格字段
    for (ti, ri, ci), (key, pattern) in TABLE_FIELDS.items():
        cell = doc.tables[ti].rows[ri].cells[ci]
        for paragraph in cell.paragraphs:
            groups = _red_groups(paragraph)
            if not groups:
                continue
            original = "".join(paragraph.runs[i].text for i in groups[0])
            # BMI 那种单元格里除了数值还有参考范围，只取红色那部分比对。
            if not re.fullmatch(pattern, original):
                raise ValueError(f"表{ti}[{ri}][{ci}] 的内容与预期不一致：{original!r}")
            _write_group(paragraph, groups[0], values[key])
            _blacken(paragraph, groups[0])
            changed = True
            break

    # 化验项：按参考范围随机取正常值
    for ti, ri, ci, ref_ci, decimals in LAB_SLOTS:
        row = doc.tables[ti].rows[ri]
        reference = row.cells[ref_ci].text
        bounds = RANGE.search(reference)
        if not bounds:
            raise ValueError(f"表{ti}[{ri}] 找不到参考范围：{reference!r}")
        lower, upper = Decimal(bounds.group(1)), Decimal(bounds.group(2))
        cell = row.cells[ci]
        for paragraph in cell.paragraphs:
            groups = _red_groups(paragraph)
            if not groups:
                continue
            _write_group(paragraph, groups[0], _normal_value(lower, upper, decimals, rng))
            _blacken(paragraph, groups[0])
            changed = True
            break

    # 段落里的化验项：碱性磷酸酶
    for index, (ref_index, decimals) in PARAGRAPH_LABS.items():
        reference = doc.paragraphs[ref_index].text
        bounds = RANGE.search(reference)
        if not bounds:
            raise ValueError(f"第 {ref_index} 段找不到参考范围：{reference!r}")
        lower, upper = Decimal(bounds.group(1)), Decimal(bounds.group(2))
        paragraph = doc.paragraphs[index]
        groups = _red_groups(paragraph)
        if not groups:
            raise ValueError(f"模板第 {index} 段没有标红化验值")
        _write_group(paragraph, groups[0], _normal_value(lower, upper, decimals, rng))
        _blacken(paragraph, groups[0])
        changed = True

    if not changed:
        return source
    body = _replace_document_part(source, doc.part.partname.membername, doc.part.blob)
    # 正文里还有文本框形式的旧日期（总检日期、审核日期、检查日期等），一并换掉。
    body = _replace_body_dates(body, OLD_DAY, _date_text(exam_day, "dash"))
    # 正文换完再换页脚，页脚里也有编号、姓名、性别、年龄、档案号。
    return _replace_footers(body, values)
