"""成都市第三人民医院体检报告：按标红位置填数据。

标红是开发时给的提示，运行时靠固定位置定位（段落号 + run 号 / 表格行列）。
需要人工提供的：姓名、身份证号、身高、体重、收缩压、舒张压、BMI、体检日期、
健康档案号、体检编号。
性别和年龄由身份证号推算；视力、各项化验值按正常范围自动生成。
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
# 化验值之间要能互相印证，不能各random各的。
# 每个位置只标「怎么取」，具体取值由 _lab_values() 统一算出来。
# (表, 行, 列) → 取值键
LAB_FIELDS = {
    (1, 2, 1): "pulse",
    (1, 28, 0): "glu",
    (1, 30, 0): "bun",
    (1, 31, 0): "cr",
    (1, 33, 2): "tp",
    (1, 33, 8): "alb",
    (1, 34, 2): "glb",
    (1, 34, 8): "ag",
    (1, 35, 2): "tbil",
    (1, 36, 2): "ibil",
    (1, 37, 2): "ast",
    (1, 37, 8): "ggt",
    (1, 38, 2): "tc",
    (2, 1, 1): "wbc",
    (2, 1, 5): "neut_p",
    (2, 2, 1): "lymph_p",
    (2, 2, 5): "mono_p",
    (2, 3, 1): "eos_p",
    (2, 4, 1): "neut_a",
}

# 未标红、但必须跟主值保持一致的项目（否则红细胞和血红蛋白对不上）
# 表格里未标红、但要跟主值一致的项目：(表, 行, 列) → (取值键, 该格里的第几个 w:t)
# 有些格子把项目名和数值放在一起，只能改数值那一个片段。
# 值占多个 w:t 的，要指定范围，把多出来的清空。
UNMARKED_LAB_FIELDS = {
    (1, 35, 8): ("dbil", 0, 1),    # 直接胆红素：总胆红素 = 直接 + 间接
    (2, 3, 5): ("baso_p", 0, 3),   # 嗜碱粒细胞百分比：值拆成「0.」「 」「7」三段
    (2, 4, 5): ("lymph_a", 0, 1),  # 淋巴细胞绝对值
    (2, 5, 1): ("mono_a", 0, 1),   # 单核细胞绝对值
    (2, 5, 5): ("eos_a", 0, 1),    # 嗜酸粒细胞绝对值
    (2, 6, 5): ("hct", 0, 1),      # 红细胞压积
    (2, 8, 1): ("mcv", 6, 8),      # 平均红细胞体积：值拆成「96. 」「5」两段
    (2, 8, 5): ("mch", 0, 1),      # 平均血红蛋白量
}

# 段落形式的化验值：段落号 → (取值键, 起, 止)
PARAGRAPH_LAB_VALUES = {
    90: ("rbc", 0, 1),    # 红细胞
    108: ("hgb", 0, 1),   # 血红蛋白
}

# 每个化验值保留几位小数
LAB_DECIMALS = {
    "glu": 2, "bun": 2, "cr": 1, "tp": 1, "alb": 1, "glb": 1, "ag": 2,
    "tbil": 1, "dbil": 1, "ibil": 1, "ast": 1, "ggt": 1, "tc": 1,
    "wbc": 1, "neut_p": 1, "lymph_p": 1, "mono_p": 1, "eos_p": 1, "baso_p": 1,
    "neut_a": 1, "lymph_a": 1, "mono_a": 2, "eos_a": 2,
}

# 参考范围（取自模板表头），用于保证生成值落在正常区间
LAB_RANGES = {
    "glu": (3.89, 6.11), "bun": (2.6, 8.8), "cr": (41, 81),
    "tp": (65.0, 85.0), "alb": (40.0, 55.0), "glb": (20.0, 40.0), "ag": (1.2, 2.4),
    "tbil": (2.2, 25.0), "dbil": (0, 6.0), "ibil": (1.2, 18.0),
    "ast": (13, 35), "ggt": (7, 45), "tc": (2.3, 5.7),
    "wbc": (3.5, 9.5), "neut_p": (40.0, 75.0), "lymph_p": (20.0, 50.0),
    "mono_p": (3.0, 10.0), "eos_p": (0.4, 8.0), "baso_p": (0.0, 1.0),
    "neut_a": (1.8, 6.3), "lymph_a": (1.1, 3.2), "mono_a": (0.1, 0.6), "eos_a": (0.02, 0.52),
}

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


def _pick(low: float, high: float, decimals: int, rng) -> float:
    """在区间中段取一个值，避开上下限。"""
    span = high - low
    lo, hi = low + span * 0.22, high - span * 0.22
    if hi < lo:
        lo, hi = low, high
    return round(rng.uniform(lo, hi), decimals)


def _lab_values(weight_kg: float, height_cm: float, rng) -> dict:
    """生成一套互相能对上的化验值。

    先定几个主值，其余由主值推算，保证：
        总蛋白 = 白蛋白 + 球蛋白，白/球 = 白蛋白 / 球蛋白
        总胆红素 = 直接胆红素 + 间接胆红素
        五项白细胞百分比合计 = 100
        各绝对值 = 白细胞 × 对应百分比
        红细胞、血红蛋白、红细胞压积、MCV、MCH 互相吻合
    """
    import random as _random

    # —— 肝功能 ——
    alb = _pick(42.0, 52.0, 1, rng)
    glb = _pick(24.0, 34.0, 1, rng)
    tp = round(alb + glb, 1)
    ag = round(alb / glb, 2)

    # —— 胆红素：总 = 直接 + 间接 ——
    dbil = _pick(1.5, 4.5, 1, rng)
    ibil = _pick(4.0, 12.0, 1, rng)
    tbil = round(dbil + ibil, 1)

    # —— 血常规：五项百分比合计 100 ——
    neut_p = _pick(48.0, 65.0, 1, rng)
    lymph_p = _pick(25.0, 38.0, 1, rng)
    mono_p = _pick(4.0, 8.0, 1, rng)
    eos_p = _pick(1.0, 4.0, 1, rng)
    baso_p = round(100.0 - neut_p - lymph_p - mono_p - eos_p, 1)
    if baso_p < 0.1:          # 嗜碱太低就把差值补给淋巴
        baso_p = 0.3
        lymph_p = round(100.0 - neut_p - mono_p - eos_p - baso_p, 1)

    wbc = _pick(5.0, 8.5, 1, rng)
    neut_a = round(wbc * neut_p / 100, 1)
    lymph_a = round(wbc * lymph_p / 100, 1)
    mono_a = round(wbc * mono_p / 100, 2)
    eos_a = round(wbc * eos_p / 100, 2)

    # —— 红细胞系统：让压积、MCV、MCH 自洽 ——
    rbc = _pick(4.3, 5.2, 2, rng)
    mcv = _pick(85.0, 96.0, 1, rng)
    hct = round(rbc * mcv / 10, 2)
    mch = _pick(28.0, 33.0, 1, rng)
    hgb = round(rbc * mch, 0)

    return {
        "pulse": str(rng.randint(68, 88)),
        "glu": f"{_pick(4.2, 5.8, 2, rng):.2f}",
        "bun": f"{_pick(4.0, 7.2, 2, rng):.2f}",
        "cr": f"{_pick(52.0, 76.0, 1, rng):.1f}",
        "tp": f"{tp:.1f}",
        "alb": f"{alb:.1f}",
        "glb": f"{glb:.1f}",
        "ag": f"{ag:.2f}",
        "tbil": f"{tbil:.1f}",
        "dbil": f"{dbil:.1f}",
        "ibil": f"{ibil:.1f}",
        "ast": f"{_pick(16.0, 30.0, 1, rng):.1f}",
        "ggt": f"{_pick(14.0, 38.0, 1, rng):.1f}",
        "tc": f"{_pick(3.2, 5.0, 1, rng):.1f}",
        "wbc": f"{wbc:.1f}",
        "neut_p": f"{neut_p:.1f}",
        "lymph_p": f"{lymph_p:.1f}",
        "mono_p": f"{mono_p:.1f}",
        "eos_p": f"{eos_p:.1f}",
        "baso_p": f"{baso_p:.1f}",
        "neut_a": f"{neut_a:.1f}",
        "lymph_a": f"{lymph_a:.1f}",
        "mono_a": f"{mono_a:.2f}",
        "eos_a": f"{eos_a:.2f}",
        "rbc": f"{rbc:.2f}",
        "hgb": f"{int(hgb)}",
        "hct": f"{hct:.2f}",
        "mcv": f"{mcv:.1f}",
        "mch": f"{mch:.1f}",
    }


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


def _unred_paragraph_marks(data: bytes) -> bytes:
    """清掉段落标记上残留的红色，避免空段显示红点。"""
    root = etree.fromstring(data)
    for paragraph in root.iter(f"{W}p"):
        properties = paragraph.find(f"{W}pPr")
        if properties is None:
            continue
        run_props = properties.find(f"{W}rPr")
        if run_props is None:
            continue
        for color in run_props.findall(f"{W}color"):
            run_props.remove(color)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _replace_body_dates(source: bytes, old_day: str, new_day: str) -> bytes:
    """替换正文 XML 里的旧日期（含文本框里的重复内容）。"""
    output = BytesIO()
    with ZipFile(BytesIO(source)) as before, ZipFile(output, "w") as after:
        after.comment = before.comment
        for info in before.infolist():
            data = before.read(info)
            if info.filename == "word/document.xml":
                data = _swap_all_dates(data, old_day, new_day)
                data = _unred_paragraph_marks(data)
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


def _unred_node(node) -> None:
    """去掉一个 w:t 所属 run 的红色，让日期打印成黑字。"""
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
                for k in (0, 1, 2, 3):
                    _unred_node(nodes[index + k])
            # 模式二：2026- / 10- /  / 26
            elif a.strip() == f"{old_y}-" and b.strip() == f"{old_m}-" and not c.strip() and d.strip() == old_d:
                nodes[index].text = f"{new_y}-"
                nodes[index + 1].text = f"{new_m}-"
                nodes[index + 3].text = new_d
                for k in (0, 1, 2, 3):
                    _unred_node(nodes[index + k])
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

    # 化验项：先按医学关系算出一整套自洽的值，再填进去
    labs = _lab_values(float(values["weight"]), float(values["height"].rstrip("cm")), rng)
    for (ti, ri, ci), key in LAB_FIELDS.items():
        cell = doc.tables[ti].rows[ri].cells[ci]
        for paragraph in cell.paragraphs:
            groups = _red_groups(paragraph)
            if not groups:
                continue
            _write_group(paragraph, groups[0], labs[key])
            _blacken(paragraph, groups[0])
            changed = True
            break

    # 未标红、但必须跟主值保持一致的项目：只改数值片段，项目名不动
    def fill_nodes(nodes, key, start, end):
        if len(nodes) < end:
            return False
        nodes[start].text = labs[key]
        for node in nodes[start + 1:end]:
            node.text = ""
        return True

    for (ti, ri, ci), (key, start, end) in UNMARKED_LAB_FIELDS.items():
        cell = doc.tables[ti].rows[ri].cells[ci]
        if fill_nodes(list(cell._tc.iter(qn("w:t"))), key, start, end):
            changed = True

    for index, (key, start, end) in PARAGRAPH_LAB_VALUES.items():
        if fill_nodes(list(doc.paragraphs[index]._p.iter(qn("w:t"))), key, start, end):
            changed = True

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
