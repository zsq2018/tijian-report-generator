"""从 Excel 批量生成新都区第三人民医院体检报告。"""
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, localcontext
from io import BytesIO
from pathlib import Path
import random
import re
from typing import Iterable, Mapping, Optional
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from report_templates import REPORT_TEMPLATES, XINDU_THIRD
from xindu_draft import render_xindu_draft
from xindu_review import (
    INVALID, LabItem, bmi_range, check_bmi, read_marked_labs, review_fields,
)
from xindu_schedule import check_plan, plan_batch

# 化验结果在模板里的字符宽度，替换后不能超过，否则单元格会重新换行。
LAB_WIDTH = {
    "生化检验": {
        "ALT": 2, "AST": 4, "A/A": 3, "TP": 4, "ALB": 4,
        "GLB": 4, "A/G": 3, "GGT": 4, "ALP": 5, "TBIL": 3,
        "DBIL": 4, "IBIL": 4, "TBA": 3, "CHE": 6, "LDH": 3,
    },
    "血常规": {
        "WBC": 4, "NEUT#": 4, "LYM#": 4, "MONO#": 4, "Eos#": 4,
        "BASO#": 4, "NEUT%": 4, "LYM%": 4, "MONO%": 3, "EOS%": 3,
        "BASO%": 3, "RBC": 4, "HGB": 3, "HCT": 4, "MCV": 4,
        "MCH": 4, "MCHC": 3, "RDW_CV": 4, "RDW_SD": 4, "PLT": 3,
        "MPV": 3, "PDW": 4, "PCT": 5, "LPCR": 2, "P-LCR": 4,
    },
}
# Excel 表头 → 内部字段。体检日期、流水、编号都可留空，由系统按顺序排。
HEADERS = {
    "姓名": "name",
    "身份证号": "idcard",
    "性别": "gender",
    "电话": "phone",
    "身高": "height",
    "体重": "weight",
    "体重单位": "weight_unit",
    "体重指数": "bmi",
    "收缩压": "sbp",
    "舒张压": "dbp",
    "左眼视力": "vision_left",
    "右眼视力": "vision_right",
    "体检日期": "exam_date",
    "病员号": "case_number",
    "检验单编号": "lab_number",
    "病员号流水": "case_sequence",
    "心电图心率": "ecg_hr",
    "生化编号": "生化检验:number",
    "血常规编号": "血常规:number",
    "开始时间": "start_time",
    "采集时间": "start_time",
}
REQUIRED = ("姓名", "身份证号", "身高")
# 下载模板时给这几列：必填项 + 体检表上的实测值 + 日期和采集时间。
# 日期、采集时间由用户定，报告和打印时间按采集时间往后推；其余自动生成。
SIMPLE_COLUMNS = (
    "姓名", "身份证号", "性别", "身高", "体重", "体重指数", "电话",
    "收缩压", "舒张压", "左眼视力", "右眼视力",
    "体检日期", "采集时间", "病员号", "检验单编号",
)


@dataclass
class Person:
    """Excel 里的一行，加上排期后得到的字段。"""

    row: int
    data: dict[str, str]
    problems: list[str] = field(default_factory=list)

    @property
    def name(self) -> str:
        return self.data.get("name", "").strip() or f"第{self.row}行"


def template_bytes() -> bytes:
    """给用户下载的 Excel：只留必填和常填的几列，其余自动生成。"""
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "人员信息"
    sheet.append(list(SIMPLE_COLUMNS))
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
        cell.alignment = Alignment(horizontal="center")
        sheet.column_dimensions[get_column_letter(cell.column)].width = 18
    sheet.append([
        "张三（示例，请替换）", "510101198309050013", "男", "173", "130", "21.72", "13800000000",
        "117", "76", "5.0", "5.1", "2026-12-10", "08:00", "2612100011", "06",
    ])
    # 每列按内容设格式，否则 Excel 会吃掉 5.0 的小数点和 08 的前导零。
    TEXT_COLUMNS = (
        "身份证号", "性别", "电话", "体检日期", "采集时间", "病员号", "检验单编号",
    )
    DECIMAL_COLUMNS = (("左眼视力", "0.0"), ("右眼视力", "0.0"), ("体重指数", "0.00"))
    for column in TEXT_COLUMNS:
        index = list(SIMPLE_COLUMNS).index(column) + 1
        letter = get_column_letter(index)
        for row in range(2, 501):
            cell = sheet[f"{letter}{row}"]
            cell.number_format = "@"
            cell.alignment = Alignment(horizontal="left")
    for column, code in DECIMAL_COLUMNS:
        index = list(SIMPLE_COLUMNS).index(column) + 1
        letter = get_column_letter(index)
        for row in range(2, 501):
            sheet[f"{letter}{row}"].number_format = code
    sheet.freeze_panes = "A2"

    notes = book.create_sheet("填写说明")
    notes.append(("列名", "说明"))
    for line in (
        ("姓名", "必填"),
        ("身份证号", "必填，18 位；年龄自动算出"),
        ("性别", "填「男」或「女」；留空则按身份证推算"),
        ("身高", "必填，单位 cm"),
        ("体重", "填斤"),
        ("体重指数", "填了就用你填的值；留空则按身高体重自动算"),
        ("电话", "手机号"),
        ("收缩压 / 舒张压", "单位 mmHg；留空自动补正常值"),
        ("左眼视力 / 右眼视力", "留空自动补 5.0 以上"),
        ("体检日期", "必填，写 2026-12-10 或 2026/12/10；不同人可以是不同日期"),
        ("采集时间", "必填，写 08:00 这种格式；同一人两张单子都用它"),
        ("病员号", "必填，12 位，例如 2612100011；心电图病历号自动跟着变"),
        ("检验单编号", "必填，只填第一张的 2 位编号，第二张自动加 2–3"),
        ("", ""),
        ("以下都自动生成，不用填：", ""),
        ("接收时间", "跟采集时间一致"),
        ("报告时间", "采集时间 + 约 2 小时"),
        ("打印时间", "报告时间 + 3–6 分钟"),
        ("病员号流水", "按表格顺序依次排，不会重复"),
        ("采集／报告／打印时间", "按顺序错开，报告约晚 2 小时，打印晚 3–6 分钟"),
        ("两张检验单编号", "自动错开"),
        ("心电图病历号", "跟病员号同一流水"),
        ("15 项化验结果", "在各自参考范围内生成"),
        ("", ""),
        ("注意：", "表里填了的值一律原样写入，系统不改写；只有留空的才自动补。"),
    ):
        notes.append(line)
    for cell in notes[1]:
        cell.font = Font(bold=True)
    notes.column_dimensions["A"].width = 26
    notes.column_dimensions["B"].width = 62
    out = BytesIO()
    book.save(out)
    return out.getvalue()


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


# 视力固定一位小数（Excel 把 5.0 存成 5，直接读会丢小数点）。
ONE_DECIMAL = {"vision_left", "vision_right"}
# 体重指数原样保留用户填的位数（21.72 就是 21.72），留空时才由系统算。
TWO_DECIMAL = {"bmi"}


def _measured(value, key: str) -> str:
    """读体检数值；视力补足一位小数，BMI 保留填写的小数位。"""
    if value is None:
        return ""
    if key in ONE_DECIMAL:
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return f"{float(value):.1f}"
        raw = str(value).strip()
        if not raw:
            return ""
        try:
            return f"{float(raw):.1f}"
        except ValueError:
            return raw
    if key in TWO_DECIMAL:
        raw = str(value).strip() if not isinstance(value, float) else str(value)
        if not raw:
            return ""
        # 原样保留：填 21.72 就是 21.72，填 21.7 就是 21.7，不擅自补零或截断。
        return raw
    return _text(value)


# 这几列必须补回两位：Excel 把 08 存成数字 8，前导零会丢。
TWO_DIGITS = {"lab_number"}


def _padded(value, key: str) -> str:
    """检验单编号这类两位数字，读成 8 也要还原成 08。"""
    text = _text(value)
    if key in TWO_DIGITS and text.isdigit() and len(text) == 1:
        return f"0{text}"
    return text


def read_workbook(source: bytes) -> list[Person]:
    """读 Excel，跳过空行；表头缺列时直接报错，避免错位。"""
    book = openpyxl.load_workbook(BytesIO(source), data_only=True)
    sheet = book.active
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Excel 是空的")
    headers = [_text(value) for value in rows[0]]
    unknown = [name for name in headers if name and name not in HEADERS]
    if unknown:
        raise ValueError(f"无法识别的列：{'、'.join(unknown)}；请用下载的模板表头")
    missing = [name for name in REQUIRED if name not in headers]
    if missing:
        raise ValueError(f"缺少必需的列：{'、'.join(missing)}")
    people = []
    for offset, row in enumerate(rows[1:], start=2):
        values = dict(zip(headers, row))
        if not any(_text(value) for value in row if value is not None):
            continue
        data = {
            key: _padded(_measured(values.get(column), key), key)
            for column, key in HEADERS.items()
            if _text(values.get(column))
        }
        people.append(Person(offset, data))
    if not people:
        raise ValueError("Excel 里没有有效数据行")
    return people


def _lab_value(item: LabItem, width: int, rng: random.Random) -> str:
    """在参考范围内随机取值，并保证与模板原宽度一致。"""
    lower, upper = item.lower, item.upper
    # 留出一点余量，避免刚好卡在临界值上看起来像异常。
    span = upper - lower
    low = lower + span * Decimal("0.15")
    high = upper - span * Decimal("0.15")
    for _ in range(200):
        raw = Decimal(str(rng.uniform(float(low), float(high))))
        places = max(0, width - len(str(int(raw))) - 1)
        if places > 6:
            continue
        value = raw.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
        if not item.in_range(value):
            continue
        text = format(value, "f")
        if len(text) == width:
            return text
    # 退而求其次：取区间中点，按宽度取整。
    middle = (lower + upper) / 2
    places = max(0, width - len(str(int(middle))) - 1)
    value = middle.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    if not item.in_range(value):
        raise ValueError(f"{item.code} 无法在参考范围 {item.reference} 内生成 {width} 位数值")
    return format(value, "f")


def _bmi_weight(height_cm: Decimal, rng: random.Random) -> str:
    """身高固定时，取一个让 BMI 落在正常范围中段的体重（斤，整数）。"""
    low, high = bmi_range(height_cm)
    # 集中在正常区间中段，避免贴着上下限显得突兀。
    span = high - low
    for _ in range(200):
        kg = low + span * Decimal(str(rng.uniform(0.3, 0.7)))
        jin = (kg * 2).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
        if jin <= 0:
            continue
        kg_actual = jin / 2
        with localcontext() as ctx:
            ctx.prec = 64
            bmi = (kg_actual / (height_cm / 100) ** 2).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        try:
            check_bmi(height_cm, bmi)
        except ValueError:
            continue
        return format(jin, "f")
    raise ValueError("无法为这个身高生成正常范围内的体重")


def _sequence_plan(people: Iterable[Person], start_sequence: int) -> None:
    """按表格顺序分配流水，同一天内保证不重复。

    填了流水的先占位；重复的会让后来者顺延，并在结果里说明改了哪个号。
    """
    people = list(people)
    used: dict[str, set[int]] = {}
    for person in people:
        day = person.data.get("exam_date", "")
        text = person.data.get("case_sequence", "")
        if not text.isdigit():
            continue
        number = int(text)
        bucket = used.setdefault(day, set())
        if number in bucket:
            # 重复的先清空，稍后按顺序补一个没被占用的号。
            person.data.pop("case_sequence")
            person.problems.append(f"流水 {text} 与同一人次的其他人重复，已自动顺延")
            continue
        bucket.add(number)
    candidate = start_sequence
    for person in people:
        if person.data.get("case_sequence", "").isdigit():
            continue
        day = person.data.get("exam_date", "")
        bucket = used.setdefault(day, set())
        while candidate in bucket:
            candidate += 1
        if candidate > 99:
            raise ValueError("流水号不够用了，请把起始流水调小或减少人数")
        person.data["case_sequence"] = str(candidate)
        bucket.add(candidate)
        candidate += 1


def _parse_day(text: str) -> date:
    """支持 2026-12-10、2026/12/10、2026.12.10、2026年12月10日 等写法。"""
    raw = str(text).strip()
    if not raw:
        raise ValueError("空日期")
    # Excel 日期单元格读出来可能是 2026-12-10 00:00:00，先砍掉时间部分。
    raw = raw.split(" ")[0].split("T")[0]
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d", "%Y年%m月%d日"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    raise ValueError(raw)


def _parse_clock(text: str) -> str:
    """把 8:00、08:00、8：00 统一成 08:00；看不懂就返回空串。"""
    raw = str(text).strip().replace("：", ":")
    if not raw:
        return ""
    match = re.fullmatch(r"(\d{1,2}):(\d{2})(?::\d{2})?", raw)
    if not match:
        return ""
    hour, minute = int(match[1]), int(match[2])
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        return ""
    return f"{hour:02d}:{minute:02d}"


def _pick(value: str, low, high, rng: random.Random, *, decimals: int = 0) -> str:
    """留空就取正常范围内的一个值；填了就原样返回，绝不改写。"""
    if value and str(value).strip():
        return str(value).strip()
    step = Decimal(1).scaleb(-decimals)
    low_d, high_d = Decimal(str(low)), Decimal(str(high))
    picks = int((high_d - low_d) / step)
    return format(low_d + step * rng.randint(0, picks), "f")


def build_person(person: Person, panels, exam_date: date, rng: random.Random) -> dict[str, str]:
    """补全一个人的所有字段。

    表格里填了的值一律照实使用，绝不改写；留空的按正常范围补一个。
    """
    data = dict(person.data)
    data.setdefault("weight_unit", "斤")
    if not data.get("height"):
        raise ValueError("缺少身高，无法计算体重指数")
    height = Decimal(data["height"])
    # 体重留空才配一个；填了就照实算 BMI。
    if not data.get("weight"):
        data["weight"] = _bmi_weight(height, rng)
    # 血压、视力留空时补正常值，报告里不出现「—」。
    data["sbp"] = _pick(data.get("sbp", ""), 100, 128, rng)
    data["dbp"] = _pick(data.get("dbp", ""), 65, 82, rng)
    data["vision_left"] = _pick(data.get("vision_left", ""), "5.0", "5.3", rng, decimals=1)
    data["vision_right"] = _pick(data.get("vision_right", ""), "5.0", "5.3", rng, decimals=1)
    if not data.get("ecg_hr"):
        data["ecg_hr"] = str(rng.randint(62, 88))
    if not data.get("summary_date"):
        data["summary_date"] = exam_date.isoformat()
    for panel, items in panels.items():
        for item in items:
            key = f"{panel}:lab:{item.code}"
            if data.get(key):
                continue
            width = LAB_WIDTH[panel][item.code]
            data[key] = _lab_value(item, width, rng)
    return data


def generate(
    source: bytes,
    *,
    exam_date: Optional[date] = None,
    start_sequence: int = 1,
    start_time: str = "08:00",
    seed: Optional[int] = None,
) -> tuple[list[tuple[str, bytes]], list[str]]:
    """返回（每人文件名与内容，错误清单）。

    表格里逐行写的体检日期和开始时间优先；留空的才用页面上的统一设置。
    """
    template = REPORT_TEMPLATES[XINDU_THIRD].path
    panels = read_marked_labs(template)
    people = read_workbook(source)
    default_day = exam_date or date.today()
    _sequence_plan(people, start_sequence)
    generator = random.Random(seed if seed is not None else 20260101)

    # 按人分组排期：同一天的人排在一起，保证前一位的现场检查结束后下一位才开始。
    groups: dict[tuple[date, str], list[Person]] = {}
    for person in people:
        raw_day = person.data.get("exam_date", "")
        try:
            day = _parse_day(raw_day) if raw_day else default_day
        except ValueError:
            person.problems.append(f"体检日期「{raw_day}」看不懂，请用 2026-12-10 或 2026/12/10 格式")
            day = default_day
        start = _parse_clock(person.data.get("start_time", "")) or start_time
        groups.setdefault((day, start), []).append(person)

    plans: dict[int, object] = {}
    for (day, start), members in groups.items():
        try:
            batch = plan_batch(day, [member.data["case_sequence"] for member in members], start, generator)
            for plan in batch:
                check_plan(plan)
        except ValueError as exc:
            for member in members:
                member.problems.append(str(exc))
            continue
        for member, plan in zip(members, batch):
            plans[id(member)] = plan

    reports, errors = [], []
    for index, person in enumerate(people):
        plan = plans.get(id(person))
        if plan is None:
            errors.append(f"第 {person.row} 行 {person.name}：{'；'.join(person.problems) or '排期失败'}")
            continue
        day = plan.collected[list(panels)[0]].date()
        try:
            data = build_person(person, panels, day, generator)
            # 表里写死的时间优先，没写的用排期结果。
            planned = plan.as_fields()
            for key, value in planned.items():
                if key in ("case_sequence", "ecg_record"):
                    continue
                data.setdefault(key, value)
            data["case_sequence"] = person.data["case_sequence"]
            data["ecg_record"] = plan.record_no
            if not data.get("ecg_time"):
                data["ecg_time"] = plan.ecg.strftime("%Y-%m-%d %H:%M:%S")
            for panel in panels:
                for key in ("collected", "reported", "printed"):
                    data.setdefault(f"{panel}:{key}", planned.get(f"{panel}:{key}", ""))
            # 编号：表里给了第一个，第二张在它基础上加 2–3；没给才自动排。
            first_number = person.data.get("lab_number", "").strip()
            if first_number.isdigit():
                base = int(first_number)
                for step, panel in enumerate(panels):
                    if step == 0:
                        value = base
                    else:
                        value = base + generator.randint(2, 3)
                    data[f"{panel}:number"] = f"{value:02d}"
            else:
                for panel in panels:
                    if not data.get(f"{panel}:number"):
                        # 每人的两张检验单短编号错开，同一人内不重复。
                        offset = 2 * index + list(panels).index(panel)
                        data[f"{panel}:number"] = f"{offset % 99 + 1:02d}"
            rows = review_fields(day, data, panels)
            bad = [row for row in rows if row.status == INVALID]
            if bad:
                raise ValueError("；".join(f"{row.label}：{row.detail}" for row in bad))
            content = render_xindu_draft(template, rows, assume_exam_day=True)
            reports.append((f"{person.name}_{day.isoformat()}_体检报告.docx", content))
        except (ValueError, OSError) as exc:
            errors.append(f"第 {person.row} 行 {person.name}：{exc}")
    return reports, errors


def bundle(reports: Iterable[tuple[str, bytes]]) -> bytes:
    """把多份报告打成一个 zip，重名自动加序号。"""
    output = BytesIO()
    seen = {}
    with ZipFile(output, "w", ZIP_DEFLATED) as archive:
        for name, content in reports:
            if name in seen:
                seen[name] += 1
                stem, _, suffix = name.rpartition(".")
                name = f"{stem}({seen[name]}).{suffix}"
            else:
                seen[name] = 0
            archive.writestr(name, content)
    return output.getvalue()
