"""新都区第三人民医院：从样例读取红字项目，校对实际录入的数据。"""
from dataclasses import dataclass
from datetime import date, datetime, time
from decimal import Decimal, ROUND_HALF_UP, localcontext
from io import BytesIO
from pathlib import Path
import re
from typing import Mapping, Optional
from zoneinfo import ZoneInfo

from docx import Document
from docx.shared import Pt, RGBColor

SHANGHAI = ZoneInfo("Asia/Shanghai")
RED = RGBColor(255, 0, 0)
LAB_HEADERS = {
    "生化检验": ("结果", "参考值"),
    "血常规": ("测定值", "参考范围"),
}
DECIMAL_TEXT = r"[+-]?(?:[0-9]+(?:\.[0-9]+)?|\.[0-9]+)"
REFERENCE = re.compile(rf"\s*({DECIMAL_TEXT})\s*[-–—~～－]\s*({DECIMAL_TEXT})\s*")


@dataclass(frozen=True)
class LabItem:
    code: str
    label: str
    unit: str
    reference: str
    lower: Decimal
    upper: Decimal

    def in_range(self, result: Decimal) -> bool:
        return self.lower <= result <= self.upper


def read_marked_labs(path: Path) -> dict[str, tuple[LabItem, ...]]:
    """Read only metadata and direct red marks; never return sample results."""
    panels = {}
    for table in Document(str(path)).tables:
        headers = [cell.text.strip() for cell in table.rows[0].cells]
        for panel, (result_header, ref_header) in LAB_HEADERS.items():
            if not {"英文名称", "中文名称", "单位", result_header, ref_header} <= set(headers):
                continue
            if panel in panels:
                raise ValueError(f"模板内有重复的{panel}表")
            items = []
            codes = set()
            for row in table.rows[1:]:
                cells = row.cells
                result_cell = cells[headers.index(result_header)]
                if not any(
                    run.font.color.rgb == RED and run.text.strip()
                    for paragraph in result_cell.paragraphs
                    for run in paragraph.runs
                ):
                    continue
                code = cells[headers.index("英文名称")].text.strip()
                label = cells[headers.index("中文名称")].text.strip().lstrip("*")
                unit = cells[headers.index("单位")].text.strip()
                reference = cells[headers.index(ref_header)].text.strip()
                bounds = REFERENCE.fullmatch(reference)
                if not code or not label or not bounds or code in codes:
                    raise ValueError(f"无法识别{panel}标红项目或参考范围")
                lower, upper = map(Decimal, bounds.groups())
                if lower > upper:
                    raise ValueError(f"{panel}项目 {code} 的参考范围上下限顺序错误")
                items.append(LabItem(code, label, unit, reference, lower, upper))
                codes.add(code)
            if not items:
                raise ValueError(f"{panel}表内没有标红结果")
            panels[panel] = tuple(items)
    if panels.keys() != LAB_HEADERS.keys():
        raise ValueError("未找到两张预期的检验结果表")
    return {panel: panels[panel] for panel in LAB_HEADERS}


def shanghai_today() -> date:
    return datetime.now(SHANGHAI).date()


def case_number(exam_date: date, sequence: str) -> str:
    sequence = sequence.strip()
    if not re.fullmatch(r"[0-9]{1,2}", sequence) or not 1 <= int(sequence) <= 99:
        raise ValueError("病员号流水须为 1–99")
    return f"{exam_date:%y%m%d}00{int(sequence):02d}"


def fixed_digits(value: str, count: int, label: str) -> str:
    value = value.strip()
    if not re.fullmatch(rf"[0-9]{{{count}}}", value):
        raise ValueError(f"{label}须为 {count} 位数字")
    return value


def id_details(value: str, exam_date: date) -> tuple[int, str]:
    value = value.strip().upper()
    if not re.fullmatch(r"[0-9]{17}[0-9X]", value):
        raise ValueError("身份证号码须为 18 位，末位可为 X")
    weights = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
    checksum = sum(int(digit) * weight for digit, weight in zip(value[:17], weights)) % 11
    if value[-1] != "10X98765432"[checksum]:
        raise ValueError("身份证号码校验位不匹配，请核对")
    try:
        birth = date(int(value[6:10]), int(value[10:12]), int(value[12:14]))
    except ValueError:
        raise ValueError("身份证号码中的出生日期无效") from None
    if birth > exam_date:
        raise ValueError("出生日期不能晚于体检日期")
    age = exam_date.year - birth.year - ((exam_date.month, exam_date.day) < (birth.month, birth.day))
    return age, "男" if int(value[16]) % 2 else "女"


def date_value(raw: str, label: str) -> date:
    value = raw.strip()
    if re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value):
        try:
            return date.fromisoformat(value)
        except ValueError:
            pass
    raise ValueError(f"{label}须填写有效日期（YYYY-MM-DD）")


def result_decimal(raw: str, label: str) -> Decimal:
    raw = raw.strip()
    if len(raw) > 20 or not re.fullmatch(DECIMAL_TEXT, raw):
        raise ValueError(f"{label}须填写有效数值，不附单位")
    return Decimal(raw)


def weight_and_bmi(height_cm: Decimal, weight: Decimal, unit: str) -> tuple[Decimal, Decimal]:
    if height_cm <= 0 or weight <= 0:
        raise ValueError("身高和体重必须大于 0")
    if unit not in ("kg", "斤"):
        raise ValueError("请确认体重是公斤还是市斤")
    with localcontext() as ctx:
        ctx.prec = 64
        kg = weight / 2 if unit == "斤" else weight
        bmi = (kg / (height_cm / 100) ** 2).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return kg, bmi


def bmi_range(height_cm: Decimal) -> tuple[Decimal, Decimal]:
    """BMI 正常范围 18.5–23.9 对应的体重区间（公斤）。"""
    with localcontext() as ctx:
        ctx.prec = 64
        scale = (height_cm / 100) ** 2
        low = (BMI_NORMAL[0] * scale).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
        high = (BMI_NORMAL[1] * scale).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return low, high


def check_bmi(height_cm: Decimal, bmi: Decimal) -> None:
    """体检结论写的是「未见明显异常」，BMI 必须落在正常范围内。"""
    if not BMI_NORMAL[0] <= bmi <= BMI_NORMAL[1]:
        low, high = bmi_range(height_cm)
        raise ValueError(
            f"体重指数 {bmi} 不在正常范围 {BMI_NORMAL[0]}–{BMI_NORMAL[1]}；"
            f"身高 {height_cm} cm 对应体重约 {low}–{high} kg"
        )


def time_value(exam_date: date, raw: str, label: str, *, seconds: bool = False) -> datetime:
    clock = r"[0-9]{2}:[0-9]{2}" + (r":[0-9]{2}" if seconds else "")
    match = re.fullmatch(rf"(?:([0-9]{{4}}-[0-9]{{2}}-[0-9]{{2}})[ T])?({clock})", raw.strip())
    if match:
        try:
            day = date.fromisoformat(match[1]) if match[1] else exam_date
            return datetime.combine(day, time.fromisoformat(match[2]), tzinfo=SHANGHAI)
        except ValueError:
            pass
    fmt = "HH:MM:SS" if seconds else "HH:MM"
    raise ValueError(f"{label}须填写有效时间（{fmt} 或 YYYY-MM-DD {fmt}）")


@dataclass(frozen=True)
class LabTimeline:
    collected: Optional[datetime]
    reported: Optional[datetime]
    printed: Optional[datetime]

    @property
    def received(self) -> Optional[datetime]:
        return self.collected

    def validate(self, panel: str) -> None:
        if self.reported is not None and self.collected is not None:
            gap = (self.reported - self.collected).total_seconds() / 60
            if gap <= 0:
                raise ValueError(f"{panel}的报告时间不能早于采集／接收时间")
            if not REPORT_GAP[0] <= gap <= REPORT_GAP[1]:
                raise ValueError(
                    f"{panel}的报告时间应比采集时间晚约 2 小时（{REPORT_GAP[0]}–{REPORT_GAP[1]} 分钟）"
                )
        if self.printed is not None and self.reported is not None:
            gap = (self.printed - self.reported).total_seconds() / 60
            if gap <= 0:
                raise ValueError(f"{panel}的打印时间必须晚于报告时间")
            if not PRINT_GAP[0] <= gap <= PRINT_GAP[1]:
                raise ValueError(f"{panel}的打印时间应比报告时间晚 {PRINT_GAP[0]}–{PRINT_GAP[1]} 分钟")


MEASUREMENTS = (
    ("vision_left", "左眼裸眼视力", ""),
    ("vision_right", "右眼裸眼视力", ""),
    ("sbp", "收缩压", "mmHg"),
    ("dbp", "舒张压", "mmHg"),
)
PENDING = "待提供"
INVALID = "请核对"
OUTSIDE = "超出参考范围"
# 报告结论为「未见明显异常」，体重指数须落在正常范围内。
BMI_NORMAL = (Decimal("18.5"), Decimal("23.9"))
# 报告时间约比采集时间晚两小时；打印时间比报告时间晚 3–6 分钟。
REPORT_GAP = (100, 140)
PRINT_GAP = (3, 6)


@dataclass(frozen=True)
class ReviewRow:
    section: str
    label: str
    value: str = ""
    unit: str = ""
    reference: str = ""
    status: str = ""
    detail: str = ""

    def display(self) -> dict[str, str]:
        return {
            "位置": self.section,
            "标红项目": self.label,
            "录入值": self.value,
            "单位": self.unit,
            "模板参考范围": self.reference,
            "核对状态": f"{self.status}：{self.detail}" if self.detail else self.status,
        }


def review_fields(
    exam_date: date, raw: Mapping[str, str], panels: Mapping[str, tuple[LabItem, ...]]
) -> tuple[ReviewRow, ...]:
    """Validate the marked fields without borrowing values from the sample."""
    rows = []
    section = "体检表"

    def text(key):
        return raw.get(key, "").strip()

    def add(label, value="", unit="", reference="", status="", detail=""):
        rows.append(ReviewRow(section, label, str(value), unit, reference, status or ("已录入" if value != "" else PENDING), detail))

    def parse(key, label, parser, unit=""):
        value = text(key)
        if not value:
            add(label, unit=unit)
            return None
        try:
            return parser(value)
        except ValueError as exc:
            add(label, value, unit, status=INVALID, detail=str(exc))
            return None

    def number(key, label, unit="", *, positive=True):
        def checked(value):
            val = result_decimal(value, label)
            if positive and val <= 0:
                raise ValueError(f"{label}须为大于 0 的数值")
            return val

        val = parse(key, label, checked, unit)
        if val is not None:
            add(label, format(val, "f"), unit)
        return val

    add("体检日期", exam_date.isoformat())
    add("姓名", text("name"))
    details = parse("idcard", "身份证号", lambda value: id_details(value, exam_date))
    if details is not None:
        add("身份证号", text("idcard").upper())
    add("性别", details[1] if details else "")
    add("年龄", details[0] if details else "", "岁")
    phone = text("phone")
    if phone and not re.fullmatch(r"1[3-9][0-9]{9}", phone):
        add("电话", phone, status=INVALID, detail="须填写 11 位手机号")
    else:
        add("电话", phone)

    for key, label, unit in MEASUREMENTS[:2]:
        number(key, label, unit)
    height = number("height", "身高", "cm")
    weight_raw, weight_unit = text("weight"), text("weight_unit")
    bmi = None
    if not weight_raw:
        add("体重", unit="kg")
    else:
        try:
            weight = result_decimal(weight_raw, "体重")
            if weight <= 0:
                raise ValueError("体重须为大于 0 的数值")
            if weight_unit not in ("kg", "斤"):
                raise ValueError("请确认体重单位：公斤或市斤")
            kg = weight / 2 if weight_unit == "斤" else weight
            add("体重", format(kg, "f"), "kg")
            if height is not None:
                # 用户填的体重按实算 BMI，不做范围拦截：真实数据优先。
                # 只有系统自动配体重时才保证落在正常范围（见 xindu_batch._bmi_weight）。
                _, bmi = weight_and_bmi(height, weight, weight_unit)
        except ValueError as exc:
            add("体重", weight_raw, weight_unit, status=INVALID, detail=str(exc))
    if bmi is not None:
        add("体重指数 BMI", bmi, "kg/m²")
    else:
        add("体重指数 BMI", unit="kg/m²")
    # 表里手填了体重指数就以手填的为准，覆盖上面按身高体重算出来的值。
    manual_bmi = text("bmi")
    if manual_bmi:
        try:
            value = result_decimal(manual_bmi, "体重指数")
            if value <= 0:
                raise ValueError("体重指数须为大于 0 的数值")
        except ValueError as exc:
            add("体重指数 BMI", manual_bmi, "kg/m²", status=INVALID, detail=str(exc))
        else:
            add("体重指数 BMI", format(value, "f"), "kg/m²")
    for key, label, unit in MEASUREMENTS[2:]:
        number(key, label, unit)
    summary = parse("summary_date", "总检日期", lambda value: date_value(value, "总检日期"))
    if summary is not None:
        add("总检日期", summary.isoformat())

    sequence = text("case_sequence")
    number_text = case_error = ""
    if sequence:
        try:
            number_text = case_number(exam_date, sequence)
        except ValueError as exc:
            case_error = str(exc)

    for section, items in panels.items():
        seq = parse(f"{section}:number", "编号（No.）", lambda value: fixed_digits(value, 2, "检验单短编号"))
        if seq is not None:
            add("编号（No.）", seq)
        add("病员号（Case No.）", number_text, status=INVALID if case_error else "", detail=case_error)
        times = {}
        for key, label in (("collected", "采集时间"), ("reported", "报告时间"), ("printed", "打印时间")):
            stamp = parse(f"{section}:{key}", label, lambda value: time_value(exam_date, value, label))
            times[key] = stamp
            if stamp is not None:
                add(label, stamp.strftime("%Y-%m-%d %H:%M"))
        timeline = LabTimeline(times["collected"], times["reported"], times["printed"])
        add("接收时间", timeline.received.strftime("%Y-%m-%d %H:%M") if timeline.received else "")
        try:
            timeline.validate(section)
        except ValueError as exc:
            add("时间顺序", status=INVALID, detail=str(exc))
        for item in items:
            label = f"{item.label} ({item.code})"
            value = text(f"{section}:lab:{item.code}")
            if not value:
                add(label, unit=item.unit, reference=item.reference)
                continue
            try:
                result = result_decimal(value, label)
            except ValueError as exc:
                add(label, value, item.unit, item.reference, status=INVALID, detail=str(exc))
                continue
            status = "参考范围内" if item.in_range(result) else OUTSIDE
            add(label, value, item.unit, item.reference, status=status)

    section = "心电图"
    # 病历号与病员号同一流水：年份写四位，其余照旧（20 + 10 位病员号）。
    expected_record = f"20{number_text}" if number_text else ""
    record = parse("ecg_record", "病历号", lambda value: fixed_digits(value, 12, "心电图病历号"))
    if record is not None:
        add("病历号", record)
        if expected_record and record != expected_record:
            add(
                "病历号与病员号", record, status=INVALID,
                detail=f"应与病员号一致（{expected_record}）",
            )
    elif expected_record:
        add("病历号", expected_record)
    number("ecg_hr", "平均心率", "bpm")
    ecg_time = parse("ecg_time", "检查时间", lambda value: time_value(exam_date, value, "心电图检查时间", seconds=True))
    if ecg_time is not None:
        add("检查时间", ecg_time.strftime("%Y-%m-%d %H:%M:%S"))
        earliest = [row for row in rows if row.section in LAB_HEADERS and row.label == "采集时间" and row.value]
        if earliest:
            first = min(datetime.strptime(row.value, "%Y-%m-%d %H:%M").replace(tzinfo=SHANGHAI) for row in earliest)
            if ecg_time <= first:
                add("检查时间顺序", status=INVALID, detail="心电图检查时间必须晚于采集时间")
    return tuple(rows)


def export_review_docx(rows: tuple[ReviewRow, ...]) -> bytes:
    """Create a separate checklist; never copy a populated hospital report."""
    doc = Document()
    doc.styles["Normal"].font.size = Pt(10)
    doc.add_heading("体检模板红字字段核对单", 0)
    doc.add_paragraph("仅供录入核对 · 不是医院体检报告")
    doc.add_paragraph("空白结果表示待提供。超出参考范围的录入值原样保留，不作为医学结论。")
    for section in ("体检表", *LAB_HEADERS, "心电图"):
        doc.add_heading(section, level=1)
        table = doc.add_table(rows=1, cols=4)
        table.style = "Table Grid"
        for cell, label in zip(table.rows[0].cells, ("标红项目", "录入值", "参考范围", "核对状态")):
            cell.text = label
        for row in rows:
            if row.section != section:
                continue
            value = " ".join(part for part in (row.value, row.unit) if row.value and part)
            for cell, text_value in zip(table.add_row().cells, (row.label, value, row.reference, row.display()["核对状态"])):
                cell.text = text_value
    out = BytesIO()
    doc.save(out)
    return out.getvalue()
