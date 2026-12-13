"""成都市第一人民医院：读 Excel 名单，批量生成体检报告。"""
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
import random
import re
from zipfile import ZIP_DEFLATED, ZipFile

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from first_people import render_first_people
from report_templates import CHENGDU_FIRST, REPORT_TEMPLATES

# Excel 表头 → 内部字段
HEADERS = {
    "姓名": "name",
    "身份证号": "idcard",
    "身高": "height",
    "体重": "weight",
    "收缩压": "sbp",
    "舒张压": "dbp",
    "体重指数": "bmi",
    "体检日期": "exam_day",
    "体检编号": "exam_no",
}

REQUIRED = ("姓名", "身份证号")

# 只保留需要人工提供的项；性别、视力、化验值全部由系统生成。
# 这份模板没有「健康档案号」字段，所以不设该列。
SIMPLE_COLUMNS = (
    "姓名", "身份证号", "身高", "体重", "收缩压", "舒张压",
    "体重指数", "体检日期", "体检编号",
)

TEXT_COLUMNS = ("身份证号", "体检日期", "体检编号")

TEMPLATE = REPORT_TEMPLATES[CHENGDU_FIRST].path


class Person:
    def __init__(self, row: int, data: dict):
        self.row = row
        self.data = data
        self.problems: list[str] = []
        self.notes: list[str] = []


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _parse_day(text: str) -> date:
    raw = _text(text)
    if not raw:
        raise ValueError("体检日期不能为空")
    raw = raw.split(" ")[0].split("T")[0]
    for pattern in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d", "%Y年%m月%d日"):
        try:
            return datetime.strptime(raw, pattern).date()
        except ValueError:
            continue
    raise ValueError(f"看不懂的体检日期：{text!r}")


def _id_details(idcard: str, exam_day: date) -> tuple[str, str]:
    """从身份证取出性别和年龄。"""
    gender = "男" if int(idcard[16]) % 2 else "女"
    birth = date(int(idcard[6:10]), int(idcard[10:12]), int(idcard[12:14]))
    age = exam_day.year - birth.year - ((exam_day.month, exam_day.day) < (birth.month, birth.day))
    return gender, str(age)


def _bmi(height_cm: float, weight_kg: float) -> float:
    return weight_kg / (height_cm / 100) ** 2


def _bmi_weight(height_cm: float) -> float:
    """按 BMI 中段给一个正常体重。"""
    return round(21.5 * (height_cm / 100) ** 2, 1)


def template_bytes() -> bytes:
    """生成空白名单。"""
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "体检人员"
    sheet.append(list(SIMPLE_COLUMNS))
    sheet.append([
        "张三", "510101198309050013", "173", "65",
        "117", "76", "21.72", "2026-12-10", "202612100011",
    ])
    for column in TEXT_COLUMNS:
        index = list(SIMPLE_COLUMNS).index(column) + 1
        letter = get_column_letter(index)
        for row in range(2, 501):
            cell = sheet[f"{letter}{row}"]
            cell.number_format = "@"
            cell.alignment = Alignment(horizontal="left")
    sheet.freeze_panes = "A2"

    notes = book.create_sheet("填写说明")
    notes.append(("列名", "说明"))
    for line in (
        ("姓名", "必填"),
        ("身份证号", "必填，18 位；性别和年龄自动算出"),
        ("身高", "单位 cm；留空按体重推算"),
        ("体重", "单位 kg；留空按身高推算正常体重"),
        ("收缩压 / 舒张压", "留空自动补正常值"),
        ("体重指数", "填了就用你填的；留空按身高体重算"),
        ("体检日期", "必填，写 2026-12-10 或 2026/12/10"),
        ("体检编号", "留空按日期自动生成，如 202612100011"),
        ("性别 / 视力 / 化验值", "不用填，系统自动生成正常值"),
    ):
        notes.append(line)
    for letter, width in (("A", 22), ("B", 30)):
        notes.column_dimensions[letter].width = width

    buffer = BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def read_workbook(source: bytes) -> list[Person]:
    book = openpyxl.load_workbook(BytesIO(source), data_only=True)
    sheet = book.active
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        raise ValueError("表格是空的")
    header = [_text(v) for v in rows[0]]
    unknown = [h for h in header if h and h not in HEADERS]
    if unknown:
        raise ValueError("表里有不认识的列：" + "、".join(unknown))
    missing = [h for h in REQUIRED if h not in header]
    if missing:
        raise ValueError("表里缺少这些列：" + "、".join(missing))

    people = []
    for index, values in enumerate(rows[1:], start=2):
        record = {HEADERS[h]: _text(values[i])
                  for i, h in enumerate(header) if h in HEADERS and i < len(values)}
        if not any(record.values()):
            continue
        person = Person(index, record)
        if not record.get("name"):
            person.problems.append("姓名不能为空")
        idcard = record.get("idcard", "").upper()
        if not re.fullmatch(r"[0-9]{17}[0-9X]", idcard):
            person.problems.append("身份证号须为 18 位")
        people.append(person)
    if not people:
        raise ValueError("表里没有可生成的人员")
    return people


def build_person(person: Person) -> dict:
    """把一行数据补全成完整的一份报告数据。"""
    data = person.data
    exam_day = _parse_day(data.get("exam_day", ""))
    idcard = data["idcard"].upper()
    gender, age = _id_details(idcard, exam_day)

    height = data.get("height", "").strip()
    weight = data.get("weight", "").strip()
    if not height and weight:
        height = str(round((float(weight) / 21.5) ** 0.5 * 100))
    if not height:
        height = "170"
    if not weight:
        weight = str(_bmi_weight(float(height)))

    bmi = data.get("bmi", "").strip()
    if not bmi:
        bmi = f"{_bmi(float(height), float(weight)):.2f}"
    else:
        # 用户填的 BMI 一律原样保留，只在和身高体重对不上时提醒一句。
        try:
            expect = _bmi(float(height), float(weight))
            if abs(expect - float(bmi)) > 0.5:
                person.notes.append(
                    f"填的 BMI {bmi} 与身高体重推算的 {expect:.2f} 不一致，已按填写的保留"
                )
        except ValueError:
            pass

    rng = random.Random(person.row * 977)
    sbp = data.get("sbp", "").strip() or str(rng.randint(105, 125))
    dbp = data.get("dbp", "").strip() or str(rng.randint(65, 80))
    vision_right = f"{rng.uniform(5.0, 5.2):.1f}"
    vision_left = f"{rng.uniform(5.0, 5.2):.1f}"

    exam_no = data.get("exam_no", "").strip()
    if not exam_no:
        exam_no = f"{exam_day:%Y%m%d}{person.row:04d}"

    return {
        "exam_no": exam_no,
        "idcard": idcard,
        "name": data["name"],
        "gender": gender,
        "age": age,
        "bmi": bmi,
        "weight": weight,
        "height": height,
        "sbp": sbp,
        "dbp": dbp,
        "vision_right": vision_right,
        "vision_left": vision_left,
        "exam_day": exam_day,
    }


def generate(source: bytes, *, seed: int | None = None):
    """批量生成，返回 [(文件名, 内容)]、错误列表、提醒列表。"""
    people = read_workbook(source)
    reports, errors, notes = [], [], []
    for person in people:
        if person.problems:
            errors.append(f"第 {person.row} 行 {person.data.get('name', '')}：" + "；".join(person.problems))
            continue
        try:
            data = build_person(person)
            content = render_first_people(
                TEMPLATE, data,
                seed=(seed + person.row) if seed is not None else person.row,
            )
        except ValueError as error:
            errors.append(f"第 {person.row} 行 {person.data.get('name', '')}：{error}")
            continue
        name = f"{data['name']}_{data['exam_day']:%Y-%m-%d}_体检报告.docx"
        reports.append((name, content))
        for note in person.notes:
            notes.append(f"第 {person.row} 行 {data['name']}：{note}")
    return reports, errors, notes


def bundle(reports) -> bytes:
    """把多份报告打成一个 zip。"""
    buffer = BytesIO()
    with ZipFile(buffer, "w", ZIP_DEFLATED) as archive:
        for name, content in reports:
            archive.writestr(name, content)
    return buffer.getvalue()
