from datetime import date
from io import BytesIO
import re
import unittest
from zipfile import ZipFile

import openpyxl
from docx import Document

from xindu_batch import (
    HEADERS, LAB_WIDTH, REQUIRED, SIMPLE_COLUMNS, bundle, generate,
    read_workbook, template_bytes,
)
from xindu_review import RED, read_marked_labs, review_fields
from xindu_schedule import COLLECTION_ORDER

DAY = date(2026, 12, 10)


def workbook(*rows, headers=None):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(list(headers or HEADERS))
    for row in rows:
        sheet.append(list(row))
    out = BytesIO()
    book.save(out)
    return out.getvalue()


def person(name, idcard, height="173", weight="130", **extra):
    """按 HEADERS 顺序拼一行。"""
    values = {
        "姓名": name, "身份证号": idcard, "电话": "13000000001", "身高": height,
        "体重": weight, "体重单位": "斤", "收缩压": "117", "舒张压": "76",
        "左眼视力": "5.0", "右眼视力": "5.1", "心电图心率": "72",
    }
    values.update(extra)
    return [values.get(column, "") for column in HEADERS]


def make_id(prefix17):
    """按国标校验位补出合法身份证号，避免测试数据本身不合法。"""
    weights = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
    total = sum(int(digit) * weight for digit, weight in zip(prefix17, weights)) % 11
    return prefix17 + "10X98765432"[total]


class XinduBatchTests(unittest.TestCase):
    def test_template_only_asks_for_a_few_columns(self):
        book = openpyxl.load_workbook(BytesIO(template_bytes()))
        self.assertEqual([cell.value for cell in book.active[1]], list(SIMPLE_COLUMNS))
        self.assertEqual(len(book.sheetnames), 2)  # 数据表 + 填写说明

    def test_template_columns_are_all_optional_but_name_id_height(self):
        # 模板里的列都要能被读取；除姓名/身份证/身高外都可以留空。
        for column in SIMPLE_COLUMNS:
            self.assertIn(column, HEADERS)
        self.assertEqual(
            set(SIMPLE_COLUMNS) - set(REQUIRED),
            {
                "性别", "体重", "体重指数", "电话", "收缩压", "舒张压",
                "左眼视力", "右眼视力", "体检日期", "采集时间",
                "病员号", "检验单编号",
            },
        )

    def test_each_person_keeps_own_date_and_collection_time(self):
        # 不同人可以不同日期、不同采集时间；报告时间按采集时间往后推。
        source = workbook(
            person("甲", "510101198309050013", 体检日期="2026-12-10", 采集时间="08:00"),
            person("乙", "510101198507070031", 体检日期="2026-12-11", 采集时间="14:15"),
        )
        reports, errors = generate(source, seed=5)
        self.assertEqual(errors, [])
        self.assertEqual(len(reports), 2)
        first = Document(BytesIO(reports[0][1]))
        second = Document(BytesIO(reports[1][1]))
        self.assertIn("2026-12-10", first.paragraphs[45].text)
        self.assertIn("08:00", first.paragraphs[45].text)
        self.assertIn("2026-12-11", second.paragraphs[45].text)
        self.assertIn("14:15", second.paragraphs[45].text)

    def test_date_accepts_slash_format(self):
        source = workbook(
            person("甲", "510101198309050013", 体检日期="2026/12/11", 采集时间="9:30"),
        )
        reports, errors = generate(source, seed=5)
        self.assertEqual(errors, [])
        doc = Document(BytesIO(reports[0][1]))
        self.assertIn("2026-12-11", doc.paragraphs[45].text)
        self.assertIn("09:30", doc.paragraphs[45].text)

    def test_reads_rows_and_skips_blanks(self):
        source = workbook(
            person("张三", "510101198309050013"),
            [""] * len(HEADERS),
            person("李四", "510101199001010028", height="168"),
        )
        people = read_workbook(source)
        self.assertEqual([p.name for p in people], ["张三", "李四"])
        self.assertEqual([p.row for p in people], [2, 4])

    def test_rejects_unknown_or_missing_headers(self):
        with self.assertRaisesRegex(ValueError, "无法识别的列"):
            read_workbook(workbook(person("张三", "510101198309050013"),
                                   headers=list(HEADERS) + ["备注"]))
        with self.assertRaisesRegex(ValueError, "缺少必需的列"):
            read_workbook(workbook(["张三"], headers=["姓名"]))

    def test_batch_generates_one_file_per_person(self):
        source = workbook(
            person("张三", "510101198309050013"),
            person("李四", "510101199001010028", height="168", weight=""),
            person("王五", "510101198507070031", height="175", weight=""),
        )
        reports, errors = generate(source, exam_date=DAY, start_sequence=11, seed=7)
        self.assertEqual(errors, [])
        self.assertEqual([name for name, _ in reports], [
            f"张三_{DAY}_体检报告.docx",
            f"李四_{DAY}_体检报告.docx",
            f"王五_{DAY}_体检报告.docx",
        ])

    def test_numbers_and_times_advance_without_overlap(self):
        source = workbook(
            person("张三", "510101198309050013"),
            person("李四", "510101199001010028", height="168"),
        )
        reports, errors = generate(source, exam_date=DAY, start_sequence=11, seed=3)
        self.assertEqual(errors, [])
        cases, starts = [], []
        for _, content in reports:
            doc = Document(BytesIO(content))
            case = doc.paragraphs[13].text.rsplit(":", 1)[-1]
            cases.append(case)
            starts.append(doc.paragraphs[45].text.split("：")[1].strip()[:17])
            # 病历号跟随病员号同一流水。
            self.assertTrue(doc.paragraphs[86].text.endswith(f"20{case}"))
            # 两张检验单共用一个病员号。
            self.assertIn(case, doc.paragraphs[66].text)
        self.assertEqual(cases, ["2612100011", "2612100012"])
        self.assertEqual(len(set(starts)), 2)
        self.assertLess(starts[0], starts[1])

    def test_values_stay_in_range_and_keep_template_width(self):
        panels = read_marked_labs(__import__("report_templates").REPORT_TEMPLATES["xindu_third"].path)
        source = workbook(*[
            person(f"测试{i}", make_id(f"51010119830905{i:03d}")) for i in range(3)
        ])
        reports, errors = generate(source, exam_date=DAY, seed=11)
        self.assertEqual(errors, [])
        for _, content in reports:
            doc = Document(BytesIO(content))
            # BMI 必须在正常范围。
            bmi = float(doc.tables[0].cell(9, 8).text.strip())
            self.assertTrue(18.5 <= bmi <= 23.9, bmi)
            # 化验值不超出参考范围，宽度与模板一致。
            for panel, table in zip(panels, doc.tables[1:3]):
                headers = [c.text.strip() for c in table.rows[0].cells]
                ref_col = headers.index("参考值" if panel == "生化检验" else "参考范围")
                res_col = headers.index("结果" if panel == "生化检验" else "测定值")
                code_col = headers.index("英文名称")
                for row in table.rows[1:]:
                    code = row.cells[code_col].text.strip()
                    if code not in LAB_WIDTH[panel]:
                        continue
                    text = row.cells[res_col].text.strip()
                    low, high = row.cells[ref_col].text.strip().split("-")
                    self.assertTrue(float(low) <= float(text) <= float(high), (code, text))
                    self.assertEqual(len(text), LAB_WIDTH[panel][code], (code, text))

    def test_no_red_marks_remain_in_output(self):
        source = workbook(person("张三", "510101198309050013"))
        reports, errors = generate(source, exam_date=DAY, seed=5)
        self.assertEqual(errors, [])
        doc = Document(BytesIO(reports[0][1]))
        leftover = [
            run.text for paragraph in doc.paragraphs for run in paragraph.runs
            if run.font.color.rgb == RED and run.text.strip()
        ]
        leftover += [
            run.text for table in doc.tables for row in table.rows for cell in row.cells
            for paragraph in cell.paragraphs for run in paragraph.runs
            if run.font.color.rgb == RED and run.text.strip()
        ]
        self.assertEqual(leftover, [])

    def test_bad_rows_are_reported_without_stopping_the_batch(self):
        source = workbook(
            person("张三", "510101198309050013"),
            person("身份证错", "510101198309050014"),   # 校验位不匹配
            person("缺身高", "510101198507070031", height=""),  # 没有身高算不出 BMI
        )
        reports, errors = generate(source, exam_date=DAY, seed=9)
        self.assertEqual([name.split("_")[0] for name, _ in reports], ["张三"])
        self.assertEqual(len(errors), 2)
        self.assertTrue(any("校验位" in message for message in errors))
        self.assertTrue(any("身高" in message for message in errors))

    def test_measured_weight_is_kept_even_when_bmi_is_high(self):
        # 用户填的体重是实测值，按实记录，不因为 BMI 高就丢行。
        source = workbook(
            person("唐兵权", "513824198309055717", height="173", weight="178"),
        )
        reports, errors = generate(source, exam_date=DAY, seed=9)
        self.assertEqual(errors, [])
        self.assertEqual(len(reports), 1)
        doc = Document(BytesIO(reports[0][1]))
        sheet = doc.tables[0]
        self.assertEqual(sheet.cell(10, 4).text.strip(), "89")   # 178 斤 = 89 kg
        self.assertEqual(sheet.cell(9, 8).text.strip(), "29.74")

    def test_explicit_values_are_kept(self):
        source = workbook(person("张三", "510101198309050013", 病员号流水="42",
                                 生化编号="06", 血常规编号="09"))
        reports, errors = generate(source, exam_date=DAY, start_sequence=11, seed=1)
        self.assertEqual(errors, [])
        doc = Document(BytesIO(reports[0][1]))
        self.assertTrue(doc.paragraphs[13].text.endswith("2612100042"))
        self.assertTrue(doc.paragraphs[12].text.endswith("06"))
        self.assertTrue(doc.paragraphs[65].text.endswith("09"))

    def test_bundle_is_a_zip_of_docx(self):
        source = workbook(
            person("张三", "510101198309050013"),
            person("李四", "510101199001010028", height="168"),
        )
        reports, errors = generate(source, exam_date=DAY, seed=2)
        self.assertEqual(errors, [])
        with ZipFile(BytesIO(bundle(reports))) as archive:
            names = archive.namelist()
            self.assertEqual(len(names), 2)
            self.assertTrue(all(name.endswith(".docx") for name in names))
            self.assertTrue(archive.read(names[0]).startswith(b"PK"))

    def test_duplicate_names_do_not_overwrite_each_other(self):
        source = workbook(
            person("张三", "510101198309050013"),
            person("张三", "510101199001010028", height="168"),
        )
        reports, errors = generate(source, exam_date=DAY, seed=4)
        self.assertEqual(errors, [])
        with ZipFile(BytesIO(bundle(reports))) as archive:
            self.assertEqual(len(set(archive.namelist())), 2)

    def test_batch_matches_the_single_person_result(self):
        """同样的输入，批量与单人两条路径必须产出同一份文档。"""
        from xindu_draft import render_xindu_draft
        from xindu_review import read_marked_labs
        from report_templates import REPORT_TEMPLATES, XINDU_THIRD

        template = REPORT_TEMPLATES[XINDU_THIRD].path
        panels = read_marked_labs(template)
        raw = {
            "name": "张三", "idcard": "510101198309050013", "phone": "13000000001",
            "height": "173", "weight": "130", "weight_unit": "斤",
            "vision_left": "5.0", "vision_right": "5.1", "sbp": "117", "dbp": "76",
            "summary_date": DAY.isoformat(), "ecg_hr": "72", "case_sequence": "11",
            "生化检验:number": "04", "血常规:number": "07",
            "生化检验:collected": f"{DAY} 08:00", "生化检验:reported": f"{DAY} 10:02",
            "生化检验:printed": f"{DAY} 10:08",
            "血常规:collected": f"{DAY} 08:07", "血常规:reported": f"{DAY} 10:10",
            "血常规:printed": f"{DAY} 10:14",
            "ecg_record": "202612100011", "ecg_time": f"{DAY} 08:17:00",
        }
        labs = {
            "生化检验": {"ALT": "26", "AST": "25.4", "TP": "74.5", "ALB": "48.6",
                     "DBIL": "3.86", "IBIL": "6.42"},
            "血常规": {"WBC": "6.28", "NEUT#": "3.94", "LYM#": "2.15", "RBC": "4.62",
                    "HCT": "45.3", "MCV": "92.6", "MCHC": "339", "LPCR": "62",
                    "P-LCR": "31.5"},
        }
        for panel, items in labs.items():
            for code, value in items.items():
                raw[f"{panel}:lab:{code}"] = value
        single = render_xindu_draft(template, review_fields(DAY, raw, panels), assume_exam_day=True)

        # Excel 里把同一批值写死，走批量路径。
        values = {
            "姓名": "张三", "身份证号": "510101198309050013", "电话": "13000000001",
            "身高": "173", "体重": "130", "体重单位": "斤", "收缩压": "117", "舒张压": "76",
            "左眼视力": "5.0", "右眼视力": "5.1", "体检日期": DAY.isoformat(),
            "病员号流水": "11", "心电图心率": "72", "生化编号": "04", "血常规编号": "07",
            "开始时间": "08:00",
        }
        source = workbook([values.get(column, "") for column in HEADERS])
        reports, errors = generate(source, exam_date=DAY, start_sequence=11, seed=11)
        self.assertEqual(errors, [])
        batch = Document(BytesIO(reports[0][1]))
        expected = Document(BytesIO(single))

        def blocks(doc):
            out = [p.text for p in doc.paragraphs]
            out += ["|".join(c.text for c in row.cells) for t in doc.tables for row in t.rows]
            return out

        # 化验值由批量随机生成，其余每个字都必须与单人结果相同。
        # 时间行允许不同：两条路径的随机数消耗顺序不一样，但规则都满足。
        time_words = ("采集时间", "接收时间", "报告时间", "打印时间", "检查时间")
        for left, right in zip(blocks(expected), blocks(batch)):
            if left == right:
                continue
            if any(word in left for word in time_words):
                continue
            self.assertRegex(left, r"^\d+\|[A-Z#\-]+")  # 只允许检验表的数据行不同
        self.assertEqual(len(blocks(expected)), len(blocks(batch)))

    def test_row_dates_and_start_times_are_respected(self):
        source = workbook(
            person("张三", "510101198309050013", 体检日期="2026-12-10", 开始时间="08:00"),
            person("李四", "510101199001010028", height="168",
                   体检日期="2026-12-11", 开始时间="09:30"),
        )
        reports, errors = generate(source, exam_date=DAY, seed=3)
        self.assertEqual(errors, [])
        days = [Document(BytesIO(content)).tables[0].cell(0, 3).text.strip() for _, content in reports]
        self.assertEqual(days, ["2026-12-10", "2026-12-11"])
        starts = [Document(BytesIO(content)).paragraphs[45].text.split("：")[1].strip()[:17]
                  for _, content in reports]
        self.assertTrue(starts[0].endswith("08:00"), starts)
        self.assertTrue(starts[1].endswith("09:30"), starts)
    def test_duplicate_sequences_are_shifted_apart(self):
        source = workbook(
            person("张三", "510101198309050013", 病员号流水="11"),
            person("李四", "510101199001010028", height="168", 病员号流水="11"),
        )
        reports, errors = generate(source, exam_date=DAY, start_sequence=11, seed=3)
        self.assertEqual(errors, [])
        cases = [Document(BytesIO(content)).paragraphs[13].text.rsplit(":", 1)[-1].strip()
                 for _, content in reports]
        self.assertEqual(len(set(cases)), 2, cases)

    def test_every_report_is_internally_consistent(self):
        source = workbook(*[
            person(f"人{i}", make_id(f"51010119830905{i:03d}"), height="170")
            for i in range(6)
        ])
        reports, errors = generate(source, exam_date=DAY, start_sequence=1, seed=42)
        self.assertEqual(errors, [])
        cases, bio, cbc, starts = [], [], [], []
        for _, content in reports:
            doc = Document(BytesIO(content))
            case = doc.paragraphs[13].text.rsplit(":", 1)[-1].strip()
            # 两张检验单共用一个病员号。
            self.assertEqual(case, doc.paragraphs[66].text.rsplit(":", 1)[-1].strip())
            # 病历号＝20＋病员号。
            self.assertEqual(doc.paragraphs[86].text.split("：", 1)[1].strip(), "20" + case)
            cases.append(case)
            bio.append(re.search(r"编号\(No\.\): ?(\d+)", doc.paragraphs[12].text)[1])
            cbc.append(re.search(r"编号\(No\.\): ?(\d+)", doc.paragraphs[65].text)[1])
            start = doc.paragraphs[45].text.split("：")[1].strip()[:17]
            starts.append(start)
            # 心电图检查时间晚于采集时间。
            self.assertGreater(doc.paragraphs[146].text.split("：")[1].strip()[:19], start)
        self.assertEqual(len(set(cases)), len(cases), cases)
        self.assertEqual(len(set(bio)), len(bio), bio)
        self.assertEqual(len(set(cbc)), len(cbc), cbc)
        self.assertEqual(starts, sorted(starts))
        self.assertEqual(len(set(starts)), len(starts))


if __name__ == "__main__":
    unittest.main()
