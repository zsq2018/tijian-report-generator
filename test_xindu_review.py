from datetime import date
from decimal import Decimal
from io import BytesIO
import unittest

from docx import Document

from report_templates import REPORT_TEMPLATES, XINDU_THIRD
from xindu_review import (
    INVALID, OUTSIDE, PENDING, LabItem, bmi_range, case_number, export_review_docx,
    id_details, read_marked_labs, review_fields, weight_and_bmi,
)

EXAM_DATE = date(2026, 12, 10)
TEMPLATE = REPORT_TEMPLATES[XINDU_THIRD].path
PANELS = {
    "生化检验": (LabItem("ALT", "丙氨酸氨基转移酶", "U/L", "5-40", Decimal(5), Decimal(40)),),
    "血常规": (LabItem("WBC", "白细胞计数", "10^9/L", "3.5-9.5", Decimal("3.5"), Decimal("9.5")),),
}


def rows_for(**data):
    return {(row.section, row.label): row for row in review_fields(EXAM_DATE, data, PANELS)}


class XinduReviewTests(unittest.TestCase):
    def test_case_number(self):
        self.assertEqual(case_number(date(2026, 11, 3), "11"), "2611030011")
        self.assertEqual(case_number(EXAM_DATE, "1"), "2612100001")
        for bad in ("0", "100", "-1", "1.5", ""):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                case_number(EXAM_DATE, bad)

    def test_lab_panels_share_case_number_but_keep_short_codes(self):
        rows = rows_for(case_sequence="11", **{"生化检验:number": "06", "血常规:number": "09"})
        self.assertEqual(rows["生化检验", "编号（No.）"].value, "06")
        self.assertEqual(rows["血常规", "编号（No.）"].value, "09")
        for panel in PANELS:
            self.assertEqual(rows[panel, "病员号（Case No.）"].value, "2612100011")
        # 病历号是独立编号，不再由病员号推出来。
        self.assertEqual(rows["心电图", "病历号"].value, "")

    def test_case_number_can_be_supplied_directly(self):
        # 表里直接给 10 位病员号时原样使用，不受流水影响。
        rows = rows_for(case_sequence="11", case_number="2612100077")
        for panel in PANELS:
            self.assertEqual(rows[panel, "病员号（Case No.）"].value, "2612100077")

    def test_missing_or_invalid_shared_sequence_does_not_assign_a_number(self):
        for sequence, status in (("", PENDING), ("100", INVALID)):
            with self.subTest(sequence=sequence):
                rows = rows_for(case_sequence=sequence)
                for panel in PANELS:
                    row = rows[panel, "病员号（Case No.）"]
                    self.assertEqual((row.value, row.status), ("", status))

    def test_age_as_of_exam_and_id_checksum(self):
        # Placeholder region code (not a real subject); valid date and checksum.
        number = "000000198309050011"
        self.assertEqual(id_details(number, date(2026, 9, 4)), (42, "男"))
        self.assertEqual(id_details(number, date(2026, 9, 5)), (43, "男"))
        with self.assertRaisesRegex(ValueError, "校验位"):
            id_details(number[:-1] + "0", EXAM_DATE)

    def test_weight_unit_and_bmi(self):
        self.assertEqual(weight_and_bmi(Decimal(173), Decimal(178), "斤"), (Decimal(89), Decimal("29.74")))
        self.assertEqual(weight_and_bmi(Decimal(173), Decimal(178), "kg"), (Decimal(178), Decimal("59.47")))
        rows = rows_for(height="173", weight="178")
        self.assertEqual(rows["体检表", "体重"].status, INVALID)
        self.assertEqual(rows["体检表", "体重指数 BMI"].status, PENDING)
        # 未确认单位时只提示，不算 BMI。
        self.assertIn("体重单位", rows["体检表", "体重"].detail)

    def test_measured_weight_is_taken_as_is(self):
        self.assertEqual(bmi_range(Decimal(173)), (Decimal("55.4"), Decimal("71.5")))
        # 用户填的体重是真实测量值，按实算 BMI，不拦截。
        # 178 斤＝89 kg，BMI 29.74，照实记录。
        rows = rows_for(height="173", weight="178", weight_unit="斤")
        self.assertEqual(rows["体检表", "体重"].status, "已录入")
        self.assertEqual(rows["体检表", "体重"].value, "89")
        self.assertEqual(rows["体检表", "体重指数 BMI"].value, "29.74")
        self.assertEqual(rows["体检表", "体重指数 BMI"].status, "已录入")
        # 正常范围内的体重同样照实记录。
        for weight, bmi in (("112", "18.71"), ("130", "21.72"), ("143", "23.89")):
            with self.subTest(weight=weight):
                rows = rows_for(height="173", weight=weight, weight_unit="斤")
                self.assertEqual(rows["体检表", "体重"].status, "已录入")
                self.assertEqual(rows["体检表", "体重指数 BMI"].value, bmi)
                self.assertEqual(rows["体检表", "体重指数 BMI"].status, "已录入")
        # 明显不合理的值仍然拒绝。
        for weight in ("0", "-5"):
            with self.subTest(weight=weight):
                rows = rows_for(height="173", weight=weight, weight_unit="斤")
                self.assertEqual(rows["体检表", "体重"].status, INVALID)

    def test_receive_equals_collection_and_cross_day_print(self):
        rows = rows_for(**{
            "生化检验:collected": "23:00", "生化检验:reported": "2026-12-11 00:58",
            "生化检验:printed": "2026-12-11 01:03",
        })
        self.assertEqual(rows["生化检验", "接收时间"].value, rows["生化检验", "采集时间"].value)
        self.assertEqual(rows["生化检验", "打印时间"].value, "2026-12-11 01:03")
        self.assertNotIn(("生化检验", "时间顺序"), rows)
        self.assertEqual(rows["血常规", "采集时间"].status, PENDING)

    def test_report_gap_and_print_gap_are_enforced(self):
        # 报告时间须比采集晚约两小时；打印比报告晚 3–6 分钟。
        for reported, printed, bad in (
            ("12:00", "12:04", False),
            ("10:44", "10:48", True),      # 只晚 44 分钟
            ("13:30", "13:35", True),      # 晚 3.5 小时
        ):
            with self.subTest(reported=reported, printed=printed):
                rows = rows_for(**{
                    "生化检验:collected": "10:00",
                    "生化检验:reported": reported,
                    "生化检验:printed": printed,
                })
                self.assertEqual(("生化检验", "时间顺序") in rows, bad)
        for printed, bad in (("11:59", True), ("12:00", True), ("12:03", False), ("12:06", False), ("12:07", True)):
            with self.subTest(printed=printed):
                rows = rows_for(**{
                    "生化检验:collected": "10:00",
                    "生化检验:reported": "12:00",
                    "生化检验:printed": printed,
                })
                self.assertEqual(("生化检验", "时间顺序") in rows, bad)

    def test_ecg_record_is_independent_and_after_collection(self):
        rows = rows_for(case_sequence="11", ecg_record="202612100020", ecg_time="09:38:52",
                        **{"生化检验:collected": "08:00"})
        self.assertEqual(rows["心电图", "病历号"].value, "202612100020")
        # 病历号不再跟病员号绑定，填什么就是什么。
        self.assertNotIn(("心电图", "病历号与病员号"), rows)
        rows = rows_for(case_sequence="11", **{"生化检验:collected": "08:00"}, ecg_time="07:50:00")
        self.assertEqual(rows["心电图", "检查时间顺序"].status, INVALID)

    def test_partial_timeline_still_checks_available_times(self):
        rows = rows_for(**{"生化检验:reported": "10:40", "生化检验:printed": "10:40"})
        self.assertEqual(rows["生化检验", "时间顺序"].status, INVALID)
        rows = rows_for(**{"生化检验:collected": "10:40", "生化检验:reported": "09:50"})
        self.assertEqual(rows["生化检验", "时间顺序"].status, INVALID)
        rows = rows_for(**{"生化检验:collected": "24:05"})
        self.assertEqual(rows["生化检验", "采集时间"].status, INVALID)
        self.assertEqual(rows["生化检验", "接收时间"].status, PENDING)

    def test_lab_missing_ends_and_out_of_range(self):
        label = ("生化检验", "丙氨酸氨基转移酶 (ALT)")
        self.assertEqual(rows_for()[label].status, PENDING)
        for bound in ("5", "40"):
            self.assertEqual(rows_for(**{"生化检验:lab:ALT": bound})[label].status, "参考范围内")
        result = rows_for(**{"生化检验:lab:ALT": "40.10"})[label]
        self.assertEqual((result.status, result.value), (OUTSIDE, "40.10"))
        self.assertEqual(rows_for(**{"生化检验:lab:ALT": "30 U/L"})[label].status, INVALID)

    def test_word_is_a_standalone_checklist(self):
        rows = review_fields(EXAM_DATE, {"name": "测试人物", "生化检验:lab:ALT": "41"}, PANELS)
        doc = Document(BytesIO(export_review_docx(rows)))
        self.assertIn("不是医院体检报告", doc.paragraphs[1].text)
        self.assertEqual(len(doc.tables), 4)
        self.assertFalse(doc.inline_shapes)
        cells = [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
        self.assertIn("测试人物", cells)
        self.assertIn("41 U/L", cells)
        self.assertIn(PENDING, cells)
        self.assertIn(OUTSIDE, cells)

    @unittest.skipUnless(TEMPLATE.is_file(), "本地医院样例不在此工作区")
    def test_marked_labs_from_original(self):
        panels = read_marked_labs(TEMPLATE)
        self.assertEqual([item.code for item in panels["生化检验"]], ["ALT", "AST", "TP", "ALB", "DBIL", "IBIL"])
        self.assertEqual([item.code for item in panels["血常规"]], ["WBC", "NEUT#", "LYM#", "RBC", "HCT", "MCV", "MCHC", "LPCR", "P-LCR"])
        self.assertEqual(panels["生化检验"][0].reference, "5-40")
        self.assertTrue(all(not row.value for row in review_fields(EXAM_DATE, {}, panels) if row.reference))


if __name__ == "__main__":
    unittest.main()
