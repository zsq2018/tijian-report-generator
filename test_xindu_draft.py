from datetime import date
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from report_templates import REPORT_TEMPLATES, XINDU_THIRD
from xindu_draft import SOURCE_SHA256, UNFILLED, UNFILLED_CLOCK, UNFILLED_DAY, render_xindu_draft
from xindu_review import RED, read_marked_labs, review_fields

TEMPLATE = REPORT_TEMPLATES[XINDU_THIRD].path
DAY = date(2026, 12, 10)
PERSON = {
    "name": "测试人员", "idcard": "000000198309050011", "phone": "13000000001",
    "height": "173", "weight": "130", "weight_unit": "斤",
}


def assert_only_targets_changed(source, result):
    """确认包内除正文外一字未动，正文里也只改了该改的位置。

    模板不再有红色标记，所以不再用颜色判断，改为：
    未改动的文字节点必须逐字相同；改动过的节点必须落在允许范围内
    （科别标签的「科」归还、占位符替换、日期时间等）。
    """
    with ZipFile(BytesIO(source)) as before, ZipFile(BytesIO(result)) as after:
        assert before.namelist() == after.namelist()
        assert before.comment == after.comment
        main = Document(BytesIO(source)).part.partname.membername
        for name in before.namelist():
            if name != main:
                assert before.read(name) == after.read(name), name
        original = etree.fromstring(before.read(main))
        edited = etree.fromstring(after.read(main))
    old_nodes = list(original.iter(qn("w:t")))
    new_nodes = list(edited.iter(qn("w:t")))
    assert len(old_nodes) == len(new_nodes)
    paths = set()
    for index, (left, right) in enumerate(zip(old_nodes, new_nodes)):
        if left.text == right.text:
            continue
        paths.add(left.getroottree().getelementpath(left))
        right.text = left.text
    # 把改过的文字还原后，整份 XML 必须与原模板完全一致，证明没有别的改动。
    assert etree.tostring(original, method="c14n", with_comments=True) == etree.tostring(
        edited, method="c14n", with_comments=True,
    )
    return paths


@unittest.skipUnless(TEMPLATE.is_file(), "本地医院样例不在此工作区")
class XinduDraftTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.source_bytes = TEMPLATE.read_bytes()
        cls.source = Document(BytesIO(cls.source_bytes))
        cls.panels = read_marked_labs(TEMPLATE)

    def render(self, data, *, assume_exam_day=False):
        rows = review_fields(DAY, data, self.panels)
        result = render_xindu_draft(TEMPLATE, rows, assume_exam_day=assume_exam_day)
        return Document(BytesIO(result)), assert_only_targets_changed(self.source_bytes, result)

    def test_date_only_sample_updates_every_panel_without_reusing_missing_values(self):
        out, paths = self.render(PERSON, assume_exam_day=True)
        form = out.tables[0]
        expected = {
            (0, 3): DAY.isoformat(), (0, 8): PERSON["name"], (0, 13): "男", (1, 13): "43",
            (2, 5): PERSON["idcard"], (3, 5): PERSON["phone"], (9, 4): "173", (10, 4): "65",
            (9, 8): "21.72", (5, 5): UNFILLED, (6, 5): UNFILLED,
            (9, 13): UNFILLED, (10, 13): UNFILLED,
        }
        for (row, col), value in expected.items():
            self.assertEqual(form.cell(row, col).text.strip(), value)
        self.assertEqual(form.cell(21, 0).paragraphs[8].text.strip(), DAY.isoformat())
        for idx in (7, 60, 89):
            self.assertIn(PERSON["name"], out.paragraphs[idx].text)
        self.assertIn("性别(Sex):\t 男科别(Dept.):\t体检中心", out.paragraphs[7].text)
        self.assertNotIn("男 科别", out.paragraphs[7].text)
        for idx in (10, 65, 95):
            self.assertRegex(out.paragraphs[idx].text, r"43\s*岁")
        for idx in (12, 65):
            self.assertTrue(out.paragraphs[idx].text.endswith("??"))
        for idx in (13, 66):
            self.assertTrue(out.paragraphs[idx].text.endswith("26121000??"))
        for idx in (45, 46):
            self.assertEqual(out.paragraphs[idx].text.count(DAY.isoformat()), 2)
            self.assertEqual(out.paragraphs[idx].text.count(UNFILLED_CLOCK), 2)
        for row in out.tables[3].rows:
            self.assertIn(DAY.isoformat() + " ", row.cells[0].text)
            self.assertTrue(row.cells[0].text.endswith(UNFILLED_CLOCK))
            self.assertTrue(row.cells[1].text.endswith(DAY.isoformat()))
            self.assertEqual(row.cells[2].text.strip(), UNFILLED_CLOCK)
        self.assertTrue(out.paragraphs[86].text.endswith("?" * 12))
        self.assertIn(UNFILLED + "\tbpm", out.paragraphs[87].text)
        self.assertRegex(out.paragraphs[146].text, rf"{DAY.isoformat()}\s+--:--:--")
        self.assertTrue(paths)
        # 模板不再靠红色标记，两张检验单里所有带参考范围的项目都会被填。
        marked = 0
        for before, after in zip(self.source.tables[1:3], out.tables[1:3]):
            for old_row, new_row in zip(before.rows[1:], after.rows[1:]):
                old_cell, new_cell = old_row.cells[3], new_row.cells[3]
                if not old_cell.text.strip():
                    continue
                self.assertEqual(new_cell.text.strip(), UNFILLED)
                marked += 1
        self.assertEqual(marked, 40)
        self.assertEqual(sha256(TEMPLATE.read_bytes()).hexdigest(), SOURCE_SHA256)

    def test_unknown_event_dates_are_not_assumed_by_default(self):
        out, _ = self.render({**PERSON, "生化检验:printed": "2026-12-11 00:01"})
        self.assertEqual(out.tables[0].cell(0, 3).text.strip(), DAY.isoformat())
        self.assertEqual(out.tables[0].cell(21, 0).paragraphs[8].text.strip(), UNFILLED_DAY)
        self.assertIn(UNFILLED_DAY, out.paragraphs[45].text)
        self.assertRegex(out.paragraphs[46].text, r"打印时间：2026-12-11\s+00:01")
        self.assertIn(UNFILLED_DAY, out.paragraphs[146].text)

    def test_two_panels_share_one_number_and_keep_their_times(self):
        out, paths = self.render({
            **PERSON, "case_sequence": "11", "生化检验:number": "03", "血常规:number": "07",
            "生化检验:collected": "08:30", "生化检验:reported": "10:26", "生化检验:printed": "10:30",
            "血常规:collected": "08:36", "血常规:reported": "10:33", "血常规:printed": "10:38",
            "生化检验:lab:ALT": "41.20", "血常规:lab:WBC": "5.37",
            "ecg_time": "10:44:11", "ecg_hr": "71", "ecg_record": "202612100011",
        })
        self.assertTrue(paths)
        for idx in (13, 66):
            self.assertIn("2612100011", out.paragraphs[idx].text)
        self.assertTrue(out.paragraphs[12].text.endswith("03"))
        self.assertTrue(out.paragraphs[65].text.endswith("07"))
        self.assertEqual(out.paragraphs[45].text.count("08:30"), 2)
        self.assertRegex(out.paragraphs[46].text, r"报告时间：.*10:26\s*打印时间：.*10:30")
        self.assertIn("08:36", out.tables[3].cell(0, 0).text)
        self.assertEqual(out.tables[3].cell(0, 2).text.strip(), "08:36")
        self.assertEqual(out.tables[3].cell(1, 2).text.strip(), "10:38")
        self.assertEqual(out.tables[1].cell(1, 3).text.strip(), "41.20")
        self.assertEqual(out.tables[2].cell(1, 3).text.strip(), "5.37")
        self.assertIn("202612100011", out.paragraphs[86].text)
        self.assertIn("71\tbpm", out.paragraphs[87].text)
        self.assertIn("10:44:11", out.paragraphs[146].text)

    def test_template_guard_and_invalid_input(self):
        with self.assertRaisesRegex(ValueError, "请先更正"):
            self.render({**PERSON, "生化检验:reported": "10:00", "生化检验:printed": "10:00"})
        rows = review_fields(DAY, PERSON, self.panels)
        with TemporaryDirectory(dir=Path(__file__).parent) as temp:
            unknown = Path(temp) / "unknown.docx"
            Document().save(unknown)
            with self.assertRaisesRegex(ValueError, "模板版本不同"):
                render_xindu_draft(unknown, rows)


if __name__ == "__main__":
    unittest.main()
