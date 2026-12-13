"""体检报告模板目录；医院名称与文件名分开维护。"""
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parent
NEW_TEMPLATES = ROOT / "新报告模版"
XINDU_DIR = ROOT / "新都体检报告"
SECOND_PEOPLE = "second_people"
XINDU_THIRD = "xindu_third"
CHENGDU_THIRD = "chengdu_third"
CHENGDU_FIRST = "chengdu_first"


def _find(*candidates: Path) -> Path:
    """模板可能被整理到不同目录；按顺序取第一个存在的，找不到时用第一个报错。"""
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return candidates[0]


@dataclass(frozen=True)
class ReportTemplate:
    title: str
    path: Path


REPORT_TEMPLATES = {
    SECOND_PEOPLE: ReportTemplate("第二人民医院体检报告", ROOT / "王显勇.docx"),
    XINDU_THIRD: ReportTemplate(
        "成都市新都区第三人民医院体检报告",
        _find(XINDU_DIR / "冷祯林11.3-.docx", NEW_TEMPLATES / "冷祯林11.3-.docx"),
    ),
    CHENGDU_FIRST: ReportTemplate(
        "成都市第一人民医院（成都市中西医结合医院）体检报告",
        _find(
            NEW_TEMPLATES / "廖进10.22- -.docx",
            ROOT / "中西结合医院第一人民医院体检报告" / "廖进10.22- -.docx",
            ROOT / "成都市第一人民医院体检报告" / "廖进10.22- -.docx",
        ),
    ),
    CHENGDU_THIRD: ReportTemplate(
        "成都市第三人民医院体检报告",
        _find(
            NEW_TEMPLATES / "林玉龙10.26-.docx",
            ROOT / "成都市第三人民医院体检报告" / "林玉龙10.26-.docx",
        ),
    ),
}
