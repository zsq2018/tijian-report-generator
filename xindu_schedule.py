"""为受检者排定检查顺序，生成互不重叠的时间点与统一编号。"""
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
import random
from typing import Iterable, Mapping, Optional, Sequence
from zoneinfo import ZoneInfo

SHANGHAI = ZoneInfo("Asia/Shanghai")
# 先抽血（生化、血常规），再查心电图；同一时刻不会有两个项目在采集。
COLLECTION_ORDER = ("生化检验", "血常规")
ECG = "心电图"
# 同一人相邻两个项目之间的间隔（分钟），保证时间不重合。
# 第二张单子的采集时间比第一张晚十几分钟。
COLLECTION_GAP = (12, 18)
ECG_GAP = (8, 16)
# 报告时间约比采集时间晚两小时；打印时间比报告时间晚 3–6 分钟。
REPORT_DELAY = (115, 125)
# 第二张单子的报告时间比第一张晚二十多分钟。
REPORT_GAP = (20, 28)
PRINT_DELAY = (3, 6)
# 同一批下一个人开始前，留出前一位收尾的间隔。
BATCH_GAP = (6, 14)


@dataclass(frozen=True)
class VisitPlan:
    """一个人的编号与时间安排。"""

    case_no: str
    record_no: str
    collected: Mapping[str, datetime]
    reported: Mapping[str, datetime]
    printed: Mapping[str, datetime]
    ecg: datetime

    def last_moment(self) -> datetime:
        return max([self.ecg, *self.collected.values(), *self.printed.values()])

    def collection_end(self) -> datetime:
        """本人现场检查结束的时刻；后续报告在后台出，不占下一位的时间。"""
        return max([self.ecg, *self.collected.values()])

    def as_fields(self) -> dict[str, str]:
        """转成录入字段；已给出的时间不会再被推算。"""
        fields = {
            "case_sequence": str(int(self.case_no[-2:])),
            "ecg_record": self.record_no,
            "ecg_time": self.ecg.strftime("%Y-%m-%d %H:%M:%S"),
        }
        for panel in self.collected:
            fields[f"{panel}:collected"] = self.collected[panel].strftime("%Y-%m-%d %H:%M")
            fields[f"{panel}:reported"] = self.reported[panel].strftime("%Y-%m-%d %H:%M")
            fields[f"{panel}:printed"] = self.printed[panel].strftime("%Y-%m-%d %H:%M")
        return fields


def _sequence(sequence) -> int:
    text = str(sequence).strip()
    if not text.isdigit() or not 1 <= int(text) <= 99:
        raise ValueError("病员号流水须为 1–99")
    return int(text)


def _start(exam_date: date, start) -> datetime:
    if isinstance(start, datetime):
        return start if start.tzinfo else start.replace(tzinfo=SHANGHAI)
    if isinstance(start, time):
        return datetime.combine(exam_date, start, tzinfo=SHANGHAI)
    try:
        return datetime.combine(exam_date, time.fromisoformat(str(start).strip()), tzinfo=SHANGHAI)
    except ValueError:
        raise ValueError("开始时间须为 HH:MM") from None


def case_no(exam_date: date, sequence) -> str:
    """YYMMDD + 00 + 两位流水，两张检验单共用。"""
    return f"{exam_date:%y%m%d}00{_sequence(sequence):02d}"


def record_no(exam_date: date, sequence) -> str:
    """心电病历号与病员号同一流水，只是年份写全，共 12 位。"""
    return f"{exam_date:%Y%m%d}00{_sequence(sequence):02d}"


def plan_visit(exam_date: date, sequence, start="08:00", rng: Optional[random.Random] = None) -> VisitPlan:
    """排定一个人的项目时间：依次采集、互不重合，报告约晚两小时。"""
    generator = rng or random.Random()
    moment = _start(exam_date, start)
    collected, reported, printed = {}, {}, {}
    previous_report = None
    for index, panel in enumerate(COLLECTION_ORDER):
        if index:
            moment = moment + timedelta(minutes=generator.randint(*COLLECTION_GAP))
        collected[panel] = moment
        report = moment + timedelta(minutes=generator.randint(*REPORT_DELAY))
        # 第二张的报告时间要比第一张晚二十多分钟，不能贴太近。
        if previous_report is not None:
            earliest = previous_report + timedelta(minutes=generator.randint(*REPORT_GAP))
            if report < earliest:
                report = earliest
        reported[panel] = previous_report = report
        printed[panel] = report + timedelta(minutes=generator.randint(*PRINT_DELAY))
    ecg = max(collected.values()) + timedelta(minutes=generator.randint(*ECG_GAP))
    return VisitPlan(case_no(exam_date, sequence), record_no(exam_date, sequence), collected, reported, printed, ecg)


def plan_batch(
    exam_date: date, sequences: Iterable, start="08:00", rng: Optional[random.Random] = None
) -> list[VisitPlan]:
    """多人连续排期：后一位开始采集时，前一位已完成现场检查，时间不重叠。"""
    generator = rng or random.Random()
    plans = []
    cursor = _start(exam_date, start)
    for sequence in sequences:
        plan = plan_visit(exam_date, sequence, cursor, generator)
        plans.append(plan)
        cursor = plan.collection_end() + timedelta(minutes=generator.randint(*BATCH_GAP))
    return plans


def check_plan(plan: VisitPlan) -> None:
    """复核顺序、间隔和时长，任何一条不满足都停止生成。"""
    stamps = sorted(plan.collected.values())
    if len(set(stamps)) != len(stamps):
        raise ValueError("同一人的采集时间出现重合")
    for panel, stamp in plan.collected.items():
        if plan.reported[panel] <= stamp:
            raise ValueError(f"{panel}的报告时间必须晚于采集时间")
        if not 100 <= (plan.reported[panel] - stamp).total_seconds() / 60 <= 145:
            raise ValueError(f"{panel}的报告时间应比采集时间晚约两小时")
        delay = (plan.printed[panel] - plan.reported[panel]).total_seconds() / 60
        if not 3 <= delay <= 6:
            raise ValueError(f"{panel}的打印时间应比报告时间晚 3–6 分钟")
    order = [plan.reported[panel] for panel in COLLECTION_ORDER]
    if order != sorted(order):
        raise ValueError("后采集的项目不能先出报告")
    if len(COLLECTION_ORDER) == 2:
        first, second = COLLECTION_ORDER
        gap = (plan.collected[second] - plan.collected[first]).total_seconds() / 60
        if not 10 <= gap <= 20:
            raise ValueError("第二张单子的采集时间应比第一张晚十几分钟")
        gap = (plan.reported[second] - plan.reported[first]).total_seconds() / 60
        if not 18 <= gap <= 32:
            raise ValueError("第二张单子的报告时间应比第一张晚二十多分钟")
    if plan.ecg <= max(plan.collected.values()):
        raise ValueError("心电图检查时间必须晚于采集时间")
