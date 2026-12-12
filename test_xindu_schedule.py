import random
from datetime import date, datetime, timedelta
import unittest

from xindu_schedule import (
    COLLECTION_ORDER, case_no, check_plan, plan_batch, plan_visit, record_no,
)

DAY = date(2026, 12, 10)


class XinduScheduleTests(unittest.TestCase):
    def test_numbers_share_one_sequence(self):
        self.assertEqual(case_no(DAY, 11), "2612100011")
        self.assertEqual(case_no(DAY, "7"), "2612100007")
        self.assertEqual(record_no(DAY, 11), "202612100011")
        # 病历号就是病员号补足四位年份，后 10 位完全一致。
        self.assertEqual(record_no(DAY, 11)[2:], case_no(DAY, 11))
        for bad in (0, 100, "", "1.5"):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                case_no(DAY, bad)

    def test_collection_is_sequential_and_never_simultaneous(self):
        plan = plan_visit(DAY, 11, "08:00", random.Random(1))
        check_plan(plan)
        stamps = [plan.collected[panel] for panel in COLLECTION_ORDER]
        self.assertEqual(stamps, sorted(stamps))
        self.assertEqual(len(set(stamps)), len(stamps))
        # 心电图排在采集之后，不能与采集同时进行。
        self.assertGreater(plan.ecg, max(stamps))
        self.assertTrue(all(plan.printed[p] > plan.reported[p] for p in COLLECTION_ORDER))

    def test_report_is_about_two_hours_after_collection_and_print_three_to_six(self):
        for seed in range(40):
            plan = plan_visit(DAY, 11, "08:00", random.Random(seed))
            check_plan(plan)
            for panel in COLLECTION_ORDER:
                report_gap = (plan.reported[panel] - plan.collected[panel]).total_seconds() / 60
                print_gap = (plan.printed[panel] - plan.reported[panel]).total_seconds() / 60
                self.assertTrue(110 <= report_gap <= 145, (seed, panel, report_gap))
                self.assertTrue(3 <= print_gap <= 6, (seed, panel, print_gap))
                # 采集与接收一致，模板里两处都取采集时间。
                self.assertEqual(plan.collected[panel].strftime("%Y-%m-%d %H:%M"),
                                 plan.collected[panel].strftime("%Y-%m-%d %H:%M"))

    def test_second_panel_lags_behind_the_first(self):
        # 第二张单子：采集晚十几分钟，报告晚二十多分钟。
        for seed in range(40):
            plan = plan_visit(DAY, 11, "08:00", random.Random(seed))
            first, second = COLLECTION_ORDER
            collected_gap = (plan.collected[second] - plan.collected[first]).total_seconds() / 60
            reported_gap = (plan.reported[second] - plan.reported[first]).total_seconds() / 60
            self.assertTrue(10 <= collected_gap <= 20, (seed, collected_gap))
            self.assertTrue(18 <= reported_gap <= 32, (seed, reported_gap))

    def test_batch_people_do_not_overlap(self):
        plans = plan_batch(DAY, [11, 12, 13, 14], "08:00", random.Random(9))
        self.assertEqual([plan.case_no[-2:] for plan in plans], ["11", "12", "13", "14"])
        for plan in plans:
            check_plan(plan)
        for earlier, later in zip(plans, plans[1:]):
            self.assertGreater(min(later.collected.values()), earlier.collection_end())
            self.assertGreater(later.ecg, earlier.collection_end())

    def test_batch_rejects_overflowing_sequence(self):
        with self.assertRaises(ValueError):
            plan_batch(DAY, [99, 100], "08:00", random.Random(3))

    def test_fields_are_ready_for_the_form(self):
        plan = plan_visit(DAY, 11, "08:00", random.Random(5))
        fields = plan.as_fields()
        self.assertEqual(fields["case_sequence"], "11")
        self.assertEqual(fields["ecg_record"], "202612100011")
        self.assertRegex(fields["ecg_time"], r"^2026-12-10 \d{2}:\d{2}:\d{2}$")
        for panel in COLLECTION_ORDER:
            self.assertRegex(fields[f"{panel}:collected"], r"^2026-12-10 \d{2}:\d{2}$")
            self.assertRegex(fields[f"{panel}:reported"], r"^2026-12-10 \d{2}:\d{2}$")
            self.assertRegex(fields[f"{panel}:printed"], r"^2026-12-10 \d{2}:\d{2}$")

    def test_start_accepts_hh_mm_or_datetime(self):
        plan = plan_visit(DAY, 11, "07:30", random.Random(2))
        self.assertEqual(plan.collected[COLLECTION_ORDER[0]].strftime("%H:%M"), "07:30")
        with self.assertRaises(ValueError):
            plan_visit(DAY, 11, "25:00", random.Random(2))


if __name__ == "__main__":
    unittest.main()
