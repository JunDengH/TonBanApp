import pytest
from docx import Document
from openpyxl import load_workbook

from src.modules.excel_generator import (
    build_weekly_rows_from_schedules,
    collect_weekly_warnings,
    generate_weekly_excel,
)
from src.modules.word_generator import build_monthly_rows
from src.modules.word_parser import _match_weekday, parse_weekly_schedule, scan_weekly_word


def make_docx(path, lines):
    doc = Document()
    for line in lines:
        doc.add_paragraph(line)
    doc.save(path)


def make_rows(**kwargs):
    return build_weekly_rows_from_schedules(
        schedule_for_should={"周一": ["张三"], "周二": ["张三", "李四", "李四"]},
        schedule_for_actual={"周一": ["张三"], "周日": ["李四"]},
        total_names=["张三", "李四", "王五"],
        holidays=kwargs.pop("holidays", []),
        **kwargs,
    )


def test_make_up_copies_only_selected_schedule_and_keeps_actual_counts():
    rows = {row["姓名"]: row for row in make_rows(make_up_mapping={"周日": "周二"})}
    assert rows["张三"]["应值班次"] == 3
    assert rows["张三"]["实际班次"] == 1
    assert rows["张三"]["缺班"] == 2
    assert rows["李四"]["应值班次"] == 4
    assert rows["李四"]["实际班次"] == 1
    assert rows["王五"]["应值班次"] == 0


def test_holiday_and_make_up_on_same_day_retain_one_copy():
    rows = {row["姓名"]: row for row in make_rows(holidays=["周二"], make_up_mapping={"周日": "周二"})}
    assert rows["张三"]["应值班次"] == 2
    assert rows["李四"]["应值班次"] == 2


def test_two_weekend_days_copy_their_respective_workdays():
    rows = {row["姓名"]: row for row in make_rows(make_up_mapping={"周六": "周一", "周日": "周二"})}
    assert rows["张三"]["应值班次"] == 4
    assert rows["李四"]["应值班次"] == 4
    assert make_rows(make_up_mapping={}) == make_rows()


@pytest.mark.parametrize("mode, quota", [("normal", 4), ("reduced", 1), ("none", 0)])
def test_make_up_respects_senior_and_long_leave_quotas(mode, quota):
    rows = {row["姓名"]: row for row in make_rows(
        make_up_mapping={"周日": "周二"},
        senior_assistants=["李四"],
        senior_should_fixed_enabled=mode,
        long_term_leave_assistants=["张三"],
    )}
    assert rows["李四"]["应值班次"] == quota
    assert rows["张三"]["应值班次"] == 2
    assert rows["张三"]["实际班次"] == 1


def test_reduced_senior_still_receives_holiday_reduction_with_make_up():
    rows = make_rows(
        holidays=["周二"],
        make_up_mapping={"周日": "周二"},
        senior_assistants=["张三"],
        senior_should_fixed_enabled="reduced",
        long_term_leave_assistants=["张三"],
    )
    assert next(row for row in rows if row["姓名"] == "张三")["应值班次"] == 0


@pytest.mark.parametrize("day", ["周六", "周日", "星期二", ""])
def test_make_up_rejects_non_workday_options(day):
    with pytest.raises(ValueError, match="周一到周五"):
        make_rows(make_up_mapping={"周日": day})


def test_final_period_cannot_enable_make_up():
    with pytest.raises(ValueError, match="期末周"):
        make_rows(make_up_mapping={"周日": "周二"}, final_week_enabled=True)


@pytest.mark.parametrize("day", ["周一", "周五", "星期日", ""])
def test_make_up_rejects_invalid_actual_weekend(day):
    with pytest.raises(ValueError, match="周六或周日"):
        make_rows(make_up_mapping={day: "周二"})


def test_two_weekend_days_can_copy_the_same_workday_twice():
    rows = {row["姓名"]: row for row in make_rows(make_up_mapping={"周六": "周二", "周日": "周二"})}
    assert rows["张三"]["应值班次"] == 4
    assert rows["李四"]["应值班次"] == 6


@pytest.mark.parametrize("heading", ["调休补班（周二）", "补周五的课", "周二调休至周六"])
def test_workday_is_not_inferred_from_make_up_prose(heading):
    assert _match_weekday(heading) is None


@pytest.mark.parametrize("heading, day", [
    ("周日", "周日"),
    ("周六", "周六"),
    ("周日（调休周二）", "周日"),
    ("星期天（补星期二的班）", "周日"),
    ("礼拜六（上周三的课）", "周六"),
    ("周六（9.26）", "周六"),
    ("周日（9月27日，调休补班周二）", "周日"),
])
def test_weekend_heading_ignores_annotations_in_counting_and_name_scan(tmp_path, heading, day):
    path = tmp_path / "actual.docx"
    make_docx(path, [heading, "1-2：张三 李四", "3-4：张三"])
    schedule = parse_weekly_schedule(str(path), ["张三", "李四", "周二"])
    assert _match_weekday(heading) == day
    assert schedule[day] == ["张三", "李四", "张三"]
    assert sum(len(names) for names in schedule.values()) == 3
    assert scan_weekly_word(str(path), ["张三", "李四", "周二"]) == {
        "matched_count": 3, "unknown_names": [],
    }


@pytest.mark.parametrize("line", ["周二 张三", "周日补周二 张三", "周六补周一，张三值班"])
def test_make_up_does_not_treat_lines_containing_names_as_headings(line):
    assert _match_weekday(line) is None


def test_repeated_day_sections_and_table_line_breaks_are_counted_once(tmp_path):
    path = tmp_path / "actual.docx"
    doc = Document()
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).text = "周日\n张三\n周日（调休周二）\n张霜 李四"
    doc.save(path)
    corrections = {"张霜": "张三"}
    schedule = parse_weekly_schedule(str(path), ["张三", "李四"], corrections)
    assert schedule["周日"] == ["张三", "张三", "李四"]
    assert schedule["周二"] == []
    assert scan_weekly_word(str(path), ["张三", "李四"], corrections) == {
        "matched_count": 3, "unknown_names": [],
    }


def test_interleaved_tables_and_merged_cells_follow_document_order(tmp_path):
    path = tmp_path / "actual.docx"
    doc = Document()
    doc.add_paragraph("周一")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).merge(table.cell(1, 1)).text = "张三 张三"
    doc.add_paragraph("周二")
    doc.add_table(rows=1, cols=1).cell(0, 0).text = "李四"
    doc.save(path)

    names = ["张三", "李四"]
    schedule = parse_weekly_schedule(str(path), names)
    assert schedule["周一"] == ["张三", "张三"]
    assert schedule["周二"] == ["李四"]
    assert scan_weekly_word(str(path), names) == {"matched_count": 3, "unknown_names": []}


def test_make_up_flows_through_excel_generation_and_monthly_aggregation(tmp_path):
    schedule = tmp_path / "schedule.docx"
    actual = tmp_path / "actual.docx"
    output = tmp_path / "weekly.xlsx"
    make_docx(schedule, ["周一", "张三", "周二", "张三 李四"])
    make_docx(actual, ["周一", "张三", "周二", "张三", "周日（调休周二）", "张三 李四"])
    generate_weekly_excel(
        str(schedule), ["张三", "李四"], [], str(output),
        actual_word_path=str(actual), make_up_mapping={"周日": "周二"},
    )
    workbook = load_workbook(output)
    try:
        counts = {row[0]: row[1:4] for row in workbook["周统计"].iter_rows(min_row=2, values_only=True)}
        assert counts == {"张三": (3, 3, 0), "李四": (2, 1, 1)}
    finally:
        workbook.close()
    monthly = {row["姓名"]: row for row in build_monthly_rows([str(output)], ["张三", "李四"], None)}
    assert monthly["张三"]["总计班次"] == monthly["张三"]["应值班次"] == 3
    assert monthly["李四"]["缺班数量"] == 1


def test_weekend_mapping_mismatch_is_reported_without_discarding_actual(tmp_path):
    schedule = tmp_path / "schedule.docx"
    actual = tmp_path / "actual.docx"
    make_docx(schedule, ["周二", "张三"])
    make_docx(actual, ["周日（调休周五）", "张三"])
    warnings = collect_weekly_warnings([], str(schedule), str(actual), ["张三"], make_up_mapping={"周六": "周二"})
    assert any("周六补周二" in msg and "未识别" in msg for msg in warnings["messages"])
    assert any("周日" in msg and "尚未设置" in msg for msg in warnings["messages"])
    warnings = collect_weekly_warnings([], str(schedule), str(actual), ["张三"], make_up_mapping={"周日": "周二"})
    assert warnings["messages"] == []


@pytest.fixture
def weekly_tab(tmp_path):
    import customtkinter as ctk
    from src.modules.data_manager import DataManager
    from src.ui.weekly_tab import WeeklyTab

    root = ctk.CTk()
    root.withdraw()
    manager = DataManager(tmp_path / "config.json")
    manager.update_name_list(["张三", "李四"])
    host = ctk.CTkFrame(root)
    host.pack(fill="both", expand=True)
    tab = WeeklyTab(host, manager)
    try:
        yield tab
    finally:
        root.destroy()


def test_pairing_requires_both_choices_and_unique_actual_day(weekly_tab):
    tab = weekly_tab
    assert tab._collect_make_up_mapping() == {}
    tab.make_up_groups[0]["weekend"].set("周日")
    with pytest.raises(ValueError, match="同时选择"):
        tab._collect_make_up_mapping()
    tab.make_up_groups[0]["weekday"].set("周二")
    assert tab._collect_make_up_mapping() == {"周日": "周二"}
    tab._add_make_up_group()
    tab.make_up_groups[1]["weekend"].set("周日")
    tab.make_up_groups[1]["weekday"].set("周一")
    with pytest.raises(ValueError, match="周日已设置"):
        tab._collect_make_up_mapping()
    tab.make_up_groups[1]["weekend"].set("周六")
    assert tab._collect_make_up_mapping() == {"周日": "周二", "周六": "周一"}
    tab._clear_weekly_inputs()
    assert tab._collect_make_up_mapping() == {}
    assert len(tab.make_up_groups) == 1


def test_weekly_preview_uses_explicit_mapping_not_word_annotation(weekly_tab, tmp_path, monkeypatch):
    tab = weekly_tab
    schedule = tmp_path / "schedule.docx"
    actual = tmp_path / "actual.docx"
    make_docx(schedule, ["周一", "张三", "周二", "李四"])
    make_docx(actual, ["周一", "张三", "周二", "李四", "周日（调休周一）", "李四"])
    tab.week_schedule_word_path.set(str(schedule))
    tab.week_actual_word_path.set(str(actual))
    tab.make_up_groups[0]["weekend"].set("周日")
    tab.make_up_groups[0]["weekday"].set("周二")
    preview = []
    monkeypatch.setattr(tab, "_open_weekly_preview", lambda rows, *_args: preview.extend(rows))
    tab._on_generate_weekly()
    counts = {row["姓名"]: row for row in preview}
    assert counts["张三"]["应值班次"] == 1
    assert counts["李四"]["应值班次"] == counts["李四"]["实际班次"] == 2
