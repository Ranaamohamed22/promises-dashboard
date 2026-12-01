import pandas as pd
from snb_activity_first3 import covered_success_rows, unsuccessful_rows, first_call_hours


def test_coverage_and_success():
    calls = pd.Series([10, 5, 2], index=["أ", "ب", "ج"])
    success = pd.Series([3, 2], index=["أ", "ب"])
    assert covered_success_rows(calls, success, 2) == [
        ("أ", 10, 3, 30), ("ب", 5, 2, 40)]
    assert covered_success_rows(calls, success)[2][-1] == 0


def test_failure_percentage_uses_unfiltered_total():
    values = pd.Series([4, 7, 4], index=["أ", "ب", "ج"])
    assert unsuccessful_rows(values, 20, 2) == [
        ("ب", 7, 35.0), ("أ", 4, 20.0)]
    assert unsuccessful_rows(values, 0, 1)[0][-1] == 0.0


def test_inclusive_hours_with_empty_bucket_and_default_tie():
    names = pd.Series(["أ", "أ", "ب", "ج", "د"])
    times = pd.to_datetime([
        "2026-01-01 07:20", "2026-01-01 08:00",
        "2026-01-01 07:40", "2026-01-01 09:10",
        "2026-01-01 10:14"])
    firsts, hours, default = first_call_hours(names, pd.Series(times))
    assert len(firsts) == 4
    assert list(hours) == [7, 8, 9, 10]
    assert len(hours[8]) == 0
    assert len(hours[7]) == 2
    assert default == 7


def test_hour_default_largest_and_empty():
    names = pd.Series(["أ", "ب", "ج"])
    times = pd.to_datetime(["2026-01-01 07:00", "2026-01-01 08:00", "2026-01-01 08:20"])
    _, hours, default = first_call_hours(names, pd.Series(times))
    assert default == 8
    assert [len(hours[h]) for h in hours] == [1, 2]
    firsts, hours, default = first_call_hours(pd.Series(dtype=str), pd.Series(dtype="datetime64[ns]"))
    assert firsts.empty and hours == {} and default is None

def test_first_call_hours_cross_midnight_keeps_all_hours():
    """Collectors' first calls on different days must not create a missing hour key."""
    names = pd.Series(["أ", "ب", "ج", "د"])
    times = pd.Series(pd.to_datetime([
        "2026-11-30 23:50", "2026-12-01 00:10",
        "2026-12-01 08:05", "2026-12-01 10:20",
    ]))
    firsts, hours, default = first_call_hours(names, times)
    assert len(firsts) == 4
    assert list(hours) == list(range(24))
    assert [len(hours[h]) for h in (0, 8, 10, 23)] == [1, 1, 1, 1]
    assert default == 0


def test_first_call_hours_hour_decreases_across_calendar_days():
    names = pd.Series(["أ", "ب"])
    times = pd.Series(pd.to_datetime([
        "2026-11-30 14:00", "2026-12-01 08:00",
    ]))
    _, hours, default = first_call_hours(names, times)
    assert list(hours) == list(range(8, 15))
    assert len(hours[8]) == len(hours[14]) == 1
    assert default == 8
