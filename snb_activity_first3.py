"""Pure computations for the three new SNB Activity display cards.

The functions take already deduplicated, period-scoped rows. They never modify
source ratings, period definitions, or collector selection.
"""
import pandas as pd


def covered_success_rows(calls, success, limit=8):
    """Rank by coverage; provide exact coverage/success and rounded percent."""
    rows = []
    for name, count in calls.head(limit).items():
        covered = int(count)
        ok = int(success.get(name, 0))
        rows.append((name, covered, ok, round(100 * ok / covered) if covered else 0))
    return rows


def unsuccessful_rows(unsuccessful, full_total, limit=8):
    """Rank failures, showing shares of the unfiltered full file total."""
    ranked = unsuccessful.sort_values(ascending=False, kind="stable").head(limit)
    return [(name, int(count), round(100 * count / full_total, 1) if full_total else 0.0)
            for name, count in ranked.items()]


def first_call_hours(names, timestamps):
    """Return first-call times, inclusive hour buckets and selected default hour.

    Includes zero-count hours. The selected bucket is the largest, with ties
    resolved in favor of the earliest hour.
    """
    firsts = (pd.DataFrame({"collector": names, "stamp": pd.to_datetime(timestamps, errors="coerce")})
              .dropna(subset=["stamp"]).groupby("collector")["stamp"]
              .min().sort_values(kind="stable"))
    if firsts.empty:
        return firsts, {}, None
    # Sorting full timestamps can put different calendar days out of hour order.
    # Bound the hour buckets by the actual minimum and maximum clock hours.
    clock_hours = firsts.dt.hour
    hours = {hour: [] for hour in range(int(clock_hours.min()),
                                       int(clock_hours.max()) + 1)}
    for name, moment in firsts.items():
        hours[moment.hour].append((name, moment))
    default = min(hours, key=lambda hour: (-len(hours[hour]), hour))
    return firsts, hours, default
