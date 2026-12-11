"""short/maya_events.reconcile — בדיקת לוח הסילוקין מול מועדי התשלום שפורסמו במאיה."""
import datetime as dt
import pandas as pd
from short import maya_events as me

D = dt.date
TODAY = D(2026, 12, 11)


def sched(*rows):
    return [{"pay_date": d, "principal_amt": p, "interest_amt": i} for d, p, i in rows]


def test_not_checked_leaves_schedule_alone():
    rows = sched((D(2026, 12, 31), 50.0, 2.0), (D(2027, 6, 30), 50.0, 1.0))
    out, ex, flags, block = me.reconcile(rows, None, TODAY)
    assert out == rows and ex is None and flags == [] and block is None


def test_ex_date_taken_from_maya():
    rows = sched((D(2026, 12, 31), 0.0, 2.0), (D(2027, 6, 30), 100.0, 2.0))
    ev = [(D(2026, 12, 18), "יום אקס - ריבית", "2%"), (D(2026, 12, 31), "יום תשלום - ריבית", "2%"),
          (D(2027, 6, 30), "יום אקס והקצאה - פדיון סופי", "100% פדיון / 100% פדיון מהיתרה")]
    out, ex, flags, block = me.reconcile(rows, ev, TODAY)
    assert block is None and ex == D(2026, 12, 18) and out == rows


def test_forced_redemption_collapses_schedule():
    rows = sched((D(2026, 12, 31), 20.0, 1.2), (D(2027, 6, 30), 20.0, 1.0), (D(2027, 12, 31), 20.0, 0.7))
    ev = [(D(2026, 12, 25), "יום אקס - פדיון חלקי", "5% פדיון"), (D(2026, 12, 31), "יום תשלום - פדיון חלקי", "5% פדיון"),
          (D(2026, 12, 31), "יום אקס והקצאה - ריבית", "1.195%, אחרונה"), (D(2026, 12, 31), "פדיון כפוי", "")]
    out, ex, flags, block = me.reconcile(rows, ev, TODAY)
    assert block is None and len(out) == 1
    assert out[0]["pay_date"] == D(2026, 12, 31) and out[0]["principal_amt"] == 60.0 and out[0]["interest_amt"] == 1.2
    assert ex is None and any("פדיון כפוי" in f for f in flags)


def test_forced_redemption_on_a_day_not_in_schedule_blocks():
    rows = sched((D(2027, 6, 30), 100.0, 3.0))
    out, ex, flags, block = me.reconcile(rows, [(D(2027, 1, 15), "פדיון כפוי", "")], TODAY)
    assert block and "פדיון כפוי" in block


def test_announced_payment_missing_from_schedule_blocks():
    rows = sched((D(2028, 6, 1), 100.0, 31.1))
    ev = [(D(2027, 2, 16), "יום אקס - ריבית", "ריבית דחויה, חסום"), (D(2027, 2, 28), "יום תשלום - ריבית", "ריבית דחויה, חסום")]
    out, ex, flags, block = me.reconcile(rows, ev, TODAY)
    assert block and "28.02.2027" in block


def test_payment_beyond_horizon_or_schedule_end_does_not_block():
    rows = sched((D(2027, 11, 1), 100.0, 3.0))
    ev = [(D(2032, 11, 1), "יום אקס והקצאה - פדיון סופי", "100% פדיון")]
    out, ex, flags, block = me.reconcile(rows, ev, TODAY)
    assert block is None and out == rows


def test_soon_payment_not_yet_announced_is_flagged_not_blocked():
    rows = sched((D(2026, 12, 31), 100.0, 42.5))
    out, ex, flags, block = me.reconcile(rows, [], TODAY)
    assert block is None and any("עוד לא פורסם" in f for f in flags)


def test_load_ignores_stale_file(tmp_path):
    pd.DataFrame([{"security_id": 1, "date": "2026-12-31", "event": "יום תשלום - ריבית", "info": "2%", "fetched_at": "2026-12-01 10:00"}]
                 ).to_csv(tmp_path / "maya_events.csv", index=False, encoding="utf-8-sig")
    assert me.load(tmp_path, TODAY) == {}


def test_load_keeps_checked_series_without_events(tmp_path):
    pd.DataFrame([{"security_id": 1, "date": "2026-12-31", "event": "יום תשלום - ריבית", "info": "2%", "fetched_at": "2026-12-11 07:00"},
                  {"security_id": 2, "date": "", "event": "", "info": "", "fetched_at": "2026-12-11 07:00"}]
                 ).to_csv(tmp_path / "maya_events.csv", index=False, encoding="utf-8-sig")
    got = me.load(tmp_path, TODAY)
    assert got[1] == [(D(2026, 12, 31), "יום תשלום - ריבית", "2%")] and got[2] == []
