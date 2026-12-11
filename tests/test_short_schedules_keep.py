"""short/schedules.py: a failed Bizportal fetch must not wipe the last good repayment schedule (10.12.2026 incident:
every fetch got HTTP 403, 165 schedules were replaced by empty error rows and no short-bond yield was computed)."""
import datetime as dt, sys, urllib.error
import pandas as pd
import pytest

from short import schedules


def _setup(tmp_path, today):
    d = tmp_path / "data"; (d / "short").mkdir(parents=True)
    pd.DataFrame([{"security_id": 1260603, "name": "ג'י סיטי אגח יב", "source": "corp_cpi", "duration": 0.5},
                  {"security_id": 1111111, "name": "חדשה אגח א", "source": "corp_fixed", "duration": 0.4}]
                 ).to_csv(d / "latest.csv", index=False, encoding="utf-8-sig")
    old_fetch = (today - dt.timedelta(days=8)).strftime("%Y-%m-%d 18:10")      # older than REFRESH_DAYS -> refetch
    terms = pd.DataFrame([{"security_id": 1260603, "name": "ג'י סיטי אגח יב", "linkage": "מדד", "coupon": 4.0,
                           "coupon_type": "קבועה", "coupon_freq": "חצי שנתי", "next_interest": str(today + dt.timedelta(days=7)),
                           "next_ex": str(today + dt.timedelta(days=2)), "next_principal": str(today + dt.timedelta(days=200)),
                           "fetched_at": old_fetch, "status": "ok", "n_flows": 3}], columns=schedules.TERM_COLS)
    terms.to_csv(d / "short" / "bond_terms.csv", index=False, encoding="utf-8-sig")
    sched = pd.DataFrame([
        {"security_id": 1260603, "pay_date": str(today - dt.timedelta(days=3)), "principal_amt": 0, "interest_amt": 2},
        {"security_id": 1260603, "pay_date": str(today + dt.timedelta(days=7)), "principal_amt": 0, "interest_amt": 2},
        {"security_id": 1260603, "pay_date": str(today + dt.timedelta(days=200)), "principal_amt": 100, "interest_amt": 2},
    ], columns=schedules.SCHED_COLS)
    sched.to_csv(d / "short" / "schedules.csv", index=False, encoding="utf-8-sig")
    return d


def _run(monkeypatch, d):
    def forbidden(url, timeout=60):
        raise urllib.error.HTTPError(url, 403, "Forbidden", {}, None)
    monkeypatch.setattr(schedules, "get", forbidden)
    monkeypatch.setattr(sys, "argv", ["schedules.py", str(d), "--sleep", "0"])
    with pytest.raises(SystemExit) as e:       # every fetch failed -> non-zero exit (the job turns it into a warning)
        schedules.main()
    assert e.value.code == 1
    t = pd.read_csv(d / "short" / "bond_terms.csv", encoding="utf-8-sig")
    s = pd.read_csv(d / "short" / "schedules.csv", encoding="utf-8-sig")
    return t, s


def test_failed_fetch_keeps_last_good_schedule(tmp_path, monkeypatch):
    today = dt.date.today()
    d = _setup(tmp_path, today)
    t, s = _run(monkeypatch, d)
    g = t[t["security_id"] == 1260603].iloc[0]
    assert g["status"] == "ok"                                   # still usable by short_yields.py
    assert str(g["fetched_at"]).startswith(str(today - dt.timedelta(days=8)))   # not marked fresh -> retried next run
    gs = s[s["security_id"] == 1260603]
    assert len(gs) == 2                                          # the payment that already passed is dropped
    assert pd.to_datetime(gs["pay_date"]).dt.date.min() >= today
    assert pd.isna(g["next_ex"])                                 # "next" dates referred to the passed payment


def test_failed_fetch_without_history_is_recorded_as_error(tmp_path, monkeypatch):
    today = dt.date.today()
    d = _setup(tmp_path, today)
    t, s = _run(monkeypatch, d)
    n = t[t["security_id"] == 1111111].iloc[0]
    assert str(n["status"]).startswith("error: HTTP Error 403")
    assert (s["security_id"] == 1111111).sum() == 0
