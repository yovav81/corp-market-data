"""קליטת נתוני השוק כשגלובס עונה לסירוגין (2–3.12.2026): מסלול ישיר (JSON) כגיבוי לדף, ושמירה על טבלה שכבר נקלטה באותו יום.

רקע: בשלוש ריצות רצופות נפלה בכל פעם טבלה אחרת (צמוד מט"ח + ממשלתי שקלי, ואז מק"מ), וכל ריצה דרסה את קובץ היום במה שהצליחה לקלוט.
הקבצים ב-fixtures/globes נלקחו מאותה סגירה (2.12.2026): תשובות ה-handler ב-01:05, ושורות הדף כפי שנשמרו בריצה של 01:00.
"""
import json
from datetime import datetime

import pandas as pd
import pytest

from conftest import ROOT
import fetch_market as fm

FIX = ROOT / "tests" / "fixtures" / "globes"
DAY = "2026-12-02"
AFTER_CLOSE_1, AFTER_CLOSE_2, INTRADAY = "2026-12-03 00:39", "2026-12-03 01:00", "2026-12-02 13:10"


def _as_saved(df, tmp_path):
    """כפי שהשורות נכתבות לקובץ היום ונקראות ממנו."""
    f = tmp_path / "out.csv"; df.to_csv(f, index=False, encoding="utf-8-sig")
    return pd.read_csv(f, dtype=str, encoding="utf-8-sig").fillna("")


@pytest.mark.parametrize("mode,source", [("unlinkedFixedRateGovernmentBonds", "gov_unlinked_fixed"),
                                         ("currencyLinkedCorporateBonds", "corp_fx"),
                                         ("unlinkedFloatingRateGovernmentBonds", "gov_float")])
def test_json_route_gives_exactly_the_rows_the_page_gives(mode, source, tmp_path):
    js = json.loads((FIX / f"json_{mode}.json").read_text(encoding="utf-8"))

    df = fm.table_from_json(js, source); df.insert(0, "source", source)
    got = _as_saved(fm.normalize(df, DAY, datetime(2026, 12, 3, 1, 0, tzinfo=fm.TZ)), tmp_path)

    page = pd.read_csv(FIX / "page_rows_2026-12-02.csv", dtype=str, encoding="utf-8-sig").fillna("")
    want = page[page["source"] == source]
    cols = [c for c in fm.FIRST if c != "snapshot"]
    pd.testing.assert_frame_equal(got.sort_values("name").reset_index(drop=True)[cols], want.sort_values("name").reset_index(drop=True)[cols])


def test_json_route_handles_a_table_with_a_single_bond():
    one = {"Table": {"-Total": "1", "Security": {"-Key": "1166552", "HebName": "ממשל   משתנה 1130", "Rate": "98.93", "TradingStage": "E",
                                                  "GrossYieldToMaturity": "3.3495", "GrossDuration": "3.77"}}}
    df = fm.table_from_json(one, "gov_float")
    assert list(df["name"]) == ["ממשל משתנה 1130"] and list(df["ytm_gross"]) == [3.35]


def _rows(source, n, snapshot, filled=None, day=DAY):
    filled = n if filled is None else filled
    return pd.DataFrame([{**{c: "" for c in fm.FIRST}, "date": day, "snapshot": snapshot, "source": source, "security_id": str(1000 + i),
                          "name": f"{source} {i}", "last_price": "100.0", "ytm_gross": "3.1" if i < filled else ""} for i in range(n)], columns=fm.FIRST)


def test_table_missing_in_this_run_is_kept_from_an_earlier_snapshot_of_the_same_day():
    new = _rows("corp_cpi", 3, AFTER_CLOSE_2)
    prior = pd.concat([_rows("corp_cpi", 3, AFTER_CLOSE_1), _rows("gov_makam", 2, AFTER_CLOSE_1)], ignore_index=True)

    out, carried = fm.carry_over(new, prior, DAY)

    assert carried == ["gov_makam"]
    assert set(out.loc[out["source"] == "gov_makam", "snapshot"]) == {AFTER_CLOSE_1}       # החותמת המקורית נשמרת
    assert set(out.loc[out["source"] == "corp_cpi", "snapshot"]) == {AFTER_CLOSE_2}        # טבלה שנקלטה עכשיו לא מוחלפת
    assert len(out) == 5


def test_table_with_fewer_yields_than_the_earlier_snapshot_is_replaced_by_it():
    new = _rows("corp_fx", 12, AFTER_CLOSE_2, filled=2)
    prior = _rows("corp_fx", 12, AFTER_CLOSE_1, filled=12)

    out, carried = fm.carry_over(new, prior, DAY)

    assert carried == ["corp_fx"] and len(out) == 12 and set(out["snapshot"]) == {AFTER_CLOSE_1}


def test_intraday_rows_are_never_kept_as_the_close():
    new = _rows("corp_cpi", 3, AFTER_CLOSE_2)

    out, carried = fm.carry_over(new, _rows("gov_makam", 2, INTRADAY), DAY)

    assert carried == [] and set(out["source"]) == {"corp_cpi"}


def test_rows_of_another_trading_day_are_never_kept():
    new = _rows("corp_cpi", 3, AFTER_CLOSE_2)

    out, carried = fm.carry_over(new, _rows("gov_makam", 2, "2026-12-01 23:12", day="2026-12-01"), DAY)

    assert carried == [] and set(out["source"]) == {"corp_cpi"}


def test_nothing_to_keep_when_there_is_no_earlier_snapshot():
    new = _rows("corp_cpi", 3, AFTER_CLOSE_2)
    out, carried = fm.carry_over(new, None, DAY)
    assert carried == [] and len(out) == 3


PREV_DAY_FILLED = {"corp_cpi": 304, "corp_fx": 12, "gov_unlinked_fixed": 15, "gov_makam": 12}
REQUIRED = ["corp_cpi", "corp_fx", "gov_unlinked_fixed"]


def test_a_required_table_with_no_yields_marks_the_day_partial():
    day = pd.concat([_rows("corp_cpi", 304, AFTER_CLOSE_2), _rows("corp_fx", 12, AFTER_CLOSE_2)], ignore_index=True)

    assert fm.open_problems(day, PREV_DAY_FILLED, REQUIRED) == ["gov_unlinked_fixed: לא התקבלה טבלה עם תשואות"]


def test_a_table_below_80_percent_of_the_previous_day_marks_the_day_partial():
    day = pd.concat([_rows("corp_cpi", 304, AFTER_CLOSE_2, filled=200), _rows("corp_fx", 12, AFTER_CLOSE_2), _rows("gov_unlinked_fixed", 16, AFTER_CLOSE_2, filled=15)],
                    ignore_index=True)

    assert fm.open_problems(day, PREV_DAY_FILLED, REQUIRED) == ["corp_cpi: נקלטו רק 200 תשואות, לעומת 304 ביום המסחר הקודם"]


def test_a_complete_day_has_no_open_problems_even_without_the_optional_makam_table():
    day = pd.concat([_rows("corp_cpi", 304, AFTER_CLOSE_2), _rows("corp_fx", 12, AFTER_CLOSE_2), _rows("gov_unlinked_fixed", 16, AFTER_CLOSE_2, filled=15)],
                    ignore_index=True)

    assert fm.open_problems(day, PREV_DAY_FILLED, REQUIRED) == []


def test_a_table_restored_from_an_earlier_snapshot_is_not_an_open_problem():
    new = pd.concat([_rows("corp_cpi", 304, AFTER_CLOSE_2), _rows("corp_fx", 12, AFTER_CLOSE_2)], ignore_index=True)
    out, _ = fm.carry_over(new, _rows("gov_unlinked_fixed", 16, AFTER_CLOSE_1, filled=15), DAY)

    assert fm.open_problems(out, PREV_DAY_FILLED, REQUIRED) == []


# ---------- main() מקצה לקצה מול דפדפן מדומה: דף שלא נטען → JSON; מק"מ שנפל → הצילום הקודם של אותו יום ----------
FX_HEADERS = ["שם אג\"ח", "סימול", "עסקה אחרונה", "שער אחרון", "שינוי יומי באג'", "שינוי יומי ב-%", "נפח מסחר (בא' ₪)", "מח\"מ", "תשואה ברוטו",
              "תשואה נטו", "ערך מתואם", "תאריך פדיון קרוב", "דירוג מעלות", "דירוג מדרוג", "לתיק", "למעקב"]
FX_ROWS = [["אלביט מע' אגח ג", "1178250", "סגירה", "95.71", "0.02", "0.02", "1,214.5", "1.51", "5.64", "4.21", "100.76", "30/06/27", "AA+il", "", "", ""],
           ["אלביט מע' אגח ד", "1178268", "סגירה", "90", "0.13", "0.14", "195.0", "4.03", "5.57", "4.18", "101", "30/06/27", "AA+il", "", "", ""],
           ["נאוויטס אגח ח", "1231828", "סגירה", "103.48", "0.51", "0.5", "514.6", "3.79", "8.09", "5.82", "103.47", "31/12/30", "BBB+il", "", "", ""]]


class _FakeBrowser:
    """דפדפן מדומה: corp_fx נטען בדף; דף הממשלתי השקלי ריק; ה-handler עונה לפי json_ok; בקשת המק"מ תמיד נופלת."""
    def __init__(self, json_ok): self.json_ok = json_ok; self.url = ""
    # sync_playwright() → context manager → .chromium.launch() → .new_context() → .new_page()
    def __call__(self): return self
    def __enter__(self): return self
    def __exit__(self, *a): return False
    chromium = property(lambda self: self)
    request = property(lambda self: self)
    def launch(self, **kw): return self
    def new_context(self, **kw): return self
    def new_page(self): return self
    def close(self): pass
    def goto(self, url, **kw): self.url = url
    def content(self): return "<html></html>"
    def screenshot(self, **kw): pass
    def evaluate(self, js): return [{"headers": FX_HEADERS, "rows": FX_ROWS}] if "currency-linked-corporate-bonds" in self.url else []
    def post(self, url, form=None, **kw):
        mode = form["mode"]
        if mode == "unlinkedFixedRateGovernmentBonds" and self.json_ok:
            body = json.loads((FIX / f"json_{mode}.json").read_text(encoding="utf-8"))
            return type("R", (), {"json": lambda self: body})()
        raise TimeoutError(f"Timeout exceeded ({mode})")


def _run_main(monkeypatch, tmp_path, json_ok, history_rows):
    import sys, types
    data = tmp_path / "data"; (data / "history").mkdir(parents=True)
    if history_rows is not None:
        history_rows.to_csv(data / "history" / "2026.csv", index=False, encoding="utf-8-sig")
    monkeypatch.setitem(sys.modules, "playwright", types.ModuleType("playwright"))
    monkeypatch.setitem(sys.modules, "playwright.sync_api", types.SimpleNamespace(sync_playwright=_FakeBrowser(json_ok)))
    monkeypatch.setattr(fm, "PAGES", {"corp_fx": "currency-linked-corporate-bonds", "gov_unlinked_fixed": "unlinked-fixed-rate-government-bonds"})
    monkeypatch.setattr(fm.time, "sleep", lambda s: None)
    monkeypatch.setattr(sys, "argv", ["fetch_market.py", "--out", str(data), "--day", DAY, "--wait", "1", "--debug-dir", str(tmp_path / "debug")])
    code = fm.main()
    daily = data / "daily" / "2026" / f"{DAY}.csv"
    return code, (pd.read_csv(daily, dtype=str, encoding="utf-8-sig").fillna("") if daily.exists() else None), daily.with_suffix(".partial")


def test_main_fills_a_table_whose_page_did_not_load_from_the_json_route_and_keeps_makam_from_the_same_day(monkeypatch, tmp_path):
    earlier = _rows("gov_makam", 2, AFTER_CLOSE_1)

    code, day, partial = _run_main(monkeypatch, tmp_path, json_ok=True, history_rows=earlier)

    assert code == 0 and not partial.exists()
    assert day["source"].value_counts().to_dict() == {"gov_unlinked_fixed": 16, "corp_fx": 3, "gov_makam": 2}
    fixed = day[day["source"] == "gov_unlinked_fixed"].set_index("name")
    assert fixed.loc["ממשל שקלית 0142", ["last_price", "ytm_gross", "duration", "maturity"]].tolist() == ["117.75", "4.3", "10.54", "2042-01-31"]
    assert set(day.loc[day["source"] == "gov_makam", "snapshot"]) == {AFTER_CLOSE_1}


def test_main_marks_the_day_partial_when_neither_the_page_nor_the_json_route_gives_a_required_table(monkeypatch, tmp_path):
    code, day, partial = _run_main(monkeypatch, tmp_path, json_ok=False, history_rows=None)

    assert code == 1
    assert partial.read_text(encoding="utf-8") == "gov_unlinked_fixed: לא התקבלה טבלה עם תשואות"
    assert day["source"].value_counts().to_dict() == {"corp_fx": 3}
