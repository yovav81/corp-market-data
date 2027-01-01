"""יום מסחר חלקי (טבלה שלמה חסרה): העקום הממשלתי וההחלטות לא נבנים מנתונים חסרים, והיום נחשב "לא שלם".

רקע: 2.12.2026 — הממשלתי השקלי בריבית קבועה לא נקלט; העקום הנומינלי נבנה ממק"מ בלבד (שטוח 3.17% מכל טווח),
ה-BEI וההחלטות התהפכו, הסטטוס נשאר "תקין", ומשימת הלילה ראתה "נתוני היום קיימים".
"""
import json
import os
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import pytest

from conftest import ROOT, write_cpi_fixture
from test_gov_data_outputs import _patch_network
import gov_data

GOOD_DAY, PARTIAL_DAY, NEXT_GOOD_DAY = "2026-10-15", "2026-10-16", "2026-10-19"


def _add_day(tmp_data, day, drop_sources=()):
    """מוסיף יום מסחר להיסטוריה (העתק של היום השלם GOOD_DAY) בלי הטבלאות שב-drop_sources, ומעדכן את latest.csv."""
    hp = tmp_data / "history" / "2026.csv"
    h = pd.read_csv(hp, encoding="utf-8-sig")
    new = h[h["date"] == GOOD_DAY].assign(date=day, snapshot=f"{day} 18:30")
    new = new[~new["source"].isin(drop_sources)]
    pd.concat([h, new], ignore_index=True).to_csv(hp, index=False, encoding="utf-8-sig")
    new.to_csv(tmp_data / "latest.csv", index=False, encoding="utf-8-sig")


@pytest.fixture
def good_day(monkeypatch, tmp_data):
    _patch_network(monkeypatch); write_cpi_fixture(tmp_data)
    gov_data.main(str(tmp_data))
    return tmp_data


@pytest.mark.parametrize("lost", ["gov_unlinked_fixed", "gov_cpi"])
def test_curve_and_bonds_are_kept_from_last_complete_day_when_a_curve_group_is_missing(good_day, lost):
    g = good_day / "gov"
    curve_before, bonds_before = (g / "curves_latest.csv").read_bytes(), (g / "bonds_latest.csv").read_bytes()
    _add_day(good_day, PARTIAL_DAY, drop_sources=[lost])

    gov_data.main(str(good_day))

    assert (g / "curves_latest.csv").read_bytes() == curve_before
    assert (g / "bonds_latest.csv").read_bytes() == bonds_before
    assert json.loads((g / "stale.json").read_text(encoding="utf-8")) == {"date": PARTIAL_DAY, "missing": [lost], "kept": GOOD_DAY}


def test_partial_day_gets_no_row_in_curve_history(good_day):
    _add_day(good_day, PARTIAL_DAY, drop_sources=["gov_unlinked_fixed"])
    hp = good_day / "history" / "2026.csv"; h = pd.read_csv(hp, encoding="utf-8-sig")       # מק"מ שלישי: כמו ב-2.12, יש מספיק מק"מ לעקום "נומינלי"
    third = h[(h["date"] == PARTIAL_DAY) & (h["source"] == "gov_makam")].head(1).assign(security_id=8270712, name="מ.ק.מ. 717", maturity="2027-07-07")
    pd.concat([h, third], ignore_index=True).to_csv(hp, index=False, encoding="utf-8-sig")

    gov_data.main(str(good_day))

    dates = set(pd.read_csv(good_day / "gov" / "curves_history.csv", encoding="utf-8-sig")["date"])
    assert GOOD_DAY in dates and PARTIAL_DAY not in dates


def test_decisions_are_flagged_missing_and_history_is_untouched_on_a_partial_day(good_day):
    g = good_day / "gov"
    history_before = (g / "decisions_history.csv").read_bytes()
    _add_day(good_day, PARTIAL_DAY, drop_sources=["gov_unlinked_fixed"])

    gov_data.main(str(good_day))

    dec = pd.read_csv(g / "decisions_latest.csv", encoding="utf-8-sig").set_index("key")
    assert dec.loc["opt_status", "value"] == "חסר"
    assert PARTIAL_DAY in dec.loc["opt_status", "why"] and GOOD_DAY in dec.loc["opt_status", "why"]
    assert (g / "decisions_history.csv").read_bytes() == history_before


def test_next_complete_day_rebuilds_the_curve_and_clears_the_flag(good_day):
    g = good_day / "gov"
    _add_day(good_day, PARTIAL_DAY, drop_sources=["gov_unlinked_fixed"])
    gov_data.main(str(good_day))
    _add_day(good_day, NEXT_GOOD_DAY)

    gov_data.main(str(good_day))

    assert not (g / "stale.json").exists()
    assert set(pd.read_csv(g / "curves_latest.csv", encoding="utf-8-sig")["date"]) == {NEXT_GOOD_DAY}
    dec = pd.read_csv(g / "decisions_latest.csv", encoding="utf-8-sig").set_index("key")
    assert dec.loc["opt_status", "value"] != "חסר"


# ---------- corp/day_status.py: האם יום המסחר הצפוי שלם במאגר ----------
def _market_repo(root: Path, spread_dates, partial_for=None, partial_text="corp_fx: לא התקבלה טבלה עם תשואות\ngov_unlinked_fixed: לא התקבלה טבלה עם תשואות"):
    d = root / "data"
    for day in spread_dates:
        f = d / "spreads" / f"{day[:4]}.csv"; f.parent.mkdir(parents=True, exist_ok=True)
        new = not f.exists()
        with f.open("a", encoding="utf-8-sig" if new else "utf-8") as fh:
            if new: fh.write("date,source,security_id,name,duration,ytm_gross,gov_ytm,spread\n")
            fh.write(f"{day},corp_cpi,1111111,דוגמה אגח א,2.5,3.1,1.6,1.5\n")
    if partial_for:
        p = d / "daily" / partial_for[:4] / f"{partial_for}.partial"; p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(partial_text, encoding="utf-8")
    return d


def _day_status(data: Path, expect: str):
    r = subprocess.run([sys.executable, str(ROOT / "corp" / "day_status.py"), str(data), expect], capture_output=True, text=True, encoding="utf-8")
    return r.returncode, r.stdout.strip()


def test_day_status_ok_when_expected_day_has_spreads_and_no_partial_marker(tmp_path):
    data = _market_repo(tmp_path, ["2026-12-01", "2026-12-02"])
    assert _day_status(data, "2026-12-02") == (0, "ok")


def test_day_status_missing_when_spreads_end_before_expected_day(tmp_path):
    data = _market_repo(tmp_path, ["2026-12-01"])
    code, out = _day_status(data, "2026-12-02")
    assert code == 2 and out.startswith("missing:") and "2026-12-01" in out


def test_day_status_partial_when_expected_day_has_a_partial_marker(tmp_path):
    data = _market_repo(tmp_path, ["2026-12-01", "2026-12-02"], partial_for="2026-12-02")
    code, out = _day_status(data, "2026-12-02")
    assert code == 2 and out.startswith("partial:") and "corp_fx" in out and "gov_unlinked_fixed" in out and "\n" not in out


def test_day_status_ignores_partial_marker_of_another_day(tmp_path):
    data = _market_repo(tmp_path, ["2026-12-01", "2026-12-02"], partial_for="2026-12-01")
    assert _day_status(data, "2026-12-02") == (0, "ok")


# ---------- corp/sync_market_to_corp.sh מקצה לקצה, מול מאגרים מקומיים ----------
def _expected_trading_day():
    """היום שהסקריפט מצפה לו: מ-12:00 (שעון ישראל) — היום; לפני כן — יום המסחר הקודם (ב'–ו')."""
    now = datetime.now(ZoneInfo("Asia/Jerusalem"))
    if now.hour >= 12:
        return now.date().isoformat()
    d = now.date() - timedelta(days=1)
    while d.isoweekday() > 5:
        d -= timedelta(days=1)
    return d.isoformat()


def _git(cwd, *args):
    env = {**os.environ, "GIT_AUTHOR_NAME": "t", "GIT_AUTHOR_EMAIL": "t@example.invalid", "GIT_COMMITTER_NAME": "t", "GIT_COMMITTER_EMAIL": "t@example.invalid"}
    subprocess.run(["git", *args], cwd=cwd, check=True, capture_output=True, env=env)


def _run_sync(tmp_path, partial: bool = False, spread_dates=None, now=None, dispatch=False):
    """מריץ את הסקריפט מול מאגרים מקומיים. now = "YYYY-MM-DD HH:MM" (שעון ישראל) דרך SYNC_NOW; בלעדיו — השעה האמיתית.
    dispatch=True: בלי NO_DISPATCH, עם gh מדומה ב-PATH שרושם כל קריאה ל-<tmp>/gh_calls.txt, ובלי המתנה (WAIT_MAX=0)."""
    expect = _expected_trading_day()
    spread_dates = spread_dates or [expect]
    remotes = tmp_path / "remotes"; remotes.mkdir()
    for name in ("corp-market-data", "corp-data"):
        _git(remotes, "init", "-q", "--bare", "-b", "main", f"{name}.git")
    seed = tmp_path / "seed"; seed.mkdir()                          # corp-data מתחיל עם קומיט אחד, כמו המאגר האמיתי
    _git(seed, "init", "-q", "-b", "main"); (seed / "README.md").write_text("corp-data", encoding="utf-8")
    guard = seed / "00_Master" / "_build" / "guard.py"; guard.parent.mkdir(parents=True)     # clone_corp_data.sh דורש guard.py ומריץ ensure
    guard.write_text("import sys\nsys.exit(0)\n", encoding="utf-8")
    _git(seed, "add", "-A"); _git(seed, "commit", "-qm", "init"); _git(seed, "push", "-q", str(remotes / "corp-data.git"), "main")
    src = tmp_path / "corp-market-data"; src.mkdir()
    data = _market_repo(src, spread_dates, partial_for=spread_dates[-1] if partial else None)
    (data / "latest.csv").write_text("date,source,name\n" + f"{spread_dates[-1]},corp_cpi,דוגמה אגח א\n", encoding="utf-8-sig")
    (data / "gov").mkdir(); (data / "gov" / "curves_latest.csv").write_text("date,tenor,nominal\n", encoding="utf-8-sig")
    (src / "corp").mkdir()
    for f in ("sync_market_to_corp.sh", "day_status.py", "clone_corp_data.sh"):
        (src / "corp" / f).write_bytes((ROOT / "corp" / f).read_bytes())
    _git(src, "init", "-q", "-b", "main"); _git(src, "add", "-A"); _git(src, "commit", "-qm", "data")
    _git(src, "remote", "add", "origin", str(remotes / "corp-market-data.git")); _git(src, "push", "-q", "-u", "origin", "main")
    work = tmp_path / "work"
    env = {k: v for k, v in os.environ.items() if k not in ("NO_DISPATCH", "SYNC_NOW", "WAIT_MAX")}
    if now: env["SYNC_NOW"] = now
    if dispatch:
        fake = tmp_path / "bin"; fake.mkdir()
        gh = fake / "gh"; gh.write_text(f'#!/usr/bin/env bash\necho "$*" >> "{tmp_path / "gh_calls.txt"}"\n', encoding="utf-8"); gh.chmod(0o755)
        env.update(PATH=f"{fake}{os.pathsep}{env['PATH']}", WAIT_MAX="0")
    else:
        env["NO_DISPATCH"] = "1"
    r = subprocess.run(["bash", str(src / "corp" / "sync_market_to_corp.sh"), str(src), str(work)], capture_output=True, text=True, encoding="utf-8", env=env)
    return r, work, expect


def test_sync_script_exits_0_when_the_expected_day_is_complete(tmp_path):
    r, work, expect = _run_sync(tmp_path, partial=False)
    assert r.returncode == 0, r.stdout + r.stderr
    assert expect in (work / "03_Market" / "data" / "daily_latest.csv").read_text(encoding="utf-8-sig")


def test_sync_script_exits_2_and_says_why_when_the_expected_day_is_partial(tmp_path):
    r, work, expect = _run_sync(tmp_path, partial=True)
    assert r.returncode == 2, r.stdout + r.stderr
    assert "partial:" in r.stdout and "gov_unlinked_fixed" in r.stdout
    assert (work / "03_Market" / "data" / "daily_latest.csv").exists()      # עדיין מעתיק את מה שיש


# ---------- מעבר שנה. רקע: בבוקר 1.1.2027 הסקריפט גזר את השנה מהתאריך של היום, חיפש data/spreads/2027.csv (שנוצר רק ביום
# המסחר הראשון של השנה) ויצא "missing source files" בקוד 2 — אף שנתוני 31.12.2026 היו שלמים; ובערב היה נעצר לפני ה-dispatch. ----------
def test_day_status_reports_the_last_date_of_the_previous_year_when_the_new_year_file_does_not_exist_yet(tmp_path):
    data = _market_repo(tmp_path, ["2026-12-30", "2026-12-31"])
    code, out = _day_status(data, "2027-01-04")
    assert code == 2 and out.startswith("missing:") and "2026-12-31" in out


def test_sync_on_the_morning_of_jan_1_takes_the_year_from_the_expected_trading_day(tmp_path):
    r, work, _ = _run_sync(tmp_path, spread_dates=["2026-12-30", "2026-12-31"], now="2027-01-01 06:40")
    assert r.returncode == 0, r.stdout + r.stderr
    assert "expected 2026-12-31, morning" in r.stdout
    out = work / "03_Market" / "data"
    assert "2026-12-31" in (out / "spreads_2026.csv").read_text(encoding="utf-8-sig")
    assert not (out / "spreads_2027.csv").exists()


def test_sync_on_the_first_trading_evening_of_a_year_reaches_the_fetch_stage_when_the_year_file_does_not_exist_yet(tmp_path):
    r, work, _ = _run_sync(tmp_path, spread_dates=["2026-12-30", "2026-12-31"], now="2027-01-01 23:10", dispatch=True)
    assert "missing source files" not in r.stdout, r.stdout + r.stderr
    calls = (tmp_path / "gh_calls.txt").read_text(encoding="utf-8")
    assert "market-data.yml/dispatches" in calls                            # הגיע לשלב המשיכה
    assert r.returncode == 2, r.stdout + r.stderr                           # הנתונים של היום עדיין חסרים
    assert "spreads last date: 2026-12-31 (expected 2027-01-01, evening" in r.stdout and "missing:" in r.stdout
    out = work / "03_Market" / "data"                                       # בונה ממה שיש: קובץ השנה הקודמת, בשמו
    assert (out / "daily_latest.csv").exists()
    assert "2026-12-31" in (out / "spreads_2026.csv").read_text(encoding="utf-8-sig")
    assert not (out / "spreads_2027.csv").exists()


def test_sync_copies_the_new_years_file_once_the_first_trading_day_of_the_year_is_in(tmp_path):
    r, work, _ = _run_sync(tmp_path, spread_dates=["2026-12-31", "2027-01-04"], now="2027-01-04 23:10")
    assert r.returncode == 0, r.stdout + r.stderr
    assert "expected 2027-01-04, evening" in r.stdout
    assert "2027-01-04" in (work / "03_Market" / "data" / "spreads_2027.csv").read_text(encoding="utf-8-sig")
