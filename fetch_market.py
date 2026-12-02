"""
fetch_market.py - נתוני שוק יומיים לאג"ח (מח"מ, תשואה, דירוג) מטבלאות האג"ח של גלובס.

למה דפדפן: המספרים בטבלה נטענים רק אחרי שהדף נפתח, ולכן Power Query לא רואה אותם.
הסקריפט פותח את הדף בכרום מוסתר, ממתין שהמספרים יופיעו וקורא את הטבלה כפי שהיא מוצגת.

רץ בענן (GitHub Actions, ראו README) או במחשב הבית. שומר:
    data/latest.csv                          העותק האחרון — אקסל העל קורא אותו
    data/daily/<YYYY>/<YYYY-MM-DD>.csv       צילום של כל יום מסחר
    data/history/<YYYY>.csv                  היסטוריה מצטברת (שורה לכל סדרה בכל יום)
    data/daily/<YYYY>/<YYYY-MM-DD>.partial   קיים רק אם היום נקלט חלקית; ההרצה הבאה תנסה שוב

הרצה:
    python fetch_market.py --out data
    python fetch_market.py --out data --skip-if-exists   # לא מוריד שוב אם היום כבר נשמר במלואו
    python fetch_market.py --only corp_cpi --show        # בדיקה של טבלה אחת בחלון גלוי; נשמר רק ב-debug
    python fetch_market.py --out data --xlsx             # גם קובץ Excel יומי

התקנה חד-פעמית במחשב:  pip install playwright pandas openpyxl  ואז  playwright install chromium
"""
import argparse
import re
import sys
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd

TZ = ZoneInfo("Asia/Jerusalem")
BASE = "https://www.globes.co.il/portal/quotes/"
PAGES = {
    "corp_cpi": "cpi-linked-corporate-bonds",
    "corp_unlinked": "unlinked-corporate-bonds",
    "corp_fx": "currency-linked-corporate-bonds",
    "gov_unlinked_fixed": "unlinked-fixed-rate-government-bonds",
    "gov_cpi": "cpi-linked-government-bonds",
    "gov_float": "unlinked-floating-rate-government-bonds",    # ממשל משתנה — לעיון בלבד
}
# מק"מ: דף גלובס (unlinked-short-government-bonds) מבקש מה-handler את המצב unlinkedShortGovernmentBonds שמחזיר 0 שורות (באג באתר);
# הנתונים עצמם קיימים באותו handler במצב shortTermTreasuryBills — נמשכים ישירות (JSON) ומצטרפים כטבלה gov_makam.
HANDLER = "https://www.globes.co.il/portal/Handlers/GTOQuotes2022.ashx"
JSON_PAGES = {"gov_makam": ("shortTermTreasuryBills", BASE + "unlinked-short-government-bonds")}
JSON_FIELDS = {"-Key": "security_id", "HebName": "name", "Rate": "last_price", "BaseRateChangePercentage": "chg_pct", "BaseRateChange": "chg_agorot",
               "GrossYieldToMaturity": "ytm_gross", "NetYieldToMaturity": "ytm_net", "GrossDuration": "duration", "DaysToRedemption": "days_to_redemption",
               "LastDealTime": "last_trade_time", "DailyNISRevenue": "volume_nis"}

# שמות עמודות אחידים לפי מילות מפתח בכותרת (אחרי הסרת מרכאות, רווחים וסימנים)
COLUMN_MAP = [
    ("שםאגח", "name"), ("שם", "name"), ("סימול", "security_id"), ("עסקהאחרונה", "last_trade_time"),
    ("שערבסיס", "base_price"), ("שעראחרון", "last_price"), ("שינוייומיבאג", "chg_agorot"),
    ("שינוייומיב", "chg_pct"), ("שינוייומי", "chg_agorot"), ("נפחמסחר", "volume_k_nis"), ("מחמ", "duration"),
    ("תשואהברוטו", "ytm_gross"), ("תשואהנטו", "ytm_net"), ("ערךמתואם", "adjusted_value"),
    ("תאריךפדיון", "maturity"), ("דירוגמעלות", "rating_maalot"), ("דירוגמדרוג", "rating_midroog"),
    ("ריביתנקובה", "coupon"), ("תשואה", "ytm_gross"),
]
NUMERIC = ["base_price", "last_price", "chg_agorot", "chg_pct", "volume_k_nis", "duration", "ytm_gross", "ytm_net",
           "adjusted_value", "coupon"]
FIRST = ["date", "snapshot", "source", "security_id", "name", "last_trade_time", "last_price", "chg_pct",
         "chg_agorot", "volume_k_nis", "duration", "ytm_gross", "ytm_net", "coupon", "adjusted_value", "maturity",
         "rating_maalot", "rating_midroog"]
KEY = ["date", "source", "security_id", "name"]  # לממשלתיות אין מספר ני"ע בגלובס, לכן המפתח כולל גם את השם
MIN_SHARE = 0.8  # טבלה נחשבת מלאה אם יש בה לפחות 80% מהתשואות של יום המסחר הקודם
OPTIONAL = {"gov_makam", "gov_float"}  # כשל בטבלאות האלה הוא אזהרה בלבד — לא מסמן את היום כחלקי
# המצב שכל דף מבקש מה-handler. כשהדף עצמו לא נטען (גלובס עונה לסירוגין — 2–3.12.2026) אותם נתונים נמשכים ישירות (JSON).
MODES = {"corp_cpi": "cpiLinkedCorporateBonds", "corp_unlinked": "unlinkedCorporateBonds", "corp_fx": "currencyLinkedCorporateBonds",
         "gov_unlinked_fixed": "unlinkedFixedRateGovernmentBonds", "gov_cpi": "cpiLinkedGovernmentBonds",
         "gov_float": "unlinkedFloatingRateGovernmentBonds"}

EXTRACT_JS = """
() => {
  const out = [];
  for (const t of document.querySelectorAll('table')) {
    const rows = [...t.querySelectorAll('tr')];
    if (rows.length < 3) continue;
    const cells = r => [...r.querySelectorAll('th,td')].map(c => c.innerText.replace(/\\s+/g, ' ').trim());
    const head = rows.find(r => /מח.?מ/.test(r.innerText));
    if (!head) continue;
    const idx = rows.indexOf(head);
    out.push({headers: cells(head), rows: rows.slice(idx + 1).map(cells)});
  }
  return out;
}
"""


def norm(s):
    return re.sub(r"[\s\"'״׳%()\-–.,/]", "", s or "")


def map_col(header, used):
    n = norm(header)
    for key, out in COLUMN_MAP:
        if key in n and out not in used:
            return out
    return header.strip() or "col"


def extract_table(page):
    tables = page.evaluate(EXTRACT_JS)
    if not tables:
        return None
    best = max(tables, key=lambda t: len(t["rows"]))
    used, cols = set(), []
    for h in best["headers"]:
        c = map_col(h, used)
        used.add(c)
        cols.append(c)
    rows = [r for r in best["rows"] if len(r) >= 3 and any(x for x in r)]
    df = pd.DataFrame([r[: len(cols)] + [""] * (len(cols) - len(r)) for r in rows], columns=cols)
    return df.drop(columns=[c for c in ("לתיק", "למעקב") if c in df.columns])


def count_filled(df):
    if df is None or "ytm_gross" not in df.columns:
        return 0
    return int(df["ytm_gross"].astype(str).str.contains(r"\d").sum())


def filled_by_source(df):
    if df is None or "ytm_gross" not in df.columns or "source" not in df.columns:
        return {}
    y = pd.to_numeric(df["ytm_gross"], errors="coerce")
    return y.notna().groupby(df["source"]).sum().astype(int).to_dict()


def fetch(page, url, wait_s):
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    deadline = time.time() + wait_s
    df = None
    while time.time() < deadline:
        time.sleep(3)
        try:
            df = extract_table(page)
        except Exception:
            df = None
        if df is not None and len(df) and count_filled(df) > 0:
            time.sleep(4)
            return extract_table(page)
    return df


def makam_maturity(name, day):
    """מק"מ נפדה ביום רביעי הראשון של החודש שבשמו (למשל 217 → פברואר 2027). מחזיר תאריך ISO או None."""
    d = re.sub(r"\D", "", str(name))
    if len(d) == 3: mo, yd = int(d[0]), int(d[2])
    elif len(d) == 4: mo, yd = int(d[:2]), int(d[3])
    else: return None
    if not 1 <= mo <= 12: return None
    ref = datetime.strptime(day, "%Y-%m-%d").date()
    base = ref.year - ref.year % 10
    y = min((base - 10 + yd, base + yd, base + 10 + yd), key=lambda yy: abs((date(yy, mo, 1) - ref).days))
    first = date(y, mo, 1); wed = first + timedelta(days=(2 - first.weekday()) % 7)
    return wed.isoformat()


def post_handler(ctx, mode, ref, timeout_ms=60000, attempts=2):
    """תשובת ה-handler של גלובס (JSON) למצב נתון. ניסיון שני אחרי timeout — ב-3.12.2026 בקשת המק"מ נפלה על 30 שניות."""
    err = None
    for i in range(attempts):
        try:
            r = ctx.request.post(HANDLER, form={"sortby": "HebName", "direction": "asc", "showAll": "true", "searchValue": "", "mode": mode,
                                                "groupType": "", "isMobile": "", "gls": "", "feeder": "0", "test": ""},
                                 headers={"X-Requested-With": "XMLHttpRequest", "Referer": ref}, timeout=timeout_ms)
            return r.json()
        except Exception as e:
            err = e
            if i + 1 < attempts: time.sleep(5)
    raise err


def securities(js):
    secs = (js or {}).get("Table", {}).get("Security", [])
    return [secs] if isinstance(secs, dict) else secs


def _rounded(x, nd):
    try: return round(float(x), nd)
    except (TypeError, ValueError): return None


def table_from_json(js, name):
    """תשובת ה-handler לטבלה רגילה (לא מק"מ) — באותן עמודות ובאותם ערכים שהדף של אותה טבלה מציג, כך שיום שנקלט
    במסלול הישיר זהה ליום שנקלט מהדף (נבדק מול הדף על סגירת 2.12.2026). הדף מעגל תשואות וריבית נקובה ל-2 ספרות;
    בדפי הממשלתי אין מספר ני"ע, שינוי באגורות ודירוג, ובדפי הקונצרני אין ריבית נקובה."""
    gov = name.startswith("gov_")
    rows = []
    for sc in securities(js):
        lt = str(sc.get("LastDealTime") or "")
        try: vol = round(float(sc.get("DailyNISRevenue")) / 1000, 1)
        except (TypeError, ValueError): vol = None
        rows.append({"name": re.sub(r"\s+", " ", str(sc.get("HebName") or "")).strip(),
                     "security_id": None if gov else sc.get("-Key"),
                     "last_trade_time": "סגירה" if sc.get("TradingStage") == "E" else lt[11:16],
                     "last_price": sc.get("Rate"), "chg_pct": sc.get("BaseRateChangePercentage"),
                     "chg_agorot": None if gov else sc.get("BaseRateChange"), "volume_k_nis": vol,
                     "duration": sc.get("GrossDuration"), "ytm_gross": _rounded(sc.get("GrossYieldToMaturity"), 2),
                     "ytm_net": _rounded(sc.get("NetYieldToMaturity"), 2), "coupon": _rounded(sc.get("AnnualInterest"), 2) if gov else None,
                     "adjusted_value": sc.get("GrossAdjustedValue"), "maturity": str(sc.get("NextRedemptionDate") or "")[:10] or None,
                     "rating_maalot": None if gov else sc.get("BondMaalotRank"), "rating_midroog": None if gov else sc.get("BondMidroogRank")})
    return pd.DataFrame(rows, columns=[c for c in FIRST if c not in ("date", "snapshot", "source")])


def carry_over(allf, prior, day):
    """טבלה שלא נקלטה בריצה הזו (או שנקלטה עם פחות תשואות) אבל כבר נקלטה אחרי הסגירה של אותו יום מסחר — נשמרת,
    עם חותמת הצילום המקורית שלה. בלי זה כל ריצה דורסת את קובץ היום במה שהצליחה לקלוט, וכשגלובס עונה לסירוגין
    נופלת בכל ריצה טבלה אחרת. צילום תוך-יומי (לפני MARKET_CLOSE) ושורות של יום אחר לא נשמרים לעולם כסגירה.
    מחזיר (הטבלה המאוחדת, רשימת המקורות שנשמרו מצילום קודם)."""
    if prior is None or not len(prior):
        return allf, []
    close = f"{day} {MARKET_CLOSE[0]:02d}:{MARKET_CLOSE[1]:02d}"
    prior = prior[(prior["date"].astype(str) == day) & (prior["snapshot"].astype(str) >= close)]
    new_filled, old_filled = filled_by_source(allf), filled_by_source(prior)
    carried = sorted(src for src, n in old_filled.items() if n > new_filled.get(src, 0))
    if not carried:
        return allf, []
    kept = allf[~allf["source"].isin(carried)]
    return pd.concat([kept, prior[prior["source"].isin(carried)]], ignore_index=True), carried


def open_problems(allf, prev_filled, required):
    """מה עדיין חסר ביום אחרי כל המסלולים (דף, JSON, צילום קודם של אותו יום) — אלה הסיבות לסימון היום כחלקי."""
    filled = filled_by_source(allf)
    out = []
    for name in required:
        n = filled.get(name, 0)
        if n == 0:
            out.append(f"{name}: לא התקבלה טבלה עם תשואות")
        elif n < int(prev_filled.get(name, 0) * MIN_SHARE):
            out.append(f"{name}: נקלטו רק {n} תשואות, לעומת {prev_filled[name]} ביום המסחר הקודם")
    return out


def fetch_json(ctx, name, day):
    """טבלה מה-handler של גלובס (JSON) — למק"מ. מחזיר DataFrame באותן עמודות של הטבלאות הרגילות."""
    mode, ref = JSON_PAGES[name]
    secs = securities(post_handler(ctx, mode, ref))
    rows = []
    for sc in secs:
        row = {out: sc.get(k) for k, out in JSON_FIELDS.items()}
        row["name"] = re.sub(r"\s+", " ", str(row.get("name") or "")).strip()
        lt = str(row.get("last_trade_time") or "")
        row["last_trade_time"] = lt[11:16] if len(lt) >= 16 else lt
        try: row["volume_k_nis"] = round(float(row.pop("volume_nis")) / 1000, 1)
        except (TypeError, ValueError): row["volume_k_nis"] = None; row.pop("volume_nis", None)
        try:
            d = int(float(row.pop("days_to_redemption")))
            row["maturity"] = (datetime.strptime(day, "%Y-%m-%d") + timedelta(days=d)).strftime("%Y-%m-%d")
        except (TypeError, ValueError): row.pop("days_to_redemption", None); row["maturity"] = None
        row["coupon"] = 0; row["adjusted_value"] = 100
        # גלובס מחזיר תשואה ומח"מ רק לחלק מהסדרות; מק"מ הוא אפס-קופון, ולכן השאר מחושבים מהמחיר ומיום הפדיון (רביעי הראשון בחודש)
        if row.get("maturity") in (None, "") : row["maturity"] = makam_maturity(row["name"], day)
        try:
            px = float(row.get("last_price")); mat = datetime.strptime(row["maturity"], "%Y-%m-%d").date()
            days = (mat - datetime.strptime(day, "%Y-%m-%d").date()).days - 1   # סליקה T+1
            if days > 0:
                if row.get("ytm_gross") in (None, ""):
                    row["ytm_gross"] = round(((100.0 / px) ** (365.0 / days) - 1) * 100, 4); row["ytm_net"] = None
                if row.get("duration") in (None, ""): row["duration"] = round(days / 365.0, 2)
        except (TypeError, ValueError):
            pass
        rows.append(row)
    return pd.DataFrame(rows)


def save_debug(page, dbg, name):
    dbg.mkdir(parents=True, exist_ok=True)
    try:
        (dbg / f"{name}.html").write_text(page.content(), encoding="utf-8")
        page.screenshot(path=str(dbg / f"{name}.png"), full_page=False)
    except Exception:
        pass


def to_num(x):
    s = str(x).replace(",", "").replace("%", "").strip()
    return float(s) if re.fullmatch(r"-?\d+(\.\d+)?", s) else None


def to_date(x):
    s = str(x).strip()
    m = re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", s)
    if not m:
        return None if s in ("", "nan") else s
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    y = y + 2000 if y < 100 else y
    return f"{y:04d}-{mo:02d}-{d:02d}"


def normalize(allf, day, now):
    for c in NUMERIC:
        if c in allf.columns:
            allf[c] = allf[c].map(to_num)
    if "maturity" in allf.columns:
        allf["maturity"] = allf["maturity"].map(to_date)
    if "security_id" in allf.columns:
        allf["security_id"] = allf["security_id"].astype(str).str.extract(r"(\d+)", expand=False)
    allf.insert(0, "snapshot", now.strftime("%Y-%m-%d %H:%M"))
    allf.insert(0, "date", day)
    return allf[[c for c in FIRST if c in allf.columns] + [c for c in allf.columns if c not in FIRST]]


def signature(df):
    """מחיר ומחזור בלבד: ביום בלי מסחר הם לא זזים, גם אם האתר מחשב מחדש תשואה לפי התאריך."""
    keys = []
    for _, r in df.iterrows():
        vals = []
        for c in ("source", "security_id", "name", "last_price", "volume_k_nis"):
            v = r.get(c, "")
            try:
                v = f"{float(v):.4f}"
            except (TypeError, ValueError):
                v = "" if pd.isna(v) else str(v)
            vals.append(v)
        keys.append("|".join(vals))
    return "\n".join(sorted(keys))


def save_outputs(allf, out, day, problems, xlsx=False):
    daily = out / "daily" / day[:4] / f"{day}.csv"
    daily.parent.mkdir(parents=True, exist_ok=True)
    allf.to_csv(daily, index=False, encoding="utf-8-sig")
    allf.to_csv(out / "latest.csv", index=False, encoding="utf-8-sig")
    hist = out / "history" / f"{day[:4]}.csv"
    hist.parent.mkdir(parents=True, exist_ok=True)
    h = allf
    if hist.exists():
        h = pd.concat([pd.read_csv(hist, dtype=str, encoding="utf-8-sig"), allf], ignore_index=True)
        h = h.drop_duplicates(subset=[c for c in KEY if c in h.columns], keep="last")
    h.to_csv(hist, index=False, encoding="utf-8-sig")
    if xlsx:
        allf.to_excel(daily.with_suffix(".xlsx"), index=False)
    partial = daily.with_suffix(".partial")
    if problems:
        partial.write_text("\n".join(problems), encoding="utf-8")
    elif partial.exists():
        partial.unlink()
    return daily


MARKET_OPEN = (9, 0)     # עד פתיחת המסחר האתרים עדיין מציגים את שערי הסגירה של יום המסחר הקודם
MARKET_CLOSE = (17, 30)  # אחרי השעה הזו השערים הם שערי סגירה של היום


def trade_day(now):
    """יום המסחר שאליו שייך צילום שנלקח ב-now (שעון ישראל).

    לפני פתיחת המסחר (09:00) הדפים מציגים את סגירת יום המסחר הקודם, ולכן ריצה שהתעכבה
    אחרי חצות — גם ב-12 שעות, כפי שקורה בתור של GitHub — מתוארכת ליום המסחר הקודם (ב'–ו').
    """
    d = now.date()
    if (now.hour, now.minute) < MARKET_OPEN:
        d -= timedelta(days=1)
        while d.weekday() >= 5:  # שבת/ראשון → יום שישי
            d -= timedelta(days=1)
    return d.strftime("%Y-%m-%d")


def market_open_now(now):
    """True בזמן המסחר (09:00–17:30 שעון ישראל, ב'–ו') — הצילום יהיה תוך-יומי ולא סגירה."""
    return now.weekday() < 5 and MARKET_OPEN <= (now.hour, now.minute) < MARKET_CLOSE


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="data")
    ap.add_argument("--only", choices=list(PAGES) + list(JSON_PAGES))
    ap.add_argument("--show", action="store_true")
    ap.add_argument("--url", help="כתובת מלאה לבדיקה בודדת")
    ap.add_argument("--skip-if-exists", action="store_true")
    ap.add_argument("--day", help="תאריך יום המסחר לתיוג הצילום (YYYY-MM-DD) במקום החישוב האוטומטי — למשל שחזור סגירה של אתמול לפני פתיחת המסחר")
    ap.add_argument("--xlsx", action="store_true")
    ap.add_argument("--wait", type=int, default=75)
    ap.add_argument("--debug-dir", default="debug")
    args = ap.parse_args()
    test_mode = bool(args.only or args.url)

    now = datetime.now(TZ)
    if args.day:
        day = datetime.strptime(args.day, "%Y-%m-%d").strftime("%Y-%m-%d")
    else:
        day = trade_day(now)
    out = Path(args.out)
    daily = out / "daily" / day[:4] / f"{day}.csv"
    if args.skip_if_exists and not test_mode:
        if market_open_now(now):
            print(f"המסחר טרם נסגר ({now:%H:%M} שעון ישראל) — הצילום היה תוך-יומי; מדלג. הריצה הבאה תקלוט את הסגירה.")
            return 0
        if daily.exists() and not daily.with_suffix(".partial").exists():
            print(f"כבר נשמר היום: {daily}")
            return 0

    latest = out / "latest.csv"
    old = None
    if latest.exists() and not test_mode:
        try:
            old = pd.read_csv(latest, dtype=str, encoding="utf-8-sig")
        except Exception as e:
            print("אזהרה: לא נקרא latest.csv:", e)
    prev = filled_by_source(old)

    from playwright.sync_api import sync_playwright

    targets = {"custom": args.url} if args.url else {
        k: BASE + v + "?showAll=true" for k, v in PAGES.items() if not args.only or k == args.only}
    if args.only in JSON_PAGES: targets = {}
    dbg = Path(args.debug_dir)
    frames = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not args.show)
        ctx = browser.new_context(locale="he-IL", timezone_id="Asia/Jerusalem",
                                  viewport={"width": 1600, "height": 1000})
        page = ctx.new_page()
        for name, url in targets.items():
            need = int(prev.get(name, 0) * MIN_SHARE)
            df = None
            for attempt in (1, 2):
                print(f"[{name}] ניסיון {attempt}: {url}")
                try:
                    df = fetch(page, url, args.wait)
                except Exception as e:
                    print("   שגיאה:", e)
                    df = None
                n = count_filled(df)
                if n > 0 and n >= need:
                    break
            if n == 0 or n < need:
                save_debug(page, dbg, name)
                if name in MODES:      # הדף לא נתן טבלה מלאה — אותם נתונים ישירות מה-handler (JSON)
                    try:
                        alt = table_from_json(post_handler(ctx, MODES[name], url), name)
                    except Exception as e:
                        alt = None
                        print("   המסלול הישיר (JSON) נכשל:", e)
                    if count_filled(alt) > n:
                        df, n = alt, count_filled(alt)
                        print("   הדף לא נטען — נקלט במסלול הישיר (JSON)")
            if n == 0:
                print(f"   אזהרה: {name} — לא התקבלה טבלה עם תשואות" + (" (אופציונלי)" if name in OPTIONAL else ""))
                continue
            print(f"   {len(df)} שורות, {n} עם תשואה")
            df.insert(0, "source", name)
            frames.append(df)
        # טבלאות JSON (מק"מ)
        if not args.url:
            for name in JSON_PAGES:
                if args.only and args.only != name: continue
                try:
                    df = fetch_json(ctx, name, day); n = count_filled(df)
                    print(f"[{name}] handler JSON: {len(df)} שורות, {n} עם תשואה")
                    if n: df.insert(0, "source", name); frames.append(df)
                    else: print(f"   אזהרה: {name} — אין תשואות (אופציונלי)")
                except Exception as e:
                    print(f"   אזהרה: {name} — {e} (אופציונלי)")
        browser.close()

    if not frames:
        print("אף טבלה לא נקלטה")
        return 1

    allf = normalize(pd.concat(frames, ignore_index=True), day, now)
    required = [k for k in targets if k not in OPTIONAL]
    if not test_mode:      # טבלה שנפלה בריצה הזו אבל כבר נקלטה אחרי הסגירה של אותו יום — נשארת (ההיסטוריה ממוזגת לפי מפתח)
        hist = out / "history" / f"{day[:4]}.csv"
        prior = pd.read_csv(hist, dtype=str, encoding="utf-8-sig") if hist.exists() else None
        allf, carried = carry_over(allf, prior, day)
        for src in carried:
            print(f"אזהרה: {src} לא נקלט בריצה הזו — נשאר הצילום הקודם של אותו יום")
    problems = open_problems(allf, prev, required)
    if test_mode:
        dbg.mkdir(parents=True, exist_ok=True)
        allf.to_csv(dbg / "test.csv", index=False, encoding="utf-8-sig")
        print(f"מצב בדיקה: {len(allf)} שורות נשמרו ב-{dbg / 'test.csv'} (תיקיית הנתונים לא שונתה)")
        return 1 if problems else 0

    if old is not None and signature(old) == signature(allf):
        print("אין שינוי מול הקובץ האחרון (כנראה יום ללא מסחר) — לא נשמר דבר")
        return 1 if problems else 0

    daily = save_outputs(allf, out, day, problems, args.xlsx)
    print(f"נשמר: {daily} ({len(allf)} שורות)")
    for m in problems:
        print("אזהרה:", m)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
