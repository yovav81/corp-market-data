"""
maya_events.py — מועדי ריבית ופדיון שהבורסה פרסמה במאיה ("מועדים ותשלומים"), כבדיקה ללוחות הסילוקין.

למה: מ-9.12.2026 ביזפורטל חוסם את המשיכה האוטומטית, ולכן לוחות הסילוקין נשארים מהמשיכה האחרונה שהצליחה.
מאיה לא נותנת לוח מלא (רק תשלומים שכבר פורסמו, כ-3 חודשים קדימה, ופדיון סופי/כפוי), אבל זה מספיק כדי:
  1. לתפוס פדיון כפוי/מוקדם שהלוח הישן לא יודע עליו — הלוח מתקצר לאותו יום וכל היתרה נפדית בו;
  2. לעצור חישוב כשמאיה מפרסמת תשלום בטווח הקרוב שאינו בלוח (הלוח כבר לא נכון);
  3. לתת את יום האקס המדויק לתשלום הקרוב;
  4. לסמן ריבית דחויה.

פלט: data/short/maya_events.csv  (security_id, date, event, info, fetched_at)
מקור: maya.tase.co.il/api/v1/corporate-actions/events — אותה קריאה שדף "מועדים ותשלומים" במאיה עושה, בדפדפן רגיל.
הרצה: python short/maya_events.py data
"""
from __future__ import annotations
import datetime as dt, json, sys, time
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
COLS = ["security_id", "date", "event", "info", "fetched_at"]
HORIZON_DAYS = 90        # מאיה מפרסמת תשלומים כ-3 חודשים קדימה; בטווח הזה תשלום שאינו בלוח = הלוח לא נכון
MAX_AGE_DAYS = 3         # קובץ ישן מזה לא משמש לבדיקה
URL = "https://maya.tase.co.il/api/v1/corporate-actions/events"


# ---------- משיכה ----------
def fetch(sids, today: dt.date, sleep=0.6):
    sys.path.insert(0, str(ROOT / "maya"))
    from playwright.sync_api import sync_playwright
    from fetch import Maya
    rows, failed = [], 0
    with sync_playwright() as p:
        m = Maya(p)
        m.page.goto("https://maya.tase.co.il/he/corporate-actions", wait_until="domcontentloaded", timeout=60000)
        m.page.wait_for_timeout(5000)
        stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        for sid in sids:
            body = {"fromDate": today.isoformat(), "toDate": (today + dt.timedelta(days=365 * 10)).isoformat(), "securityId": int(sid)}
            res = m.page.evaluate("""async ([url, body]) => { const r = await fetch(url, {method:'POST',
                     headers:{'Content-Type':'application/json','Accept':'application/json'}, body: JSON.stringify(body)});
                     const t = await r.text(); return {status: r.status, text: t}; }""", [URL, body])
            try:
                if res["status"] != 200: raise ValueError(res["status"])
                for e in json.loads(res["text"]):
                    rows.append({"security_id": int(sid), "date": str(e.get("date", ""))[:10], "event": e.get("eventName"),
                                 "info": e.get("moreInfo"), "fetched_at": stamp})
                rows.append({"security_id": int(sid), "date": "", "event": "", "info": "", "fetched_at": stamp})  # נבדק, גם בלי אירועים
            except Exception as e:
                failed += 1
                print(f"  {sid}: {res.get('status')} {str(res.get('text'))[:80]!r}", flush=True)
            time.sleep(sleep)
        m.b.close()
    return rows, failed


def main(data="data"):
    sd = Path(data) / "short"
    today = dt.date.today()
    terms = pd.read_csv(sd / "bond_terms.csv", encoding="utf-8-sig")
    sids = sorted(pd.to_numeric(terms["security_id"], errors="coerce").dropna().astype(int).unique())
    rows, failed = fetch(sids, today)
    checked = len({r["security_id"] for r in rows})
    print(f"מאיה: {checked} סדרות נבדקו, {failed} נכשלו, {sum(1 for r in rows if r['event'])} אירועים")
    if checked == 0:
        print("::warning::short/maya_events: כל הבדיקות מול מאיה נכשלו; הקובץ הקודם נשאר")
        sys.exit(1)
    out = pd.DataFrame(rows, columns=COLS)
    out.to_csv(sd / "maya_events.csv", index=False, encoding="utf-8-sig")


# ---------- שימוש בחישוב ----------
def load(sd: Path, today: dt.date) -> dict:
    """sid -> רשימת (date, event, info). ריק אם אין קובץ או שהוא ישן. סדרה שנבדקה בלי אירועים מקבלת רשימה ריקה."""
    p = Path(sd) / "maya_events.csv"
    if not p.exists(): return {}
    df = pd.read_csv(p, encoding="utf-8-sig", dtype={"info": str, "event": str})
    if df.empty: return {}
    stamp = pd.to_datetime(df["fetched_at"], errors="coerce").max()
    if pd.isna(stamp) or (today - stamp.date()).days > MAX_AGE_DAYS:
        print(f"::warning::maya_events.csv ישן ({stamp}) — לא משמש לבדיקת הלוחות")
        return {}
    out = {}
    for _, r in df.iterrows():
        sid = int(r["security_id"]); out.setdefault(sid, [])
        d = pd.to_datetime(r["date"], errors="coerce")
        if pd.isna(d) or not isinstance(r["event"], str) or not r["event"]: continue
        out[sid].append((d.date(), r["event"].strip(), r["info"] if isinstance(r["info"], str) else ""))
    return out


def is_pay(ev: str) -> bool:
    return ev.startswith("יום תשלום") or ev.startswith("יום אקס והקצאה")


def is_ex(ev: str) -> bool:
    return ev.startswith("יום אקס -")       # "יום אקס והקצאה" = יום התשלום עצמו (פדיון סופי), לא יום האקס


def reconcile(rows: list[dict], events: list[tuple] | None, today: dt.date, horizon=HORIZON_DAYS):
    """rows: לוח הסילוקין (pay_date כ-date, principal_amt, interest_amt). events: מ-load() לסדרה, או None אם לא נבדקה.
    מחזיר (rows, next_ex או None, flags, block). block = סיבה לא לחשב (הלוח לא תואם את מה שמאיה פרסמה)."""
    if events is None:
        return rows, None, [], None
    flags = []
    num = lambda v: 0.0 if v is None or v != v else float(v)
    pays = sorted({d for d, ev, _ in events if is_pay(ev) and d >= today})
    forced = sorted({d for d, ev, _ in events if "פדיון כפוי" in ev and d >= today})
    if forced:
        fd = forced[0]
        on = [r for r in rows if r["pay_date"] == fd]
        if not on:
            return rows, None, flags, f"מאיה: פדיון כפוי ב-{fd:%d.%m.%Y} שאינו בלוח"
        rest = sum(num(r["principal_amt"]) for r in rows if r["pay_date"] >= fd)
        rows = [r for r in rows if r["pay_date"] < fd] + [dict(on[0], principal_amt=rest)]
        flags.append(f"פדיון כפוי ב-{fd:%d.%m.%Y} (מאיה) — כל היתרה נפדית בו")
    dates = {r["pay_date"] for r in rows}
    last = max(dates) if dates else None
    lim = today + dt.timedelta(days=horizon)
    extra = [d for d in pays if d <= lim and d not in dates and (last is None or d <= last)]
    if extra:
        return rows, None, flags, f"מאיה: תשלום ב-{extra[0]:%d.%m.%Y} שאינו בלוח"
    soon = [d for d in sorted(dates) if today <= d <= today + dt.timedelta(days=45) and d not in pays]
    if soon:
        flags.append(f"תשלום ב-{soon[0]:%d.%m.%Y} עוד לא פורסם במאיה")
    if any("דחוי" in (info or "") for _, _, info in events):
        flags.append("ריבית דחויה (מאיה)")
    nxt = min((d for d in dates if d >= today), default=None)
    next_ex = None
    final_day = any(d == nxt and (ev.startswith("יום אקס והקצאה") or "כפוי" in ev) for d, ev, _ in events)
    if nxt and nxt in pays and not final_day:     # ביום פדיון סופי/כפוי האקס הוא יום התשלום עצמו — נשאר ברירת המחדל
        exs = [d for d, ev, _ in events if is_ex(ev) and d <= nxt]
        next_ex = max(exs) if exs else None
    return rows, next_ex, flags, None


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "data")
