#!/usr/bin/env python3
"""האם נתוני יום המסחר הצפוי שלמים במאגר (corp-market-data).

    python corp/day_status.py <data dir> <YYYY-MM-DD>

שורה אחת לפלט, וקוד יציאה:
    ok                    0   יש מרווחים ליום הזה, והיום לא מסומן כחלקי
    missing: <למה>        2   אין נתונים ליום הזה (התאריך האחרון במרווחים מוקדם יותר)
    partial: <מה חסר>     2   היום נקלט חלקית — קיים data/daily/<שנה>/<יום>.partial (fetch_market.py)

משמש את corp/sync_market_to_corp.sh. עד 3.12.2026 הסקריפט בדק רק את התאריך האחרון בקובץ המרווחים, ולכן יום שנקלט
בלי הממשלתי השקלי (2.12.2026) נחשב "קיים": לא הופעלה ריצה חוזרת ולא נשלחה התראה.
"""
import csv
import sys
from pathlib import Path


def day_status(data, expect: str) -> tuple[str, str]:
    data = Path(data)
    spreads = data / "spreads" / f"{expect[:4]}.csv"
    if not spreads.exists():        # יום המסחר הראשון בשנה, לפני שקובץ השנה נוצר: התאריך האחרון — מהקובץ השנתי האחרון שלפניו
        older = sorted(p for p in (data / "spreads").glob("[0-9][0-9][0-9][0-9].csv") if p.stem < expect[:4])
        spreads = older[-1] if older else spreads
    last = ""
    if spreads.exists():
        with spreads.open(encoding="utf-8-sig", newline="") as fh:
            last = max((r.get("date") or "" for r in csv.DictReader(fh)), default="")
    if last != expect:
        return "missing", f"התאריך האחרון במרווחים {last or 'אין'}"
    partial = data / "daily" / expect[:4] / f"{expect}.partial"
    if partial.exists():
        return "partial", "; ".join(x.strip() for x in partial.read_text(encoding="utf-8").splitlines() if x.strip())
    return "ok", ""


if __name__ == "__main__":
    status, why = day_status(sys.argv[1], sys.argv[2])
    print(status if status == "ok" else f"{status}: {why}")
    sys.exit(0 if status == "ok" else 2)
