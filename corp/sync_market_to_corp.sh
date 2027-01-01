#!/usr/bin/env bash
# מעתיק את נתוני השוק העדכניים מ-corp-market-data אל corp-data/03_Market/data (לשאילתת Power Query במאסטר החי)
# ובונה מחדש את קובץ הממשלתי corp-data/00_Gov/ממשלתי.xlsx.
# שימוש: bash corp/sync_market_to_corp.sh <corp-market-data dir> <work dir>
# יציאה: 0 = הקובץ מעודכן ליום המסחר הצפוי; 2 = נתוני יום המסחר הצפוי חסרים במאגר או נקלטו חלקית (נבנה מהנתונים האחרונים שיש)
# "שלם" נקבע ב-corp/day_status.py: יש מרווחים ליום הצפוי וגם אין לו סימון .partial. יום חלקי מטופל כמו יום חסר
# (ריצה חוזרת בערב, יציאה 2 בבוקר) — ב-2.12.2026 יום בלי הממשלתי השקלי נחשב "קיים" ושום דבר לא התריע.
#
# יום המסחר הצפוי: בערב (מ-12:00) — היום; בבוקר (עד 12:00) — יום המסחר הקודם (ריצת גיבוי של הבוקר).
# הריצה המתוזמנת של market-data ב-GitHub מתעכבת לפעמים בשעות (תור של GitHub) ומסתיימת אחרי 23:10 — לכן בערב,
# אם נתוני היום חסרים, הסקריפט מפעיל את הריצה בעצמו (workflow_dispatch) ומחכה לה (WAIT_MAX שניות, ברירת מחדל 35 דקות).
# בבוקר אין dispatch (fetch_market מתארך לפי השעה — משיכה בבוקר הייתה נרשמת על היום החדש); רק בנייה ממה שיש.
#
# מעבר שנה: קובץ המרווחים (data/spreads/<שנה>.csv) נבחר לפי שנת יום המסחר הצפוי, לא לפי שנת היום — בבוקר 1.1 היום הצפוי
# הוא 31.12 של השנה הקודמת. כשקובץ השנה החדשה עוד לא נוצר (הערב של יום המסחר הראשון בשנה, לפני ריצת market-data) הסקריפט
# לא נעצר: היום נחשב חסר (dispatch והמתנה בערב), ואם הנתונים לא הגיעו — בונה מהקובץ השנתי האחרון שקיים ויוצא 2.
# ב-1.1.2027 השנה נגזרה מהתאריך של היום: ריצת הבוקר חיפשה 2027.csv ויצאה "missing source files" אף שנתוני 31.12.2026 היו שלמים.
# SYNC_NOW="YYYY-MM-DD HH:MM" (שעון ישראל) — לבדיקות בלבד: מחליף את השעה הנוכחית בקביעת היום הצפוי.
set -euo pipefail
SRC=${1:-.}; WORK=${2:-/tmp/corp-data-sync}
REPO=yovav81/corp-market-data
NOW=${SYNC_NOW:-now}
TODAY=$(TZ=Asia/Jerusalem date -d "$NOW" +%F); HOUR=$(TZ=Asia/Jerusalem date -d "$NOW" +%-H)
prev_trading_day() {   # יום המסחר הקודם (הבורסה: שני–שישי)
  local d=$1 dow
  while :; do d=$(date -u -d "$d -1 day" +%F); dow=$(date -u -d "$d" +%u); [ "$dow" -ge 1 ] && [ "$dow" -le 5 ] && { echo "$d"; return; }; done
}
if [ "$HOUR" -ge 12 ]; then EXPECT=$TODAY; MODE=evening; else EXPECT=$(prev_trading_day "$TODAY"); MODE=morning; fi
YEAR=${EXPECT%%-*}   # שנת יום המסחר הצפוי (לא שנת היום)
cd "$SRC"; git pull -q --rebase || true
LAT=data/latest.csv
pick_sp() {   # קובץ המרווחים של שנת היום הצפוי; אם עוד לא נוצר — הקובץ השנתי האחרון שקיים (ריק אם אין אף קובץ)
  local f=data/spreads/$YEAR.csv g
  if [ ! -f "$f" ]; then f=""; for g in data/spreads/[0-9][0-9][0-9][0-9].csv; do if [ -f "$g" ]; then f=$g; fi; done; fi
  echo "$f"
}
SP=$(pick_sp)
[ -f "$LAT" ] && [ -n "$SP" ] || { echo "missing source files"; exit 2; }
last_date() { tail -n +2 "$SP" | cut -d, -f1 | sort | tail -1; }
day_state() { python3 corp/day_status.py data "$EXPECT" || true; }   # ok | missing: ... | partial: ...
LAST=$(last_date); STATE=$(day_state)
echo "spreads last date: $LAST (expected $EXPECT, $MODE, today $TODAY) — $STATE"

# --- ערב: נתוני היום חסרים → להפעיל את ריצת הנתונים ולחכות לה ---
if [ "$STATE" != ok ] && [ "$MODE" = evening ] && [ "${NO_DISPATCH:-0}" != 1 ]; then
  if gh api -X POST "repos/$REPO/actions/workflows/market-data.yml/dispatches" -f ref=main >/dev/null 2>&1; then
    echo "dispatched market-data ($(date -u +%H:%MZ)); waiting for $EXPECT data"
    DEADLINE=$(( $(date +%s) + ${WAIT_MAX:-2100} ))
    while [ "$(date +%s)" -lt "$DEADLINE" ]; do
      sleep 60; git pull -q --rebase || true; SP=$(pick_sp); LAST=$(last_date); STATE=$(day_state)
      if [ "$STATE" = ok ]; then echo "today's data arrived ($(date -u +%H:%MZ))"; break; fi
      # הריצה הסתיימה בלי לשמור יום חדש (יום ללא מסחר / כשל) — אין טעם להמשיך לחכות
      ST=$(gh api "repos/$REPO/actions/workflows/market-data.yml/runs?per_page=1" --jq '.workflow_runs[0] | "\(.status) \(.conclusion)"' 2>/dev/null || echo "")
      case "$ST" in "completed failure"*|"completed cancelled"*) echo "market-data run ended: $ST"; break;; esac
    done
    [ "$STATE" = ok ] || echo "waited; latest data still $LAST — $STATE"
  else
    echo "dispatch failed (gh not available or no permission) — building from existing data"
  fi
fi

REMOTE=$(git remote get-url origin | sed 's#corp-market-data#corp-data#')
# הורדה קלה של corp-data (12.12.2026): בלי תיקיות _archive ובלי תוכן היסטורי — שניות במקום כ-1GB. הסקריפט מריץ בסופו
# guard.py ensure (שלמות העותק + בלם commit); אם ההורדה נכשלת — עוצרים בלי לשמור דבר.
rm -rf "$WORK"
CORP_DATA_URL="$REMOTE" bash "$(dirname "$0")/clone_corp_data.sh" "$WORK" || { echo "sync: ההורדה של corp-data נכשלה — עוצר בלי לשמור"; exit 3; }
mkdir -p "$WORK/03_Market/data"
cp "$LAT" "$WORK/03_Market/data/daily_latest.csv"
cp "$SP" "$WORK/03_Market/data/spreads_$(basename "$SP")"   # spreads_<שנה>.csv — לפי הקובץ שנבחר בפועל
# כל קבצי הממשלתי (data/gov/*.csv) → 03_Market/data/gov_<שם>.csv — מקור ה-Power Query של קובץ הממשלתי v2
for f in data/gov/*.csv; do [ -f "$f" ] && cp "$f" "$WORK/03_Market/data/gov_$(basename "$f")"; done
# קובץ הממשלתי v2. הנתונים זורמים ב-Power Query מקבצי gov_*.csv; הקלטים הידניים של יובב עוברים (--settings).
# בנייה מחדש: (א) כשגרסת gov/VERSION שונה מ-00_Gov/_build/VERSION או כשהקובץ חסר; (ב) כל ערב, כל עוד אין סימון 00_Gov/_build/PQ_OK
#   (= יובב אישר שאקסל מרענן את השאילתות; עד אז הקובץ נבנה מחדש כמו v1 כדי שלא יקפא על ערכים סטטיים). הגרסה הקודמת → 00_Gov/_archive (רק בשינוי גרסה).
GOV="$WORK/00_Gov/ממשלתי.xlsx"; BUILD="$WORK/00_Gov/_build"; mkdir -p "$BUILD" "$WORK/00_Gov/_archive"
python3 -c "import pandas, numpy, openpyxl" 2>/dev/null || pip install -q --break-system-packages pandas numpy openpyxl 2>/dev/null || true
if [ -f data/gov/bonds_latest.csv ]; then
  # החלטות המודל עם ההגדרות של יובב מהחוברת (p_*, משקלי החלטה, תחזית לפי טווח, 'כלול בעקום?') — מקור "אתמול" בדשבורד
  if [ -f "$GOV" ]; then python3 gov/gov_decide.py data --settings "$GOV" >/dev/null 2>&1 && cp data/gov/decisions_latest.csv "$WORK/03_Market/data/gov_decisions_latest.csv" && cp data/gov/decisions_history.csv "$WORK/03_Market/data/gov_decisions_history.csv" || echo "אזהרה: decide עם הגדרות החוברת נכשל"; fi
  NEWVER=0; cmp -s gov/VERSION "$BUILD/VERSION" || NEWVER=1
  if [ ! -f "$GOV" ] || [ "$NEWVER" = 1 ] || [ ! -f "$BUILD/PQ_OK" ]; then
    [ "$NEWVER" = 1 ] && echo "בניית קובץ הממשלתי v$(cat gov/VERSION) (קודם: $(cat "$BUILD/VERSION" 2>/dev/null || echo 'אין'))" || echo "בנייה לילית (אין סימון PQ_OK — Power Query טרם אושר באקסל)"
    [ -f "$GOV" ] && [ "$NEWVER" = 1 ] && cp "$GOV" "$WORK/00_Gov/_archive/ממשלתי_לפני_v$(cat gov/VERSION)_$(TZ=Asia/Jerusalem date +%F).xlsx"
    if python3 gov/build_gov2.py data "$GOV.new" --settings "$GOV"; then
      mv -f "$GOV.new" "$GOV"
      cp gov/VERSION gov/build_gov2.py gov/build_gov.py gov/pq_gov.py gov/check_gov2.py gov/settings_default.json gov/gov_data.py gov/gov_decide.py gov/gov_history.py gov/gov_cpi.py gov/gov_foreign.py gov/gov_signals.py gov/README.md "$BUILD/"
    else echo "אזהרה: בניית קובץ הממשלתי v2 נכשלה — הקובץ הקודם נשאר"; rm -f "$GOV.new"; fi
  else echo "קובץ הממשלתי: גרסה $(cat gov/VERSION) מותקנת ו-PQ_OK קיים — הנתונים מתעדכנים דרך Power Query"; fi
fi
cd "$WORK"; git add 03_Market/data 00_Gov
if git diff --cached --quiet; then echo "no change"; else
  git -c user.name="market-bot" -c user.email="corp-bot@users.noreply.github.com" commit -qm "נתוני שוק וקובץ ממשלתי $LAST"
  for i in 1 2 3; do git push -q && break || { git pull -q --rebase; sleep 3; }; done
  echo "pushed market data $LAST"
fi
[ "$STATE" = ok ] || { echo "data for $EXPECT is not complete — $STATE"; exit 2; }
