#!/usr/bin/env bash
# clone_corp_data.sh — ההורדה התקנית של corp-data לריצות המתוזמנות ולסשנים בענן (מ-12.12.2026).
#
#   bash /home/claude/cmd/corp/clone_corp_data.sh <dest>            # למשל /home/claude/cd
#   bash /home/claude/cmd/corp/clone_corp_data.sh <dest> --full     # עותק מלא כולל _archive (נדיר; כבד — כ-1GB)
#
# למה: ב-7.12.2026 `git clone` מלא (כ-1GB, 91% ממנו עותקי `_archive`) נקטע באמצע, הריצה עבדה על עותק חלקי
# ומחקה 676 קבצים (commit a93cb288). ההורדה כאן קלה פי 10 ונמשכת שניות:
#   • partial clone (--filter=blob:none): כל ההיסטוריה (commits) זמינה, תוכן קבצים יורד רק כשצריך אותו;
#   • sparse checkout בלי תיקיות `_archive`: הקבצים הישנים נשארים במאגר ובאינדקס, אבל לא יורדים לדיסק.
# אחרי ההורדה רץ `guard.py ensure` (שלמות העותק + בלם ה-commit).
#
# מה חשוב לדעת כשעובדים על עותק כזה:
#   • תיקיות `_archive` ריקות/חסרות בדיסק — זה תקין. לא יוצרים מחדש קבצים ״חסרים״ ולא קובעים שם גרסה לפי `ls`.
#   • ארכוב גרסת מודל: `python3 <dest>/00_Master/_build/gitutil.py archive <model.xlsx>` (מעביר ל-vN הבא) או
#     `... gitutil.py archive-copy <model.xlsx>` (מעתיק עם תאריך). לקרוא גרסה ישנה: `... gitutil.py get-archive <path>`
#     / `last-archive <issuer_dir>`; רשימה: `... gitutil.py list-archive <issuer_dir>`.
#   • commit רק דרך `python3 <dest>/00_Master/_build/guard.py commit <dest> -m "..."` (מוסיף גם קבצים חדשים תחת
#     `_archive`). `git add -A` רגיל יסרב להוסיף קובץ תחת `_archive` (צריך `git add --sparse`).
#   • לא להריץ פקודות שקוראות את כל ההיסטוריה עם תוכן (`git log -p`, `git ls-tree -l`, `git diff -M` על קומיטים ישנים) —
#     הן יורידו מאות MB.
set -euo pipefail

DEST="${1:?usage: clone_corp_data.sh <dest> [--full]}"
MODE="${2:-}"
URL="${CORP_DATA_URL:-https://github.com/yovav81/corp-data}"
BRANCH="${CORP_DATA_BRANCH:-main}"

if [ -e "$DEST" ]; then
  if git -C "$DEST" rev-parse -q --verify HEAD >/dev/null 2>&1 && [ -f "$DEST/00_Master/_build/guard.py" ]; then
    echo "clone_corp_data: $DEST כבר קיים — מעדכן (fetch) ובודק שלמות"
    git -C "$DEST" fetch -q origin "$BRANCH" || echo "clone_corp_data: (אזהרה) fetch נכשל — ממשיך עם העותק הקיים"
    python3 "$DEST/00_Master/_build/guard.py" ensure "$DEST"
    exit $?
  fi
  if [ -n "$(ls -A "$DEST" 2>/dev/null)" ]; then
    BAD="${DEST%/}.broken.$(date +%s)"
    echo "clone_corp_data: $DEST קיים אבל אינו עותק תקין — מועבר ל-$BAD ומוריד מחדש"
    mv "$DEST" "$BAD"
  else
    rmdir "$DEST" 2>/dev/null || true
  fi
fi

clone_light() {
  git clone -q --filter=blob:none --no-checkout "$URL" "$DEST" || return 1
  git -C "$DEST" sparse-checkout set --no-cone '/*' '!_archive/' || return 1
  git -C "$DEST" checkout -q "$BRANCH" || return 1
}

clone_full() {
  git clone -q "$URL" "$DEST"
}

if [ "$MODE" = "--full" ]; then
  echo "clone_corp_data: עותק מלא (כולל _archive) — כבד, להריץ עם timeout של 10 דקות לפחות"
  clone_full
else
  if ! clone_light; then
    echo "clone_corp_data: ההורדה הקלה נכשלה — מנסה פעם נוספת"
    rm -rf "$DEST"
    sleep 5
    if ! clone_light; then
      echo "clone_corp_data: ההורדה הקלה נכשלה פעמיים. לא להמשיך על תיקייה חלקית; לנסות שוב, או --full עם timeout של 10 דקות." >&2
      rm -rf "$DEST"
      exit 4
    fi
  fi
fi

git -C "$DEST" config core.quotepath false
if [ ! -f "$DEST/00_Master/_build/guard.py" ]; then
  echo "clone_corp_data: guard.py חסר בעותק — ההורדה לא שלמה. למחוק את $DEST ולהריץ שוב." >&2
  exit 4
fi
python3 "$DEST/00_Master/_build/guard.py" ensure "$DEST"
N_DISK=$(git -C "$DEST" ls-files -t | grep -vc '^S' || true)
N_SKIP=$(git -C "$DEST" ls-files -t | grep -c '^S' || true)
echo "clone_corp_data: OK — $DEST | $(git -C "$DEST" log -1 --format='%h %cd' --date=format:'%Y-%m-%d %H:%M') | בדיסק $N_DISK קבצים, לא ירדו (ארכיון) $N_SKIP"
