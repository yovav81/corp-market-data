# CORP daily run — runbook for Claude's scheduled task (17:57 Israel time, cloud only)

Goal: every evening, pick up the reports the CORP issuers published on Maya since the last run, file them,
update the issuer Excel models (as drafts), rebuild the master, and send one Hebrew Telegram message.
**Days with nothing new (and no pending merge): send nothing.** Yovav's PC is NOT needed: the models live in the
private repo `yovav81/corp-data`, and his PC syncs with it on its own (`_sync/corp_sync.ps1`, see its README).

Standing rules (from the CORP project — `claude/CORP-principles.md`, `claude/CORP-process.md`):
- Models are built only from the company's own reports. Any non-report datum is marked with a URL.
  Never invent or estimate a number; derived figures are flagged as derived.
- Models stay **drafts** until Yovav approves. Never delete his files; before overwriting a model,
  copy the previous version to `<issuer>/_archive/` with `python3 cd/00_Master/_build/gitutil.py archive-copy <model.xlsx>`
  (it names the copy `<file>_<YYYY-MM-DD>.xlsx`, adding b, c… when that name is taken). The `_archive` folders are not on
  disk in the working copy, so never pick an archive name from `ls`, never `cp` over an existing name, and never edit or
  overwrite an existing archive file — the commit is blocked.
- **Never overwrite a change Yovav made by hand**: always start from the latest `corp-data` main, and if the push
  races with one of his, rebase and redo your edit on top of his version (step 6).
- All user-facing text in Hebrew.

Repos (clone both; if a clone or `gh api` call is refused, attach the repo with the add_repo tool —
owner `yovav81`, access `push` — and retry once):
- `yovav81/corp-market-data` → `/home/claude/cmd`: bot code `maya/`, master builder `corp/build_live.py` (+ `build_master.py`, `short_sheet.py`),
  sectors `corp/sectors.csv`, merge tool `corp/merge_xlsx.py`, spreads `data/spreads/<year>.csv`, workflows.
- `yovav81/corp-data` → `/home/claude/cd` (light copy made by `corp/clone_corp_data.sh` — full history, no `_archive` folders on disk): the CORP folder tree —
  `00_Master_LIVE.xlsx` (the single master — no `00_Master_vNN` versions since 29.10.2026), `00_Master/` (build scripts, `פרמטרים_רוחביים.xlsx`), `01_Template/`, `_archive/` (old versions — ignore), `02_Issuers/<corp_folder>/` (model `*.xlsx`, `_log/`, `_archive/`, `_build/`),
  `_sync/` (PC sync tool; conflict records in `_sync/conflicts/`). No report PDFs here.
Only REST `gh api` works for workflows (no GraphQL, no branch deletes, no artifact downloads) — bot results
travel through `maya-out/*` branches of corp-market-data; those are deleted by dispatching `maya-cleanup`.

```
git clone --depth 1 https://github.com/yovav81/corp-market-data /home/claude/cmd
bash /home/claude/cmd/corp/clone_corp_data.sh /home/claude/cd                # must end with "clone_corp_data: OK"
git -C /home/claude/cd config user.name "CORP bot"; git -C /home/claude/cd config user.email corp-bot@users.noreply.github.com
```

**How corp-data is downloaded (since 12.12.2026).** Never `git clone` corp-data directly, and ignore any older
instruction that says "full clone": a full copy is about 1 GB (91% of it old `_archive` versions) and gets cut off.
`clone_corp_data.sh` makes a light copy in seconds — the whole commit history is available, file contents are fetched
on demand, and the `_archive` folders are not written to disk (they stay in the repository and in git's index). It
finishes by running `guard.py ensure`. Consequences:
- Missing `_archive` folders are normal. To read an old version: `python3 cd/00_Master/_build/gitutil.py last-archive
  <issuer_dir>` or `... get-archive <path>` (prints a readable path); to list them: `... list-archive <issuer_dir>`.
- To archive a model before changing it: `... gitutil.py archive-copy <model.xlsx>` (copy, dated) or `... gitutil.py
  archive <model.xlsx>` (move to the next `_vN`). Both check git's index, so an existing name is never reused.
- Do not run history-wide content commands (`git log -p`, `git ls-tree -l`, `git diff -M` over old commits): in a light
  copy they download hundreds of MB.

**Working-copy integrity — mandatory in every run (added 12.12.2026).** On 7.12.2026 a scheduled run deleted 676
files from corp-data (commit a93cb288): the checkout of its `git clone` was cut off half-way, the run kept working
on the partial copy and saved with `git add -A`, so every file that had not been checked out was recorded as deleted.
- If the download is cut off or fails, do not work on that directory and do not delete `.git/index.lock` by hand —
  run `clone_corp_data.sh` again (it sets a broken directory aside and downloads afresh).
- The script ends with `guard.py ensure`, which completes an interrupted checkout from HEAD, installs the commit guard
  (a pre-commit hook), and reports any mass deletion in the history that is still not restored (if it does: make a
  separate restore commit and tell Yovav by Telegram). In a copy obtained any other way, run
  `python3 /home/claude/cd/00_Master/_build/guard.py ensure /home/claude/cd` yourself before touching anything.
- Commit only through `guard.py commit` (step 6) — never `git add -A` + `git commit` directly, never `--no-verify`.
- A blocked commit (`guard: ⛔`) almost always means a partial copy, not a real deletion: follow its message, do not
  work around it. A model folder, `_log` file or index that "does not exist" in corp-data is a sign of a partial
  copy — do not recreate it; run `guard.py ensure`. An intentional deletion of more than 5 files needs Yovav's
  explicit approval (`CORP_ALLOW_DELETE=<count>` + `[allow-mass-delete]` in the commit message).

## 0. Before any ID-targeted download (lesson 9.11.2026)
Local folder first — a deed / series terms may already be there. Before dispatching `mode=download` with `ids`:
1. grep the report id in `cd/02_Issuers/<corp_folder>/_log/maya_manifest.csv`;
2. list `_log/reports_index.csv` rows whose path has the same date (`YYYY-MM-DD_`) or `הצעת-מדף` / `שטר-נאמנות` + the series letter —
   the FINAL deed is usually an annex inside the offering report (ת022) of the series, not a separate ת128 (ת128 exists only since ~2020);
3. only then pull what is really absent. On 9.11.2026 four of the pulled documents (Mega Or ט׳, Summit יג׳, Ribua ט׳ ×2) were duplicates of local files.

## 1. Fetch new Maya reports
1. Dispatch: `gh api -X POST repos/yovav81/corp-market-data/actions/workflows/maya-watch.yml/dispatches -f ref=main`
   Find the run (`.../workflows/maya-watch.yml/runs?per_page=1`, created after the dispatch) and poll
   `.../actions/runs/<id>` every 20 s until `completed` (normally 3–6 min; give up after 30 min →
   Telegram "בדיקת מאיה נכשלה היום" and continue with step 2 only).
2. List branches `gh api repos/yovav81/corp-market-data/branches?per_page=100` → every `maya-out/watch-*`
   (today's plus any leftovers). For each: `git clone --depth 1 -b <branch> https://github.com/yovav81/corp-market-data <dir>`
   and read `summary.json`. `issuers[].kept` = new relevant reports; `dir` = folder with the files.

## 2. Merge Yovav's conflicting edits (every run, even with no new reports)
For each `cd/_sync/conflicts/*.json` with `"resolved": null` (the PC wrote it when a file changed both on the PC and
in the cloud; his version is at `local_copy`, the cloud version stayed at `path`):
1. `git -C cd cat-file blob <base_blob> > base.xlsx` (if `base_blob` is null, use the commit before the first
   cloud change of `path` after `time`: `git -C cd log --format=%H -- <path>`).
2. `python cmd/corp/merge_xlsx.py base.xlsx <cd/local_copy> <cd/path> merged.xlsx --report rep.json`
3. Recalc (`python /mnt/skills/public/xlsx/scripts/recalc.py merged.xlsx 180`, 0 errors) and check `בקרות`.
   OK → archive the current `path` (`python3 cd/00_Master/_build/gitutil.py archive-copy <path>`), replace `path` with merged.xlsx, log in the model's `יומן`.
   Conflicting cells keep the cloud value; list them. Not OK → leave both files, report "נדרשת בדיקה".
4. Set `"resolved"` in the json to `{"time": ..., "applied": N, "conflicts": [cells...], "result": "merged"|"review"}`.
   Do not delete the `_מקומי` copy (Yovav moves it to DELETE himself; the PC sync then removes it from the cloud).
If a model is a non-xlsx file (csv/py/md), merge by hand the same way (his lines win where the cloud did not touch them).

## 3. File the new reports
For each issuer with kept reports (`corp_folder` from summary.json):
1. `python cmd/maya/index_hashes.py cd/02_Issuers/<corp_folder>/_log/reports_index.csv > hashes.txt`
   (the PC writes that index: every file already in its דוחות folder, with md5).
2. `python cmd/maya/sort_to_corp.py <branch>/<dir> stg/<corp_folder> --existing hashes.txt` (CORP naming + folders).
3. Drop `*_שער-מגנא.htm` and `*_טקסט.txt` from `stg/<corp_folder>/דוחות` (low value; mark "לא נשמר" in the manifest).
4. Move `stg/<corp_folder>/דוחות` to `deliver_root/02_Issuers/<corp_folder>/דוחות`.
5. Append the manifest rows to `cd/02_Issuers/<corp_folder>/_log/maya_manifest.csv` and one row to
   `_log/updates.csv` (append, never rewrite history; keep the existing header/encoding: utf-8-sig).
Then push all issuers' files at once:
`python cmd/maya/push_deliver.py deliver_root https://github.com/yovav81/corp-data <YYYY-MM-DD>-<watch run id>`
The PC copies `deliver/*` into its דוחות folders when it is on and deletes the branches — never delete them here.
Keep `deliver_root` for step 4: the models are updated from these files.
**New issuer too (lesson 2026-11-05):** a new-issuer build must also run steps 3.1–3.5 and push to deliver/* —
Zorim, Reit 1, Sella, Azrieli and Gav-Yam were built from cloud files that never reached the PC (766 files re-delivered).
Check after the PC syncs: every `דוחות/...` row in `maya_manifest.csv` (except cover pages/txt) is in `reports_index.csv`.
Never write `reports_index.csv` from the cloud — only the PC writes it.

## 4. Update the issuer model (draft) in `cd/02_Issuers/<corp_folder>/`
Take the newest `CORP_<corp_folder>_*.xlsx` (not `_מקומי`; file-name rule from 15.12.2026: every debt model starts with `CORP_`, every equity model starts with `EQ_` and lives in the issuer's `EQ\` subfolder — the debt run never opens or changes `EQ_` files; a new model or a new period is saved as `CORP_<corp_folder>_<period>.xlsx`), archive a copy first (`gitutil.py archive-copy`). By report type:

| form / reason | what to update | how |
|---|---|---|
| ת125 / ד125 דירוג | `סדרות` rating cols (R/S…), `דירוג` sheet, `פרופיל` B44 events | read the rating PDF; per series rating + outlook + date; source note |
| ת126 מצבת התחייבויות | `סדרות` J (ע.נ. במחזור) per ISIN, notes; `חוב ונזילות` schedule if the model reads it | parse the htm table (cp1255) |
| ת077 מצבת בעלי עניין | `פרופיל` holdings block (row 55+) and B11 controller % | parse htm/pdf; exact % with report ref |
| ת020/ת022/ת128/ת026, הרחבת סדרה | `סדרות` nominal/terms notes (AG), `קובננטים` if new covenants | quote the document; mark drafts as drafts |
| ת930 דוח רבעוני/שנתי — **and any full periodic financial report in another form** (C001 10-Q / 10-K / 20-F, results release with full statements: `freshness.is_periodic(form, title)` in `cd/00_Master/_build/freshness.py`) | **Do NOT update the model in this run** (since 13.11.2026). Queue it for the roll task instead — see 4a. Still write the key figures to `פרופיל` B44 and log in `updates.csv` as today. | 4a below |
| מצגת / אחר / משפטי / מימון | `פרופיל` B44 events + `מקורות` | one line + source |

After any change: `python /mnt/skills/public/xlsx/scripts/recalc.py <model> 180` must report 0 errors, and
the `בקרות` sheet must have no critical failures. **If either fails, or a quarterly report cannot be
completed with confidence, do not overwrite the model** — keep the files filed and report
"נדרשת בדיקה" with the reason. Register every document in `מקורות` and log in `יומן`.

### 4a. Periodic report → roll queue (since 13.11.2026)
For each issuer with a periodic report in this run (period = `freshness.period_of(form, title)`):
0. If `freshness.looks_periodic_unparsed(form, title)` is True for any row (looks like a 10-Q/10-K/20-F/6-K/results/periodic report but no period could be parsed): do NOT skip silently — put "⚠️ דוח תקופתי לא זוהה: <issuer> — <title> (מאיה <id>)" in the Telegram and leave it for Yovav.
1. `python cd/00_Master/_build/roll_queue.py add cd/00_Master/roll_queue.csv '<json>'` FIRST, with
   `{"issuer_dir": "<corp_folder>", "issuer_id": ..., "period": ..., "kind": "Q" or "FY", "report_date": "YYYY-MM-DD", "form": ..., "maya_ids": "id1;id2", "rollq_branch": "rollq/<issuer_id>-<period>", "priority": 1 if the issuer has a series with a non-zero "משקל בתיק המודל" in cd/00_Master/recommended.csv (match column "מנפיק" to the model's issuer_name), else 2}`.
   (Do not read the master xlsx for the Watchlist — never open 00_Master_LIVE.xlsx with openpyxl.)
2. Then `python cmd/maya/rollq_push.py <dir with that report's files: the report + its attachments, and ת126 / presentation of the same day if any> <issuer_id> <period> https://github.com/yovav81/corp-data`. If the branch already exists (a correction for the same period, or `add` returned False), the script adds the new files on top — it never overwrites.
3. Commit `00_Master/roll_queue.csv` with the run's commit. The hourly roll task (`cd/00_Master/_build/ROLL_RUNBOOK.md`) updates the model.
Never delete `rollq/*` branches here.

## 5. Master
If any model changed, rebuild the single live master **in place** (never create `00_Master_vNN.xlsx`):
`python3 cd/00_Master/_build/build_live.py /home/claude/cd /home/claude/cmd --check`
It rebuilds `cd/00_Master_LIVE.xlsx` from all models in `cd/02_Issuers` + `cmd/data` (spreads, hist, short, factors),
adds the `בדיקות_לדוח_הבא` sheet, keeps Yovav's Watchlist / parameters / index overrides from the existing file,
and re-injects the three Power Query queries. `--check` recalcs a copy in LibreOffice and must report 0 errors
(needs `pandas openpyxl numpy` and `soffice`). Do not open or edit `00_Master_LIVE.xlsx` with openpyxl afterwards —
that would strip the queries; any change goes through the build scripts.

## 6. Commit and push corp-data
`python3 cd/00_Master/_build/guard.py commit /home/claude/cd -m "<Hebrew summary>" -m "<trailer lines>"` (it stages
everything like `add -A`, but refuses to commit more than 5 deletions or a file saved empty/half-written), then
`git -C cd push origin main`.
If the push is rejected (Yovav's PC pushed meanwhile — it syncs on every save and every 30 min):
1. `git -C cd fetch origin`; mine = `git -C cd diff --name-only origin/main...HEAD`, his = `git -C cd diff --name-only HEAD...origin/main`.
2. No common file → `git -C cd rebase origin/main` and push.
3. Common file(s) → copy all of *your* changed files to a temp dir, `git -C cd reset --hard origin/main`, copy back
   the files he did not touch, and **redo** your edit for each common file on top of his new version (re-run the
   step-4 update; for CSV logs re-append your rows). Commit, push. Never discard his commit.

## 7. Telegram (one message per run, only if something new or merged)
Dispatch `corp-notify` with input `text` (HTML). Link the updated model in GitHub:
`https://github.com/yovav81/corp-data/blob/main/<url-encoded path>`. Format:

```
<b>CORP אג״ח | דיווחים חדשים — 19.10.2026</b>

<b>ביג</b>
• 18.10 דוח רבעון 3/2026 — <a href="https://maya.tase.co.il/he/reports/NNN">מאיה</a>
• 18.10 מעלות: אישור דירוג ilAA- יציב
✅ <a href="https://github.com/yovav81/corp-data/blob/main/...">האקסל</a> עודכן (טיוטה): רבעון 3/2026, דירוג; בקרות תקינות
— או — ⚠️ נדרשת בדיקה: <סיבה>
📥 לדוח תקופתי: דוח <תקופה> נכנס לתור העדכון (העדכון והטבלה לפני/אחרי יגיעו בהודעה נפרדת)

🔀 מוזגו השינויים הידניים שלך ב-<קובץ>: N תאים; בהתנגשות (נשאר ערך הענן): A1, B7
📊 המאסטר עודכן: v20
💻 הקבצים יגיעו למחשב בסנכרון הבא שלו
```
Keep it short; company names in Hebrew; no local paths.

## 8. Clean up
Dispatch `maya-cleanup` (corp-market-data) with input `branches` = the `maya-out/watch-*` branches you filed
(space-separated). Leave any branch you could not process.
