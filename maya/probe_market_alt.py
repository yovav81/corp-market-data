#!/usr/bin/env python3
"""TEMPORARY probe (throwaway branch only, 2026-12-03): two Globes bond tables return no yields.

1. Loads the two broken pages and one working page with Playwright and records what the page asks the
   quotes handler for and what comes back.
2. Calls the handler directly with candidate modes.
3. Lists handler mode names found in the page scripts.
4. Fetches Bizportal pages for the missing bonds (same plain-HTTP route short/schedules.py already uses).
Everything is written to the output folder; nothing in data/ is touched.
"""
import json
import re
import sys
import time
import urllib.request
from pathlib import Path

out = Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out")
out.mkdir(parents=True, exist_ok=True)
LOG = []


def P(*a):
    s = " ".join(str(x) for x in a)
    print(s, flush=True)
    LOG.append(s)


BASE = "https://www.globes.co.il/portal/quotes/"
HANDLER = "https://www.globes.co.il/portal/Handlers/GTOQuotes2022.ashx"
PAGES = {
    "gov_cpi": "cpi-linked-government-bonds",                 # control: works
    "gov_unlinked_fixed": "unlinked-fixed-rate-government-bonds",
    "corp_fx": "currency-linked-corporate-bonds",
}
MODES = ["cpiLinkedGovernmentBonds", "unlinkedFixedRateGovernmentBonds", "currencyLinkedCorporateBonds",
         "unlinkedCorporateBonds", "cpiLinkedCorporateBonds", "unlinkedFloatingRateGovernmentBonds",
         "shortTermTreasuryBills", "unlinkedShortGovernmentBonds", "governmentBonds", "fixedRateGovernmentBonds",
         "unlinkedGovernmentBonds", "currencyLinkedBonds", "dollarLinkedCorporateBonds", "foreignCurrencyLinkedCorporateBonds"]
COUNT_JS = """() => [...document.querySelectorAll('table')].map(t => ({rows: t.querySelectorAll('tr').length,
  head: (t.querySelector('tr') || {innerText: ''}).innerText.replace(/\\s+/g, ' ').slice(0, 200),
  second: ((t.querySelectorAll('tr')[1]) || {innerText: ''}).innerText.replace(/\\s+/g, ' ').slice(0, 200)}))"""


def handler_post(ctx, mode, ref):
    r = ctx.request.post(HANDLER, form={"sortby": "HebName", "direction": "asc", "showAll": "true", "searchValue": "", "mode": mode,
                                        "groupType": "", "isMobile": "", "gls": "", "feeder": "0", "test": ""},
                         headers={"X-Requested-With": "XMLHttpRequest", "Referer": ref}, timeout=60000)
    body = r.text()
    n, keys, sample, filled = None, None, None, None
    try:
        js = json.loads(body)
        secs = js.get("Table", {}).get("Security", []) if isinstance(js, dict) else []
        if isinstance(secs, dict):
            secs = [secs]
        n = len(secs)
        if secs:
            keys = sorted(secs[0].keys())
            sample = {k: secs[0].get(k) for k in ("-Key", "HebName", "Rate", "GrossYieldToMaturity", "GrossDuration", "DaysToRedemption", "LastDealTime")}
            filled = sum(1 for s in secs if s.get("GrossYieldToMaturity") not in (None, ""))
    except Exception as e:
        sample = f"not JSON: {e}"
    return {"mode": mode, "status": r.status, "len": len(body), "rows": n, "filled_ytm": filled, "keys": keys, "sample": sample, "head": body[:300]}


def part_globes():
    from playwright.sync_api import sync_playwright
    res = {"pages": {}, "handler": [], "modes_in_js": []}
    with sync_playwright() as p:
        b = p.chromium.launch(headless=True)
        ctx = b.new_context(locale="he-IL", timezone_id="Asia/Jerusalem", viewport={"width": 1600, "height": 1000})
        scripts = set()
        for name, slug in PAGES.items():
            page = ctx.new_page()
            seen = []

            def on_resp(resp, seen=seen):
                u = resp.url
                if ".ashx" in u or "/Handlers/" in u or "/api/" in u.lower():
                    try:
                        body = resp.text()
                    except Exception as e:
                        body = f"<<no body: {e}>>"
                    seen.append({"url": u[:300], "status": resp.status, "method": resp.request.method,
                                 "post": (resp.request.post_data or "")[:400], "len": len(body), "head": body[:400]})
            page.on("response", on_resp)
            failed = []
            page.on("requestfailed", lambda rq, failed=failed: failed.append({"url": rq.url[:200], "err": str(rq.failure)[:200]}))
            t0 = time.time()
            err = None
            try:
                page.goto(BASE + slug + "?showAll=true", wait_until="domcontentloaded", timeout=60000)
            except Exception as e:
                err = str(e)[:300]
            time.sleep(30)
            try:
                tables = page.evaluate(COUNT_JS)
            except Exception as e:
                tables = f"evaluate failed: {e}"
            try:
                for s in page.evaluate("() => [...document.scripts].map(s => s.src).filter(Boolean)"):
                    scripts.add(s)
                (out / f"globes_{name}.html").write_text(page.content(), encoding="utf-8")
                page.screenshot(path=str(out / f"globes_{name}.png"), full_page=False)
            except Exception as e:
                P(name, "save failed", e)
            res["pages"][name] = {"goto_error": err, "seconds": round(time.time() - t0, 1), "tables": tables,
                                  "handler_calls": seen, "failed_requests": [f for f in failed if "globes" in f["url"]][:20]}
            P(f"[page {name}] goto_error={err} tables={json.dumps(tables, ensure_ascii=False)[:500]}")
            for s in seen:
                P(f"   handler call: {s['method']} {s['status']} len={s['len']} post={s['post'][:200]} head={s['head'][:160]!r}")
            page.close()
        for mode in MODES:
            try:
                r = handler_post(ctx, mode, BASE + "unlinked-fixed-rate-government-bonds")
            except Exception as e:
                r = {"mode": mode, "error": str(e)[:300]}
            res["handler"].append(r)
            P(f"[handler {mode}] " + json.dumps({k: r.get(k) for k in ("status", "len", "rows", "filled_ytm", "sample", "error")}, ensure_ascii=False)[:400])
        found = set()
        for s in sorted(scripts):
            if "globes" not in s:
                continue
            try:
                js = ctx.request.get(s, timeout=30000).text()
            except Exception:
                continue
            for m in re.findall(r"""mode["']?\s*[:=]\s*["']([A-Za-z0-9_]{4,60})["']""", js):
                found.add(m)
            for m in re.findall(r"""["']([a-z][A-Za-z]{3,50}(?:Bonds|Bills))["']""", js):
                found.add(m)
        res["modes_in_js"] = sorted(found)
        res["scripts"] = sorted(scripts)[:80]
        P("[modes in js]", sorted(found))
        b.close()
    (out / "globes.json").write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")


UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124 Safari/537.36",
      "Accept-Language": "he-IL,he;q=0.9,en;q=0.8"}
GOV = {1241991: "ממשל שקלית 0530", 1233782: "ממשל שקלית 0731", 1150879: "ממשל שקלית 0928", 1180660: "ממשל שקלית 0432",
       1184076: "ממשל שקלית 1152", 1166180: "ממשל שקלית 0537", 1194802: "ממשל שקלית 0229", 1202332: "ממשל שקלית 0335",
       1203579: "ממשל שקלית 0927", 1212893: "ממשל שקלית 0829", 1226240: "ממשל שקלית 0728", 1227784: "ממשל שקלית 1035",
       1139344: "ממשל שקלית 0327", 1160985: "ממשל שקלית 0330", 1140193: "ממשל שקלית 0347", 1125400: "ממשל שקלית 0142"}
FX = {1178250: "אלביט מע' אגח ג", 1178268: "אלביט מע' אגח ד", 6270193: "דלתא גליל אגח ו", 1229442: "חלל תקש אגח כ",
      1184167: "יו.אמ.איץ' אגחא", 1225739: "יו.אמ.איץ' אגחב", 2320224: "ישראמקו אגח ב", 1231828: "נאוויטס אגח ח",
      1208495: "סאמיט אגח יג", 1178144: "רציו מימון אגחד", 1155951: "שמוס אגח א", 1141332: "תמר פטרו אגח א"}
BIZ = ["https://www.bizportal.co.il/bonds/quote/bondsdata/{sid}", "https://www.bizportal.co.il/bonds/quote/generalview/{sid}"]
WORDS = ["תשואה ברוטו", "תשואה לפדיון", "תשואה נטו", "מח\"מ", "מח״מ", "שער אחרון", "שער", "ערך מתואם", "מחזור", "שינוי", "נכון ל", "תאריך פדיון", "שיעור ריבית"]


def http_get(url, timeout=45):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.status, r.read().decode("utf-8", errors="replace")


def part_bizportal():
    from bs4 import BeautifulSoup
    (out / "biz").mkdir(exist_ok=True)
    summary = {}
    full_html_for = {1160985, 1241991, 1178250, 6270193}
    for sid, name in {**GOV, **FX}.items():
        summary[sid] = {"name": name}
        for tpl in BIZ:
            kind = tpl.rsplit("/", 2)[1]
            url = tpl.format(sid=sid)
            try:
                st, html = http_get(url)
            except Exception as e:
                summary[sid][kind] = {"error": str(e)[:200]}
                P(f"[biz {sid} {kind}] ERROR {e}")
                continue
            text = re.sub(r"\s+", " ", BeautifulSoup(html, "lxml").get_text(" ", strip=True))
            snip = {}
            for w in WORDS:
                i = text.find(w)
                if i >= 0:
                    snip[w] = text[i:i + 70]
            summary[sid][kind] = {"status": st, "len": len(html), "snips": snip}
            (out / "biz" / f"{sid}_{kind}.txt").write_text(text[:30000], encoding="utf-8")
            if sid in full_html_for:
                (out / "biz" / f"{sid}_{kind}.html").write_text(html, encoding="utf-8")
            P(f"[biz {sid} {name} {kind}] status={st} len={len(html)} " + json.dumps(snip, ensure_ascii=False)[:420])
            time.sleep(0.6)
    (out / "bizportal.json").write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")


def part_dump_json():
    """Round 2: full handler JSON for the small tables, to pin down the field mapping."""
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch(headless=True)
        ctx = b.new_context(locale="he-IL", timezone_id="Asia/Jerusalem")
        for mode in ("unlinkedFixedRateGovernmentBonds", "currencyLinkedCorporateBonds", "cpiLinkedGovernmentBonds",
                     "unlinkedFloatingRateGovernmentBonds", "shortTermTreasuryBills"):
            for attempt in (1, 2):
                try:
                    r = ctx.request.post(HANDLER, form={"sortby": "HebName", "direction": "asc", "showAll": "true", "searchValue": "", "mode": mode,
                                                        "groupType": "", "isMobile": "", "gls": "", "feeder": "0", "test": ""},
                                         headers={"X-Requested-With": "XMLHttpRequest", "Referer": BASE + "unlinked-fixed-rate-government-bonds"}, timeout=60000)
                    body = r.text()
                    (out / f"json_{mode}.json").write_text(body, encoding="utf-8")
                    P(f"[dump {mode}] attempt {attempt} status={r.status} len={len(body)}")
                    break
                except Exception as e:
                    P(f"[dump {mode}] attempt {attempt} ERROR {e!r}")
        b.close()


if __name__ == "__main__":
    for part in (part_dump_json,):
        try:
            part()
        except Exception as e:
            P(f"PART {part.__name__} FAILED: {e!r}")
    (out / "log.txt").write_text("\n".join(LOG), encoding="utf-8")
