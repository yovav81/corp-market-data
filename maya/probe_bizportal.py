"""Probe: why does bizportal.co.il answer 403 to short/schedules.py from GitHub runners (since 9.12.2026)?

Tries the same bond-data page three ways and records what comes back (status, server headers, a text snippet,
and whether short/schedules.parse() finds a schedule):
  1. urllib with the headers schedules.py uses today
  2. urllib with a fuller browser header set
  3. Playwright Chromium (same browser the market-data job already installs)
Output goes to the probe_out folder that maya-probe.yml publishes to a throwaway maya-out/probe-* branch.
"""
import json, sys, pathlib, time, urllib.request, urllib.error

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))
from short.schedules import parse, UA as SCHED_UA

OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); OUT.mkdir(parents=True, exist_ok=True)
IDS = [1260603, 1158732, 1151117]
URL = "https://www.bizportal.co.il/bonds/quote/bondsdata/{}"
CHROME = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
FULL = {"User-Agent": CHROME, "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "he-IL,he;q=0.9,en-US;q=0.8,en;q=0.7", "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document", "Sec-Fetch-Mode": "navigate", "Sec-Fetch-Site": "none", "Sec-Fetch-User": "?1",
        "Referer": "https://www.bizportal.co.il/bonds"}
log = []


def note(**k):
    log.append(k); print(json.dumps(k, ensure_ascii=False)[:400], flush=True)


def check(method, sid, status, headers, html):
    rec = dict(method=method, sid=sid, status=status,
               headers={k: v for k, v in (headers or {}).items()
                        if k.lower() in ("server", "cf-ray", "cf-mitigated", "x-iinfo", "x-cdn", "set-cookie", "content-type", "via")},
               length=len(html or ""), snippet=(html or "")[:300])
    try:
        terms, rows = parse(html) if html else ({}, [])
        rec.update(n_flows=len(rows), linkage=terms.get("linkage"), next_ex=str(terms.get("next_ex")))
    except Exception as e:
        rec["parse_error"] = str(e)[:200]
    note(**rec)
    if html:
        (OUT / f"{method}_{sid}.html").write_text(html, encoding="utf-8")


def via_urllib(method, headers):
    for sid in IDS:
        req = urllib.request.Request(URL.format(sid), headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                check(method, sid, r.status, dict(r.headers), r.read().decode("utf-8", errors="replace"))
        except urllib.error.HTTPError as e:
            check(method, sid, e.code, dict(e.headers or {}), e.read().decode("utf-8", errors="replace"))
        except Exception as e:
            note(method=method, sid=sid, error=str(e)[:200])
        time.sleep(1)


via_urllib("urllib_current", SCHED_UA)
via_urllib("urllib_full", FULL)

try:
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        b = p.chromium.launch(headless=True)
        ctx = b.new_context(locale="he-IL", timezone_id="Asia/Jerusalem", user_agent=CHROME,
                            viewport={"width": 1400, "height": 1000})
        page = ctx.new_page()
        for sid in IDS:
            try:
                resp = page.goto(URL.format(sid), wait_until="domcontentloaded", timeout=60000)
                page.wait_for_timeout(2500)
                check("playwright", sid, resp.status if resp else None, dict(resp.headers) if resp else {}, page.content())
            except Exception as e:
                note(method="playwright", sid=sid, error=str(e)[:200])
        page.screenshot(path=str(OUT / "playwright_last.png"))
        b.close()
except Exception as e:
    note(method="playwright", error=str(e)[:300])

(OUT / "probe_bizportal.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
