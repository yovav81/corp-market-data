"""Probe: which TASE / Maya pages give a bond's payment schedule (interest + principal dates)?
Opens each bond page in a normal headless browser, records the JSON the page itself loads, and stops
at any bot check (nothing is bypassed). Output: probe_out/<sid>/*.json + log.json"""
import json, sys, time, pathlib, re
from playwright.sync_api import sync_playwright
OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); OUT.mkdir(parents=True, exist_ok=True)
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
SIDS = [1260603, 1260769]
log = []
CHALLENGE = re.compile(r"Just a moment|רק רגע|captcha|Incapsula|Request unsuccessful|cf-chl", re.I)
with sync_playwright() as p:
    b = p.chromium.launch(headless=True)
    ctx = b.new_context(locale="he-IL", timezone_id="Asia/Jerusalem", user_agent=UA)
    page = ctx.new_page()
    for sid in SIDS:
        d = OUT / str(sid); d.mkdir(exist_ok=True)
        seen = []
        def on_resp(r):
            try:
                ct = r.headers.get("content-type", "")
                if "json" in ct and ("tase" in r.url):
                    t = r.text()
                    seen.append({"url": r.url, "status": r.status, "len": len(t), "body": t[:20000]})
            except Exception as e:
                seen.append({"url": r.url, "err": str(e)})
        page.on("response", on_resp)
        start = f"https://market.tase.co.il/he/market_data/security/{sid}/major_data"
        urls = [start]
        visited = set()
        while urls and len(visited) < 12:
            u = urls.pop(0)
            if u in visited: continue
            visited.add(u)
            rec = {"sid": sid, "page": u}
            try:
                resp = page.goto(u, wait_until="networkidle", timeout=90000)
                page.wait_for_timeout(4000)
                html = page.content()
                rec["status"] = resp.status if resp else None
                rec["title"] = page.title()
                rec["challenge"] = bool(CHALLENGE.search(html[:5000]))
                rec["text_has"] = {k: (k in page.inner_text("body")) for k in ("סילוקין", "תשלומים", "ריבית", "קרן", "תאריך תשלום")}
                if rec["challenge"]:
                    log.append(rec); print(json.dumps(rec, ensure_ascii=False), flush=True); break
                for a in page.eval_on_selector_all("a[href]", "els => els.map(e => e.getAttribute('href'))"):
                    if a and f"/security/{sid}/" in a:
                        full = a if a.startswith("http") else "https://market.tase.co.il" + a
                        full = full.split("?")[0]
                        if full not in visited and full not in urls: urls.append(full)
                (d / (re.sub(r"\W+", "_", u.split(str(sid))[-1]) or "root") ).with_suffix(".txt").write_text(page.inner_text("body")[:30000], encoding="utf-8")
            except Exception as e:
                rec["err"] = str(e)[:300]
            log.append(rec); print(json.dumps(rec, ensure_ascii=False), flush=True)
        page.remove_listener("response", on_resp)
        for i, s in enumerate(seen):
            (d / f"api_{i:02d}.json").write_text(json.dumps(s, ensure_ascii=False, indent=1), encoding="utf-8")
        log.append({"sid": sid, "api_urls": [s.get("url") for s in seen]})
        print(json.dumps(log[-1], ensure_ascii=False), flush=True)
        time.sleep(3)
    b.close()
(OUT / "log.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
