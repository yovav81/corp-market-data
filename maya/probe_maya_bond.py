"""Probe: does Maya show a bond's payment schedule? Opens Maya pages for G City (company 126) and its
bond 1260603 in a normal headless browser, records the JSON the pages load and the page text.
Stops at any bot check (nothing is bypassed). Output: probe_out/*"""
import json, sys, time, pathlib, re
from playwright.sync_api import sync_playwright
sys.path.insert(0, str(pathlib.Path(__file__).parent))
from fetch import Maya
OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); OUT.mkdir(parents=True, exist_ok=True)
CHALLENGE = re.compile(r"Just a moment|רק רגע|captcha|Incapsula|Request unsuccessful|cf-chl", re.I)
log, seen = [], []
def on_resp(r):
    try:
        if "json" in r.headers.get("content-type", "") and "tase" in r.url and "translation" not in r.url:
            t = r.text(); seen.append({"url": r.url, "status": r.status, "len": len(t), "body": t[:30000]})
    except Exception as e:
        seen.append({"url": r.url, "err": str(e)})
with sync_playwright() as p:
    m = Maya(p)
    m.page.on("response", on_resp)
    pages = ["https://maya.tase.co.il/he/companies/126", "https://maya.tase.co.il/he/companies/126/securities",
             "https://maya.tase.co.il/he/securities/1260603", "https://maya.tase.co.il/he/bonds/1260603"]
    visited = set()
    while pages and len(visited) < 14:
        u = pages.pop(0)
        if u in visited: continue
        visited.add(u)
        rec = {"page": u}
        try:
            r = m.page.goto(u, wait_until="networkidle", timeout=90000); m.page.wait_for_timeout(4000)
            body = m.page.inner_text("body")
            rec.update(status=r.status if r else None, final=m.page.url, title=m.page.title(),
                       challenge=bool(CHALLENGE.search(m.page.content()[:5000])),
                       has={k: (k in body) for k in ("סילוקין", "תשלומים", "ריבית", "פדיון", "קרן")})
            (OUT / (re.sub(r"\W+", "_", u.split(".il")[-1]) + ".txt")).write_text(body[:30000], encoding="utf-8")
            if rec["challenge"]:
                log.append(rec); break
            for a in m.page.eval_on_selector_all("a[href]", "els => els.map(e => e.getAttribute('href'))"):
                if a and ("/companies/126" in a or "1260603" in a):
                    full = (a if a.startswith("http") else "https://maya.tase.co.il" + a).split("?")[0]
                    if full not in visited and full not in pages: pages.append(full)
        except Exception as e:
            rec["err"] = str(e)[:300]
        log.append(rec); print(json.dumps(rec, ensure_ascii=False), flush=True)
    for q in ("1260603", "ג'י סיטי אגח יב"):
        try:
            from urllib.parse import quote
            res = m.api(f"/api/v1/companies/autocomplete?search={quote(q)}&take=10", tries=1)
            log.append({"autocomplete": q, "res": res}); print(json.dumps(log[-1], ensure_ascii=False)[:800], flush=True)
        except Exception as e:
            log.append({"autocomplete": q, "err": str(e)[:200]})
    m.b.close()
for i, s in enumerate(seen):
    (OUT / f"api_{i:02d}.json").write_text(json.dumps(s, ensure_ascii=False, indent=1), encoding="utf-8")
log.append({"api_urls": [s.get("url") for s in seen]})
(OUT / "log.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
