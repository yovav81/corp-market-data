"""Probe: Maya 'מועדים ותשלומים' (corporate actions) — how far ahead do bond interest/redemption dates go?
Normal headless browser; records the JSON the pages load. Stops at any bot check. Output: probe_out/*"""
import json, sys, pathlib, re
from playwright.sync_api import sync_playwright
sys.path.insert(0, str(pathlib.Path(__file__).parent))
from fetch import Maya
OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); OUT.mkdir(parents=True, exist_ok=True)
CHALLENGE = re.compile(r"Just a moment|רק רגע|captcha|Incapsula|Request unsuccessful|cf-chl", re.I)
log, seen = [], []
def save():
    for i, s in enumerate(seen):
        (OUT / f"api_{i:02d}.json").write_text(json.dumps(s, ensure_ascii=False, indent=1), encoding="utf-8")
    (OUT / "log.json").write_text(json.dumps(log + [{"api_urls": [s.get("url") for s in seen]}], ensure_ascii=False, indent=1), encoding="utf-8")
def on_resp(r):
    try:
        if "json" in r.headers.get("content-type", "") and "tase" in r.url and "translation" not in r.url:
            t = r.text(); seen.append({"url": r.url, "status": r.status, "len": len(t), "body": t[:60000]})
    except Exception as e:
        seen.append({"url": r.url, "err": str(e)})
with sync_playwright() as p:
    m = Maya(p)
    m.page.on("response", on_resp)
    for u in ("https://maya.tase.co.il/he/companies/126", "https://maya.tase.co.il/he/companies/126/corporate-action",
              "https://maya.tase.co.il/he/corporate-actions"):
        rec = {"page": u}
        try:
            r = m.page.goto(u, wait_until="domcontentloaded", timeout=60000); m.page.wait_for_timeout(9000)
            body = m.page.inner_text("body")
            rec.update(status=r.status if r else None, final=m.page.url, title=m.page.title(),
                       challenge=bool(CHALLENGE.search(m.page.content()[:5000])))
            (OUT / (re.sub(r"\W+", "_", u.split(".il")[-1]) + ".txt")).write_text(body[:40000], encoding="utf-8")
        except Exception as e:
            rec["err"] = str(e)[:300]
        log.append(rec); print(json.dumps(rec, ensure_ascii=False), flush=True); save()
        if rec.get("challenge"): break
    m.b.close()
save()
