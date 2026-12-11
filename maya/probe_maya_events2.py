"""Probe 2: Maya corporate-actions events API — request body the page sends, and whether interest /
partial-redemption dates are listed beyond the default 3 months (G City יב 1260603 redeems 30.6.2027).
Normal headless browser, same calls the page makes. Stops at any bot check. Output: probe_out/*"""
import json, sys, pathlib, time
from playwright.sync_api import sync_playwright
sys.path.insert(0, str(pathlib.Path(__file__).parent))
from fetch import Maya
OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); OUT.mkdir(parents=True, exist_ok=True)
log = []
def save(): (OUT / "log.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
with sync_playwright() as p:
    m = Maya(p)
    reqs = []
    m.page.on("request", lambda r: reqs.append({"url": r.url, "method": r.method, "post": r.post_data}) if "corporate-actions/events" in r.url else None)
    m.page.goto("https://maya.tase.co.il/he/companies/126/corporate-action", wait_until="domcontentloaded", timeout=60000); m.page.wait_for_timeout(8000)
    m.page.goto("https://maya.tase.co.il/he/corporate-actions", wait_until="domcontentloaded", timeout=60000); m.page.wait_for_timeout(8000)
    log.append({"page_requests": reqs}); print(json.dumps(reqs, ensure_ascii=False), flush=True); save()
    def call(body):
        r = m.page.evaluate("""async ([url, body]) => { const r = await fetch(url, {method:'POST', headers:{'Content-Type':'application/json','Accept':'application/json'}, body: JSON.stringify(body)});
            const t = await r.text(); return {status:r.status, text:t}; }""", ["https://maya.tase.co.il/api/v1/corporate-actions/events", body])
        time.sleep(1.0); return r
    base = None
    for q in reqs:
        if q["post"]:
            try: base = json.loads(q["post"]); break
            except Exception: pass
    log.append({"base_body": base}); save()
    tries = []
    if base:
        for to in ("2027-06-30", "2027-12-31", "2029-12-31"):
            b = dict(base); 
            for k in list(b):
                if k.lower().startswith("to"): b[k] = to
            tries.append(b)
            b2 = dict(b); b2["companyId"] = 126; tries.append(b2)
    tries += [{"fromDate": "2026-12-11", "toDate": "2027-12-31", "companyId": 126},
              {"fromDate": "2026-12-11", "toDate": "2027-12-31", "securityId": 1260603}]
    for b in tries:
        r = call(b)
        rec = {"body": b, "status": r["status"], "len": len(r["text"])}
        try:
            d = json.loads(r["text"]); rows = d if isinstance(d, list) else d.get("items") or d.get("data") or []
            rec["n"] = len(rows)
            rec["dates"] = [x.get("date", "")[:10] for x in rows][-3:]
            rec["g12"] = [x for x in rows if x.get("securityId") == 1260603]
            rec["bond_events"] = sorted({x.get("eventName") for x in rows if "ריבית" in (x.get("eventName") or "") or "פדיון" in (x.get("eventName") or "")})
            rec["max_date"] = max((x.get("date", "") for x in rows), default=None)
        except Exception:
            rec["head"] = r["text"][:300]
        log.append(rec); print(json.dumps(rec, ensure_ascii=False)[:1500], flush=True); save()
    m.b.close()
save()
