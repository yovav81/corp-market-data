"""Probe 3: Maya corporate-actions events for every series in data/short/bond_terms.csv, up to 2035,
so they can be compared with the last good Bizportal schedules. Same POST the Maya page makes.
Output: probe_out/events.json (raw rows per security) + log.json"""
import json, sys, pathlib, time, csv, datetime as dt
from playwright.sync_api import sync_playwright
sys.path.insert(0, str(pathlib.Path(__file__).parent))
from fetch import Maya
OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); OUT.mkdir(parents=True, exist_ok=True)
root = pathlib.Path(__file__).resolve().parent.parent
sids = [int(r["security_id"]) for r in csv.DictReader(open(root / "data/short/bond_terms.csv", encoding="utf-8-sig"))]
today = dt.date.today().isoformat()
res, log = {}, []
with sync_playwright() as p:
    m = Maya(p)
    m.page.goto("https://maya.tase.co.il/he/corporate-actions", wait_until="domcontentloaded", timeout=60000); m.page.wait_for_timeout(6000)
    t0 = time.time()
    for i, sid in enumerate(sids):
        body = {"fromDate": today, "toDate": "2035-12-31", "securityId": sid}
        r = m.page.evaluate("""async ([url, body]) => { const r = await fetch(url, {method:'POST', headers:{'Content-Type':'application/json','Accept':'application/json'}, body: JSON.stringify(body)});
            const t = await r.text(); return {status:r.status, text:t}; }""", ["https://maya.tase.co.il/api/v1/corporate-actions/events", body])
        try: res[sid] = json.loads(r["text"])
        except Exception: res[sid] = {"status": r["status"], "head": r["text"][:200]}
        if r["status"] != 200: log.append({"sid": sid, "status": r["status"], "head": r["text"][:200]})
        if i % 20 == 0:
            print(i, sid, r["status"], round(time.time() - t0), flush=True)
            (OUT / "events.json").write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
        time.sleep(0.6)
    # paging check: does a company query page past 30 rows?
    for body in ({"fromDate": today, "toDate": "2035-12-31", "companyId": 126, "pageSize": 100, "pageNumber": 1},
                 {"fromDate": today, "toDate": "2035-12-31", "companyId": 126, "pageNumber": 2}):
        r = m.page.evaluate("""async ([url, body]) => { const r = await fetch(url, {method:'POST', headers:{'Content-Type':'application/json','Accept':'application/json'}, body: JSON.stringify(body)});
            const t = await r.text(); return {status:r.status, text:t}; }""", ["https://maya.tase.co.il/api/v1/corporate-actions/events", body])
        try: n = len(json.loads(r["text"]))
        except Exception: n = None
        log.append({"paging": body, "status": r["status"], "n": n})
    m.b.close()
(OUT / "events.json").write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
(OUT / "log.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
print("done", len(res), flush=True)
