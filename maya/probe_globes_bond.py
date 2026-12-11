"""Probe: does Globes show a bond's repayment schedule? Opens the corporate CPI-linked bonds list, follows the link
of G City יב (1260603) and טו (1260769) to their instrument pages and every tab there, saves the page text and the
JSON / handler responses. Normal headless browser; stops at any bot check. Output: probe_out/*"""
import json, sys, pathlib, re
from playwright.sync_api import sync_playwright
OUT = pathlib.Path(sys.argv[1] if len(sys.argv) > 1 else "probe_out"); OUT.mkdir(parents=True, exist_ok=True)
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
CHALLENGE = re.compile(r"Just a moment|רק רגע|captcha|Incapsula|Request unsuccessful|cf-chl", re.I)
KW = ("סילוקין", "לוח תשלומים", "מועד תשלום", "תשלומי ריבית", "פדיון חלקי", "תשלום הבא", "יתרה")
log, seen = [], []
def save():
    for i, s in enumerate(seen):
        (OUT / f"resp_{i:02d}.json").write_text(json.dumps(s, ensure_ascii=False, indent=1), encoding="utf-8")
    (OUT / "log.json").write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
def on_resp(r):
    try:
        ct = r.headers.get("content-type", "")
        if "globes" in r.url and ("json" in ct or "ashx" in r.url or "asmx" in r.url) and r.request.resource_type in ("xhr", "fetch"):
            t = r.text(); seen.append({"url": r.url, "status": r.status, "post": r.request.post_data, "len": len(t), "body": t[:40000]})
    except Exception as e:
        seen.append({"url": r.url, "err": str(e)[:200]})
with sync_playwright() as p:
    b = p.chromium.launch(headless=True)
    ctx = b.new_context(locale="he-IL", timezone_id="Asia/Jerusalem", user_agent=UA)
    page = ctx.new_page(); page.on("response", on_resp)
    page.goto("https://www.globes.co.il/portal/quotes/cpi-linked-corporate-bonds", wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(8000)
    links = page.eval_on_selector_all("a[href]", "els => els.map(e => [e.innerText.trim(), e.getAttribute('href')])")
    targets = [(t, h) for t, h in links if t and ("ג'י סיטי אגח יב" in t or "ג'י סיטי אגח טו" in t or "גי סיטי" in t)]
    log.append({"list_links_sample": [l for l in links if l[1] and "instrument" in l[1]][:5], "targets": targets}); save()
    print(json.dumps(log[-1], ensure_ascii=False)[:1500], flush=True)
    queue = []
    queue += ["https://www.globes.co.il/portal/instrument.aspx?quote=TASE:1260603", "https://www.globes.co.il/portal/instrument.aspx?quote=TASE:1260769"]
    visited = set()
    while queue and len(visited) < 16:
        u = queue.pop(0)
        if u in visited: continue
        visited.add(u)
        rec = {"page": u}
        try:
            r = page.goto(u, wait_until="domcontentloaded", timeout=60000); page.wait_for_timeout(7000)
            body = page.inner_text("body")
            rec.update(status=r.status if r else None, final=page.url, title=page.title(),
                       challenge=bool(CHALLENGE.search(page.content()[:5000])), has={k: (k in body) for k in KW})
            (OUT / (re.sub(r"\W+", "_", u.split(".il")[-1])[:90] + ".txt")).write_text(body[:40000], encoding="utf-8")
            if rec["challenge"]: log.append(rec); break
            m = re.search(r"(?:instrumentid=|TASE:)(\d+)", page.url + " " + u, re.I)
            if m:
                iid = m.group(1)
                for t, h in page.eval_on_selector_all("a[href]", "els => els.map(e => [e.innerText.trim(), e.getAttribute('href')])"):
                    if h and iid in h:
                        full = h if h.startswith("http") else "https://www.globes.co.il" + (h if h.startswith("/") else "/portal/" + h)
                        if full not in visited and full not in queue: queue.append(full)
                rec["tabs"] = [t for t, h in page.eval_on_selector_all("a[href]", "els => els.map(e => [e.innerText.trim(), e.getAttribute('href')])") if h and iid in h][:30]
        except Exception as e:
            rec["err"] = str(e)[:300]
        log.append(rec); print(json.dumps(rec, ensure_ascii=False)[:800], flush=True); save()
    b.close()
save()
