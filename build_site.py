# -*- coding: utf-8 -*-
"""
Сборка единого дашборда index.html из data/*.json + cost.xlsx (для GitHub Pages).
"""
import os
import re
import json
from collections import defaultdict
from datetime import datetime, timezone

import openpyxl
import requests

COST_FILE = "cost.xlsx"
OUT = os.path.join("public", "index.html")
PAYOUT = 0.6556
TAX = 0.06


def norm(s):
    return re.sub(r"\s+", " ", str(s or "").strip()).lower()


def f(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def load(name):
    p = os.path.join("data", name)
    if os.path.exists(p):
        with open(p, encoding="utf-8") as fp:
            return json.load(fp)
    return []


def token():
    t = os.environ.get("WB_TOKEN", "")
    if t:
        return t
    with open(".env", encoding="utf-8") as fp:
        for line in fp:
            line = line.strip()
            if line.startswith("WB_TOKEN="):
                return line.split("=", 1)[1].strip()
    return ""


def main():
    tok = token()
    H = {"Authorization": tok, "Content-Type": "application/json"}

    cards = load("cards.json")
    prices = load("prices.json")
    sales = load("sales.json")
    fbs = load("fbs_stocks.json")
    stocks = load("stocks.json")

    wb = openpyxl.load_workbook(COST_FILE, data_only=True)
    cost = {}
    for r in wb.active.iter_rows(min_row=2, values_only=True):
        name, art, c = r
        if art is not None and str(art).strip():
            cost[norm(art)] = float(c) if c is not None else 0.0

    vc = {}
    for c in cards:
        vc[c.get("nmID")] = (c.get("vendorCode") or "").strip()

    price_by_nm = {}
    for p in prices:
        sz = (p.get("sizes") or [{}])[0]
        price_by_nm[p.get("nmID")] = {"base": f(sz.get("price")), "disc": f(sz.get("discountedPrice")), "d": f(p.get("discount"))}

    rev = sum(f(s.get("priceWithDisc")) for s in sales)
    forpay = sum(f(s.get("forPay")) for s in sales)
    n_sales = len(sales)

    byday = defaultdict(float)
    for s in sales:
        byday[(s.get("date") or "")[:10]] += f(s.get("priceWithDisc"))
    days = sorted(byday)[-30:]
    daily = [round(byday[d]) for d in days]

    prev = defaultdict(float)
    for s in sales:
        prev[s.get("nmId")] += f(s.get("priceWithDisc"))
    top_rev = sorted(prev.items(), key=lambda x: -x[1])[:8]
    top_rev = [{"l": (vc.get(n, "") or str(n))[:24], "v": round(x)} for n, x in top_rev]

    margins = []
    for nm in vc:
        p = price_by_nm.get(nm)
        if not p:
            continue
        price = p["disc"] if p["disc"] > 0 else p["base"]
        cst = cost.get(norm(vc.get(nm, "")))
        if cst is None or price <= 0:
            continue
        m = price * PAYOUT - cst - (price * PAYOUT) * TAX
        margins.append((vc.get(nm, ""), nm, m))
    margins.sort(key=lambda x: x[2])
    avg_margin = sum(m[2] for m in margins) / len(margins) if margins else 0
    top_bad = [{"l": (a or str(n))[:24], "v": round(m)} for a, n, m in margins[:8]]
    neg_count = sum(1 for m in margins if m[2] < 0)

    # активные акции
    active_promo = []
    now = datetime.now()
    try:
        r = requests.get("https://dp-calendar-api.wildberries.ru/api/v1/calendar/promotions",
                         headers=H, params={"startDateTime": (now - __import__("datetime").timedelta(days=60)).strftime("%Y-%m-%dT00:00:00Z"),
                                            "endDateTime": (now + __import__("datetime").timedelta(days=60)).strftime("%Y-%m-%dT23:59:59Z"),
                                            "allPromo": "true", "limit": 100, "offset": 0}, timeout=60)
        for p in (r.json().get("data") or {}).get("promotions", []):
            s = datetime.fromisoformat(p["startDateTime"].replace("Z", "+00:00")).replace(tzinfo=None)
            e = datetime.fromisoformat(p["endDateTime"].replace("Z", "+00:00")).replace(tzinfo=None)
            if s <= now <= e:
                active_promo.append({"n": p["name"][:40], "e": e.strftime("%d.%m")})
    except Exception:
        pass

    # заказы сегодня
    today = now.strftime("%Y-%m-%d")
    orders_today = orders_cancel = fbs_new = 0
    try:
        r = requests.get("https://statistics-api.wildberries.ru/api/v1/supplier/orders",
                         headers={"Authorization": tok}, params={"dateFrom": today + "T00:00:00Z", "flag": 0}, timeout=60)
        if r.status_code == 200:
            oo = [o for o in r.json() if (o.get("date") or "")[:10] == today]
            orders_today = len(oo)
            orders_cancel = sum(1 for o in oo if o.get("isCancel"))
        r2 = requests.get("https://marketplace-api.wildberries.ru/api/v3/orders/new", headers=H, params={"limit": 1000}, timeout=60)
        if r2.status_code == 200:
            fbs_new = len(r2.json().get("orders") or [])
    except Exception:
        pass

    fbo_qty = sum(int(s.get("quantity") or 0) for s in stocks)
    fbs_qty = sum(int(s.get("amount") or 0) for s in fbs)

    data = {
        "kpi": {"rev": round(rev), "forpay": round(forpay), "sales": n_sales, "neg": neg_count,
                "avg_margin": round(avg_margin), "orders": orders_today, "cancel": orders_cancel,
                "fbs_new": fbs_new, "promo": len(active_promo), "fbo": fbo_qty, "fbs": fbs_qty},
        "days": days, "daily": daily, "top_rev": top_rev, "top_bad": top_bad, "promo": active_promo,
        "date": today,
    }
    payload = json.dumps(data, ensure_ascii=False)
    chartjs = ""
    if os.path.exists("chart.umd.min.js"):
        with open("chart.umd.min.js", encoding="utf-8") as fp:
            chartjs = fp.read().replace("</script>", "<\\/script>")

    html = HTML.replace("__DATA__", payload).replace("/*CHARTJS*/", chartjs)
    os.makedirs("public", exist_ok=True)
    with open(OUT, "w", encoding="utf-8") as fp:
        fp.write(html)
    print("готово:", OUT)


HTML = open(os.path.join(os.path.dirname(__file__), "_template.html"), encoding="utf-8").read() if os.path.exists("_template.html") else """<!DOCTYPE html>
<html lang="ru">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Wildberries — дашборд</title><script>/*CHARTJS*/</script>
<style>:root{--bg:#0f1420;--card:#181f30;--txt:#e6e9f2;--muted:#8a94ad;--green:#35c48d;--red:#ff5d6c;--amber:#ffb547}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--txt);font-family:'Segoe UI',sans-serif}
.wrap{max-width:1200px;margin:0 auto;padding:24px 18px 60px}h1{font-size:22px;margin:0 0 4px}
.sub{color:var(--muted);font-size:13px;margin-bottom:18px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin-bottom:18px}
.kpi{background:var(--card);border-radius:14px;padding:14px 16px}.kpi .v{font-size:22px;font-weight:700}.kpi .l{color:var(--muted);font-size:11px;margin-top:3px}
.grid{display:grid;grid-template-columns:repeat(2,1fr);gap:14px}.box{background:var(--card);border-radius:14px;padding:16px}
.box h3{margin:0 0 10px;font-size:14px;font-weight:600}.box.full{grid-column:1/-1}canvas{max-height:300px}
.promo div{padding:6px 0;border-bottom:1px solid #242e46}@media(max-width:820px){.grid{grid-template-columns:1fr}}</style></head>
<body><div class="wrap"><h1>Wildberries — общий дашборд</h1>
<div class="sub">Обновление по расписанию · данные за 90 дней</div>
<div class="kpis">
<div class="kpi"><div class="v" id="k-rev"></div><div class="l">Выручка (90 дн)</div></div>
<div class="kpi"><div class="v" id="k-forpay"></div><div class="l">К выплате</div></div>
<div class="kpi"><div class="v" id="k-margin" style="color:#35c48d"></div><div class="l">Ср. маржа ₽/шт</div></div>
<div class="kpi"><div class="v" id="k-neg" style="color:#ff5d6c"></div><div class="l">Убыточных</div></div>
<div class="kpi"><div class="v" id="k-orders"></div><div class="l">Заказов сегодня</div></div>
<div class="kpi"><div class="v" id="k-fbs" style="color:#ffb547"></div><div class="l">FBS к сборке</div></div>
<div class="kpi"><div class="v" id="k-promo"></div><div class="l">Активных акций</div></div>
<div class="kpi"><div class="v" id="k-stock"></div><div class="l">Остатки</div></div>
</div>
<div class="grid">
<div class="box full"><h3>Выручка по дням (30)</h3><canvas id="daily"></canvas></div>
<div class="box"><h3>Топ-8 по выручке</h3><canvas id="topRev"></canvas></div>
<div class="box"><h3>Топ-8 по наименьшей марже</h3><canvas id="topBad"></canvas></div>
<div class="box full"><h3>Активные акции</h3><div class="promo" id="promo"></div></div>
</div></div>
<script>const D=__DATA__;const fmt=n=>n.toLocaleString('ru-RU');const rub=n=>Math.round(n).toLocaleString('ru-RU')+' ₽';
const gc='rgba(255,255,255,0.06)',tk='rgba(230,233,242,0.65)';Chart.defaults.color=tk;Chart.defaults.borderColor=gc;Chart.defaults.font.family="'Segoe UI',sans-serif";
document.getElementById('k-rev').textContent=rub(D.kpi.rev);document.getElementById('k-forpay').textContent=rub(D.kpi.forpay);
document.getElementById('k-margin').textContent=rub(D.kpi.avg_margin);document.getElementById('k-neg').textContent=D.kpi.neg;
document.getElementById('k-orders').textContent=D.kpi.orders;document.getElementById('k-fbs').textContent=D.kpi.fbs_new;
document.getElementById('k-promo').textContent=D.kpi.promo;document.getElementById('k-stock').textContent=fmt(D.kpi.fbo+D.kpi.fbs);
new Chart(document.getElementById('daily'),{type:'line',data:{labels:D.days,datasets:[{data:D.daily,borderColor:'#5b8cff',backgroundColor:'rgba(91,140,255,0.12)',fill:true,tension:0.25,pointRadius:0}]},options:{plugins:{legend:{display:false}},scales:{x:{ticks:{maxTicksLimit:12}},y:{grid:{color:gc}}}}});
new Chart(document.getElementById('topRev'),{type:'bar',data:{labels:D.top_rev.map(x=>x.l),datasets:[{data:D.top_rev.map(x=>x.v),backgroundColor:'#35c48d'}]},options:{indexAxis:'y',plugins:{legend:{display:false}},scales:{x:{grid:{color:gc}}}}});
new Chart(document.getElementById('topBad'),{type:'bar',data:{labels:D.top_bad.map(x=>x.l),datasets:[{data:D.top_bad.map(x=>x.v),backgroundColor:'#ff5d6c'}]},options:{indexAxis:'y',plugins:{legend:{display:false}},scales:{x:{grid:{color:gc}}}}});
const po=document.getElementById('promo');if(D.promo.length)D.promo.forEach(p=>{const d=document.createElement('div');d.textContent=p.n+' · до '+p.e;po.appendChild(d)});else po.textContent='Нет активных акций';
</script></body></html>"""


if __name__ == "__main__":
    main()
