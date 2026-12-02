# -*- coding: utf-8 -*-
"""
Сборка дашборда с вкладками (public/index.html) из data/*.json + cost.xlsx.
"""
import os
import re
import json
from collections import defaultdict
from datetime import datetime, timedelta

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
    orders = load("orders.json")
    fdetail = load("finance_detail.json")
    fbs = load("fbs_stocks.json")
    stocks = load("stocks.json")

    # себестоимость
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

    # ===== ПРОДАЖИ =====
    rev = sum(f(s.get("priceWithDisc")) for s in sales)
    forpay = sum(f(s.get("forPay")) for s in sales)
    n_sales = len(sales)
    byday = defaultdict(float)
    bymonth = defaultdict(float)
    for s in sales:
        d = (s.get("date") or "")[:10]
        byday[d] += f(s.get("priceWithDisc"))
        bymonth[d[:7]] += f(s.get("priceWithDisc"))
    days = sorted(byday)[-30:]
    daily = [round(byday[d]) for d in days]
    months = sorted(bymonth)
    monthly = [round(bymonth[m]) for m in months]

    prev = defaultdict(float)
    punits = defaultdict(int)
    for s in sales:
        prev[s.get("nmId")] += f(s.get("priceWithDisc"))
        punits[s.get("nmId")] += 1
    top_rev = sorted(prev.items(), key=lambda x: -x[1])[:10]
    top_rev = [{"l": (vc.get(n, "") or str(n))[:26], "v": round(x)} for n, x in top_rev]

    # статусы заказов
    n_orders = len(orders)
    n_cancel = sum(1 for o in orders if o.get("isCancel"))
    ret_qty = sum(int(float(r.get("quantity") or 0)) for r in fdetail if (r.get("docTypeName") or "").strip() == "Возврат")
    order_status = {"Доставлено": n_orders - n_cancel, "Отменено": n_cancel, "Возвращено": ret_qty}

    # ===== МАРЖА =====
    margins = []
    disc_buckets = {"0%": 0, "1–25%": 0, "26–50%": 0, "51–75%": 0, "76–100%": 0}
    for nm in vc:
        p = price_by_nm.get(nm)
        if not p:
            continue
        price = p["disc"] if p["disc"] > 0 else p["base"]
        cst = cost.get(norm(vc.get(nm, "")))
        d = p["d"]
        if d <= 0:
            disc_buckets["0%"] += 1
        elif d <= 25:
            disc_buckets["1–25%"] += 1
        elif d <= 50:
            disc_buckets["26–50%"] += 1
        elif d <= 75:
            disc_buckets["51–75%"] += 1
        else:
            disc_buckets["76–100%"] += 1
        if cst is None or price <= 0:
            continue
        m = price * PAYOUT - cst - (price * PAYOUT) * TAX
        margins.append({"a": vc.get(nm, ""), "nm": nm, "c": cst, "p": price, "d": d, "m": round(m), "mp": round(m / price * 100, 1)})

    margins.sort(key=lambda x: x["m"])
    avg_margin = sum(m["m"] for m in margins) / len(margins) if margins else 0
    neg_count = sum(1 for m in margins if m["m"] < 0)
    top_bad = [{"l": (m["a"] or str(m["nm"]))[:26], "v": m["m"]} for m in margins[:8]]
    top_good = [{"l": (m["a"] or str(m["nm"]))[:26], "v": m["m"]} for m in margins[-8:][::-1]]

    mb = {"<0%": 0, "0–20%": 0, "20–40%": 0, "40–60%": 0, "60–80%": 0, ">80%": 0}
    for m in margins:
        v = m["mp"]
        if v < 0:
            mb["<0%"] += 1
        elif v < 20:
            mb["0–20%"] += 1
        elif v < 40:
            mb["20–40%"] += 1
        elif v < 60:
            mb["40–60%"] += 1
        elif v < 80:
            mb["60–80%"] += 1
        else:
            mb[">80%"] += 1

    # таблица маржи
    margin_table = [{"a": m["a"], "nm": m["nm"], "c": round(m["c"]), "p": round(m["p"]),
                     "d": m["d"], "m": m["m"], "mp": m["mp"]} for m in margins]

    # ===== АКЦИИ =====
    now = datetime.now()
    active_promo = []
    try:
        r = requests.get("https://dp-calendar-api.wildberries.ru/api/v1/calendar/promotions",
                         headers=H, params={"startDateTime": (now - timedelta(days=60)).strftime("%Y-%m-%dT00:00:00Z"),
                                            "endDateTime": (now + timedelta(days=60)).strftime("%Y-%m-%dT23:59:59Z"),
                                            "allPromo": "true", "limit": 100, "offset": 0}, timeout=60)
        for p in (r.json().get("data") or {}).get("promotions", []):
            s = datetime.fromisoformat(p["startDateTime"].replace("Z", "+00:00")).replace(tzinfo=None)
            e = datetime.fromisoformat(p["endDateTime"].replace("Z", "+00:00")).replace(tzinfo=None)
            if s <= now <= e:
                active_promo.append({"n": p["name"][:50], "s": s.strftime("%d.%m"), "e": e.strftime("%d.%m"), "t": p.get("type")})
    except Exception:
        pass

    # ===== ЗАКАЗЫ СЕГОДНЯ =====
    today = now.strftime("%Y-%m-%d")
    orders_today = orders_cancel = fbs_new = 0
    fbs_rows = []
    try:
        r = requests.get("https://statistics-api.wildberries.ru/api/v1/supplier/orders",
                         headers={"Authorization": tok}, params={"dateFrom": today + "T00:00:00Z", "flag": 0}, timeout=60)
        if r.status_code == 200:
            oo = [o for o in r.json() if (o.get("date") or "")[:10] == today]
            orders_today = len(oo)
            orders_cancel = sum(1 for o in oo if o.get("isCancel"))
        r2 = requests.get("https://marketplace-api.wildberries.ru/api/v3/orders/new", headers=H, params={"limit": 1000}, timeout=60)
        if r2.status_code == 200:
            new_fbs = r2.json().get("orders") or []
            fbs_new = len(new_fbs)
            ids = [o.get("id") for o in new_fbs if o.get("id")]
            st = {}
            if ids:
                r3 = requests.post("https://marketplace-api.wildberries.ru/api/v3/orders/status", headers=H, json={"orders": ids[:1000]}, timeout=60)
                if r3.status_code == 200:
                    st = {s["id"]: s for s in (r3.json().get("orders") or [])}
            for o in new_fbs:
                ss = st.get(o.get("id"), {})
                fbs_rows.append({"a": o.get("article") or "", "p": (o.get("salePrice") or 0) / 100,
                                 "t": (o.get("createdAt") or "")[:16].replace("T", " "),
                                 "sup": ss.get("supplierStatus", ""), "wb": ss.get("wbStatus", "")})
    except Exception:
        pass

    # ===== ОСТАТКИ =====
    fbo_qty = sum(int(s.get("quantity") or 0) for s in stocks)
    fbs_qty = sum(int(s.get("amount") or 0) for s in fbs)

    data = {
        "kpi": {"rev": round(rev), "forpay": round(forpay), "sales": n_sales, "neg": neg_count,
                "avg_margin": round(avg_margin), "orders": orders_today, "cancel": orders_cancel,
                "fbs_new": fbs_new, "promo": len(active_promo), "fbo": fbo_qty, "fbs": fbs_qty},
        "days": days, "daily": daily, "months": months, "monthly": monthly,
        "top_rev": top_rev, "order_status": order_status,
        "mb": mb, "db": disc_buckets, "top_bad": top_bad, "top_good": top_good,
        "margin_table": margin_table, "promo": active_promo,
        "fbs": fbs_rows, "date": today,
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


HTML = """<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Wildberries — дашборд</title>
<script>/*CHARTJS*/</script>
<style>
  :root { --bg:#0f1420; --card:#181f30; --txt:#e6e9f2; --muted:#8a94ad; --green:#35c48d; --red:#ff5d6c; --amber:#ffb547; }
  * { box-sizing: border-box; }
  body { margin:0; background:var(--bg); color:var(--txt); font-family:'Segoe UI',system-ui,sans-serif; }
  .wrap { max-width:1240px; margin:0 auto; padding:22px 16px 60px; }
  h1 { font-size:21px; margin:0 0 4px; }
  .sub { color:var(--muted); font-size:12px; margin-bottom:14px; }
  .tabs { display:flex; flex-wrap:wrap; gap:8px; margin-bottom:18px; }
  .tab { padding:9px 16px; border-radius:10px; background:#1a2236; color:var(--muted); cursor:pointer; font-size:14px; border:none; }
  .tab.on { background:#2b3a5c; color:#fff; font-weight:600; }
  .panel { display:none; }
  .panel.on { display:block; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(140px,1fr)); gap:10px; margin-bottom:16px; }
  .kpi { background:var(--card); border-radius:12px; padding:13px 15px; }
  .kpi .v { font-size:21px; font-weight:700; }
  .kpi .l { color:var(--muted); font-size:11px; margin-top:3px; }
  .grid { display:grid; grid-template-columns:repeat(2,1fr); gap:14px; }
  .box { background:var(--card); border-radius:14px; padding:16px; }
  .box h3 { margin:0 0 10px; font-size:14px; font-weight:600; }
  .box.full { grid-column:1 / -1; }
  canvas { max-height:300px; }
  table { border-collapse:collapse; width:100%; font-size:12.5px; white-space:nowrap; }
  th, td { padding:7px 9px; border-bottom:1px solid #242e46; text-align:right; }
  th { color:var(--muted); cursor:pointer; position:sticky; top:0; background:#1f2a44; }
  th:first-child, td:first-child { text-align:left; }
  .neg { color:#ff5d6c; font-weight:600; }
  .pos { color:#35c48d; }
  .promo div { padding:7px 0; border-bottom:1px solid #242e46; font-size:13px; }
  .promo .t { color:var(--muted); font-size:11px; }
  input { background:#0f1420; border:1px solid #2a3550; color:var(--txt); padding:7px 11px; border-radius:8px; width:260px; margin-bottom:10px; }
  @media(max-width:820px){ .grid{grid-template-columns:1fr;} }
</style>
</head>
<body>
<div class="wrap">
  <h1>Wildberries — дашборд</h1>
  <div class="sub" id="sub"></div>

  <div class="tabs">
    <button class="tab on" onclick="show('overview',this)">Обзор</button>
    <button class="tab" onclick="show('sales',this)">Продажи</button>
    <button class="tab" onclick="show('margin',this)">Цены и маржа</button>
    <button class="tab" onclick="show('promo',this)">Акции</button>
    <button class="tab" onclick="show('orders',this)">Заказы</button>
  </div>

  <!-- ОБЗОР -->
  <div class="panel on" id="overview">
    <div class="kpis">
      <div class="kpi"><div class="v" id="ov-rev"></div><div class="l">Выручка (90 дн)</div></div>
      <div class="kpi"><div class="v" id="ov-forpay"></div><div class="l">К выплате</div></div>
      <div class="kpi"><div class="v" id="ov-margin" style="color:#35c48d"></div><div class="l">Ср. маржа ₽/шт</div></div>
      <div class="kpi"><div class="v" id="ov-neg" style="color:#ff5d6c"></div><div class="l">Убыточных</div></div>
      <div class="kpi"><div class="v" id="ov-orders"></div><div class="l">Заказов сегодня</div></div>
      <div class="kpi"><div class="v" id="ov-fbs" style="color:#ffb547"></div><div class="l">FBS к сборке</div></div>
      <div class="kpi"><div class="v" id="ov-promo"></div><div class="l">Акций</div></div>
      <div class="kpi"><div class="v" id="ov-stock"></div><div class="l">Остатки</div></div>
    </div>
    <div class="box"><h3>Выручка по дням (30)</h3><canvas id="ov-daily"></canvas></div>
  </div>

  <!-- ПРОДАЖИ -->
  <div class="panel" id="sales">
    <div class="grid">
      <div class="box"><h3>Выручка по месяцам</h3><canvas id="s-month"></canvas></div>
      <div class="box"><h3>Статусы заказов</h3><canvas id="s-status"></canvas></div>
      <div class="box full"><h3>Топ-10 по выручке</h3><canvas id="s-top"></canvas></div>
    </div>
  </div>

  <!-- МАРЖА -->
  <div class="panel" id="margin">
    <div class="grid">
      <div class="box"><h3>Распределение маржи</h3><canvas id="m-mb"></canvas></div>
      <div class="box"><h3>Распределение скидок</h3><canvas id="m-db"></canvas></div>
      <div class="box"><h3>Худшие по марже</h3><canvas id="m-bad"></canvas></div>
      <div class="box"><h3>Лучшие по марже</h3><canvas id="m-good"></canvas></div>
      <div class="box full"><h3>Все товары</h3>
        <input id="m-q" placeholder="Поиск по артикулу..." oninput="renderMargin()">
        <table id="m-tbl"><thead><tr id="m-th"></tr></thead><tbody id="m-tb"></tbody></table>
      </div>
    </div>
  </div>

  <!-- АКЦИИ -->
  <div class="panel" id="promo">
    <div class="box"><h3>Активные акции</h3><div class="promo" id="p-list"></div></div>
  </div>

  <!-- ЗАКАЗЫ -->
  <div class="panel" id="orders">
    <div class="kpis">
      <div class="kpi"><div class="v" id="or-total"></div><div class="l">Заказов сегодня</div></div>
      <div class="kpi"><div class="v" id="or-cancel" style="color:#ff5d6c"></div><div class="l">Отменено</div></div>
      <div class="kpi"><div class="v" id="or-fbs" style="color:#ffb547"></div><div class="l">FBS новых</div></div>
    </div>
    <div class="box"><h3>Сборочные задания (FBS)</h3>
      <table><thead><tr><th>Артикул</th><th>Цена</th><th>Создан</th><th>Статус продавца</th><th>Статус WB</th></tr></thead><tbody id="or-tbl"></tbody></table>
    </div>
  </div>
</div>

<script>
const D = __DATA__;
const fmt = n => (n==null||isNaN(n))?'—':n.toLocaleString('ru-RU');
const rub = n => (n==null)?'—':Math.round(n).toLocaleString('ru-RU')+' ₽';
const gc='rgba(255,255,255,0.06)', tk='rgba(230,233,242,0.65)';
Chart.defaults.color=tk; Chart.defaults.borderColor=gc; Chart.defaults.font.family="'Segoe UI',sans-serif";

function show(id, btn){
  document.querySelectorAll('.panel').forEach(p=>p.classList.remove('on'));
  document.querySelectorAll('.tab').forEach(t=>t.classList.remove('on'));
  document.getElementById(id).classList.add('on');
  btn.classList.add('on');
}

document.getElementById('sub').textContent = 'Обновление каждые 6 часов · данные за 90 дней · ' + D.date;

// ОБЗОР
document.getElementById('ov-rev').textContent = rub(D.kpi.rev);
document.getElementById('ov-forpay').textContent = rub(D.kpi.forpay);
document.getElementById('ov-margin').textContent = rub(D.kpi.avg_margin);
document.getElementById('ov-neg').textContent = D.kpi.neg;
document.getElementById('ov-orders').textContent = D.kpi.orders;
document.getElementById('ov-fbs').textContent = D.kpi.fbs_new;
document.getElementById('ov-promo').textContent = D.kpi.promo;
document.getElementById('ov-stock').textContent = fmt(D.kpi.fbo + D.kpi.fbs);
new Chart(document.getElementById('ov-daily'), {type:'line', data:{labels:D.days, datasets:[{data:D.daily, borderColor:'#5b8cff', backgroundColor:'rgba(91,140,255,0.12)', fill:true, tension:0.25, pointRadius:0}]}, options:{plugins:{legend:{display:false}}, scales:{x:{ticks:{maxTicksLimit:12}}, y:{grid:{color:gc}}}}});

// ПРОДАЖИ
new Chart(document.getElementById('s-month'), {type:'bar', data:{labels:D.months, datasets:[{data:D.monthly, backgroundColor:'#35c48d'}]}, options:{plugins:{legend:{display:false}}, scales:{y:{grid:{color:gc}}}}});
new Chart(document.getElementById('s-status'), {type:'doughnut', data:{labels:Object.keys(D.order_status), datasets:[{data:Object.values(D.order_status), backgroundColor:['#35c48d','#ffb547','#ff5d6c']}]}, options:{plugins:{legend:{position:'bottom'}}}});
new Chart(document.getElementById('s-top'), {type:'bar', data:{labels:D.top_rev.map(x=>x.l), datasets:[{data:D.top_rev.map(x=>x.v), backgroundColor:'#5b8cff'}]}, options:{indexAxis:'y', plugins:{legend:{display:false}}, scales:{x:{grid:{color:gc}}}}});

// МАРЖА
new Chart(document.getElementById('m-mb'), {type:'bar', data:{labels:Object.keys(D.mb), datasets:[{data:Object.values(D.mb), backgroundColor:'#5b8cff'}]}, options:{plugins:{legend:{display:false}}, scales:{y:{grid:{color:gc}}}}});
new Chart(document.getElementById('m-db'), {type:'bar', data:{labels:Object.keys(D.db), datasets:[{data:Object.values(D.db), backgroundColor:'#8a94ad'}]}, options:{plugins:{legend:{display:false}}, scales:{y:{grid:{color:gc}}}}});
new Chart(document.getElementById('m-bad'), {type:'bar', data:{labels:D.top_bad.map(x=>x.l), datasets:[{data:D.top_bad.map(x=>x.v), backgroundColor:'#ff5d6c'}]}, options:{indexAxis:'y', plugins:{legend:{display:false}}, scales:{x:{grid:{color:gc}}}}});
new Chart(document.getElementById('m-good'), {type:'bar', data:{labels:D.top_good.map(x=>x.l), datasets:[{data:D.top_good.map(x=>x.v), backgroundColor:'#35c48d'}]}, options:{indexAxis:'y', plugins:{legend:{display:false}}, scales:{x:{grid:{color:gc}}}}});

// таблица маржи
const mCols = [{k:'a',t:'Артикул',l:1},{k:'nm',t:'Арт.WB',num:1},{k:'c',t:'Себес',money:1},{k:'p',t:'Цена',money:1},{k:'d',t:'Скидка%',num:1},{k:'m',t:'Маржа',money:1},{k:'mp',t:'Маржа%',num:1}];
let mOrder={k:'m',dir:1}, mQuery='';
const mth=document.getElementById('m-th');
mCols.forEach(c=>{const th=document.createElement('th');th.textContent=c.t;th.onclick=()=>{mOrder.dir=(mOrder.k===c.k)?-mOrder.dir:1;mOrder.k=c.k;renderMargin();};mth.appendChild(th);});
function cell(r,c){const v=r[c.k];if(c.money)return rub(v);if(c.num)return v==null?'—':v;return v;}
function renderMargin(){
  mQuery=document.getElementById('m-q').value.toLowerCase();
  const rows=D.margin_table.filter(r=>(r.a+' '+r.nm).toLowerCase().includes(mQuery));
  rows.sort((x,y)=>{const a=x[mOrder.k],b=y[mOrder.k];if(a==null)return 1;if(b==null)return -1;return (typeof a==='number'&&typeof b==='number')?(a-b)*mOrder.dir:String(a).localeCompare(String(b),'ru')*mOrder.dir;});
  const tb=document.getElementById('m-tb');tb.innerHTML='';
  rows.forEach(r=>{const tr=document.createElement('tr');
    mCols.forEach(c=>{const td=document.createElement('td');td.textContent=cell(r,c);if(c.k==='m'&&r.m!=null)td.className=r.m<0?'neg':'pos';tr.appendChild(td);});
    tb.appendChild(tr);});
}
renderMargin();

// АКЦИИ
const pl=document.getElementById('p-list');
if(D.promo.length){D.promo.forEach(p=>{const d=document.createElement('div');d.innerHTML='<div>'+p.n+'</div><div class="t">'+p.s+' → '+p.e+' · '+(p.t==='auto'?'автоакция':'акция')+'</div>';pl.appendChild(d);});} else pl.textContent='Нет активных акций';

// ЗАКАЗЫ
document.getElementById('or-total').textContent=D.kpi.orders;
document.getElementById('or-cancel').textContent=D.kpi.cancel;
document.getElementById('or-fbs').textContent=D.kpi.fbs_new;
const supRu={new:'Новое',confirm:'На сборке',complete:'В доставке',cancel:'Отменено'};
const wbRu={waiting:'В работе',sold:'Получен',canceled:'Отменён',canceled_by_client:'Отменён клиентом',defect:'Брак'};
const otb=document.getElementById('or-tbl');
if(D.fbs.length){D.fbs.forEach(r=>{const tr=document.createElement('tr');tr.innerHTML='<td>'+r.a+'</td><td>'+r.p.toLocaleString('ru-RU')+' ₽</td><td>'+r.t+'</td><td>'+(supRu[r.sup]||r.sup)+'</td><td>'+(wbRu[r.wb]||r.wb)+'</td>';otb.appendChild(tr);});} else otb.innerHTML='<tr><td colspan="5">Нет новых FBS-заданий</td></tr>';
</script>
</body>
</html>
"""


if __name__ == "__main__":
    main()
