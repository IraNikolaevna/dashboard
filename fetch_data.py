# -*- coding: utf-8 -*-
"""
Полная выгрузка данных WB (для GitHub Actions). Токен читает из .env.
"""
import os
import json
import time
from datetime import datetime, timedelta

import requests

STAT = "https://statistics-api.wildberries.ru"
CONT = "https://content-api.wildberries.ru"
PRC = "https://discounts-prices-api.wildberries.ru"
MKT = "https://marketplace-api.wildberries.ru"
ANA = "https://seller-analytics-api.wildberries.ru"
FIN = "https://finance-api.wildberries.ru"

DAYS = 90
DATA = "data"


def token():
    t = os.environ.get("WB_TOKEN", "")
    if t:
        return t
    with open(".env", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line.startswith("WB_TOKEN="):
                return line.split("=", 1)[1].strip()
    raise SystemExit("Нет токена")


def req(method, url, params=None, body=None, retries=3):
    h = {"Authorization": TOKEN, "Content-Type": "application/json"}
    for i in range(retries):
        try:
            r = (requests.get if method == "GET" else requests.post)(url, headers=h, params=params, json=body, timeout=90)
            if r.status_code == 429:
                time.sleep(20 * (i + 1))
                continue
            if r.status_code in (401, 403):
                raise SystemExit(f"AUTH {r.status_code}: {r.text[:150]}")
            r.raise_for_status()
            return r.json() if r.status_code != 204 else None
        except requests.RequestException as e:
            if i == retries - 1:
                print(f"ERR {url}: {e}")
                return None
            time.sleep(5 * (i + 1))
    return None


def save(name, data):
    os.makedirs(DATA, exist_ok=True)
    with open(os.path.join(DATA, name), "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)


def fetch_cards():
    cards = []
    cursor = {"limit": 100}
    while True:
        body = {"settings": {"sort": {"ascending": True}, "cursor": cursor, "filter": {"withPhoto": -1}}}
        d = req("POST", f"{CONT}/content/v2/get/cards/list", {"locale": "ru"}, body)
        if not d:
            break
        b = d.get("cards", [])
        cards.extend(b)
        c = d.get("cursor", {})
        if not b or c.get("total", 0) < 100:
            break
        cursor = {"updatedAt": c.get("updatedAt"), "nmID": c.get("nmID"), "limit": 100}
    return cards


def fetch_trash():
    cards = []
    cursor = {"limit": 100}
    while True:
        body = {"settings": {"sort": {"ascending": True}, "cursor": cursor, "filter": {"withPhoto": -1}}}
        d = req("POST", f"{CONT}/content/v2/get/cards/trash", {"locale": "ru"}, body)
        if not d:
            break
        b = d.get("cards", [])
        cards.extend(b)
        c = d.get("cursor", {})
        if not b or c.get("total", 0) < 100:
            break
        cursor = {"updatedAt": c.get("updatedAt"), "nmID": c.get("nmID"), "limit": 100}
    return cards


def fetch_prices():
    goods, offset, limit = [], 0, 1000
    while True:
        d = req("GET", f"{PRC}/api/v2/list/goods/filter", {"limit": limit, "offset": offset})
        if not d:
            break
        lg = (d.get("data") or {}).get("listGoods", [])
        if not lg:
            break
        goods.extend(lg)
        if len(lg) < limit:
            break
        offset += limit
    return goods


def fetch_stats(kind, date_from):
    return req("GET", f"{STAT}/api/v1/supplier/{kind}", {"dateFrom": date_from, "flag": 0}) or []


def fetch_stocks_fbo():
    items, offset, limit = [], 0, 100000
    while True:
        d = req("POST", f"{ANA}/api/analytics/v1/stocks-report/wb-warehouses", None, {"limit": limit, "offset": offset})
        if not d:
            break
        it = (d.get("data") or {}).get("items", [])
        if not it:
            break
        items.extend(it)
        if len(it) < limit:
            break
        offset += limit
        time.sleep(20)
    return items


def fetch_finance_list(date_from, date_to):
    return req("POST", f"{FIN}/api/finance/v1/sales-reports/list", None, {"dateFrom": date_from, "dateTo": date_to}) or []


def fetch_finance_detail(date_from, date_to):
    rows, rrd = [], 0
    while True:
        d = req("POST", f"{FIN}/api/finance/v1/sales-reports/detailed", None,
                {"dateFrom": date_from, "dateTo": date_to, "limit": 100000, "rrdId": rrd, "period": "daily"})
        if not d:
            break
        rows.extend(d)
        if len(d) < 100000:
            break
        rrd = d[-1].get("rrdId", 0)
        time.sleep(60)
    return rows


def main():
    global TOKEN
    TOKEN = token()

    end = datetime.now()
    start = end - timedelta(days=DAYS)
    df = start.strftime("%Y-%m-%d")
    dt = end.strftime("%Y-%m-%d")
    print("период", df, dt)

    print("cards..."); save("cards.json", fetch_cards())
    print("trash..."); save("trash_cards.json", fetch_trash())
    print("prices..."); save("prices.json", fetch_prices())
    print("orders..."); save("orders.json", fetch_stats("orders", df))
    print("sales..."); save("sales.json", fetch_stats("sales", df))
    print("stocks FBO..."); save("stocks.json", fetch_stocks_fbo())

    # FBS: склады + остатки по складам
    wh = req("GET", f"{MKT}/api/v3/warehouses") or []
    save("warehouses.json", wh)
    cards = json.load(open(f"{DATA}/cards.json", encoding="utf-8"))
    chrt = list({s["chrtID"] for c in cards for s in c.get("sizes", []) if s.get("chrtID")})
    sku2nm = {sk: c["nmID"] for c in cards for s in c.get("sizes", []) for sk in s.get("skus", [])}
    fbs = []
    for w in wh:
        d = req("POST", f"{MKT}/api/v3/stocks/{w.get('id')}", None, {"chrtIds": chrt})
        if not d:
            continue
        for row in d.get("stocks", []):
            fbs.append({"nmId": sku2nm.get(row.get("sku")), "chrtId": row.get("chrtId"),
                        "sku": row.get("sku"), "amount": row.get("amount"),
                        "warehouseId": w.get("id"), "warehouseName": w.get("name")})
    save("fbs_stocks.json", fbs)
    print("fbs...")

    print("finance list..."); save("finance_list.json", fetch_finance_list(df, dt))
    print("finance detail..."); save("finance_detail.json", fetch_finance_detail(df, dt))
    print("готово")


if __name__ == "__main__":
    main()
