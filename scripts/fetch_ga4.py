#!/usr/bin/env python3
"""ホットロブスター通販サイトの GA4 データ取得

使い方:
    python3 scripts/fetch_ga4.py              # 直近28日
    python3 scripts/fetch_ga4.py --days 90

取得するレポート（data/ga4_YYYYMMDD.json に保存）:
    overview   サイト全体の数字（今期・前期・前年同期）
    channels   流入元（参照元 / メディア）
    landing    入口になったページ
    pages      ページ別の閲覧
    items      商品別の閲覧・カート追加・購入
    funnel     購入までのイベント数（計測漏れの診断用）
    hosts      ホスト名（カートが別ドメインで計測が切れていないかの確認）
    daily      日別の推移
"""

import argparse
import json
import os
from datetime import date, timedelta
from pathlib import Path

from dotenv import load_dotenv
from google.analytics.data_v1beta import BetaAnalyticsDataClient
from google.analytics.data_v1beta.types import (
    DateRange,
    Dimension,
    Filter,
    FilterExpression,
    FilterExpressionList,
    Metric,
    OrderBy,
    RunReportRequest,
)
from google.oauth2 import service_account

ROOT = Path(__file__).resolve().parent.parent
load_dotenv(ROOT / ".env")

SCOPES = ["https://www.googleapis.com/auth/analytics.readonly"]
CREDENTIALS_PATH = ROOT / os.getenv("GOOGLE_CREDENTIALS_PATH", "config/credentials/service-account.json")
PROPERTY_ID = os.getenv("GA4_PROPERTY_ID")

# 購入までの標準的な eコマースイベント（GA4 推奨イベント名）
FUNNEL_EVENTS = ["page_view", "view_item", "add_to_cart", "view_cart", "begin_checkout",
                 "add_shipping_info", "add_payment_info", "purchase"]


def client():
    creds = service_account.Credentials.from_service_account_file(str(CREDENTIALS_PATH), scopes=SCOPES)
    return BetaAnalyticsDataClient(credentials=creds)


def run(c, ranges, dims, mets, order_metric=None, limit=1000, dim_filter=None):
    req = RunReportRequest(
        property=f"properties/{PROPERTY_ID}",
        date_ranges=[DateRange(start_date=s, end_date=e, name=n) for n, s, e in ranges],
        dimensions=[Dimension(name=d) for d in dims],
        metrics=[Metric(name=m) for m in mets],
        limit=limit,
        dimension_filter=dim_filter,
        order_bys=[OrderBy(metric=OrderBy.MetricOrderBy(metric_name=order_metric), desc=True)] if order_metric else None,
    )
    res = c.run_report(req)
    dim_names = [h.name for h in res.dimension_headers]
    met_names = [h.name for h in res.metric_headers]
    rows = []
    for r in res.rows:
        row = {k: v.value for k, v in zip(dim_names, r.dimension_values)}
        for k, v in zip(met_names, r.metric_values):
            row[k] = float(v.value) if "." in v.value else int(v.value)
        rows.append(row)
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--days", type=int, default=28)
    args = ap.parse_args()

    if not PROPERTY_ID:
        raise SystemExit(".env に GA4_PROPERTY_ID を設定してください（.env.example 参照）")
    if not CREDENTIALS_PATH.exists():
        raise SystemExit(f"JSON キーが見つかりません: {CREDENTIALS_PATH}")

    end = date.today() - timedelta(days=1)
    start = end - timedelta(days=args.days - 1)
    prev_end = start - timedelta(days=1)
    prev_start = prev_end - timedelta(days=args.days - 1)
    ly_start, ly_end = start.replace(year=start.year - 1), end.replace(year=end.year - 1)
    cur = [("current", start.isoformat(), end.isoformat())]
    three = cur + [("previous", prev_start.isoformat(), prev_end.isoformat()),
                   ("last_year", ly_start.isoformat(), ly_end.isoformat())]

    c = client()
    out = {"period": {"current": f"{start} ~ {end}", "previous": f"{prev_start} ~ {prev_end}",
                      "last_year": f"{ly_start} ~ {ly_end}"}}

    out["overview"] = run(c, three, ["dateRange"],
                          ["activeUsers", "newUsers", "sessions", "engagedSessions", "userEngagementDuration",
                           "screenPageViews", "addToCarts", "checkouts", "ecommercePurchases",
                           "purchaseRevenue", "totalRevenue", "keyEvents"])
    for r in out["overview"]:
        r["avgEngagementSecPerUser"] = round(r["userEngagementDuration"] / r["activeUsers"], 1) if r["activeUsers"] else 0

    out["channels"] = run(c, cur, ["sessionSourceMedium"],
                          ["sessions", "activeUsers", "engagedSessions", "addToCarts",
                           "ecommercePurchases", "purchaseRevenue", "keyEvents"], "sessions", 100)
    out["landing"] = run(c, cur, ["landingPagePlusQueryString"],
                         ["sessions", "engagedSessions", "userEngagementDuration", "addToCarts",
                          "ecommercePurchases", "purchaseRevenue"], "sessions", 200)
    out["pages"] = run(c, cur, ["pagePath", "pageTitle"],
                       ["screenPageViews", "activeUsers", "userEngagementDuration"], "screenPageViews", 300)
    out["items"] = run(c, cur, ["itemName"],
                       ["itemsViewed", "itemsAddedToCart", "itemsPurchased", "itemRevenue"], "itemsViewed", 200)
    out["funnel"] = run(c, cur, ["eventName"], ["eventCount", "totalUsers"], "eventCount", 200,
                        FilterExpression(or_group=FilterExpressionList(expressions=[
                            FilterExpression(filter=Filter(field_name="eventName",
                                                           string_filter=Filter.StringFilter(value=e)))
                            for e in FUNNEL_EVENTS])))
    out["all_events"] = run(c, cur, ["eventName"], ["eventCount"], "eventCount", 200)
    out["hosts"] = run(c, cur, ["hostName"], ["sessions", "screenPageViews"], "sessions", 50)
    out["daily"] = run(c, cur, ["date"], ["activeUsers", "sessions", "ecommercePurchases", "purchaseRevenue"])
    out["daily"].sort(key=lambda r: r["date"])

    out_dir = ROOT / "data"
    out_dir.mkdir(exist_ok=True)
    path = out_dir / f"ga4_{date.today():%Y%m%d}.json"
    path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"保存しました: {path}")
    print(f"期間: {out['period']['current']}")
    found = {r["eventName"] for r in out["funnel"]}
    print("購入までのイベント: " + " / ".join(f"{e}{'○' if e in found else '×'}" for e in FUNNEL_EVENTS))


if __name__ == "__main__":
    main()
