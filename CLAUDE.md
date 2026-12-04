# ホットロブスター通販サイト 分析プロジェクト

GA4 のデータを API で取得し、通販サイトの売上につながる改善点を探す。

## 使い方

```bash
source venv/bin/activate          # 初回は: python3 -m venv venv && pip install -r requirements.txt
python3 scripts/fetch_ga4.py      # 直近28日（--days 90 などで変更）
```

結果は `data/ga4_YYYYMMDD.json`（コミットしない）。

## 設定

- `.env` に `GA4_PROPERTY_ID` を書く（`.env.example` 参照）
- サービスアカウントの JSON キーを `config/credentials/service-account.json` に置く
- JSON キーと `.env` は `.gitignore` 済み。チャットにもコミットにも中身を出さない

## 分析の進め方

1. 「計測が正しいか」を先に確認する。`funnel` と `hosts` を見て、
   view_item / add_to_cart / purchase が記録されているか、カートが別ドメインで切れていないかを確かめる
2. 計測に問題がなければ、流入元・入口ページ・商品別にカート追加率と購入率を比べる
3. 今期・前期・前年同期を比べ、季節要因（お歳暮・クリスマス・母の日など）と施策の効果を分けて考える

## 説明のしかた

- ユーザーは GA4 の初心者。用語は初出で一言説明する
- 数字には「だから何をすべきか」まで添える
