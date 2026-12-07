#!/usr/bin/env python3
"""HOT LOBSTER ビジネスロードマップ（xlsx）を作る。Googleドライブにアップロードしてスプレッドシートに変換して使う。"""

import sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

OUT = sys.argv[1] if len(sys.argv) > 1 else "hotlobster_roadmap.xlsx"

FONT = "Arial"
RED = "8B1A1A"
BLUE = "0000FF"
GREEN = "008000"
YELLOW = "FFFF00"
BOX_FILL = "FBF3EE"
KPI_FILL = "C62828"

f_title = Font(name=FONT, size=14, bold=True)
f_note = Font(name=FONT, size=9, color="555555")
f_head = Font(name=FONT, bold=True, color="FFFFFF")
f_body = Font(name=FONT)
f_bold = Font(name=FONT, bold=True)
f_input = Font(name=FONT, color=BLUE)
f_link = Font(name=FONT, color=GREEN)
fill_head = PatternFill("solid", fgColor=RED)
fill_yellow = PatternFill("solid", fgColor=YELLOW)
fill_box = PatternFill("solid", fgColor=BOX_FILL)
fill_kpi = PatternFill("solid", fgColor=KPI_FILL)
thin = Side(style="thin", color="999999")
med = Side(style="medium", color="333333")
b_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)

NUM = "#,##0"
YEN = '#,##0"円"'
PCT = '0.0%;(0.0%);"-"'

SRC_GA4_SNAP = "Source: GA4 レポートのスナップショット（11/6〜12/3）、ユーザーのスクリーンショット 2026-12-04"
SRC_GA4_EVT = "Source: GA4 エンゲージメント > イベント（11/6〜12/3）、ユーザーのスクリーンショット 2026-12-04"
SRC_MS_28 = "Source: makeshop 売上分析（2026-11-06〜2026-12-03）、ユーザーのスクリーンショット 2026-12-04"
SRC_MS_NOV = "Source: makeshop 商品の売れ筋分析（2026/11/1〜11/30）"
SRC_STAGE = "Source: ユーザーが設定した段階目標（2026-12-07）"
DOC_URL = "https://docs.google.com/document/d/1T2BfsdK7TCtDkyJPTOzZlJYYgvt30pD8TvzA9MdWE6s/edit"
DOC_TITLE = "HOT LOBSTER サイト調査と売上を伸ばす施策（Googleドキュメント）"


def note(cell, text):
    cell.comment = Comment(text, "Claude")


def header(ws, row, labels, col=1):
    for i, label in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=label)
        c.font = f_head
        c.fill = fill_head
        c.alignment = center
        c.border = b_thin


def title(ws, text, sub=None, legend=True):
    ws["A1"] = text
    ws["A1"].font = f_title
    if sub:
        ws["A2"] = sub
        ws["A2"].font = f_note
    if legend:
        ws["A3"] = "凡例：青字＝入力値（出典はセルのメモ）、黄色＝未入力・要確認、黒字＝計算式、緑字＝他のシートの参照"
        ws["A3"].font = f_note


wb = Workbook()

# ---------------------------------------------------------------- 数値
ws_n = wb.active
ws_n.title = "数値"
title(ws_n, "現状の数値（直近28日）", "期間：2026/11/6〜12/3（GA4・makeshopの管理画面の数値）")
header(ws_n, 5, ["項目", "値", "単位", "メモ"])
rows = [
    ("訪問者（アクティブユーザー）", 3250, "人", "", SRC_GA4_SNAP),
    ("セッション", 3761, "回", "", SRC_GA4_SNAP),
    ("新規ユーザー", 3206, "人", "", SRC_GA4_SNAP),
    ("カート追加ユーザー（add_to_cart）", 37, "人", "一部のボタンで記録されていない可能性あり", SRC_GA4_EVT),
    ("Amazon Payボタン押下ユーザー", 38, "人", "", SRC_GA4_EVT),
    ("購入手続き開始ユーザー（begin_checkout）", 13, "人", "", SRC_GA4_EVT),
    ("売上（税込・キャンセル除外）", 794855, "円", "", SRC_MS_28),
    ("うちAmazon Pay", 380738, "円", "", SRC_MS_28 + "、支払方法＝Amazon Payで絞り込み"),
    ("注文件数", 48, "件", "商品別の注文件数の合計のため上限値（複数商品の注文は重複して数えられる）",
     "Source: makeshop 商品の売れ筋分析（2026/11/6〜12/3、注文件数順）の注文件数の合計。16商品の合計のため上限値。"
     "ユーザーのスクリーンショット 2026-12-07"),
    ("推定客単価（注文件数が未入力のときに使う）", 16000, "円",
     "注文件数を入力すると使われなくなる",
     SRC_MS_NOV + "の売上合計688,900円 ÷ 注文件数43件 ＝ 約16,021円を丸めた値。"
     "43件は商品別の合計（上限値）のため、実際の客単価はこれ以上。ユーザー提示 2026-12-07"),
]
r = 6
for label, val, unit, memo, src in rows:
    ws_n.cell(row=r, column=1, value=label).font = f_body
    c = ws_n.cell(row=r, column=2, value=val)
    c.number_format = NUM
    c.font = f_input
    if val is None or label.startswith("推定"):
        c.fill = fill_yellow
    if src:
        note(c, src)
    ws_n.cell(row=r, column=3, value=unit).font = f_body
    ws_n.cell(row=r, column=4, value=memo).font = f_note
    r += 1
# r == 16
ws_n.cell(row=16, column=1, value="計算").font = f_bold
calc = [
    (17, "決済開始ユーザー（Amazon Pay＋購入手続き）", "=B10+B11", NUM, "人", "同じ人が両方に数えられている可能性あり"),
    (18, "注文件数（計算に使う値）", '=IF(B14="",B12/B15,B14)', NUM, "件", ""),
    (19, "計算の状態", '=IF(B14="","推定（注文件数が未入力）","実績")', None, "", ""),
    (20, "客単価", "=IF(B18=0,0,B12/B18)", NUM, "円", ""),
    (21, "カート追加率（訪問者→カート追加）", "=IF(B6=0,0,B9/B6)", PCT, "", ""),
    (22, "決済開始率（カート追加→決済開始）", "=IF(B9=0,0,B17/B9)", PCT, "", "100%を超えるのはadd_to_cartの記録漏れのため"),
    (23, "購入率（訪問者→注文）", "=IF(B6=0,0,B18/B6)", PCT, "", ""),
    (24, "新規ユーザーの割合", "=IF(B6=0,0,B8/B6)", PCT, "", ""),
    (25, "Amazon Payの売上の割合", "=IF(B12=0,0,B13/B12)", PCT, "", ""),
]
for row, label, fml, fmt, unit, memo in calc:
    ws_n.cell(row=row, column=1, value=label).font = f_body
    c = ws_n.cell(row=row, column=2, value=fml)
    c.font = f_body
    if fmt:
        c.number_format = fmt
    ws_n.cell(row=row, column=3, value=unit).font = f_body
    ws_n.cell(row=row, column=4, value=memo).font = f_note

ws_n.cell(row=27, column=1, value="流入元（セッション）").font = f_bold
header(ws_n, 28, ["参照元 / メディア", "セッション", "割合"])
sources = [("google / organic", 2287), ("(direct) / (none)", 655), ("yahoo / organic", 633),
           ("bing / organic", 69), ("service.smt.docomo.ne.jp / referral", 40),
           ("chatgpt.com / ai-assistant", 31), ("websearch.rakuten.co.jp / referral", 6)]
for i, (name, v) in enumerate(sources):
    rr = 29 + i
    ws_n.cell(row=rr, column=1, value=name).font = f_body
    c = ws_n.cell(row=rr, column=2, value=v)
    c.font = f_input
    c.number_format = NUM
    ws_n.cell(row=rr, column=3, value=f"=IF($B$7=0,0,B{rr}/$B$7)").number_format = PCT
note(ws_n["A28"], SRC_GA4_SNAP + "、上位トラフィック獲得の表")
ws_n["A36"] = "その他"
ws_n["B36"] = "=B7-SUM(B29:B35)"
ws_n["C36"] = "=IF($B$7=0,0,B36/$B$7)"
ws_n["A37"] = "検索経由の合計（Google・Yahoo・Bing・docomo・楽天）"
ws_n["B37"] = "=B29+B31+B32+B33+B35"
ws_n["C37"] = "=IF($B$7=0,0,B37/$B$7)"
for a in ("A36", "A37"):
    ws_n[a].font = f_body
ws_n["A37"].font = f_bold
for a in ("B36", "B37"):
    ws_n[a].number_format = NUM
for a in ("C36", "C37"):
    ws_n[a].number_format = PCT
ws_n.column_dimensions["A"].width = 44
ws_n.column_dimensions["B"].width = 16
ws_n.column_dimensions["C"].width = 10
ws_n.column_dimensions["D"].width = 48
ws_n.freeze_panes = "A6"

# ---------------------------------------------------------------- 月次実績
ws_m = wb.create_sheet("月次実績")
title(ws_m, "月次実績と目標", "2026年11月は売れ筋分析の実績、それ以外の月はmakeshopの月別グラフから読み取った値"
      "（±3万円程度の誤差あり）。2027年は毎月5日に前月分を入力する")
header(ws_m, 5, ["月", "売上（円）", "注文件数", "訪問者", "クーポン利用注文", "LINE・メール経由注文",
                 "初回クーポン利用件数", "次回クーポン利用件数", "LINE友だち数", "メルマガ登録者数",
                 "客単価", "購入率", "目標月商", "達成率"])
sales_2026 = [80000, 150000, 190000, 390000, 270000, 160000, 410000, 420000, 130000, 250000, 688900, 157777]
orders_2026 = {10: 43}  # 11月（売れ筋分析の商品別合計。上限値）
INPUT_COLS = (3, 4, 5, 6, 7, 8, 9, 10)
months = [f"2026-{m:02d}" for m in range(1, 13)] + [f"2027-{m:02d}" for m in range(1, 13)]
for i, mon in enumerate(months):
    rr = 6 + i
    ws_m.cell(row=rr, column=1, value=mon).font = f_body
    sv = sales_2026[i] if i < 12 else None
    c = ws_m.cell(row=rr, column=2, value=sv)
    c.font = f_input
    c.number_format = NUM
    for col in INPUT_COLS:
        cc = ws_m.cell(row=rr, column=col, value=orders_2026.get(i) if col == 3 else None)
        cc.font = f_input
        cc.number_format = NUM
    if i >= 12:
        for col in (2,) + INPUT_COLS:
            ws_m.cell(row=rr, column=col).fill = fill_yellow
    ws_m.cell(row=rr, column=11, value=f'=IF(OR(B{rr}="",C{rr}=""),"",B{rr}/C{rr})').number_format = NUM
    ws_m.cell(row=rr, column=12, value=f'=IF(OR(C{rr}="",D{rr}=""),"",C{rr}/D{rr})').number_format = PCT
    t = ws_m.cell(row=rr, column=13, value="='KPI設定'!$B$5")
    t.font = f_link
    t.number_format = NUM
    ws_m.cell(row=rr, column=14, value=f'=IF(B{rr}="","",B{rr}/M{rr})').number_format = PCT
note(ws_m["B6"], "Source: makeshop 売上分析（月表示、2026-01〜2026-12）の累計グラフから各月の伸び幅を読み取り。ユーザーのスクリーンショット 2026-12-04")
note(ws_m["B16"], SRC_MS_NOV + "の売上合計 688,900円。ユーザー提示 2026-12-07")
note(ws_m["C16"], SRC_MS_NOV + "の注文件数の合計 43件。商品別の件数の合計のため上限値（実際の注文件数はこれ以下）。ユーザー提示 2026-12-07")
note(ws_m["B17"], "Source: makeshop 売上分析「今月の受注金額」¥157,777（12/1〜12/3のみ）。2026-12-04")
ws_m["A31"] = "平常月の平均（2026年1〜10月）"
ws_m["A31"].font = f_bold
ws_m["B31"] = "=AVERAGE(B6:B15)"
ws_m["B31"].number_format = NUM
ws_m["A32"] = "2026年の合計（12/3まで）"
ws_m["B32"] = "=SUM(B6:B17)"
ws_m["B32"].number_format = NUM
ws_m["A33"] = "makeshop表示の累計（照合用）"
ws_m["B33"] = 3330321
ws_m["B33"].font = f_input
ws_m["B33"].number_format = NUM
note(ws_m["B33"], "Source: makeshop 売上分析（2026-01〜2026-12）の累計グラフ上端の値 ¥3,330,321。2026-12-04")
ws_m["A34"] = "読み取り値との差"
ws_m["B34"] = "=B33-B32"
ws_m["B34"].number_format = NUM
ws_m.column_dimensions["A"].width = 30
for col in "BCDEFGHIJKLMN":
    ws_m.column_dimensions[col].width = 14
ws_m.freeze_panes = "B6"
chart = BarChart()
chart.type = "col"
chart.title = "2026年の月別売上と目標月商"
chart.y_axis.title = "円"
chart.add_data(Reference(ws_m, min_col=2, min_row=5, max_row=17), titles_from_data=True)
chart.add_data(Reference(ws_m, min_col=13, min_row=5, max_row=17), titles_from_data=True)
chart.set_categories(Reference(ws_m, min_col=1, min_row=6, max_row=17))
chart.height = 9
chart.width = 20
ws_m.add_chart(chart, "P5")

# ---------------------------------------------------------------- KPI設定
ws_k = wb.create_sheet("KPI設定")
title(ws_k, "KGIとKPIの目標値",
      "考え方：KPIの数をnとして、n−1個が目標どおり改善すれば目標月商に届くように1つあたりの目標を決める（1つは予備）")
header(ws_k, 4, ["項目", "値", "メモ"])
krows = [
    (5, "目標月商（KGI）", 1000000, NUM, "input", "Source: ユーザーが設定した目標（2026-12-04）"),
    (6, "基準月商（2026年1〜10月の平均）", "='月次実績'!B31", NUM, "link", None),
    (7, "目標までの差", "=B5-B6", NUM, None, None),
    (8, "KPIの数", 3, "0", "input", "Source: KPI選定シートで採用した数"),
    (9, "1つのKPIで上積みする売上", "=IF(B8<=1,B7,B7/(B8-1))", NUM, None, None),
    (10, "客単価", "='数値'!B20", NUM, "link", None),
    (11, "1つのKPIで増やす注文件数（月）", "=IF(B10=0,0,ROUNDUP(B9/B10,0))", NUM, None, None),
    (12, "基準の注文件数（月）", "=IF(B10=0,0,B6/B10)", "#,##0.0", None, None),
    (13, "訪問者（月）", "='数値'!B6", NUM, "link", None),
]
for row, label, val, fmt, kind, src in krows:
    ws_k.cell(row=row, column=1, value=label).font = f_body
    c = ws_k.cell(row=row, column=2, value=val)
    c.number_format = fmt
    c.font = f_input if kind == "input" else f_link if kind == "link" else f_body
    if src:
        note(c, src)
ws_k["C10"] = "注文件数が未入力の間は推定客単価（数値シート）"
ws_k["C13"] = "直近28日の値。月による変化は小さい"
for a in ("C10", "C13"):
    ws_k[a].font = f_note

header(ws_k, 15, ["区分", "指標", "対応する施策", "現状", "目標", "測る場所"])
kpis = [
    ("KPI①", "購入率（訪問者→注文）", "季節ごとの特集、父の日", "=IF(B13=0,0,B12/B13)", "=IF(B13=0,0,(B12+B11)/B13)", PCT,
     "makeshopの注文件数 ÷ GA4の訪問者"),
    ("KPI②", "クーポン利用の注文件数（月）", "購入者に次回クーポンを同梱", 0, 24, NUM, "makeshop クーポン分析"),
    ("KPI③", "LINE・メール経由の注文", "記念日・季節の案内（LINE・メール）", None, 24, NUM,
     "LINE・メール専用クーポンの利用件数、またはGA4（購入計測の修正後）"),
    ("KPI③の手前", "LINE友だち数", "公式LINEを開設（2026年12月）", None, None, NUM, "LINE公式アカウントの管理画面"),
    ("KPI③の手前", "メルマガ登録者数", "購入時・同梱物で登録を案内（施策C1）", None, None, NUM,
     "makeshop 会員分析（メルマガ受け取り人数）"),
    ("KGI", "月商", "", "=B6", "=B5", NUM, "makeshop 売上分析"),
]
for i, (kind, ind, act, now, goal, fmt, where) in enumerate(kpis):
    rr = 16 + i
    vals = [kind, ind, act, now, goal, where]
    for j, v in enumerate(vals):
        c = ws_k.cell(row=rr, column=1 + j, value=v)
        c.border = b_thin
        c.alignment = wrap
        c.font = f_body
    if kind.endswith("手前"):
        ws_k.cell(row=rr, column=1).font = f_bold
        ws_k.cell(row=rr, column=1).fill = fill_box
    else:
        ws_k.cell(row=rr, column=1).font = Font(name=FONT, bold=True, color="FFFFFF")
        ws_k.cell(row=rr, column=1).fill = fill_kpi if kind != "KGI" else fill_head
    ws_k.cell(row=rr, column=4).number_format = fmt
    ws_k.cell(row=rr, column=5).number_format = fmt
note(ws_k["D17"], "Source: makeshop 売上分析 クーポン分析（11/6〜12/3）でクーポン利用0件。2026-12-04")
ws_k["D17"].font = f_input
for a in ("E17", "E18"):
    ws_k[a].font = f_input
    note(ws_k[a], "Source: ユーザーが設定した最終目標（2026-12-07）。客単価16,000円で計算した値。実績の客単価での計算値はB11")
ws_k["D18"].fill = fill_yellow
ws_k["D18"].font = f_input
note(ws_k["D18"], "LINE・メルマガの配信状況と、LINE・メール経由の注文件数を確認して入力する")
for a, memo in (("D19", "未確認。公式LINEの開設後、LINE公式アカウントの管理画面で友だち数を確認して入力する"),
                ("D20", "未確認。makeshopの会員分析でメルマガ受け取り人数を確認して入力する")):
    ws_k[a].fill = fill_yellow
    ws_k[a].font = f_input
    note(ws_k[a], memo)
ws_k["A23"] = "3つのKPIがすべて目標どおりになると、基準月商＋上積み×3になり、目標月商を上回る（1つが未達でも届く）"
ws_k["A23"].font = f_note
ws_k["A24"] = "全KPI達成時の月商（見込み）"
ws_k["B24"] = "=B6+B9*B8"
ws_k["B24"].number_format = NUM

# 段階目標（KPI②③）
ws_k["A26"] = "KPI②③の段階目標（月あたりの件数の目安）"
ws_k["A26"].font = f_bold
header(ws_k, 27, ["区分", "指標", "3か月後（2027年3月）", "6か月後（2027年6月）", "12か月後（2027年12月）"])
for rr, kind, ind, final in ((28, "KPI②", "クーポン利用の注文件数", "=E17"),
                             (29, "KPI③", "LINE・メール経由の注文", "=E18")):
    for j, v in enumerate([kind, ind, 5, 10, final]):
        c = ws_k.cell(row=rr, column=1 + j, value=v)
        c.border = b_thin
        c.font = f_body
        if j >= 2:
            c.number_format = NUM
        if j in (2, 3):
            c.font = f_input
            note(c, SRC_STAGE)
    ws_k.cell(row=rr, column=1).font = Font(name=FONT, bold=True, color="FFFFFF")
    ws_k.cell(row=rr, column=1).fill = fill_kpi
ws_k["A30"] = "12か月後は最終目標（E17・E18）を参照する。最終目標は月商目標からの計算値（B11）ではなく、24件で固定している"
ws_k["A30"].font = f_note
ws_k.column_dimensions["A"].width = 34
ws_k.column_dimensions["B"].width = 30
ws_k.column_dimensions["C"].width = 30
ws_k.column_dimensions["D"].width = 12
ws_k.column_dimensions["E"].width = 12
ws_k.column_dimensions["F"].width = 40

# ---------------------------------------------------------------- KPI選定
ws_s = wb.create_sheet("KPI選定")
title(ws_s, "KPIの選定（SMARTでの評価）",
      "SpecificとMeasurableを満たす指標に絞り、Actionable・Realistic・Time-boundで評価した案。社内で確認して確定する", legend=False)
header(ws_s, 4, ["指標", "対応する施策", "Actionable（実行できるか）", "Realistic（現実的か）",
                 "Time-bound（期限を決められるか）", "評価", "採用"])
sel = [
    ("購入率（訪問者→注文）", "季節ごとの特集、父の日",
     "○ 特集ページは自社で作れる", "○ 需要期の月は平常月の約3倍売れている",
     "○ 施策カレンダーで公開時期が決まっている", "◎", "KPI①"),
    ("クーポン利用の注文件数", "購入者に次回クーポンを同梱",
     "○ makeshopのクーポン機能で発行できる", "○ 現状は利用0件で、増やせる余地が大きい",
     "○ 12月の発送分から始められる", "◎", "KPI②"),
    ("LINE・メール経由の注文", "記念日・季節の案内（LINE・メール）",
     "○ メルマガ機能があり、公式LINEは12月に開設する", "△ LINE友だち数とメルマガ登録者数がまだわからない",
     "○ 施策カレンダーで配信日を決める", "○", "KPI③"),
    ("客単価", "送料無料ライン、セット商品",
     "○ 価格と送料の設定で変えられる", "△ 価格の方針を社長と相談する必要がある",
     "△ 方針が決まるまで日程を立てられない", "○", "候補"),
    ("訪問者数", "SEO、需要期の広告",
     "△ 広告は購入計測が直るまで効果を測れない", "△ 2026年7〜12月の訪問者はほぼ横ばい",
     "△ 購入計測の修正が先", "△", "後回し"),
    ("カート追加率", "商品ページの改善",
     "△ add_to_cartが一部で記録されていない", "△ 正しい現状値がわからない",
     "△ 計測の修正が先", "×", "見送り"),
]
for i, rowv in enumerate(sel):
    rr = 5 + i
    for j, v in enumerate(rowv):
        c = ws_s.cell(row=rr, column=1 + j, value=v)
        c.font = f_body
        c.alignment = wrap if j < 5 else center
        c.border = b_thin
    if rowv[6].startswith("KPI"):
        ws_s.cell(row=rr, column=7).font = Font(name=FONT, bold=True, color="FFFFFF")
        ws_s.cell(row=rr, column=7).fill = fill_kpi
for col, w in zip("ABCDEFG", [22, 24, 30, 30, 30, 8, 10]):
    ws_s.column_dimensions[col].width = w

# ---------------------------------------------------------------- 施策カレンダー
ws_c = wb.create_sheet("施策カレンダー")
title(ws_c, "施策カレンダー（2026年12月〜2027年）",
      "特集は需要日の約1か月前に公開する。メールは購入者に、前年の同じ時期の購入をもとに送る", legend=False)
ws_c["A3"] = f'=HYPERLINK("{DOC_URL}","施策の詳細：{DOC_TITLE}")'
header(ws_c, 4, ["月", "需要・イベント", "特集（公開の目安）", "メール（配信の目安）", "クーポン", "サイト・LINE",
                 "担当", "状態"])
cal = [
    ("2026年12月", "クリスマス、年末年始", "", "", "次回クーポンの同梱を開始",
     "公式LINEを開設、2026年末・2027年始のお知らせを掲載"),
    ("1月", "新年会・景品、お年賀", "新年会・景品の特集（12/24公開）", "12月購入者へクーポンの案内（1月中旬）", "12月の同梱クーポン（期限3/31）",
     "「初めての方へ」の入口位置テスト（1/6〜2/2）"),
    ("2月", "バレンタイン、記念日", "記念日ディナーの特集（1月中旬）", "記念日の案内（2/1）", "初回クーポンを続けるか判断（2月初め）",
     "入口位置テストの結果を確認（2月初め）"),
    ("3月", "ホワイトデー、送別会", "ホワイトデー・送別会の特集（2月中旬）", "ホワイトデーの案内（3/1）", "期限前のお知らせ（3月中旬）"),
    ("4月", "お花見、GWの準備", "GWホームパーティーの特集（4月上旬）", "GWの案内（4月中旬）", "2026年4月に売上が多かった理由を確認する"),
    ("5月", "母の日（5/9）、GW", "母の日の特集（4/10公開）", "母の日のお届け締め切りの案内（4/20）", ""),
    ("6月", "父の日（6/20）", "父の日の特集（5/10公開、母の日の翌日）", "父の日の案内（5月下旬）と締め切りの案内（6月上旬）", ""),
    ("7月", "お中元、BBQ、夏休み", "お中元・BBQの特集（6月中旬）", "夏の案内（7/1）", ""),
    ("8月", "お盆の帰省、BBQ", "BBQの特集を継続", "お盆の案内（8/1）", ""),
    ("9月", "敬老の日（9/20）、連休", "敬老の日の特集（8月中旬）", "敬老の日の案内（9/1）", ""),
    ("10月", "ハロウィン、記念日", "秋のホームパーティーの特集（9月下旬）", "秋の案内（10月上旬）", ""),
    ("11月", "お歳暮、いい夫婦の日（11/22）", "お歳暮の特集（10月中旬）", "お歳暮の案内（11/1、11/15）", ""),
    ("12月", "クリスマス、年末年始", "クリスマスの特集（11月上旬）、年末年始のお届け締め切り", "クリスマスの案内（12/1、12/15）", "購入者全員に次回クーポンを同梱"),
    ("通年", "誕生日、結婚記念日", "", "前年に購入した日の約3週間前に案内", ""),
]
for i, rowv in enumerate(cal):
    rr = 5 + i
    for j in range(8):
        v = rowv[j] if j < len(rowv) else ""
        c = ws_c.cell(row=rr, column=1 + j, value=v if v != "" else None)
        c.font = f_body
        c.alignment = wrap
        c.border = b_thin
    ws_c.cell(row=rr, column=8).fill = fill_yellow
for col, w in zip("ABCDEFGH", [12, 26, 36, 36, 30, 36, 10, 10]):
    ws_c.column_dimensions[col].width = w
ws_c.freeze_panes = "B5"

# ---------------------------------------------------------------- ロードマップ（先頭）
ws_r = wb.create_sheet("ロードマップ", 0)
ws_r["A1"] = "HOT LOBSTER ビジネスロードマップ（月あたり）"
ws_r["A1"].font = f_title
ws_r["A2"] = "□＝場（数）、→＝遷移率、赤＝KPI、濃い赤＝KGI。現状は直近28日（2026/11/6〜12/3）、目標はKPI設定シートから参照"
ws_r["A2"].font = f_note
ws_r["A3"] = '=IF(\'数値\'!B14="","※注文件数が未入力のため、注文件数・購入率・客単価は推定客単価で計算しています","")'
ws_r["A3"].font = Font(name=FONT, size=9, color="C62828")

for col in "ACEGIKM":
    ws_r.column_dimensions[col].width = 3 if col in "AM" else 11
for col in "BDFHJL":
    ws_r.column_dimensions[col].width = 20
ws_r.column_dimensions["B"].width = 32


def box(rng, formula, fill=fill_box, font=f_bold):
    ws_r.merge_cells(rng)
    first = rng.split(":")[0]
    c = ws_r[first]
    c.value = formula
    c.alignment = center
    c.font = font
    c.fill = fill
    # 外枠
    from openpyxl.utils.cell import range_boundaries
    c1, r1, c2, r2 = range_boundaries(rng)
    for rr in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws_r.cell(row=rr, column=cc)
            cell.border = Border(left=med if cc == c1 else None, right=med if cc == c2 else None,
                                 top=med if rr == r1 else None, bottom=med if rr == r2 else None)
            if fill:
                cell.fill = fill


def arrow(cell, formula):
    c = ws_r[cell]
    c.value = formula
    c.alignment = center
    c.font = Font(name=FONT, bold=True, size=11)


N = "'数値'!"
K = "'KPI設定'!"
# 上段：リピートとメール
box("F6:F8", f'="KPI③の手前"&CHAR(10)&"LINE友だち "&IF({K}D19="","未確認",TEXT({K}D19,"#,##0")&"人")'
            f'&CHAR(10)&"メルマガ登録 "&IF({K}D20="","未確認",TEXT({K}D20,"#,##0")&"人")')
arrow("G7", "→")
box("H6:H8", f'="記念日・季節の"&CHAR(10)&"LINE・メール経由の注文"&CHAR(10)&"目標 "&TEXT({K}E18,"#,##0")&"件"')
box("J6:J8", f'="リピート客"&CHAR(10)&"（次回クーポン）"&CHAR(10)&"現状 "&TEXT({K}D17,"#,##0")&"件 → 目標 "&TEXT({K}E17,"#,##0")&"件"')
arrow("I7", "↘")
arrow("J9", "↓")
# 本線
box("B10:B13", '="流入元"&CHAR(10)&"検索経由 "&TEXT(' + N + 'C37,"0%")')
arrow("C11", "→")
box("D10:D13", f'="訪問者"&CHAR(10)&TEXT({N}B6,"#,##0")&"人"&CHAR(10)&"（新規 "&TEXT({N}B24,"0%")&"）"')
arrow("E11", f'="→"&CHAR(10)&TEXT({N}B21,"0.0%")')
box("F10:F13", f'="カート追加"&CHAR(10)&TEXT({N}B9,"#,##0")&"人"')
arrow("G11", f'="→"&CHAR(10)&TEXT({N}B22,"0%")')
box("H10:H13", f'="決済開始"&CHAR(10)&TEXT({N}B17,"#,##0")&"人"&CHAR(10)&"（Amazon Pay "&TEXT({N}B10,"#,##0")&"）"')
arrow("I11", "→")
box("J10:J13", f'="注文"&CHAR(10)&TEXT({N}B18,"#,##0")&"件"&CHAR(10)&"客単価 "&TEXT({N}B20,"#,##0")&"円"')
arrow("K11", "→")
box("L10:L13", f'="売上"&CHAR(10)&TEXT({N}B12,"#,##0")&"円"&CHAR(10)&"（Amazon Pay "&TEXT({N}B25,"0%")&"）"')
# KPI吹き出し
kfont = Font(name=FONT, bold=True, color="FFFFFF")
def steps(r):
    return "&\"→\"&".join(f'TEXT({K}{c}{r},"#,##0")' for c in "CDE")


box("H4:H5", f'="KPI③"&CHAR(10)&"LINE・メール経由 "&{steps(29)}&"件/月"', fill=fill_kpi, font=kfont)
box("J4:J5", f'="KPI②"&CHAR(10)&"クーポン利用 "&{steps(28)}&"件/月"', fill=fill_kpi, font=kfont)
box("D15:J16", f'="KPI①　購入率（訪問者→注文）"&CHAR(10)&TEXT({K}D16,"0.0%")&" → "&TEXT({K}E16,"0.0%")&"（季節ごとの特集・父の日）"', fill=fill_kpi, font=kfont)
box("L15:L16", f'="KGI　月商"&CHAR(10)&TEXT({K}E21,"#,##0")&"円"', fill=fill_head, font=kfont)
ws_r["L17"] = f'="基準（平常月）"&TEXT({K}D21,"#,##0")&"円"'
ws_r["L17"].font = f_note
ws_r["L17"].alignment = center

# 流入元の内訳
ws_r["B19"] = "流入元の内訳（セッション）"
ws_r["B19"].font = f_bold
for i in range(7):
    rr = 20 + i
    a = ws_r.cell(row=rr, column=2, value=f"={N}A{29 + i}")
    a.font = f_link
    b = ws_r.cell(row=rr, column=3, value=f"={N}B{29 + i}")
    b.font = f_link
    b.number_format = NUM
ws_r["B27"] = "その他"
ws_r["C27"] = f"={N}B36"
ws_r["C27"].number_format = NUM
ws_r["C27"].font = f_link
for rr in range(10, 14):
    ws_r.row_dimensions[rr].height = 18
for rr in (6, 7, 8, 15, 16):
    ws_r.row_dimensions[rr].height = 20
for rr in (4, 5):
    ws_r.row_dimensions[rr].height = 23

ws_r["F19"] = "見えていない数字（取得を進める）"
ws_r["F19"].font = f_bold
gaps = [
    "• 注文件数：makeshopの注文分析で確認する",
    "• 購入の流入元：GA4の購入計測（purchase）が8月末から止まっている",
    "• 商品ページの閲覧（view_item）：GA4に記録されていない",
    "• LINE・メール経由の注文：LINE友だち数とメルマガ登録者数を確認する",
]
for i, t in enumerate(gaps):
    ws_r.cell(row=20 + i, column=6, value=t).font = f_body
ws_r["F25"] = "施策の詳細"
ws_r["F25"].font = f_bold
ws_r["F26"] = f'=HYPERLINK("{DOC_URL}","{DOC_TITLE}")'
ws_r["F26"].font = Font(name=FONT, color="1155CC", underline="single")

# ---------------------------------------------------------------- データ出典（最後）
ws_d = wb.create_sheet("データ出典")
header(ws_d, 1, ["書き込み先", "出典", "対象", "取得方法", "依頼内容", "条件", "取得日", "依頼者",
                 "行数", "取得後の変更", "メモ"])
ds = [
    ("数値!B6:B8、数値!A28:B35", "GA4", "レポートのスナップショット（プロパティ312672574）", "ユーザーのスクリーンショットから転記",
     "GA4の見方を知りたい", "過去28日（2026/11/6〜12/3）", "2026-12-04", "", "10", "なし", ""),
    ("数値!B9:B11", "GA4", "エンゲージメント > イベント", "ユーザーのスクリーンショットから転記",
     "イベントの一覧を確認", "過去28日（2026/11/6〜12/3）", "2026-12-04", "", "3", "なし", "総ユーザー数を使用"),
    ("数値!B12:B13", "makeshop", "分析・販促管理 > 売上分析", "ユーザーのスクリーンショットから転記",
     "売上と支払方法の内訳を確認", "2026/11/6〜12/3（支払方法：すべて／Amazon Pay）", "2026-12-04", "", "2", "なし", ""),
    ("月次実績!A5:B17、月次実績!B33", "makeshop", "分析・販促管理 > 売上分析（月表示）", "ユーザーのスクリーンショットから読み取り",
     "過去12か月の月別売上を確認", "2026-01〜2026-12", "2026-12-04", "", "12", "累計グラフの伸び幅から各月の値を算出",
     "目盛りからの読み取りのため±3万円程度の誤差あり。12月は12/1〜12/3のみ。11月（B16）は7行目の実績に差し替え済み"),
    ("数値!B15", "HOT LOBSTER トップページ", "https://www.hotlobster.jp/", "ユーザーのスクリーンショットから推定",
     "クリスマス仕様のページを確認", "", "2026-12-04", "", "1", "商品価格と送料から客単価を推定",
     "superseded：2026-12-07に7行目の値（16,000円）に差し替え"),
    ("数値!B15、月次実績!B16:C16", "makeshop", "分析・販促管理 > 売れ筋分析（商品の売れ筋分析）", "ユーザーが管理画面の数値を提示",
     "11月の実績を入れる", "2026/11/1〜11/30", "2026-12-07", "", "2",
     "売上688,900円÷注文43件＝約16,021円を丸めて数値!B15に16,000円として入力",
     "注文件数は商品別の件数の合計のため上限値（複数商品の注文は重複して数えられる）。実際の客単価は16,021円以上"),
    ("数値!B14", "makeshop", "分析・販促管理 > 売れ筋分析（商品の売れ筋分析）", "ユーザーのスクリーンショットから転記",
     "直近28日の注文件数を入れる", "2026/11/6〜12/3、注文件数順", "2026-12-07", "", "16", "16商品の注文件数を合計（48件）",
     "商品別の合計のため上限値。同じ画面の売上合計は753,160円で、売上分析の794,855円との差は送料などとみられる"),
]
for i, rowv in enumerate(ds):
    for j, v in enumerate(rowv):
        c = ws_d.cell(row=2 + i, column=1 + j, value=v)
        c.font = f_body
        c.alignment = wrap
        c.border = b_thin
for col, w in zip("ABCDEFGHIJK", [26, 14, 30, 22, 22, 26, 12, 10, 6, 24, 30]):
    ws_d.column_dimensions[col].width = w

for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if c.font and c.font.name != FONT:
                c.font = Font(name=FONT, bold=c.font.bold, color=c.font.color, size=c.font.size)

wb.save(OUT)
print("saved", OUT)
