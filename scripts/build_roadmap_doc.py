#!/usr/bin/env python3
"""ビジネスロードマップの説明資料（docx）を作る。Googleドライブでドキュメントに変換して使う。"""

import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
FIG = ROOT / "docs" / "figures"
OUT = sys.argv[1] if len(sys.argv) > 1 else "roadmap_doc.docx"
SHEET_URL = sys.argv[2] if len(sys.argv) > 2 else ""

doc = Document()
sec = doc.sections[0]
sec.left_margin = sec.right_margin = Cm(2)
sec.top_margin = sec.bottom_margin = Cm(2)

style = doc.styles["Normal"]
style.font.name = "Arial"
style.font.size = Pt(10.5)
style.element.rPr.rFonts.set(qn("w:eastAsia"), "Noto Sans JP")


def para(text, bold=False, size=None, color=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return p


def bullets(items):
    for t in items:
        doc.add_paragraph(t, style="List Bullet")


def figure(path, caption):
    doc.add_picture(str(path), width=Cm(17))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c = para(caption, size=9, color="666666")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER


doc.add_heading("HOT LOBSTER ビジネスロードマップ", level=0)
para("作成日：2026年12月7日　対象：hotlobster.jp（makeshop）", size=9, color="666666")
para("平常月でも月商100万円を安定して出すために、お客様が来てから買うまでの流れを数字で並べ、"
     "どこを伸ばすかを3つのKPIに絞りました。")

doc.add_heading("1. ロードマップ", level=1)
figure(FIG / "roadmap.png", "図1　お客様が来てから売上になるまでの流れ（直近28日：2026/11/6〜12/3）")
para("図の見方", bold=True)
bullets([
    "左から右へ、流入元 → 訪問者 → カート追加 → 決済 → 注文 → 売上 の順に並べています。",
    "箱の中の数字はその段階の人数・件数、矢印の上の数字は次の段階に進んだ割合です。",
    "上の2つの箱（メールとリピート客）は、検索を通らずに直接注文につながる流れです。",
    "灰色の点線は、今は数字が取れていない部分です（GA4の購入計測が8月末から止まっています）。",
])

doc.add_heading("2. わかったこと", level=1)
bullets([
    "訪問者の81%が検索から来ており、99%が初めての訪問です。リピートで戻ってくる流れがほとんどありません。",
    "訪問者のうちカートに入れるのは約1.1%です。",
    "決済の約半分（売上の48%）がAmazon Payです。",
    "月ごとの売上は13万〜70万円と大きく動きますが、訪問者数はほぼ横ばいです。売上の差は、買う理由がある時期かどうかで生まれています。",
])

doc.add_heading("3. KPIと目標", level=1)
para("平常月（2026年1〜10月の平均）は約24.5万円で、100万円まで約75.5万円足りません。"
     "KPIを3つ決め、そのうち2つが達成できれば100万円に届くように、1つあたり約37.8万円の上積みを目標にしました。")
table = doc.add_table(rows=1, cols=4)
table.style = "Light Grid Accent 2"
hdr = table.rows[0].cells
for i, t in enumerate(["", "指標", "現状 → 目標", "施策"]):
    hdr[i].text = t
rows = [
    ("KPI①", "購入率（訪問者→注文）", "0.5% → 1.4%", "季節ごとの特集、父の日"),
    ("KPI②", "クーポン利用の注文", "0件 → 月27件", "購入者に次回クーポンを同梱"),
    ("KPI③", "メール経由の注文", "未確認 → 月27件", "記念日・季節の案内メール"),
    ("KGI", "月商", "24.5万円 → 100万円", ""),
]
for r in rows:
    cells = table.add_row().cells
    for i, t in enumerate(r):
        cells[i].text = t
doc.add_paragraph()
figure(FIG / "target.png", "図2　月商100万円までの内訳")

doc.add_heading("4. 前提と注意", level=1)
bullets([
    "注文件数はまだ確認できていないため、トップページの商品価格から客単価を約1.4万円と推定して計算しています。"
    "makeshopの注文分析で件数を確認したら、スプレッドシートに入れて目標を計算し直します。",
    "2026年の月別売上は、makeshopのグラフから読み取った値です（±3万円程度の誤差があります）。",
    "KPI②・③の月27件は、今の注文数（11月で月50〜60件程度）から見ると高い目標です。期限や目標月商は相談して決めます。",
])

doc.add_heading("5. 次にやること", level=1)
bullets([
    "makeshopで注文件数を確認し、目標を実績ベースで計算し直す",
    "GA4の購入計測（purchase）を直し、どの特集・メールから売れたかを見られるようにする",
    "12月の購入者に次回クーポンを同梱する（KPI②の開始）",
    "施策カレンダーに沿って、1月の特集（新年会・景品）を12/24に公開する",
])
if SHEET_URL:
    p = para("数字の詳細と月ごとの記録：", size=9.5)
    r = p.add_run("HOT LOBSTER ビジネスロードマップ（スプレッドシート）")
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGBColor.from_string("1155CC")
    r.underline = True
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    rid = p.part.relate_to(SHEET_URL, RT.HYPERLINK, is_external=True)
    from docx.oxml import OxmlElement
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), rid)
    link.append(r._r)
    p._p.append(link)

doc.save(OUT)
print("saved", OUT)
