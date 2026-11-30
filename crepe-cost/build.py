# -*- coding: utf-8 -*-
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from data import MATERIALS, PREP, PREP_NAMES, PRODUCTS, SET_PRICE

OUT = sys.argv[1]
FONT = "Meiryo UI"
HEAD = PatternFill("solid", fgColor="8B4A5C")
INPUT = PatternFill("solid", fgColor="FFF2CC")
CALC = PatternFill("solid", fgColor="F3F3F3")
SUB = PatternFill("solid", fgColor="F8E1E7")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
OK = PatternFill("solid", fgColor="D9EAD3")
NG = PatternFill("solid", fgColor="F4CCCC")
LOW = PatternFill("solid", fgColor="CFE2F3")

wb = Workbook()


def header(ws, row, cols, widths=None):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = HEAD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BOX
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.row_dimensions[row].height = 32


def style(cell, fill=None, fmt=None, bold=False):
    cell.font = Font(name=FONT, bold=bold)
    cell.border = BOX
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt


def title(ws, text, note):
    ws["A1"] = text
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="8B4A5C")
    ws["A2"] = note
    ws["A2"].font = Font(name=FONT, size=9, color="666666")


# ---------------- 0. 設定・使い方
ws0 = wb.active
ws0.title = "設定・使い方"
title(ws0, "くるっとドルチェ 商品原価管理表", "黄色セル＝入力（変更可）／灰色セル＝自動計算。仕入価格・使用量はすべて「想定」です。実際の請求書・計量値に置き換えてください。")
rows = [
    ("目標 食材原価率（下限）", 0.20, "0%"),
    ("目標 食材原価率（上限）", 0.28, "0%"),
    ("売価の税抜換算（税込価格なら1.08 または 1.10 を入力）", 1.00, "0.00"),
]
ws0["A4"] = "■ 設定"
ws0["A4"].font = Font(name=FONT, bold=True)
for i, (k, v, f) in enumerate(rows, 5):
    style(ws0.cell(row=i, column=1, value=k))
    c = ws0.cell(row=i, column=2, value=v)
    style(c, INPUT, f)
ws0.column_dimensions["A"].width = 58
ws0.column_dimensions["B"].width = 14
LO, HI, TAX = "'設定・使い方'!$B$5", "'設定・使い方'!$B$6", "'設定・使い方'!$B$7"

guide = [
    "■ シート構成",
    "1. 商品管理表 … 全商品の売価・食材原価・原価率・判定・粗利の一覧（このシートを毎月確認）",
    "2. 材料明細 … 商品1個あたりの具材と使用量（g・ml・枚）。使用量を変えると原価が自動で再計算されます",
    "3. 材料マスタ … 仕入価格・内容量・歩留まり → 1g（1個）あたりの実質単価",
    "4. 仕込みレシピ … 自家製の紅茶生地・ホイップ・ティラミスクリームの配合と1gあたり原価",
    "5. カテゴリ集計 … カテゴリ別の平均原価率と範囲外の品目数",
    "",
    "■ 計算ルール",
    "・食材原価率 ＝ 食材原価 ÷（販売価格 ÷ 税抜換算）。包材（包装紙・カップ・ストロー等）は食材原価に含めず、参考として「包材込み原価率」を表示します",
    "・実質単価 ＝ 仕入価格 ÷ 内容量 ÷ 歩留まり（例：バナナは皮を除く可食部65%で計算）",
    "・判定：目標下限未満＝「低い（盛り付け見直し可）」、上限超＝「要改善」、範囲内＝「OK」",
    "・店舗限定価格 ＝ メニュー表の「クレープ全品50円引き」適用時の価格。キャンペーン時の参考値です",
    "・ドリンクのセット価格（ジュース+150円／コーヒー200円）時の原価率も参考表示します",
    "",
    "■ 毎月の運用",
    "① 仕入価格が変わったら「材料マスタ」の黄色セルを更新 → 全商品の原価が自動更新",
    "② 実際に計量した使用量を「材料明細」に反映（盛り付けのブレ確認）",
    "③「商品管理表」で要改善の商品を確認 → 使用量の調整、仕入先の変更、価格改定を検討",
    "",
    "■ 注意",
    "・仕入価格は業務用食材の一般的な水準を想定した仮の数値です（根拠となる実績値ではありません）",
    "・いちご等の季節食材は時期により価格が大きく変動します。月1回は単価を見直してください",
    "・氷は購入氷として食材原価に含めています（製氷機を使う場合は0円に変更可）",
]
for i, g in enumerate(guide, 10):
    c = ws0.cell(row=i, column=1, value=g)
    c.font = Font(name=FONT, bold=g.startswith("■"))

# ---------------- 3. 材料マスタ
wm = wb.create_sheet("材料マスタ")
title(wm, "材料マスタ（仕入価格は想定・税抜）", "黄色セルを実際の仕入値に更新してください。M始まりは自家製（仕込みレシピから自動計算）。")
header(wm, 4, ["コード", "材料名", "区分", "仕入単位", "仕入価格(円)", "内容量", "単位", "歩留まり", "実質単価(円/単位)"],
       [8, 30, 7, 14, 12, 10, 7, 10, 16])
r = 5
for code, name, kind, unit, price, qty, un, y in MATERIALS:
    vals = [code, name, kind, unit, price, qty, un, y]
    for j, v in enumerate(vals, 1):
        c = wm.cell(row=r, column=j, value=v)
        style(c, INPUT if j in (4, 5, 6, 8) else None, "#,##0" if j in (5, 6) else ("0%" if j == 8 else None))
    c = wm.cell(row=r, column=9, value=f"=IFERROR(E{r}/F{r}/H{r},0)")
    style(c, CALC, "#,##0.000")
    r += 1
MAT_LAST_FIXED = r - 1
prep_rows = {}
for code in PREP:
    prep_rows[code] = r
    vals = [code, PREP_NAMES[code], "食材", "自家製", None, None, "g", None]
    for j, v in enumerate(vals, 1):
        style(wm.cell(row=r, column=j, value=v), SUB)
    r += 1
MAT_LAST = r - 1
wm.freeze_panes = "C5"
MAT_RANGE = f"材料マスタ!$A$5:$I${MAT_LAST}"

# ---------------- 4. 仕込みレシピ
wp = wb.create_sheet("仕込みレシピ")
title(wp, "仕込みレシピ（自家製の半製品）", "1回の仕込み量と配合。できあがり1gあたりの原価が材料マスタ（M01〜M03）に連動します。")
header(wp, 4, ["仕込み品", "材料コード", "材料名", "使用量", "単位", "単価", "原価(円)"], [26, 10, 30, 10, 7, 12, 12])
r = 5
for code, (pname, items) in PREP.items():
    start = r
    for m, q in items:
        wp.cell(row=r, column=1, value=PREP_NAMES[code])
        wp.cell(row=r, column=2, value=m)
        wp.cell(row=r, column=3, value=f"=VLOOKUP(B{r},{MAT_RANGE},2,FALSE)")
        wp.cell(row=r, column=4, value=q)
        wp.cell(row=r, column=5, value=f"=VLOOKUP(B{r},{MAT_RANGE},7,FALSE)")
        wp.cell(row=r, column=6, value=f"=VLOOKUP(B{r},{MAT_RANGE},9,FALSE)")
        wp.cell(row=r, column=7, value=f"=D{r}*F{r}")
        for j in range(1, 8):
            style(wp.cell(row=r, column=j), INPUT if j == 4 else (CALC if j in (3, 5, 6, 7) else None),
                  "#,##0.000" if j == 6 else ("#,##0.0" if j == 7 else None))
        r += 1
    end = r - 1
    wp.cell(row=r, column=1, value=f"{PREP_NAMES[code]} 合計")
    wp.cell(row=r, column=3, value="できあがり量(g)／1回あたり原価")
    wp.cell(row=r, column=4, value=f"=SUM(D{start}:D{end})")
    wp.cell(row=r, column=7, value=f"=SUM(G{start}:G{end})")
    for j in range(1, 8):
        style(wp.cell(row=r, column=j), SUB, "#,##0.0" if j in (4, 7) else None, bold=True)
    r += 1
    wp.cell(row=r, column=3, value="1gあたり原価(円)")
    wp.cell(row=r, column=7, value=f"=IFERROR(G{r-1}/D{r-1},0)")
    for j in range(1, 8):
        style(wp.cell(row=r, column=j), SUB, "#,##0.000", bold=True)
    mr = prep_rows[code]
    c = wm.cell(row=mr, column=9, value=f"=仕込みレシピ!G{r}")
    style(c, CALC, "#,##0.000")
    r += 2
wp.freeze_panes = "A5"

# ---------------- 2. 材料明細
wr = wb.create_sheet("材料明細")
title(wr, "材料明細（商品1個あたりの具材と使用量）", "使用量（黄色）を実測値に合わせて更新してください。区分=包材は食材原価率に含めません。")
header(wr, 4, ["商品コード", "カテゴリ", "商品名", "材料コード", "材料名", "区分", "使用量", "単位", "単価(円)", "原価(円)"],
       [10, 16, 26, 10, 30, 7, 9, 7, 11, 11])
r = 5
for code, cat, name, price, disc, items, memo in PRODUCTS:
    first = True
    for m, q in items:
        vals = [code, cat, name, m]
        for j, v in enumerate(vals, 1):
            wr.cell(row=r, column=j, value=v)
        wr.cell(row=r, column=5, value=f"=VLOOKUP(D{r},{MAT_RANGE},2,FALSE)")
        wr.cell(row=r, column=6, value=f"=VLOOKUP(D{r},{MAT_RANGE},3,FALSE)")
        wr.cell(row=r, column=7, value=q)
        wr.cell(row=r, column=8, value=f"=VLOOKUP(D{r},{MAT_RANGE},7,FALSE)")
        wr.cell(row=r, column=9, value=f"=VLOOKUP(D{r},{MAT_RANGE},9,FALSE)")
        wr.cell(row=r, column=10, value=f"=G{r}*I{r}")
        for j in range(1, 11):
            style(wr.cell(row=r, column=j), INPUT if j in (4, 7) else (CALC if j in (5, 6, 8, 9, 10) else None),
                  "#,##0.000" if j == 9 else ("#,##0.0" if j == 10 else ("#,##0.##" if j == 7 else None)))
        if first:
            for j in range(1, 11):
                wr.cell(row=r, column=j).border = Border(left=thin, right=thin, bottom=thin,
                                                         top=Side(style="medium", color="8B4A5C"))
            first = False
        r += 1
REC_LAST = r + 300  # 追加入力用の余白
wr.freeze_panes = "D5"
wr.auto_filter.ref = f"A4:J{r-1}"
RC = lambda col: f"材料明細!${col}$5:${col}${REC_LAST}"

# ---------------- 1. 商品管理表
wsP = wb.create_sheet("商品管理表", 1)
title(wsP, "商品管理表（1個あたり原価・原価率）", "原価は「材料明細」から自動集計。目標食材原価率は設定シートで変更できます。")
cols = ["No", "商品コード", "カテゴリ", "商品名", "販売価格(円)", "食材原価(円)", "食材原価率", "判定",
        "包材費(円)", "包材込み原価率", "1個あたり粗利(円)", "店舗限定価格(円)", "限定価格時の原価率",
        "セット時売価(円)", "セット時の原価率", "メモ（主な具材量など）"]
header(wsP, 4, cols, [5, 10, 16, 26, 11, 11, 10, 18, 10, 10, 12, 11, 11, 11, 11, 30])
r = 5
for i, (code, cat, name, price, disc, items, memo) in enumerate(PRODUCTS, 1):
    wsP.cell(row=r, column=1, value=i)
    wsP.cell(row=r, column=2, value=code)
    wsP.cell(row=r, column=3, value=cat)
    wsP.cell(row=r, column=4, value=name)
    wsP.cell(row=r, column=5, value=price)
    wsP.cell(row=r, column=6, value=f'=SUMIFS({RC("J")},{RC("A")},B{r},{RC("F")},"食材")')
    wsP.cell(row=r, column=7, value=f"=IFERROR(F{r}/(E{r}/{TAX}),0)")
    wsP.cell(row=r, column=8, value=f'=IF(E{r}="","",IF(G{r}>{HI},"要改善（上限超）",IF(G{r}<{LO},"低い（見直し可）","OK")))')
    wsP.cell(row=r, column=9, value=f'=SUMIFS({RC("J")},{RC("A")},B{r},{RC("F")},"包材")')
    wsP.cell(row=r, column=10, value=f"=IFERROR((F{r}+I{r})/(E{r}/{TAX}),0)")
    wsP.cell(row=r, column=11, value=f"=E{r}/{TAX}-F{r}-I{r}")
    wsP.cell(row=r, column=12, value=disc)
    wsP.cell(row=r, column=13, value=f'=IF(L{r}="","",F{r}/(L{r}/{TAX}))')
    wsP.cell(row=r, column=14, value=SET_PRICE.get(code))
    wsP.cell(row=r, column=15, value=f'=IF(N{r}="","",F{r}/(N{r}/{TAX}))')
    wsP.cell(row=r, column=16, value=memo)
    fmts = {5: "#,##0", 6: "#,##0.0", 7: "0.0%", 9: "#,##0.0", 10: "0.0%", 11: "#,##0", 12: "#,##0", 13: "0.0%", 14: "#,##0", 15: "0.0%"}
    for j in range(1, 17):
        fill = INPUT if j in (5, 12, 14, 16) else (CALC if j in (6, 7, 9, 10, 11, 13, 15) else None)
        style(wsP.cell(row=r, column=j), fill, fmts.get(j))
    r += 1
P_LAST = r - 1
rng = f"H5:H{P_LAST}"
wsP.conditional_formatting.add(rng, FormulaRule(formula=['LEFT($H5,3)="要改善"'], fill=NG))
wsP.conditional_formatting.add(rng, FormulaRule(formula=['$H5="OK"'], fill=OK))
wsP.conditional_formatting.add(rng, FormulaRule(formula=['LEFT($H5,2)="低い"'], fill=LOW))
for col in ("M", "O"):
    wsP.conditional_formatting.add(f"{col}5:{col}{P_LAST}", FormulaRule(formula=[f'AND(${col}5<>"",${col}5>{HI})'],
                                                                       fill=PatternFill("solid", fgColor="FCE5CD")))
wsP.freeze_panes = "E5"
wsP.auto_filter.ref = f"A4:P{P_LAST}"
r = P_LAST + 2
summary = [
    ("登録商品数", f"=COUNTA(B5:B{P_LAST})", "0"),
    ("範囲内（OK）", f'=COUNTIF(H5:H{P_LAST},"OK")', "0"),
    ("要改善（上限超）", f'=COUNTIF(H5:H{P_LAST},"要改善*")', "0"),
    ("低い（下限未満）", f'=COUNTIF(H5:H{P_LAST},"低い*")', "0"),
    ("食材原価率の単純平均", f"=AVERAGE(G5:G{P_LAST})", "0.0%"),
    ("店舗限定価格で上限超の商品数（参考）", f'=COUNTIF(M5:M{P_LAST},">"&{HI})', "0"),
]
for k, f, fmt in summary:
    style(wsP.cell(row=r, column=3, value=k), SUB, bold=True)
    wsP.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    style(wsP.cell(row=r, column=5, value=f), CALC, fmt, bold=True)
    r += 1

# ---------------- 5. カテゴリ集計
wc = wb.create_sheet("カテゴリ集計")
title(wc, "カテゴリ別 原価率サマリー", "単純平均（販売数量の加重ではありません）。販売数を入れると加重平均原価率も算出します。")
header(wc, 4, ["カテゴリ", "品目数", "平均売価(円)", "平均食材原価(円)", "平均食材原価率", "最小", "最大", "範囲外の品目数"],
       [20, 8, 12, 14, 13, 10, 10, 14])
cats = []
for p in PRODUCTS:
    if p[1] not in cats:
        cats.append(p[1])
P = lambda col: f"商品管理表!${col}$5:${col}${P_LAST}"
for i, cat in enumerate(cats, 5):
    wc.cell(row=i, column=1, value=cat)
    wc.cell(row=i, column=2, value=f'=COUNTIF({P("C")},A{i})')
    wc.cell(row=i, column=3, value=f'=AVERAGEIF({P("C")},A{i},{P("E")})')
    wc.cell(row=i, column=4, value=f'=AVERAGEIF({P("C")},A{i},{P("F")})')
    wc.cell(row=i, column=5, value=f'=AVERAGEIF({P("C")},A{i},{P("G")})')
    wc.cell(row=i, column=6, value=f'=_xlfn.MINIFS({P("G")},{P("C")},A{i})')
    wc.cell(row=i, column=7, value=f'=_xlfn.MAXIFS({P("G")},{P("C")},A{i})')
    wc.cell(row=i, column=8, value=f'=COUNTIFS({P("C")},A{i},{P("H")},"<>OK")')
    for j, fmt in enumerate([None, "0", "#,##0", "#,##0.0", "0.0%", "0.0%", "0.0%", "0"], 1):
        style(wc.cell(row=i, column=j), CALC if j > 1 else None, fmt)

for w in wb.worksheets:
    w.sheet_view.zoomScale = 90
wb.save(OUT)
print("saved", OUT)
