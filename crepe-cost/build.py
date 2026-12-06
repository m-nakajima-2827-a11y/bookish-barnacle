# -*- coding: utf-8 -*-
"""くるっとドルチェ 商品原価管理表の生成スクリプト
使い方: python build.py <出力先.xlsx> && python embed_values.py <出力先.xlsx>
（embed_values.py で関数の計算結果を埋め込み、再計算しないアプリでも値が見えるようにする）
"""
import sys
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from data import (MATERIALS, FACILITY, SHIPPING_PER_ORDER, PREP, PRODUCTS, BATTER, BATTER_BATCH_G,
                  BATTER_SHEETS_REGULAR, BATTER_SHEETS_ROLL)

OUT = sys.argv[1]
FONT = "Meiryo UI"
HEAD = PatternFill("solid", fgColor="8B4A5C")
INPUT = PatternFill("solid", fgColor="FFF2CC")
CALC = PatternFill("solid", fgColor="F3F3F3")
SUB = PatternFill("solid", fgColor="F8E1E7")
OK = PatternFill("solid", fgColor="D9EAD3")
NG = PatternFill("solid", fgColor="F4CCCC")
LOW = PatternFill("solid", fgColor="CFE2F3")
WARN = PatternFill("solid", fgColor="FCE5CD")
thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()


def header(ws, row, cols, widths):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = HEAD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BOX
        ws.column_dimensions[cell.column_letter].width = widths[i - 1]
    ws.row_dimensions[row].height = 34


def put(ws, r, c, v, fill=None, fmt=None, bold=False):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = Font(name=FONT, bold=bold)
    cell.border = BOX
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    return cell


def title(ws, text, note):
    ws["A1"] = text
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="8B4A5C")
    ws["A2"] = note
    ws["A2"].font = Font(name=FONT, size=9, color="666666")


# ======================= 設定・使い方
ws0 = wb.active
ws0.title = "設定・使い方"
title(ws0, "くるっとドルチェ 売上・原価管理ブック（2026年12月 仕入価格反映）",
      "黄色セル＝入力／灰色セル＝自動計算／オレンジ行＝価格が「想定」の品目（判明しだい材料マスタを更新）")
ws0.column_dimensions["A"].width = 60
ws0.column_dimensions["B"].width = 14
ws0["A4"] = "■ 設定"
ws0["A4"].font = Font(name=FONT, bold=True)
settings = [
    ("目標 食材原価率（下限）", 0.20, "0%"),
    ("目標 食材原価率（上限）", 0.28, "0%"),
    ("売価の税抜換算（税込価格なら 1.08 または 1.10）", 1.00, "0.00"),
    ("生地 1バッチの量（g）", BATTER_BATCH_G, "#,##0"),
    ("1バッチで焼ける枚数：通常クレープ", BATTER_SHEETS_REGULAR, "0"),
    ("1バッチで焼ける枚数：クレープロール（自販機）", BATTER_SHEETS_ROLL, "0"),
    ("年度の開始月（全体サマリーの1列目の月）", datetime.date(2026, 1, 1), "yyyy/mm"),
    ("Uber Eats 手数料率（契約が変わったらこのセルを変更）", 0.35, "0.0%"),
]
for i, (k, v, f) in enumerate(settings, 5):
    put(ws0, i, 1, k)
    put(ws0, i, 2, v, INPUT, f)
LO, HI, TAX = "'設定・使い方'!$B$5", "'設定・使い方'!$B$6", "'設定・使い方'!$B$7"
N_REG, N_ROLL = "'設定・使い方'!$B$9", "'設定・使い方'!$B$10"
FY_START, UBER_FEE = "'設定・使い方'!$B$11", "'設定・使い方'!$B$12"

ws0["A14"] = "■ 仕入価格の確認状況"
ws0["A14"].font = Font(name=FONT, bold=True)
n_all = len(MATERIALS)
put(ws0, 15, 1, "登録品目数")
put(ws0, 15, 2, f"=COUNTA(材料マスタ!A5:A{4 + n_all})", CALC, "0")
put(ws0, 16, 1, "うち 価格「確定」（実際の仕入価格）")
put(ws0, 16, 2, f'=COUNTIF(材料マスタ!K5:K{4 + n_all},"確定")', CALC, "0")
put(ws0, 17, 1, "うち 価格「想定」／「一部確定」（仮置きあり → 要更新）")
put(ws0, 17, 2, f'=COUNTIF(材料マスタ!K5:K{4 + n_all},"想定")+COUNTIF(材料マスタ!K5:K{4 + n_all},"一部確定")', CALC, "0")

guide = [
    "■ シート構成（左から）",
    "1. 全体サマリー … 対象月のKPI、月次売上管理表（売上・仕入・粗利・利益率）、仕入全体一覧表（区分別・品目別）",
    "2. 年間売上実績 … 2026年1月〜12月の 目標計画・売上合計・仕入合計・利益合計・利益率・計画差異の一覧とグラフ",
    "3. 売上入力 … 日々の販売実績を入力（日付・販路・商品コード・数量）",
    "4. 仕入入力 … 材料・資材・設備費の支払いを入力（品目コード・数量、またはコードなしで品名・区分・金額）",
    "5. 商品管理表 … キッチンカー価格・店舗価格それぞれの食材原価率、判定、資材費、粗利",
    "6. 販路別価格 … 売上入力の標準単価。宅配（Uber Eats）・自動販売機の価格をここで設定",
    "7. 材料明細 … 商品1個あたりの具材と使用量",
    "8. 材料マスタ … 食材・資材の仕入価格 → 実質単価。価格の状態（確定／一部確定／想定）つき",
    "9. 仕込みレシピ … 紅茶生地（1バッチ）・ホイップ・ティラミスクリームの配合と原価",
    "10. 資材費・設備費（月次） … 毎月定額の設備費（家賃・水道の月割り・減価償却）と資材使用量の目安",
    "11. カテゴリ集計 … カテゴリ別の平均原価率",
    "13〜24. 2026年1月〜2026年12月（右端） … 月ごとの全商品 × 販路（店舗・キッチンカー・宅配（Uber Eats）・自動販売機）の数量・売上・理論原価・粗利と、その月の合計数字",
    "  ※ 翌年は月別シートのB3（対象月）とシート名、設定シートの年度開始月を変更して使います",
    "",
    "■ データの流れ（すべて関数で連動）",
    "材料マスタ → 仕込みレシピ・材料明細 → 商品管理表（1個原価）→ 販路別価格",
    "売上入力（数量×単価、理論原価）→ 全体サマリー・月別シート（2026年1月〜12月）→ 年間売上実績",
    "仕入入力（区分別の実績）＋ 資材費・設備費（毎月定額）→ 全体サマリー",
    "",
    "■ 費用の仕分けルール",
    "・材料費（食材） … 商品の材料。食材原価率の計算対象。業者からの仕入送料（1回1,800円）も材料費に含める",
    "・資材費①包装 … 包装紙・容器・蓋・ストロー・カップ・持ち帰り袋・自販機用包装袋・シール・フォーク・デリバリーパック",
    "・資材費②消耗品 … 手袋・消毒液・ハイター・キッチンペーパー・タオル・ラップ・アルミホイル・ゴミ袋・マスク・テープ・印刷用紙・インク・自販機メニュー表",
    "・設備費 … 店舗家賃・水道光熱費・ガソリン（キッチンカー・発電機）・発電機の減価償却費（購入）・自販機などの設備",
    "・包装資材は商品1個あたりの資材費として商品管理表に表示し、消耗品は商品に配分せず月額で管理します",
    "",
    "■ 計算ルール",
    "・食材原価率 ＝ 食材原価 ÷（販売価格 ÷ 税抜換算）",
    "・判定：キッチンカー価格・店舗価格のどちらかが上限超 →「要改善」、どちらかが下限未満 →「低い」、それ以外 →「OK」",
    "・セット価格の原価率はドリンク単体の参考値です（セット全体では クレープ＋ドリンクで判断）",
    "・生地1枚の原価 ＝ 1バッチの材料費 ÷ 焼ける枚数（通常29枚・ロール40枚）",
    "",
    "■ 毎日・毎月の運用",
    "① 毎日：「売上入力」に販売実績を入力（セット・値引き・宅配は実売単価も入力）",
    "② 仕入のたび：「仕入入力」に入力（送料は区分＝仕入送料、電気・ガス・ガソリンは区分＝設備費）",
    "③ 月末：「全体サマリー」の人件費・その他の行に金額を入力し、右端の月別シート（例：2026年1月）と「年間売上実績」を確認",
    "　 年初・月初に「年間売上実績」の目標売上・目標利益（黄色）へ計画を入力すると計画差異が出ます",
    "④ 仕入価格が変わったら「材料マスタ」の黄色セルを更新し、価格の状態を「確定」にする",
    "⑤「商品管理表」・月別シートの原価率が上限を超えた商品は、使用量・仕入先・価格を見直す",
    "※ 家賃・水道（月割り）・減価償却は自動計上されるため、仕入入力には入れないでください",
    "※ 実際の材料費率と理論原価率の差（原価差異）は、廃棄・試作・在庫の増減・盛りすぎで生じます",
    "",
    "■ 注意",
    "・価格の状態が「想定」「一部確定」の品目は仮の数値を含みます。実績値ではありません",
    "・生地の配合（粉・卵・牛乳・糖・紅茶の量）は未確認のため仮置きです。実際の配合に置き換えてください",
    "・消費税・経費区分の最終判断は税理士にご確認ください",
]
for i, g in enumerate(guide, 19):
    c = ws0.cell(row=i, column=1, value=g)
    c.font = Font(name=FONT, bold=g.startswith("■"))

# ======================= 材料マスタ
wm = wb.create_sheet("材料マスタ")
title(wm, "材料マスタ（仕入価格は税抜）", "黄色セルを更新してください。M始まりは自家製（仕込みレシピから自動計算）。")
header(wm, 4, ["コード", "品名", "区分", "仕入単位", "仕入価格(円)", "内容量", "単位", "歩留まり",
               "実質単価(円/単位)", "購入先", "価格の状態", "備考"],
       [7, 32, 10, 13, 12, 9, 6, 9, 15, 12, 10, 36])
r = 5
for code, name, kind, unit, price, qty, un, y, st, memo in MATERIALS:
    vals = [code, name, kind, unit, price, qty, un, y]
    for j, v in enumerate(vals, 1):
        put(wm, r, j, v, INPUT if j in (4, 5, 6, 8) else None,
            "#,##0" if j in (5, 6) else ("0%" if j == 8 else None))
    put(wm, r, 9, f"=IFERROR(E{r}/F{r}/H{r},0)", CALC, "#,##0.000")
    put(wm, r, 10, None, INPUT)
    put(wm, r, 11, st, INPUT)
    put(wm, r, 12, memo)
    r += 1
MAT_LAST_RAW = r - 1
wm.conditional_formatting.add(f"A5:L{MAT_LAST_RAW}", FormulaRule(formula=['OR($K5="想定",$K5="一部確定")'], fill=WARN))
prep_rows = {}
self_made = [("M01N", "紅茶クレープ生地（通常1枚）", "枚"), ("M01R", "紅茶クレープ生地（ロール1枚）", "枚")] + \
            [(k, v[0], "g") for k, v in PREP.items()]
for code, name, un in self_made:
    prep_rows[code] = r
    vals = [code, name, "食材", "自家製", None, None, un, None]
    for j, v in enumerate(vals, 1):
        put(wm, r, j, v, SUB)
    put(wm, r, 10, "自家製", SUB)
    put(wm, r, 11, "計算", SUB)
    put(wm, r, 12, "仕込みレシピから自動計算", SUB)
    r += 1
MAT_LAST = r - 1
wm.freeze_panes = "C5"
wm.auto_filter.ref = f"A4:L{MAT_LAST}"
MAT = f"材料マスタ!$A$5:$I${MAT_LAST}"


def lookup_row(ws, r, code_col, name_col, unit_col, price_col):
    ws.cell(row=r, column=name_col, value=f"=VLOOKUP({code_col}{r},{MAT},2,FALSE)")
    ws.cell(row=r, column=unit_col, value=f"=VLOOKUP({code_col}{r},{MAT},7,FALSE)")
    ws.cell(row=r, column=price_col, value=f"=VLOOKUP({code_col}{r},{MAT},9,FALSE)")


# ======================= 仕込みレシピ
wp = wb.create_sheet("仕込みレシピ")
title(wp, "仕込みレシピ（自家製の半製品）", "生地は1バッチ単位（配合は仮置き）。ホイップ・ティラミスクリームは1gあたり原価を算出します。")
header(wp, 4, ["仕込み品", "材料コード", "材料名", "使用量", "単位", "単価(円)", "原価(円)"], [28, 10, 30, 10, 7, 12, 12])
r = 5


def prep_block(label, items):
    global r
    start = r
    for m, q in items:
        wp.cell(row=r, column=1, value=label)
        wp.cell(row=r, column=2, value=m)
        wp.cell(row=r, column=4, value=q)
        lookup_row(wp, r, "B", 3, 5, 6)
        wp.cell(row=r, column=7, value=f"=D{r}*F{r}")
        for j in range(1, 8):
            c = wp.cell(row=r, column=j)
            c.font = Font(name=FONT)
            c.border = BOX
            c.fill = INPUT if j == 4 else (CALC if j in (3, 5, 6, 7) else PatternFill())
            c.number_format = "#,##0.000" if j == 6 else ("#,##0.0" if j == 7 else "General")
        r += 1
    return start, r - 1


def total_row(label, formula_d, formula_g, fmt="#,##0.0"):
    global r
    put(wp, r, 1, None, SUB)
    put(wp, r, 2, None, SUB)
    put(wp, r, 3, label, SUB, bold=True)
    put(wp, r, 4, formula_d, SUB, "#,##0", bold=True)
    put(wp, r, 5, None, SUB)
    put(wp, r, 6, None, SUB)
    put(wp, r, 7, formula_g, SUB, fmt, bold=True)
    r += 1
    return r - 1


# 生地
s, e = prep_block("紅茶クレープ生地（1バッチ）", BATTER)
t = total_row("1バッチ合計（D=できあがり量g：設定シート）", "='設定・使い方'!$B$8", f"=SUM(G{s}:G{e})")
rn = total_row("通常クレープ 1枚あたり原価（D=枚数）", f"={N_REG}", f"=IFERROR(G{t}/D{r},0)".replace("D{r}", ""), "#,##0.00")
wp.cell(row=rn, column=7, value=f"=IFERROR(G{t}/D{rn},0)")
rr = total_row("クレープロール 1枚あたり原価（D=枚数）", f"={N_ROLL}", "", "#,##0.00")
wp.cell(row=rr, column=7, value=f"=IFERROR(G{t}/D{rr},0)")
put(wm, prep_rows["M01N"], 9, f"=仕込みレシピ!G{rn}", CALC, "#,##0.000")
put(wm, prep_rows["M01R"], 9, f"=仕込みレシピ!G{rr}", CALC, "#,##0.000")
r += 1
for code, (pname, _, items) in PREP.items():
    s, e = prep_block(pname, items)
    t = total_row("合計（D=できあがり量g）", f"=SUM(D{s}:D{e})", f"=SUM(G{s}:G{e})")
    g = total_row("1gあたり原価(円)", None, f"=IFERROR(G{t}/D{t},0)", "#,##0.000")
    put(wm, prep_rows[code], 9, f"=仕込みレシピ!G{g}", CALC, "#,##0.000")
    r += 1
wp.freeze_panes = "A5"

# ======================= 材料明細
wr = wb.create_sheet("材料明細")
title(wr, "材料明細（商品1個あたりの具材と使用量）", "使用量（黄色）を実測値に合わせて更新してください。区分＝資材は資材費として集計します。")
header(wr, 4, ["商品コード", "カテゴリ", "商品名", "材料コード", "材料名", "区分", "使用量", "単位", "単価(円)", "原価(円)"],
       [10, 16, 26, 10, 32, 8, 9, 7, 11, 11])
r = 5
for code, cat, name, kc, st, ks, ss, items, memo in PRODUCTS:
    for k, (m, q) in enumerate(items):
        for j, v in enumerate([code, cat, name, m], 1):
            wr.cell(row=r, column=j, value=v)
        wr.cell(row=r, column=5, value=f"=VLOOKUP(D{r},{MAT},2,FALSE)")
        wr.cell(row=r, column=6, value=f"=VLOOKUP(D{r},{MAT},3,FALSE)")
        wr.cell(row=r, column=7, value=q)
        wr.cell(row=r, column=8, value=f"=VLOOKUP(D{r},{MAT},7,FALSE)")
        wr.cell(row=r, column=9, value=f"=VLOOKUP(D{r},{MAT},9,FALSE)")
        wr.cell(row=r, column=10, value=f"=G{r}*I{r}")
        for j in range(1, 11):
            c = wr.cell(row=r, column=j)
            c.font = Font(name=FONT)
            c.fill = INPUT if j in (4, 7) else (CALC if j >= 5 else PatternFill())
            c.number_format = {9: "#,##0.000", 10: "#,##0.0", 7: "#,##0.##"}.get(j, "General")
            c.border = Border(left=thin, right=thin, bottom=thin,
                              top=Side(style="medium", color="8B4A5C") if k == 0 else thin)
        r += 1
REC_LAST = r + 300
wr.freeze_panes = "D5"
wr.auto_filter.ref = f"A4:J{r - 1}"
RC = lambda col: f"材料明細!${col}$5:${col}${REC_LAST}"

# ======================= 商品管理表
wsP = wb.create_sheet("商品管理表", 1)
title(wsP, "商品管理表（1個あたりの原価・原価率）",
      "店舗はクレープほぼ全品50円引き。空欄＝販売なし・価格未確認。")
cols = ["No", "商品コード", "カテゴリ", "商品名", "キッチンカー\n価格(円)", "店舗価格(円)", "食材原価(円)",
        "食材原価率\n(キッチンカー)", "食材原価率\n(店舗)", "判定", "資材費(円)", "資材込み原価率\n(安い方の価格)",
        "1個あたり粗利(円)\n(安い方の価格)", "キッチンカー\nセット価格(円)", "キッチンカー\nセット時原価率", "店舗セット\n価格(円)",
        "店舗セット時\n原価率", "メモ"]
header(wsP, 4, cols, [5, 9, 15, 24, 12, 13, 13, 13, 13, 16, 9, 12, 13, 12, 13, 9, 10, 34])
r = 5
for i, (code, cat, name, kc, st, ks, ss, items, memo) in enumerate(PRODUCTS, 1):
    vals = {1: i, 2: code, 3: cat, 4: name, 5: kc, 6: st,
            7: f'=SUMIFS({RC("J")},{RC("A")},B{r},{RC("F")},"食材")',
            8: f'=IF(E{r}="","",G{r}/(E{r}/{TAX}))',
            9: f'=IF(F{r}="","",G{r}/(F{r}/{TAX}))',
            10: f'=IF(COUNT(H{r}:I{r})=0,"価格未設定",IF(MAX(H{r}:I{r})>{HI},"要改善（上限超）",'
                f'IF(MIN(H{r}:I{r})<{LO},"低い（下限未満）","OK")))',
            11: f'=SUMIFS({RC("J")},{RC("A")},B{r},{RC("F")},"資材*")',
            12: f'=IF(COUNT(E{r}:F{r})=0,"",(G{r}+K{r})/(MIN(E{r}:F{r})/{TAX}))',
            13: f'=IF(COUNT(E{r}:F{r})=0,"",MIN(E{r}:F{r})/{TAX}-G{r}-K{r})',
            14: ks, 15: f'=IF(N{r}="","",G{r}/(N{r}/{TAX}))',
            16: ss, 17: f'=IF(P{r}="","",G{r}/(P{r}/{TAX}))', 18: memo}
    fmts = {5: "#,##0", 6: "#,##0", 7: "#,##0.0", 8: "0.0%", 9: "0.0%", 11: "#,##0.0", 12: "0.0%",
            13: "#,##0", 14: "#,##0", 15: "0.0%", 16: "#,##0", 17: "0.0%"}
    for j in range(1, 19):
        fill = INPUT if j in (5, 6, 14, 16, 18) else (CALC if j in (7, 8, 9, 11, 12, 13, 15, 17) else None)
        put(wsP, r, j, vals[j], fill, fmts.get(j))
    r += 1
P_LAST = r - 1
rng = f"J5:J{P_LAST}"
wsP.conditional_formatting.add(rng, FormulaRule(formula=['LEFT($J5,3)="要改善"'], fill=NG))
wsP.conditional_formatting.add(rng, FormulaRule(formula=['$J5="OK"'], fill=OK))
wsP.conditional_formatting.add(rng, FormulaRule(formula=['LEFT($J5,2)="低い"'], fill=LOW))
for col in ("H", "I", "O", "Q"):
    wsP.conditional_formatting.add(f"{col}5:{col}{P_LAST}",
                                   FormulaRule(formula=[f'AND(ISNUMBER(${col}5),${col}5>{HI})'], fill=WARN))
wsP.freeze_panes = "E5"
wsP.auto_filter.ref = f"A4:R{P_LAST}"
r = P_LAST + 2
for k, f, fmt in [
    ("登録商品数", f"=COUNTA(B5:B{P_LAST})", "0"),
    ("範囲内（OK）", f'=COUNTIF(J5:J{P_LAST},"OK")', "0"),
    ("要改善（上限超）", f'=COUNTIF(J5:J{P_LAST},"要改善*")', "0"),
    ("低い（下限未満）", f'=COUNTIF(J5:J{P_LAST},"低い*")', "0"),
    ("食材原価率の単純平均（キッチンカー）", f"=AVERAGE(H5:H{P_LAST})", "0.0%"),
    ("食材原価率の単純平均（店舗）", f"=AVERAGE(I5:I{P_LAST})", "0.0%"),
]:
    put(wsP, r, 3, k, SUB, bold=True)
    put(wsP, r, 4, None, SUB)
    wsP.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    put(wsP, r, 5, f, CALC, fmt, bold=True)
    r += 1

# ======================= 資材費・設備費（月次）
wg = wb.create_sheet("資材費・設備費（月次）")
title(wg, "資材費・設備費の月額（材料以外の費用）",
      "黄色セルに月の使用数量・月額を入力します。包装資材は商品別の資材費（商品管理表）にも反映済みです。")
for col, w in zip("ABCDEFGH", [8, 34, 14, 12, 13, 12, 7, 14]):
    wg.column_dimensions[col].width = w
r = 4


def section(label):
    global r
    c = wg.cell(row=r, column=1, value=label)
    c.font = Font(name=FONT, bold=True, size=12, color="8B4A5C")
    r += 1


def mat_rows(codes):
    global r
    header(wg, r, ["コード", "品名", "仕入単位", "仕入価格(円)", "単位あたり(円)", "月の使用数量", "単位", "月額(円)"],
           [8, 34, 14, 12, 13, 12, 7, 14])
    r += 1
    start = r
    for code in codes:
        put(wg, r, 1, code)
        put(wg, r, 2, f"=VLOOKUP(A{r},材料マスタ!$A$5:$D${MAT_LAST},2,FALSE)", CALC)
        put(wg, r, 3, f"=VLOOKUP(A{r},材料マスタ!$A$5:$D${MAT_LAST},4,FALSE)", CALC)
        put(wg, r, 4, f"=VLOOKUP(A{r},材料マスタ!$A$5:$E${MAT_LAST},5,FALSE)", CALC, "#,##0")
        put(wg, r, 5, f"=VLOOKUP(A{r},{MAT},9,FALSE)", CALC, "#,##0.00")
        put(wg, r, 6, None, INPUT, "#,##0")
        put(wg, r, 7, f"=VLOOKUP(A{r},{MAT},7,FALSE)", CALC)
        put(wg, r, 8, f"=N(E{r})*N(F{r})", CALC, "#,##0")
        r += 1
    return start, r - 1


section("■ 資材費①　包装資材（使用量からの目安。実績は「仕入入力」で集計）")
c = wg.cell(row=r, column=2, value="商品1個あたりの包装資材は「商品管理表」の資材費列に計上済み。ここに月の使用数量を入力すると月額を算出します。")
c.font = Font(name=FONT, size=9, color="666666")
r += 1
s1, e1 = mat_rows([m[0] for m in MATERIALS if m[2] == "資材（包装）"])
section("■ 資材費②　消耗品（使用量からの目安。実績は「仕入入力」で集計）")
s2, e2 = mat_rows([m[0] for m in MATERIALS if m[2] == "資材（消耗品）"])
put(wg, r, 2, "資材費 合計（①＋②）", SUB, bold=True)
put(wg, r, 8, f"=SUM(H{s1}:H{e1})+SUM(H{s2}:H{e2})", SUB, "#,##0", bold=True)
MAT_TOTAL = r
r += 2

section("■ 設備費（毎月定額：家賃・水道の月割り・減価償却など）")
header(wg, r, ["No", "項目", "状態", "月額(円)", "", "", "", "備考"], [8, 34, 14, 12, 13, 12, 7, 14])
r += 1
fs = r
for i, (name, amt, st, memo) in enumerate(FACILITY, 1):
    put(wg, r, 1, i)
    put(wg, r, 2, name)
    put(wg, r, 3, st)
    if amt == "DEPR":
        depr_target = r
        put(wg, r, 4, None, CALC, "#,##0")
    else:
        put(wg, r, 4, amt, INPUT, "#,##0")
    put(wg, r, 8, memo)
    r += 1
for i in range(2):
    put(wg, r, 1, len(FACILITY) + i + 1)
    put(wg, r, 2, None, INPUT)
    put(wg, r, 3, None)
    put(wg, r, 4, None, INPUT, "#,##0")
    put(wg, r, 8, "（追加用：通信費・保険・駐車場・自販機リースなど毎月定額のもの）")
    r += 1
put(wg, r, 2, "設備費 合計", SUB, bold=True)
put(wg, r, 4, f"=SUM(D{fs}:D{r - 1})", SUB, "#,##0", bold=True)
FAC_TOTAL = r
r += 2

section("■ 設備の減価償却（購入した設備）")
header(wg, r, ["No", "設備名", "購入日", "取得価額(円)", "耐用年数(年)", "月額(円)", "", "備考"], [8, 34, 14, 12, 13, 12, 7, 14])
r += 1
put(wg, r, 1, 1)
put(wg, r, 2, "発電機")
put(wg, r, 3, None, INPUT, "yyyy/mm/dd")
put(wg, r, 4, None, INPUT, "#,##0")
put(wg, r, 5, None, INPUT, "0")
put(wg, r, 6, f"=IFERROR(D{r}/E{r}/12,0)", CALC, "#,##0")
put(wg, r, 8, "取得価額と耐用年数は税理士に確認して入力（10万円未満などは購入時に一括で経費にできる場合あり）")
wg.cell(row=depr_target, column=4, value=f"=F{r}")
r += 2

section("■ 仕入送料の目安（実績は「仕入入力」に区分＝仕入送料で入力）")
put(wg, r, 2, "1回あたり送料(円)")
put(wg, r, 4, SHIPPING_PER_ORDER, INPUT, "#,##0")
r += 1
put(wg, r, 2, "月の発注回数")
put(wg, r, 4, None, INPUT, "0")
r += 1
put(wg, r, 2, "仕入送料 月額", SUB, bold=True)
put(wg, r, 4, f"=D{r - 2}*N(D{r - 1})", SUB, "#,##0", bold=True)
put(wg, r, 8, "材料費として計上（月次収支の材料費に加算）")
SHIP_TOTAL = r
r += 2

section("■ 月額まとめ")
for label, ref in [("資材費", f"H{MAT_TOTAL}"), ("設備費", f"D{FAC_TOTAL}"), ("仕入送料（材料費へ）", f"D{SHIP_TOTAL}")]:
    put(wg, r, 2, label, SUB, bold=True)
    put(wg, r, 4, f"={ref}", CALC, "#,##0", bold=True)
    r += 1
wg.conditional_formatting.add(f"C5:C{r}", FormulaRule(formula=['OR($C5="未提示",$C5="想定")'], fill=WARN))

# ======================= カテゴリ集計
wc = wb.create_sheet("カテゴリ集計")
title(wc, "カテゴリ別 原価率サマリー", "単純平均（販売数量による加重ではありません）。")
header(wc, 4, ["カテゴリ", "品目数", "平均食材原価(円)", "平均原価率\n(キッチンカー)", "平均原価率(店舗)", "範囲外の品目数"],
       [20, 8, 15, 14, 15, 14])
cats = []
for p in PRODUCTS:
    if p[1] not in cats:
        cats.append(p[1])
PP = lambda col: f"商品管理表!${col}$5:${col}${P_LAST}"
for i, cat in enumerate(cats, 5):
    put(wc, i, 1, cat)
    put(wc, i, 2, f'=COUNTIF({PP("C")},A{i})', CALC, "0")
    put(wc, i, 3, f'=AVERAGEIF({PP("C")},A{i},{PP("G")})', CALC, "#,##0.0")
    put(wc, i, 4, f'=IFERROR(AVERAGEIF({PP("C")},A{i},{PP("H")}),"-")', CALC, "0.0%")
    put(wc, i, 5, f'=IFERROR(AVERAGEIF({PP("C")},A{i},{PP("I")}),"-")', CALC, "0.0%")
    put(wc, i, 6, f'=COUNTIFS({PP("C")},A{i},{PP("J")},"<>OK")', CALC, "0")

# ======================= 販路別価格
CHANNELS = ["店舗", "キッチンカー", "宅配（Uber Eats）", "自動販売機"]
CH_SHORT = ["店舗", "キッチンカー", "宅配（Uber Eats）", "自動販売機"]
wv = wb.create_sheet("販路別価格")
title(wv, "販路別の販売価格（売上入力の標準単価）",
      "店舗・キッチンカーは商品管理表と連動。宅配（Uber Eats）・自動販売機は黄色セルに価格を入力。空欄＝その販路では販売なし。")
header(wv, 4, ["商品コード", "カテゴリ", "商品名"] + CHANNELS + ["備考"], [10, 16, 26, 11, 11, 14, 11, 30])
for i in range(len(PRODUCTS)):
    r = 5 + i
    pr = 5 + i
    code = PRODUCTS[i][0]
    cat = PRODUCTS[i][1]
    put(wv, r, 1, f"=商品管理表!B{pr}", CALC)
    put(wv, r, 2, f"=商品管理表!C{pr}", CALC)
    put(wv, r, 3, f"=商品管理表!D{pr}", CALC)
    put(wv, r, 4, f'=IF(商品管理表!F{pr}="","",商品管理表!F{pr})', CALC, "#,##0")
    put(wv, r, 5, f'=IF(商品管理表!E{pr}="","",商品管理表!E{pr})', CALC, "#,##0")
    put(wv, r, 6, None, INPUT, "#,##0")
    # 自販機はクレープロールのみKC価格を初期値とする
    put(wv, r, 7, f"=商品管理表!E{pr}" if cat == "クレープロール" else None, INPUT, "#,##0")
    put(wv, r, 8, "自販機の初期値はキッチンカー価格と同じ（変更可）" if cat == "クレープロール" else None)
V_LAST = 4 + len(PRODUCTS)
wv.freeze_panes = "D5"

# ======================= 売上入力
S_ROWS = 3000
ws_in = wb.create_sheet("売上入力")
title(ws_in, "売上入力（日々の販売実績）",
      "黄色セルに 日付・販路・商品コード・数量 を入力。セット・値引きなど標準と違う価格は「実売単価」に入力。灰色は自動計算。")
header(ws_in, 4, ["日付", "販路", "商品コード", "数量", "実売単価(円)\n※任意", "商品名", "標準単価(円)",
                  "売上金額(円)", "食材原価(円)\n理論値", "資材費(円)\n理論値", "チェック"],
       [12, 16, 11, 8, 12, 26, 11, 12, 12, 12, 16])
PCODE = f"商品管理表!$B$5:$B${P_LAST}"
PTAB = f"商品管理表!$B$5:$K${P_LAST}"
for r in range(5, 5 + S_ROWS):
    put(ws_in, r, 1, None, INPUT, "yyyy/mm/dd")
    put(ws_in, r, 2, None, INPUT)
    put(ws_in, r, 3, None, INPUT)
    put(ws_in, r, 4, None, INPUT, "#,##0")
    put(ws_in, r, 5, None, INPUT, "#,##0")
    put(ws_in, r, 6, f'=IF(C{r}="","",IFERROR(VLOOKUP(C{r},{PTAB},3,FALSE),"コード誤り"))', CALC)
    put(ws_in, r, 7, f'=IF(OR(B{r}="",C{r}=""),"",IFERROR(IF(INDEX(販路別価格!$D$5:$G${V_LAST},'
                     f'MATCH(C{r},販路別価格!$A$5:$A${V_LAST},0),MATCH(B{r},販路別価格!$D$4:$G$4,0))="","",INDEX(販路別価格!$D$5:$G${V_LAST},'
                     f'MATCH(C{r},販路別価格!$A$5:$A${V_LAST},0),MATCH(B{r},販路別価格!$D$4:$G$4,0))),""))', CALC, "#,##0")
    put(ws_in, r, 8, f'=IF(D{r}="","",D{r}*IF(E{r}<>"",E{r},N(G{r})))', CALC, "#,##0")
    put(ws_in, r, 9, f'=IF(OR(C{r}="",D{r}=""),"",D{r}*IFERROR(VLOOKUP(C{r},{PTAB},6,FALSE),0))', CALC, "#,##0.0")
    put(ws_in, r, 10, f'=IF(OR(C{r}="",D{r}=""),"",D{r}*IFERROR(VLOOKUP(C{r},{PTAB},10,FALSE),0))', CALC, "#,##0.0")
    put(ws_in, r, 11, f'=IF(D{r}="","",IF(A{r}="","日付なし",IF(B{r}="","販路なし",'
                      f'IF(F{r}="コード誤り","コード誤り",IF(AND(E{r}="",G{r}=""),"単価なし","")))))', CALC)
S_LAST = 4 + S_ROWS
dv_ch = DataValidation(type="list", formula1='"' + ",".join(CHANNELS) + '"', allow_blank=True)
ws_in.add_data_validation(dv_ch)
dv_ch.add(f"B5:B{S_LAST}")
dv_pc = DataValidation(type="list", formula1=f"={PCODE}", allow_blank=True)
ws_in.add_data_validation(dv_pc)
dv_pc.add(f"C5:C{S_LAST}")
ws_in.conditional_formatting.add(f"K5:K{S_LAST}", FormulaRule(formula=['$K5<>""'], fill=NG))
ws_in.freeze_panes = "A5"
SI = lambda col: f"売上入力!${col}$5:${col}${S_LAST}"

# ======================= 仕入入力
B_ROWS = 1500
KINDS = ["食材", "仕入送料", "資材（包装）", "資材（消耗品）", "設備費"]
wb_in = wb.create_sheet("仕入入力")
title(wb_in, "仕入入力（材料・資材・設備費の支払い実績）",
      "材料マスタにある品目はコードと数量だけでOK（金額が空欄なら 仕入価格×数量）。コードがない支出（送料・電気・ガス・ガソリン等）は品名と区分を入力。")
header(wb_in, 4, ["日付", "購入先", "品目コード", "数量\n（仕入単位）", "金額(円・税抜)\n※空欄なら自動",
                  "品名\n（コードなし時）", "区分\n（コードなし時）", "品名", "区分", "計上金額(円)", "チェック"],
       [12, 14, 10, 10, 14, 20, 14, 30, 14, 13, 14])
MTAB = f"材料マスタ!$A$5:$E${MAT_LAST}"
for r in range(5, 5 + B_ROWS):
    put(wb_in, r, 1, None, INPUT, "yyyy/mm/dd")
    put(wb_in, r, 2, None, INPUT)
    put(wb_in, r, 3, None, INPUT)
    put(wb_in, r, 4, None, INPUT, "#,##0.##")
    put(wb_in, r, 5, None, INPUT, "#,##0")
    put(wb_in, r, 6, None, INPUT)
    put(wb_in, r, 7, None, INPUT)
    put(wb_in, r, 8, f'=IF(C{r}="",IF(F{r}="","",F{r}),IFERROR(VLOOKUP(C{r},{MTAB},2,FALSE),"コード誤り"))', CALC)
    put(wb_in, r, 9, f'=IF(C{r}="",IF(G{r}="","",G{r}),IFERROR(VLOOKUP(C{r},{MTAB},3,FALSE),""))', CALC)
    put(wb_in, r, 10, f'=IF(E{r}<>"",E{r},IF(AND(C{r}<>"",D{r}<>""),'
                      f'IFERROR(VLOOKUP(C{r},{MTAB},5,FALSE)*D{r},0),""))', CALC, "#,##0")
    put(wb_in, r, 11, f'=IF(J{r}="","",IF(A{r}="","日付なし",IF(I{r}="","区分なし",IF(H{r}="コード誤り","コード誤り",""))))', CALC)
B_LAST = 4 + B_ROWS
dv_k = DataValidation(type="list", formula1='"' + ",".join(KINDS) + '"', allow_blank=True)
wb_in.add_data_validation(dv_k)
dv_k.add(f"G5:G{B_LAST}")
dv_m = DataValidation(type="list", formula1=f"=材料マスタ!$A$5:$A${MAT_LAST_RAW}", allow_blank=True)
wb_in.add_data_validation(dv_m)
dv_m.add(f"C5:C{B_LAST}")
wb_in.conditional_formatting.add(f"K5:K{B_LAST}", FormulaRule(formula=['$K5<>""'], fill=NG))
wb_in.freeze_panes = "A5"
BI = lambda col: f"仕入入力!${col}$5:${col}${B_LAST}"

# ======================= 全体サマリー
wsum = wb.create_sheet("全体サマリー")
title(wsum, "くるっとドルチェ 全体サマリー（月次の売上・仕入・利益）",
      "すべて自動計算です。入力は「売上入力」「仕入入力」と、この表の「人件費・その他」行・対象月のみ。")
wsum.column_dimensions["A"].width = 34
for i in range(2, 16):
    wsum.column_dimensions[wsum.cell(row=1, column=i).column_letter].width = 12
put(wsum, 4, 1, "対象月（KPIに反映）", SUB, bold=True)
put(wsum, 4, 2, f"={FY_START}", INPUT, "yyyy/mm")
put(wsum, 4, 4, "年度の開始月", SUB, bold=True)
put(wsum, 4, 5, f"={FY_START}", CALC, "yyyy/mm")
TARGET = "'全体サマリー'!$B$4"

# --- 月次売上管理表
MT = 12  # 表のヘッダー行
c = wsum.cell(row=MT - 1, column=1, value="■ 月次売上管理表")
c.font = Font(name=FONT, bold=True, size=12, color="8B4A5C")
heads = ["項目"] + [None] * 12 + ["年間合計"]
for j, h in enumerate(heads, 1):
    put(wsum, MT, j, h, HEAD, "yyyy/mm" if 2 <= j <= 13 else None, bold=True)
    wsum.cell(row=MT, column=j).font = Font(name=FONT, bold=True, color="FFFFFF")
put(wsum, MT, 2, f"={FY_START}", HEAD, "yyyy/mm")
for j in range(3, 14):
    put(wsum, MT, j, f"=EDATE({wsum.cell(row=MT, column=j - 1).coordinate},1)", HEAD, "yyyy/mm")
for j in range(2, 15):
    wsum.cell(row=MT, column=j).font = Font(name=FONT, bold=True, color="FFFFFF")


def mrange(col_letter):
    m = f"{col_letter}${MT}"
    return m, f"EDATE({m},1)"


rows_def = []  # (key, label, kind, formula_builder)
ROW = {}


def srow(key, label, builder, fmt="#,##0", total="sum", bold=False, fill=CALC):
    rows_def.append((key, label, builder, fmt, total, bold, fill))


def sales_by(ch):
    return lambda L: (f'=SUMIFS({SI("H")},{SI("B")},"{ch}",{SI("A")},">="&{mrange(L)[0]},{SI("A")},"<"&{mrange(L)[1]})')


def buy_by(kind):
    return lambda L: (f'=SUMIFS({BI("J")},{BI("I")},"{kind}",{BI("A")},">="&{mrange(L)[0]},{BI("A")},"<"&{mrange(L)[1]})')


for ch in CHANNELS:
    srow("s_" + ch, f"売上：{ch}", sales_by(ch))
srow("sales", "売上合計", lambda L: f"=SUM({L}{{s_first}}:{L}{{s_last}})", bold=True, fill=SUB)
srow("qty", "販売数量合計（個）",
     lambda L: f'=SUMIFS({SI("D")},{SI("A")},">="&{mrange(L)[0]},{SI("A")},"<"&{mrange(L)[1]})')
srow("b_food", "仕入実績：食材", buy_by("食材"))
srow("b_ship", "仕入実績：仕入送料", buy_by("仕入送料"))
srow("buy", "仕入実績（材料費）合計", lambda L: f"={L}{{b_food}}+{L}{{b_ship}}", bold=True, fill=SUB)
srow("gp", "粗利（売上−材料費）", lambda L: f"={L}{{sales}}-{L}{{buy}}", bold=True, fill=SUB)
srow("gpr", "粗利率", lambda L: f'=IF({L}{{sales}}=0,"",{L}{{gp}}/{L}{{sales}})', "0.0%", "rate_gp")
srow("theo", "理論食材原価（販売数×1個原価）",
     lambda L: f'=SUMIFS({SI("I")},{SI("A")},">="&{mrange(L)[0]},{SI("A")},"<"&{mrange(L)[1]})', "#,##0")
srow("theo_r", "理論原価率（目標 20〜28%）", lambda L: f'=IF({L}{{sales}}=0,"",{L}{{theo}}/{L}{{sales}})', "0.0%", "rate_theo")
srow("act_r", "実際の材料費率（仕入÷売上）", lambda L: f'=IF({L}{{sales}}=0,"",{L}{{buy}}/{L}{{sales}})', "0.0%", "rate_act")
srow("gap", "原価差異（実際−理論）※廃棄・在庫増減など", lambda L: f"={L}{{buy}}-{L}{{theo}}")
srow("fee", "Uber Eats 手数料", lambda L: f"={L}{{s_宅配（Uber Eats）}}*N({UBER_FEE})")
srow("m_pack", "資材費（包装）", buy_by("資材（包装）"))
srow("m_cons", "資材費（消耗品）", buy_by("資材（消耗品）"))
srow("f_fix", "設備費（毎月定額：家賃・水道・減価償却）※経過月のみ",
     lambda L: f"=IF({L}${MT}<=TODAY(),'資材費・設備費（月次）'!$D${FAC_TOTAL},0)")
srow("f_var", "設備費（変動：電気・ガス・ガソリン等）", buy_by("設備費"))
srow("other", "人件費・その他（入力）", lambda L: None, fill=INPUT)
srow("op", "営業利益", lambda L: f"={L}{{gp}}-{L}{{fee}}-{L}{{m_pack}}-{L}{{m_cons}}-{L}{{f_fix}}-{L}{{f_var}}-N({L}{{other}})",
     bold=True, fill=SUB)
srow("opr", "営業利益率", lambda L: f'=IF({L}{{sales}}=0,"",{L}{{op}}/{L}{{sales}})', "0.0%", "rate_op", bold=True, fill=SUB)

r = MT + 1
for key, *_ in rows_def:
    ROW[key] = r
    r += 1
ROW["s_first"] = ROW["s_" + CHANNELS[0]]
ROW["s_last"] = ROW["s_" + CHANNELS[-1]]
for key, label, builder, fmt, total, bold, fill in rows_def:
    rr = ROW[key]
    put(wsum, rr, 1, label, SUB if bold else None, bold=bold)
    for j in range(2, 14):
        L = wsum.cell(row=1, column=j).column_letter
        f = builder(L)
        if f is not None:
            f = f.format(**{k: v for k, v in ROW.items()})
        put(wsum, rr, j, f, fill, fmt, bold=bold)
    N_ = "N"
    if total == "sum":
        tf = f"=SUM(B{rr}:M{rr})"
    else:
        num, den = {"rate_gp": ("gp", "sales"), "rate_theo": ("theo", "sales"),
                    "rate_act": ("buy", "sales"), "rate_op": ("op", "sales")}[total]
        tf = f'=IF(N{ROW[den]}=0,"",N{ROW[num]}/N{ROW[den]})'
    put(wsum, rr, 14, tf, SUB, fmt, bold=True)
M_END = r - 1
for key in ("theo_r",):
    rr = ROW[key]
    wsum.conditional_formatting.add(f"B{rr}:N{rr}", FormulaRule(formula=[f'AND(ISNUMBER(B{rr}),B{rr}>{HI})'], fill=NG))
    wsum.conditional_formatting.add(f"B{rr}:N{rr}", FormulaRule(formula=[f'AND(ISNUMBER(B{rr}),B{rr}<={HI},B{rr}>={LO})'], fill=OK))
rr = ROW["op"]
wsum.conditional_formatting.add(f"B{rr}:N{rr}", FormulaRule(formula=[f'B{rr}<0'], fill=NG))

# --- KPI（対象月）
c = wsum.cell(row=6, column=1, value="■ 対象月のKPI")
c.font = Font(name=FONT, bold=True, size=12, color="8B4A5C")
kpis = [("売上合計", "sales", "#,##0"), ("仕入実績（材料費）", "buy", "#,##0"), ("粗利", "gp", "#,##0"),
        ("粗利率", "gpr", "0.0%"), ("理論原価率", "theo_r", "0.0%"), ("営業利益", "op", "#,##0"), ("営業利益率", "opr", "0.0%")]
for k, (label, key, fmt) in enumerate(kpis):
    col = 2 + k * 2 if False else None
for k, (label, key, fmt) in enumerate(kpis):
    put(wsum, 7, 2 + k, label, HEAD, bold=True)
    wsum.cell(row=7, column=2 + k).font = Font(name=FONT, bold=True, color="FFFFFF", size=9)
    wsum.cell(row=7, column=2 + k).alignment = Alignment(horizontal="center", wrap_text=True)
    put(wsum, 8, 2 + k, f'=IFERROR(INDEX($B${ROW[key]}:$M${ROW[key]},MATCH({TARGET},$B${MT}:$M${MT},0)),"")', CALC, fmt, bold=True)
put(wsum, 7, 1, "指標", SUB, bold=True)
put(wsum, 8, 1, "対象月の値", SUB, bold=True)
put(wsum, 9, 1, "入力チェック（エラー行数）", SUB)
put(wsum, 9, 2, f'=COUNTIF({SI("K")},"?*")+COUNTIF({BI("K")},"?*")', CALC, "0")
put(wsum, 9, 3, "← 0でない場合は売上入力・仕入入力の「チェック」列を確認", None)
wsum.row_dimensions[7].height = 30

# --- 仕入全体一覧表（区分別・月別）
r = M_END + 3
c = wsum.cell(row=r, column=1, value="■ 仕入全体一覧表（区分別・月別）")
c.font = Font(name=FONT, bold=True, size=12, color="8B4A5C")
r += 1
for j in range(1, 15):
    put(wsum, r, j, None, HEAD)
put(wsum, r, 1, "区分", HEAD, bold=True)
for j in range(2, 14):
    put(wsum, r, j, f"={wsum.cell(row=MT, column=j).coordinate}", HEAD, "yyyy/mm")
put(wsum, r, 14, "年間合計", HEAD)
for j in range(1, 15):
    wsum.cell(row=r, column=j).font = Font(name=FONT, bold=True, color="FFFFFF")
KH = r
r += 1
kstart = r
for kind in KINDS:
    put(wsum, r, 1, kind)
    for j in range(2, 14):
        L = wsum.cell(row=1, column=j).column_letter
        put(wsum, r, j, buy_by(kind)(L).replace(f"{L}${MT}", f"{L}${KH}"), CALC, "#,##0")
    put(wsum, r, 14, f"=SUM(B{r}:M{r})", SUB, "#,##0", bold=True)
    r += 1
put(wsum, r, 1, "設備費（毎月定額）※経過月のみ", None)
for j in range(2, 14):
    L = wsum.cell(row=1, column=j).column_letter
    put(wsum, r, j, f"=IF({L}${KH}<=TODAY(),'資材費・設備費（月次）'!$D${FAC_TOTAL},0)", CALC, "#,##0")
put(wsum, r, 14, f"=SUM(B{r}:M{r})", SUB, "#,##0", bold=True)
r += 1
put(wsum, r, 1, "支出合計", SUB, bold=True)
for j in range(2, 15):
    L = wsum.cell(row=1, column=j).column_letter
    put(wsum, r, j, f"=SUM({L}{kstart}:{L}{r - 1})", SUB, "#,##0", bold=True)
r += 3

# --- 品目別 仕入一覧
c = wsum.cell(row=r, column=1, value="■ 品目別 仕入一覧（材料マスタの全品目）")
c.font = Font(name=FONT, bold=True, size=12, color="8B4A5C")
r += 1
ih = ["品名", "コード", "区分", "仕入単位", "仕入価格(円)", "価格の状態", "対象月\n仕入数量", "対象月\n仕入額(円)",
      "年間\n仕入額(円)", "年間構成比"]
for j, h in enumerate(ih, 1):
    put(wsum, r, j, h, HEAD, bold=True)
    wsum.cell(row=r, column=j).font = Font(name=FONT, bold=True, color="FFFFFF")
    wsum.cell(row=r, column=j).alignment = Alignment(horizontal="center", wrap_text=True)
wsum.row_dimensions[r].height = 30
r += 1
istart = r
YEAR_FROM, YEAR_TO = f"$B${MT}", f"EDATE($B${MT},12)"
for k in range(len(MATERIALS)):
    mr = 5 + k
    put(wsum, r, 1, f"=材料マスタ!B{mr}", CALC)
    put(wsum, r, 2, f"=材料マスタ!A{mr}", CALC)
    put(wsum, r, 3, f"=材料マスタ!C{mr}", CALC)
    put(wsum, r, 4, f"=材料マスタ!D{mr}", CALC)
    put(wsum, r, 5, f"=材料マスタ!E{mr}", CALC, "#,##0")
    put(wsum, r, 6, f"=材料マスタ!K{mr}", CALC)
    put(wsum, r, 7, f'=SUMIFS({BI("D")},{BI("C")},B{r},{BI("A")},">="&{TARGET},{BI("A")},"<"&EDATE({TARGET},1))', CALC, "#,##0.##")
    put(wsum, r, 8, f'=SUMIFS({BI("J")},{BI("C")},B{r},{BI("A")},">="&{TARGET},{BI("A")},"<"&EDATE({TARGET},1))', CALC, "#,##0")
    put(wsum, r, 9, f'=SUMIFS({BI("J")},{BI("C")},B{r},{BI("A")},">="&{YEAR_FROM},{BI("A")},"<"&{YEAR_TO})', CALC, "#,##0")
    r += 1
iend = r - 1
for rr in range(istart, iend + 1):
    put(wsum, rr, 10, f'=IF(SUM($I${istart}:$I${iend})=0,"",I{rr}/SUM($I${istart}:$I${iend}))', CALC, "0.0%")
wsum.conditional_formatting.add(f"A{istart}:J{iend}", FormulaRule(formula=[f'OR($F{istart}="想定",$F{istart}="一部確定")'], fill=WARN))
put(wsum, r, 1, "コードなしの支出（送料・電気・ガス・ガソリン等）", SUB, bold=True)
put(wsum, r, 8, f'=SUMIFS({BI("J")},{BI("C")},"",{BI("A")},">="&{TARGET},{BI("A")},"<"&EDATE({TARGET},1))', SUB, "#,##0")
put(wsum, r, 9, f'=SUMIFS({BI("J")},{BI("C")},"",{BI("A")},">="&{YEAR_FROM},{BI("A")},"<"&{YEAR_TO})', SUB, "#,##0")
r += 1
put(wsum, r, 1, "合計", SUB, bold=True)
put(wsum, r, 8, f"=SUM(H{istart}:H{r - 1})", SUB, "#,##0", bold=True)
put(wsum, r, 9, f"=SUM(I{istart}:I{r - 1})", SUB, "#,##0", bold=True)
wsum.freeze_panes = "B5"

# ======================= 月次売上実績（2026年1月〜12月：月ごとのシート）
YEAR = 2026
MONTH_SHEETS = []


def summary_val(key, month_ref):
    return (f"IFERROR(INDEX('全体サマリー'!$B${ROW[key]}:$M${ROW[key]},"
            f"MATCH({month_ref},'全体サマリー'!$B${MT}:$M${MT},0)),0)")


for m in range(1, 13):
    sname = f"{YEAR}年{m}月"
    MONTH_SHEETS.append(sname)
    wms = wb.create_sheet(sname)
    title(wms, f"月次売上実績　{YEAR}年{m}月（全商品 × 販路）",
          "数量・売上は「売上入力」、仕入・経費は「仕入入力」「全体サマリー」から自動集計。B3の月を変えると集計月が変わります。")
    put(wms, 3, 1, "対象月", SUB, bold=True)
    put(wms, 3, 2, datetime.date(YEAR, m, 1), INPUT, "yyyy/mm")
    MS_T = "$B$3"
    # --- 月の合計（年間売上実績が参照）
    kp = ["売上合計", "仕入合計\n（材料費）", "粗利", "粗利率", "その他経費\n（手数料・資材・設備・人件費）",
          "利益合計\n（営業利益）", "利益率"]
    for k, lab in enumerate(kp):
        cc = wms.cell(row=3, column=4 + k * 2)
        put(wms, 3, 4 + k * 2, lab, HEAD, bold=True)
        put(wms, 3, 5 + k * 2, None, HEAD)
        wms.merge_cells(start_row=3, start_column=4 + k * 2, end_row=3, end_column=5 + k * 2)
        cc.font = Font(name=FONT, bold=True, color="FFFFFF", size=9)
        cc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    wms.row_dimensions[3].height = 32
    TOT = 7
    vals = [f"=N{TOT}",
            "=" + summary_val("buy", MS_T),
            "=D4-F4",
            '=IF(D4=0,"",H4/D4)',
            "=" + summary_val("gp", MS_T) + "-" + summary_val("op", MS_T),
            "=H4-L4",
            '=IF(D4=0,"",N4/D4)']
    for k, v in enumerate(vals):
        fmt = "0.0%" if k in (3, 6) else "#,##0"
        put(wms, 4, 4 + k * 2, v, SUB, fmt, bold=True)
        put(wms, 4, 5 + k * 2, None, SUB)
        wms.merge_cells(start_row=4, start_column=4 + k * 2, end_row=4, end_column=5 + k * 2)
    # --- 商品 × 販路
    cols = ["商品コード", "カテゴリ", "商品名", "1個あたり\n食材原価(円)"]
    for ch in CHANNELS:
        cols += [f"{ch}\n数量", f"{ch}\n売上(円)"]
    cols += ["合計数量", "合計売上(円)", "売上構成比", "理論食材原価(円)", "粗利(円)\n売上−理論原価", "原価率"]
    header(wms, 6, cols, [10, 15, 24, 11] + [9, 11] * 4 + [9, 12, 9, 12, 12, 9])
    date_cond = f'{SI("A")},">="&{MS_T},{SI("A")},"<"&EDATE({MS_T},1)'
    r = TOT + 1
    pstart = r
    for i in range(len(PRODUCTS)):
        pr = 5 + i
        put(wms, r, 1, f"=商品管理表!B{pr}", CALC)
        put(wms, r, 2, f"=商品管理表!C{pr}", CALC)
        put(wms, r, 3, f"=商品管理表!D{pr}", CALC)
        put(wms, r, 4, f"=商品管理表!G{pr}", CALC, "#,##0.0")
        for k, ch in enumerate(CHANNELS):
            cq, cs = 5 + 2 * k, 6 + 2 * k
            put(wms, r, cq, f'=SUMIFS({SI("D")},{SI("C")},$A{r},{SI("B")},"{ch}",{date_cond})', CALC, "#,##0")
            put(wms, r, cs, f'=SUMIFS({SI("H")},{SI("C")},$A{r},{SI("B")},"{ch}",{date_cond})', CALC, "#,##0")
        put(wms, r, 13, f"=E{r}+G{r}+I{r}+K{r}", CALC, "#,##0")
        put(wms, r, 14, f"=F{r}+H{r}+J{r}+L{r}", CALC, "#,##0", bold=True)
        put(wms, r, 15, f'=IF($N${TOT}=0,"",N{r}/$N${TOT})', CALC, "0.0%")
        put(wms, r, 16, f'=SUMIFS({SI("I")},{SI("C")},$A{r},{date_cond})', CALC, "#,##0")
        put(wms, r, 17, f"=N{r}-P{r}", CALC, "#,##0")
        put(wms, r, 18, f'=IF(N{r}=0,"",P{r}/N{r})', CALC, "0.0%")
        r += 1
    pend = r - 1
    put(wms, TOT, 1, "合計", SUB, bold=True)
    for j in (2, 4):
        put(wms, TOT, j, None, SUB)
    put(wms, TOT, 3, "（全商品）", SUB)
    for j in range(5, 19):
        L = wms.cell(row=1, column=j).column_letter
        if j == 15:
            put(wms, TOT, j, f'=IF(N{TOT}=0,"",1)', SUB, "0.0%", bold=True)
        elif j == 18:
            put(wms, TOT, j, f'=IF(N{TOT}=0,"",P{TOT}/N{TOT})', SUB, "0.0%", bold=True)
        else:
            put(wms, TOT, j, f"=SUM({L}{pstart}:{L}{pend})", SUB, "#,##0", bold=True)
    wms.conditional_formatting.add(f"R{pstart}:R{pend}",
                                   FormulaRule(formula=[f'AND(ISNUMBER(R{pstart}),R{pstart}>{HI})'], fill=NG))
    r = pend + 2
    put(wms, r, 3, "売上入力の当月合計（照合用）", SUB, bold=True)
    put(wms, r, 14, f'=SUMIFS({SI("H")},{date_cond})', SUB, "#,##0", bold=True)
    r += 1
    put(wms, r, 3, "差額（0でなければ入力ミスあり）", SUB, bold=True)
    put(wms, r, 14, f"=N{r - 1}-N{TOT}", SUB, "#,##0", bold=True)
    wms.conditional_formatting.add(f"N{r}", FormulaRule(formula=[f'N{r}<>0'], fill=NG))
    r += 2
    c = wms.cell(row=r, column=1, value="■ カテゴリ別")
    c.font = Font(name=FONT, bold=True, size=12, color="8B4A5C")
    r += 1
    for j in range(1, 19):
        src = wms.cell(row=6, column=j).value
        put(wms, r, j, "カテゴリ" if j == 1 else (None if j in (2, 3, 4) else src), HEAD, bold=True)
        wms.cell(row=r, column=j).font = Font(name=FONT, bold=True, color="FFFFFF")
        wms.cell(row=r, column=j).alignment = Alignment(horizontal="center", wrap_text=True)
    wms.row_dimensions[r].height = 30
    r += 1
    seen = []
    for p in PRODUCTS:
        if p[1] not in seen:
            seen.append(p[1])
    for cat in seen:
        put(wms, r, 1, cat)
        for j in list(range(5, 15)) + [16, 17]:
            L = wms.cell(row=1, column=j).column_letter
            put(wms, r, j, f"=SUMIFS({L}${pstart}:{L}${pend},$B${pstart}:$B${pend},$A{r})", CALC, "#,##0")
        put(wms, r, 15, f'=IF($N${TOT}=0,"",N{r}/$N${TOT})', CALC, "0.0%")
        put(wms, r, 18, f'=IF(N{r}=0,"",P{r}/N{r})', CALC, "0.0%")
        r += 1
    wms.freeze_panes = "D8"

# ======================= 年間売上実績
wy = wb.create_sheet("年間売上実績")
title(wy, f"年間売上実績（{YEAR}年1月〜12月）",
      "各月の数字は月別シート（右端の「2026年1月」〜「2026年12月」）から自動集計。目標売上・目標利益（黄色）を入力すると計画差異を計算します。")
ycols = ["月", "目標売上(円)\n［計画］", "売上合計(円)", "売上\n計画差異(円)", "売上\n達成率", "仕入合計(円)\n（材料費）",
         "粗利(円)", "粗利率", "その他経費(円)\n手数料・資材・設備・人件費", "利益合計(円)\n（営業利益）", "利益率",
         "目標利益(円)\n［計画］", "利益\n計画差異(円)"]
header(wy, 4, ycols, [12, 13, 13, 13, 9, 14, 12, 9, 18, 14, 9, 13, 13])
wy.row_dimensions[4].height = 44
for m, sname in enumerate(MONTH_SHEETS, 1):
    r = 4 + m
    q = f"'{sname}'!"
    put(wy, r, 1, f"{YEAR}年{m}月", SUB, bold=True)
    put(wy, r, 2, None, INPUT, "#,##0")
    put(wy, r, 3, f"={q}D4", CALC, "#,##0")
    put(wy, r, 4, f'=IF(B{r}="","",C{r}-B{r})', CALC, "#,##0")
    put(wy, r, 5, f'=IF(N(B{r})=0,"",C{r}/B{r})', CALC, "0.0%")
    put(wy, r, 6, f"={q}F4", CALC, "#,##0")
    put(wy, r, 7, f"={q}H4", CALC, "#,##0")
    put(wy, r, 8, f'=IF(C{r}=0,"",G{r}/C{r})', CALC, "0.0%")
    put(wy, r, 9, f"={q}L4", CALC, "#,##0")
    put(wy, r, 10, f"={q}N4", CALC, "#,##0")
    put(wy, r, 11, f'=IF(C{r}=0,"",J{r}/C{r})', CALC, "0.0%")
    put(wy, r, 12, None, INPUT, "#,##0")
    put(wy, r, 13, f'=IF(L{r}="","",J{r}-L{r})', CALC, "#,##0")
YT = 17
put(wy, YT, 1, "年間合計", SUB, bold=True)
for j, L in enumerate("BCDEFGHIJKLM", 2):
    if L in "BCFGIJL":
        put(wy, YT, j, f"=SUM({L}5:{L}16)", SUB, "#,##0", bold=True)
    elif L == "D":
        put(wy, YT, j, f'=IF(COUNT(B5:B16)=0,"",SUMPRODUCT((B5:B16<>"")*(C5:C16-N(+B5:B16))))', SUB, "#,##0", bold=True)
    elif L == "E":
        put(wy, YT, j, f'=IF(B{YT}=0,"",SUMPRODUCT((B5:B16<>"")*C5:C16)/B{YT})', SUB, "0.0%", bold=True)
    elif L == "H":
        put(wy, YT, j, f'=IF(C{YT}=0,"",G{YT}/C{YT})', SUB, "0.0%", bold=True)
    elif L == "K":
        put(wy, YT, j, f'=IF(C{YT}=0,"",J{YT}/C{YT})', SUB, "0.0%", bold=True)
put(wy, YT, 13, f'=IF(COUNT(L5:L16)=0,"",SUMPRODUCT((L5:L16<>"")*(J5:J16-N(+L5:L16))))', SUB, "#,##0", bold=True)
for col in ("D", "M"):
    wy.conditional_formatting.add(f"{col}5:{col}{YT}", FormulaRule(formula=[f'AND(ISNUMBER({col}5),{col}5<0)'], fill=NG))
    wy.conditional_formatting.add(f"{col}5:{col}{YT}", FormulaRule(formula=[f'AND(ISNUMBER({col}5),{col}5>=0)'], fill=OK))
wy.conditional_formatting.add(f"J5:J{YT}", FormulaRule(formula=['J5<0'], fill=NG))
put(wy, YT + 2, 1, "計画差異＝実績−計画（プラス＝計画超え／マイナス＝未達）。年間の差異・達成率は計画を入力した月だけで計算します。")
wy.cell(row=YT + 2, column=1).border = Border()
wy.freeze_panes = "B5"

from openpyxl.chart import BarChart, LineChart, Reference
cats = Reference(wy, min_col=1, min_row=5, max_row=16)
ch1 = BarChart()
ch1.type = "col"
ch1.title = "月別 売上（計画・実績）と利益率"
ch1.y_axis.title = "金額（円）"
ch1.add_data(Reference(wy, min_col=2, min_row=4, max_row=16), titles_from_data=True)
ch1.add_data(Reference(wy, min_col=3, min_row=4, max_row=16), titles_from_data=True)
ch1.set_categories(cats)
ln = LineChart()
ln.add_data(Reference(wy, min_col=11, min_row=4, max_row=16), titles_from_data=True)
ln.y_axis.axId = 200
ln.y_axis.title = "利益率"
ln.y_axis.number_format = "0%"
ln.y_axis.crosses = "max"
ch1.y_axis.majorGridlines = None
ch1 += ln
ch1.height, ch1.width = 9, 22
wy.add_chart(ch1, "A21")
ch2 = BarChart()
ch2.type = "col"
ch2.title = "月別 売上・仕入・利益（実績）"
ch2.y_axis.title = "金額（円）"
for col in (3, 6, 10):
    ch2.add_data(Reference(wy, min_col=col, min_row=4, max_row=16), titles_from_data=True)
ch2.set_categories(cats)
ch2.height, ch2.width = 9, 22
wy.add_chart(ch2, "A40")
ch3 = BarChart()
ch3.type = "col"
ch3.title = "月別 利益（計画・実績）"
for col in (12, 10):
    ch3.add_data(Reference(wy, min_col=col, min_row=4, max_row=16), titles_from_data=True)
ch3.set_categories(cats)
ch3.height, ch3.width = 9, 22
wy.add_chart(ch3, "H40")

# ======================= シートの並び順
order = ["全体サマリー", "年間売上実績", "売上入力", "仕入入力", "商品管理表", "販路別価格", "材料明細",
         "材料マスタ", "仕込みレシピ", "資材費・設備費（月次）", "カテゴリ集計", "設定・使い方"] + MONTH_SHEETS
wb._sheets = [wb[n] for n in order]
wb.active = 0
for w in wb.worksheets:
    w.sheet_view.tabSelected = (w.title == "全体サマリー")


for w in wb.worksheets:
    w.sheet_view.zoomScale = 90
wb.save(OUT)
print("saved", OUT)
