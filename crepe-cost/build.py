# -*- coding: utf-8 -*-
"""くるっとドルチェ 商品原価管理表の生成スクリプト
使い方: python build.py <出力先.xlsx>
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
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
title(ws0, "くるっとドルチェ 商品原価管理表（2026年12月 仕入価格反映）",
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
]
for i, (k, v, f) in enumerate(settings, 5):
    put(ws0, i, 1, k)
    put(ws0, i, 2, v, INPUT, f)
LO, HI, TAX = "'設定・使い方'!$B$5", "'設定・使い方'!$B$6", "'設定・使い方'!$B$7"
N_REG, N_ROLL = "'設定・使い方'!$B$9", "'設定・使い方'!$B$10"

ws0["A12"] = "■ 仕入価格の確認状況"
ws0["A12"].font = Font(name=FONT, bold=True)
n_all = len(MATERIALS)
put(ws0, 13, 1, "登録品目数")
put(ws0, 13, 2, f"=COUNTA(材料マスタ!A5:A{4 + n_all})", CALC, "0")
put(ws0, 14, 1, "うち 価格「確定」（実際の仕入価格）")
put(ws0, 14, 2, f'=COUNTIF(材料マスタ!K5:K{4 + n_all},"確定")', CALC, "0")
put(ws0, 15, 1, "うち 価格「想定」／「一部確定」（仮置きあり → 要更新）")
put(ws0, 15, 2, f'=COUNTIF(材料マスタ!K5:K{4 + n_all},"想定")+COUNTIF(材料マスタ!K5:K{4 + n_all},"一部確定")', CALC, "0")

guide = [
    "■ シート構成",
    "1. 商品管理表 … キッチンカー価格・店舗価格それぞれの食材原価率、判定、資材費、粗利、セット時の原価率",
    "2. 材料明細 … 商品1個あたりの具材と使用量。使用量を変えると原価が自動で再計算されます",
    "3. 材料マスタ … 食材・資材の仕入価格 → 実質単価。価格の状態（確定／一部確定／想定）つき",
    "4. 仕込みレシピ … 紅茶生地（1バッチ）・ホイップ・ティラミスクリームの配合と原価",
    "5. 資材費・設備費（月次） … 材料以外の費用を資材費・設備費に分けて月額を集計",
    "6. カテゴリ集計 … カテゴリ別の平均原価率と範囲外の品目数",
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
    "■ 毎月の運用",
    "① 仕入価格が変わったら「材料マスタ」の黄色セルを更新し、価格の状態を「確定」にする",
    "② 実際の計量値を「材料明細」の使用量に反映",
    "③「資材費・設備費（月次）」に月の使用数量・月額・発注回数を入力",
    "④「商品管理表」で要改善の商品を確認 → 使用量・仕入先・価格を見直す",
    "",
    "■ 注意",
    "・価格の状態が「想定」「一部確定」の品目は仮の数値を含みます。実績値ではありません",
    "・生地の配合（粉・卵・牛乳・糖・紅茶の量）は未確認のため仮置きです。実際の配合に置き換えてください",
    "・消費税・経費区分の最終判断は税理士にご確認ください",
]
for i, g in enumerate(guide, 17):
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
      "KC＝キッチンカー。店舗はクレープほぼ全品50円引き。空欄＝販売なし・価格未確認。")
cols = ["No", "商品コード", "カテゴリ", "商品名", "KC価格(円)", "店舗価格(円)", "食材原価(円)",
        "食材原価率\n(KC)", "食材原価率\n(店舗)", "判定", "資材費(円)", "資材込み原価率\n(安い方の価格)",
        "1個あたり粗利(円)\n(安い方の価格)", "KCセット\n価格(円)", "KCセット時\n原価率", "店舗セット\n価格(円)",
        "店舗セット時\n原価率", "メモ"]
header(wsP, 4, cols, [5, 9, 15, 24, 10, 10, 10, 10, 10, 16, 9, 12, 13, 9, 10, 9, 10, 34])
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
    ("食材原価率の単純平均（KC）", f"=AVERAGE(H5:H{P_LAST})", "0.0%"),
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


section("■ 資材費①　包装資材（商品ごとに使う容器・包装）")
c = wg.cell(row=r, column=2, value="商品1個あたりの包装資材は「商品管理表」の資材費列に計上済み。ここに月の使用数量を入力すると月額を算出します。")
c.font = Font(name=FONT, size=9, color="666666")
r += 1
s1, e1 = mat_rows([m[0] for m in MATERIALS if m[2] == "資材（包装）"])
section("■ 資材費②　消耗品（衛生用品・事務用品など。商品に配分しない）")
s2, e2 = mat_rows([m[0] for m in MATERIALS if m[2] == "資材（消耗品）"])
put(wg, r, 2, "資材費 合計（①＋②）", SUB, bold=True)
put(wg, r, 8, f"=SUM(H{s1}:H{e1})+SUM(H{s2}:H{e2})", SUB, "#,##0", bold=True)
MAT_TOTAL = r
r += 2

section("■ 設備費（店舗・キッチンカー・自販機の維持費）")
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
    put(wg, r, 8, "（追加用：通信費・保険・駐車場・自販機リースなど）")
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

section("■ 仕入送料（材料費として計上）")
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
header(wc, 4, ["カテゴリ", "品目数", "平均食材原価(円)", "平均原価率(KC)", "平均原価率(店舗)", "範囲外の品目数"],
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

for w in wb.worksheets:
    w.sheet_view.zoomScale = 90
wb.save(OUT)
print("saved", OUT)
