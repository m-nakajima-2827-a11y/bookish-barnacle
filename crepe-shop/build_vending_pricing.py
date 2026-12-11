#!/usr/bin/env python3
"""自販機メニューの価格設定シート（Excel / Googleスプレッドシート対応）を生成する。

- 単価シート：材料の仕入単価（黄色セル）。初期値は業務用の一般的な価格帯から置いた「想定値」。
- レシピシート：メニュー×材料の使用量（g・枚・個）。範囲指定のある材料は中央値。
- 価格設定シート：販売価格（税込）→ 税抜価格、材料原価、材料原価率、包材込み原価率、
  原価率35%を守る最低価格、650円・600円の上限チェック。

使い方: python build_vending_pricing.py --out vending_menu_pricing.xlsx
"""
from __future__ import annotations

import argparse

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Meiryo"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
FILL = {k: PatternFill("solid", fgColor=v) for k, v in {
    "head": "1F4E79", "sub": "DDEBF7", "input": "FFF2CC", "calc": "F2F2F2", "total": "E2EFDA",
    "warn": "F8CBAD", "good": "C6EFCE"}.items()}

# 材料（キー, 名称, 単位, 想定単価, 想定の根拠）
MATERIALS = [
    ("batter", "生地（通常・1枚）", "枚", 35, "粉・牛乳・卵・砂糖・バター。1枚あたり25〜40円程度を想定"),
    ("matcha", "抹茶（製菓用）", "g", 6.0, "製菓用抹茶 1kgあたり4,000〜8,000円程度を想定"),
    ("cream", "生クリーム（ホイップ後・加糖）", "g", 1.0, "動物性・植物性ブレンドを想定。動物性100%なら1.3〜1.5円/g"),
    ("banana", "バナナ（可食部）", "g", 0.35, "1本30〜40円・可食部約100gを想定"),
    ("choco", "チョコソース", "g", 1.2, "業務用1kgあたり1,000〜1,500円程度を想定"),
    ("caramel", "キャラメルソース", "g", 1.5, "業務用1kgあたり1,200〜1,800円程度を想定"),
    ("strawberry", "いちご（冷凍）", "g", 1.0, "冷凍いちご1kgあたり800〜1,200円程度を想定。生のいちごは2〜3円/g"),
    ("custard", "カスタード", "g", 1.0, "業務用1kgあたり800〜1,200円程度を想定"),
    ("mascarpone", "マスカルポーネ", "g", 2.8, "250gあたり600〜800円程度を想定"),
    ("cocoa", "ココアパウダー", "g", 1.5, "業務用を想定"),
    ("montblanc", "モンブランペースト（ブレンド）", "g", 2.0, "マロンペースト等のブレンド。1kgあたり1,500〜2,500円程度を想定"),
    ("kanroni", "栗の甘露煮", "個", 50, "1粒40〜60円程度を想定"),
    ("azuki", "ゆであずき", "g", 0.8, "業務用1kgあたり600〜900円程度を想定"),
    ("gyuhi", "求肥", "g", 1.5, "業務用を想定"),
]
MKEYS = [m[0] for m in MATERIALS]

# レシピ（範囲は中央値）。抹茶生地＝通常生地1枚＋抹茶（1枚あたりの使用量は単価シートで設定）
MATCHA_PER_SHEET = 4  # g/枚（想定：粉250gで10枚焼くバッチで粉40g→抹茶40g）
RECIPES = [
    ("チョコクリーム", "ベース", {"batter": 1, "cream": 50, "choco": 12.5}),
    ("チョコバナナ", "1番人気", {"batter": 1, "cream": 50, "banana": 45, "choco": 12.5}),
    ("キャラメルバナナ", "", {"batter": 1, "cream": 50, "banana": 45, "caramel": 10}),
    ("いちごチョコ", "", {"batter": 1, "cream": 50, "strawberry": 20, "choco": 12.5}),
    ("いちごクリーム（カスタード入り）", "", {"batter": 1, "cream": 25, "custard": 25, "strawberry": 20}),
    ("ミックス（いちご＋バナナ）", "", {"batter": 1, "cream": 50, "banana": 25, "strawberry": 25}),
    ("抹茶チョコ", "", {"batter": 1, "matcha": "M", "cream": 50, "choco": 12.5}),
    ("ティラミス", "", {"batter": 1, "cream": 37.5, "mascarpone": 15, "custard": 12.5, "cocoa": 2}),
    ("抹茶あずき（求肥入り）", "", {"batter": 1, "matcha": "M", "cream": 40, "azuki": 25, "gyuhi": 15}),
    ("モンブラン", "現行レシピ", {"batter": 1, "montblanc": 60, "kanroni": 0.5, "cream": 50}),
    ("モンブラン（調整案）", "ペースト45g・甘露煮1/4・生クリーム45g",
     {"batter": 1, "montblanc": 45, "kanroni": 0.25, "cream": 45}),
]
# 提案価格（税込）
PRICES = {
    "チョコクリーム": 450, "チョコバナナ": 500, "キャラメルバナナ": 500, "いちごチョコ": 500,
    "いちごクリーム（カスタード入り）": 500, "ミックス（いちご＋バナナ）": 500, "抹茶チョコ": 500,
    "ティラミス": 550, "抹茶あずき（求肥入り）": 550, "モンブラン": 600, "モンブラン（調整案）": 600,
}
TIER = {450: "ベース", 500: "スタンダード（＋50円）", 550: "プレミアム（＋100円）", 600: "スペシャル（＋150円）"}


def sty(c, kind="calc", fmt=None, bold=False):
    c.font = Font(name=FONT, size=10, bold=bold, color="FFFFFF" if kind == "head" else "000000")
    c.border = BORDER
    c.fill = FILL[kind]
    if fmt:
        c.number_format = fmt
    if kind == "head":
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def title(ws, text, note):
    ws["A1"] = text
    ws["A1"].font = Font(name=FONT, size=14, bold=True, color="1F4E79")
    ws["A2"] = note
    ws["A2"].font = Font(name=FONT, size=9, color="595959")
    ws.sheet_view.showGridLines = False


def build(out):
    wb = Workbook()
    wb.remove(wb.active)

    # --- 価格設定（最初のタブ） ---
    pr = wb.create_sheet("価格設定")
    # --- 単価 ---
    up = wb.create_sheet("単価（想定）")
    title(up, "材料の仕入単価（税抜）", "黄色セルを実際の仕入単価に置き換えてください。初期値は業務用の一般的な価格帯から置いた想定値で、実績ではありません。")
    for i, h in enumerate(["材料", "単位", "単価（円/単位）", "想定の根拠"], start=1):
        sty(up.cell(row=4, column=i, value=h), "head")
    for c, w in zip("ABCD", [30, 8, 14, 70]):
        up.column_dimensions[c].width = w
    URow = {}
    for i, (k, name, unit, price, memo) in enumerate(MATERIALS):
        r = 5 + i
        URow[k] = r
        sty(up.cell(row=r, column=1, value=name), "sub", bold=True)
        sty(up.cell(row=r, column=2, value=unit), "calc")
        sty(up.cell(row=r, column=3, value=price), "input", '#,##0.00')
        sty(up.cell(row=r, column=4, value=memo), "calc")
    r = 6 + len(MATERIALS)
    params = [("抹茶生地の抹茶使用量（g/枚）", MATCHA_PER_SHEET, '0.0',
               "想定：粉250gで10枚焼くバッチの場合、粉40g→抹茶40gで1枚あたり4g。バッチの枚数に合わせて変更"),
              ("自販機用包材（円/個）", 30, '#,##0',
               "容器・ラベル・スプーン等の想定。包材込み原価率の参考計算に使用"),
              ("消費税率（自販機＝持ち帰り）", 0.08, '0%', "軽減税率"),
              ("目標原価率（上限）", 0.35, '0%', "ご指定：35%以内"),
              ("価格の上限（税込）", 650, '#,##0', "ご指定：一番高いメニューでも650円以内"),
              ("価格の希望上限（税込）", 600, '#,##0', "ご希望：600円以内")]
    P = {}
    for i, (label, v, fmt, memo) in enumerate(params):
        rr = r + i
        P[label] = f"'単価（想定）'!$C${rr}"
        sty(up.cell(row=rr, column=1, value=label), "sub", bold=True)
        sty(up.cell(row=rr, column=2, value=""), "calc")
        sty(up.cell(row=rr, column=3, value=v), "input", fmt)
        sty(up.cell(row=rr, column=4, value=memo), "calc")
    MATCHA_G = P["抹茶生地の抹茶使用量（g/枚）"]
    PACK = P["自販機用包材（円/個）"]
    TAX = P["消費税率（自販機＝持ち帰り）"]
    TGT = P["目標原価率（上限）"]
    MAX = P["価格の上限（税込）"]
    HOPE = P["価格の希望上限（税込）"]

    # --- レシピ ---
    rc = wb.create_sheet("レシピ")
    title(rc, "レシピ（1個あたりの使用量）", "範囲で指定された量は中央値で入力しています（例：チョコソース10〜15g→12.5g）。抹茶は単価シートの『抹茶使用量』を自動で参照します。")
    sty(rc.cell(row=4, column=1, value="メニュー"), "head")
    rc.column_dimensions["A"].width = 32
    for j, (k, name, unit, *_r) in enumerate(MATERIALS):
        c = rc.cell(row=4, column=2 + j, value=f"{name}\n({unit})")
        sty(c, "head")
        rc.column_dimensions[get_column_letter(2 + j)].width = 11
    lastc = get_column_letter(1 + len(MATERIALS))
    costc = get_column_letter(2 + len(MATERIALS))
    sty(rc.cell(row=4, column=2 + len(MATERIALS), value="材料原価\n(円/個)"), "head")
    rc.column_dimensions[costc].width = 12
    rc.row_dimensions[4].height = 44
    # 単価を横並びで参照する行（SUMPRODUCT用）
    sty(rc.cell(row=3, column=1, value="単価（単価シート参照）"), "sub", bold=True)
    for j, k in enumerate(MKEYS):
        sty(rc.cell(row=3, column=2 + j, value=f"='単価（想定）'!$C${URow[k]}"), "calc", '#,##0.00')
    RRow = {}
    for i, (name, _note, rec) in enumerate(RECIPES):
        r = 5 + i
        RRow[name] = r
        sty(rc.cell(row=r, column=1, value=name), "sub", bold=True)
        for j, k in enumerate(MKEYS):
            v = rec.get(k)
            if v == "M":
                v = f"={MATCHA_G}"
                sty(rc.cell(row=r, column=2 + j, value=v), "calc", '0.0')
            else:
                sty(rc.cell(row=r, column=2 + j, value=v), "input", '0.0#')
        sty(rc.cell(row=r, column=2 + len(MATERIALS), value=f"=SUMPRODUCT(B{r}:{lastc}{r},$B$3:${lastc}$3)"),
            "total", '#,##0.0', True)
    rc.freeze_panes = "B5"

    # --- 自販機の経費（想定） ---
    ex = wb.create_sheet("自販機の経費（想定）")
    wb.move_sheet(ex, offset=-(len(wb.sheetnames) - 2))
    title(ex, "自販機の経費（月額・税抜）と販売数", "黄色セルを実際の金額に置き換えてください。初期値は仮に置いた想定値で、実績ではありません。")
    for c, w in zip("ABCD", [40, 14, 12, 70]):
        ex.column_dimensions[c].width = w
    for i, h in enumerate(["項目", "金額・率", "区分", "メモ（想定の根拠）"], start=1):
        sty(ex.cell(row=4, column=i, value=h), "head")
    VAR = [("設置場所代（売上歩合）", 0.10, "設置先に支払う売上歩合。定額のみなら0%"),
           ("キャッシュレス決済手数料（実効）", 0.02, "決済手数料率3%台×キャッシュレス比率の想定")]
    FIX = [("自販機本体（リース料または減価償却費）", 30000, "リースの月額、または購入価格÷耐用年数÷12。例：150万円÷5年÷12＝25,000円"),
           ("電気代（冷蔵自販機）", 8000, "冷蔵自販機1台の月額電気代の想定"),
           ("設置場所代（定額）", 5000, "売上歩合とは別に定額の場所代がある場合"),
           ("通信費（キャッシュレス端末・在庫監視）", 3000, "決済端末・遠隔監視サービスの月額の想定"),
           ("補充・製造の人件費", 33000, "時給1,100円×月30時間（製造・補充・清掃・回収）の想定"),
           ("製造時の光熱費（厨房のガス・電気・水道の按分）", 3000, "店舗厨房で自販機用を製造する分の按分の想定"),
           ("保守・清掃用品・保険", 3000, "メンテナンス・保険の按分の想定")]
    r = 5
    VROW = []
    for label, v, memo in VAR:
        sty(ex.cell(row=r, column=1, value=label), "sub", bold=True)
        sty(ex.cell(row=r, column=2, value=v), "input", '0.0%')
        sty(ex.cell(row=r, column=3, value="変動費（売上比）"), "calc")
        sty(ex.cell(row=r, column=4, value=memo), "calc")
        VROW.append(r)
        r += 1
    FROW0 = r
    for label, v, memo in FIX:
        sty(ex.cell(row=r, column=1, value=label), "sub", bold=True)
        sty(ex.cell(row=r, column=2, value=v), "input", '#,##0')
        sty(ex.cell(row=r, column=3, value="固定費（月額）"), "calc")
        sty(ex.cell(row=r, column=4, value=memo), "calc")
        r += 1
    FROW1 = r - 1
    sty(ex.cell(row=r, column=1, value="固定費 合計（月額）"), "total", bold=True)
    sty(ex.cell(row=r, column=2, value=f"=SUM(B{FROW0}:B{FROW1})"), "total", '#,##0', True)
    sty(ex.cell(row=r, column=3, value=""), "total")
    sty(ex.cell(row=r, column=4, value="設備費・電気代・場所代・人件費など、売上に関係なくかかる費用"), "total")
    FIXTOT = f"'自販機の経費（想定）'!$B${r}"
    r += 1
    sty(ex.cell(row=r, column=1, value="月間の稼働日数"), "sub", bold=True)
    sty(ex.cell(row=r, column=2, value=30), "input", '#,##0')
    sty(ex.cell(row=r, column=3, value="日"), "calc")
    sty(ex.cell(row=r, column=4, value="24時間稼働を想定して暦日"), "calc")
    DAYS = f"'自販機の経費（想定）'!$B${r}"
    FEE = f"('自販機の経費（想定）'!$B${VROW[0]}+'自販機の経費（想定）'!$B${VROW[1]})"
    ex.cell(row=r + 2, column=1, value="※ 1日あたりのメニュー別販売数（想定）は『価格設定』シートの黄色セルで入力します。").font = Font(name=FONT, size=9, color="595959")

    # --- 価格設定 ---
    title(pr, "自販機メニュー 価格設定・粗利・営業利益（チョコクリームをベースに設定）",
          "黄色＝入力（販売価格・1日販売数）。金額は税抜。材料単価・経費・販売数は想定値のため、実際の数値に置き換えて確認してください。")
    heads = ["メニュー", "価格帯", "販売価格\n(税込)", "税抜価格", "① 材料原価", "材料\n原価率", "判定\n(35%以内)", "② 包材",
             "粗利\n(税抜−①−②)", "粗利率", "③ 販売手数料\n(歩合＋決済)", "④ 固定費\n(1個あたり)", "総原価\n(①〜④)",
             "総原価率", "営業利益\n(1個あたり)", "営業\n利益率", "1日販売数\n(想定)", "月間\n販売数", "月間売上\n(税抜)",
             "月間粗利", "月間\n営業利益", "35%を守る\n最低価格", "価格上限\nチェック", "備考"]
    for i, h in enumerate(heads, start=1):
        sty(pr.cell(row=4, column=i, value=h), "head")
    widths = [30, 20, 10, 9, 9, 8, 9, 8, 11, 8, 12, 11, 10, 8, 11, 8, 10, 9, 11, 11, 11, 11, 11, 40]
    for i, w in enumerate(widths, start=1):
        pr.column_dimensions[get_column_letter(i)].width = w
    pr.row_dimensions[4].height = 44
    notes = {
        "チョコクリーム": "ベース。学生が手に取りやすいワンコイン以下",
        "チョコバナナ": "1番人気。ベース＋バナナ",
        "モンブラン": "現行レシピは参考表示（販売数0）。650円でも材料原価率35%を超える",
        "モンブラン（調整案）": "ペースト・甘露煮・生クリームを減量して600円で35%以内",
    }
    daily = {"チョコクリーム": 1, "チョコバナナ": 2, "キャラメルバナナ": 1, "いちごチョコ": 1,
             "いちごクリーム（カスタード入り）": 1, "ミックス（いちご＋バナナ）": 1, "抹茶チョコ": 1, "ティラミス": 1,
             "抹茶あずき（求肥入り）": 0.5, "モンブラン": 0, "モンブラン（調整案）": 0.5}
    first, last = 5, 4 + len(RECIPES)
    tot = last + 1
    UNITFIX = f"IFERROR({FIXTOT}/$R${tot},0)"
    for i, (name, note, _rec) in enumerate(RECIPES):
        r = first + i
        price = PRICES[name]
        vals = [
            (name, "sub", None, True),
            (TIER[price], "calc", None, False),
            (price, "input", '#,##0', True),
            (f"=C{r}/(1+{TAX})", "calc", '#,##0', False),
            (f"='レシピ'!{costc}{RRow[name]}", "calc", '#,##0', False),
            (f"=IFERROR(E{r}/D{r},0)", "calc", '0.0%', True),
            (f'=IF(F{r}<={TGT},"OK","超過")', "calc", None, True),
            (f"={PACK}", "calc", '#,##0', False),
            (f"=D{r}-E{r}-H{r}", "total", '#,##0', True),
            (f"=IFERROR(I{r}/D{r},0)", "total", '0.0%', True),
            (f"=D{r}*{FEE}", "calc", '#,##0', False),
            (f"={UNITFIX}", "calc", '#,##0', False),
            (f"=E{r}+H{r}+K{r}+L{r}", "calc", '#,##0', False),
            (f"=IFERROR(M{r}/D{r},0)", "calc", '0.0%', False),
            (f"=D{r}-M{r}", "total", '#,##0;[Red]-#,##0', True),
            (f"=IFERROR(O{r}/D{r},0)", "total", '0.0%;[Red]-0.0%', True),
            (daily[name], "input", '0.0', False),
            (f"=Q{r}*{DAYS}", "calc", '#,##0', False),
            (f"=D{r}*R{r}", "calc", '#,##0', False),
            (f"=I{r}*R{r}", "calc", '#,##0', False),
            (f"=O{r}*R{r}", "calc", '#,##0;[Red]-#,##0', False),
            (f"=CEILING(E{r}/{TGT}*(1+{TAX}),10)", "calc", '#,##0', False),
            (f'=IF(C{r}>{MAX},"650円超",IF(C{r}>{HOPE},"600円超","OK"))', "calc", None, False),
            (notes.get(name, note), "calc", None, False),
        ]
        for c, (v, kind, fmt, bold) in enumerate(vals, start=1):
            sty(pr.cell(row=r, column=c, value=v), kind, fmt, bold)
    # 合計行
    sty(pr.cell(row=tot, column=1, value="合計（月間）"), "total", bold=True)
    for c in range(2, 25):
        sty(pr.cell(row=tot, column=c, value=None), "total", None, True)
    for c, fmt in (("Q", '0.0'), ("R", '#,##0'), ("S", '#,##0'), ("T", '#,##0'), ("U", '#,##0;[Red]-#,##0')):
        pr[f"{c}{tot}"] = f"=SUM({c}{first}:{c}{last})"
        pr[f"{c}{tot}"].number_format = fmt
    pr.conditional_formatting.add(f"G{first}:G{last}", CellIsRule(operator="equal", formula=['"超過"'], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"G{first}:G{last}", CellIsRule(operator="equal", formula=['"OK"'], fill=FILL["good"]))
    pr.conditional_formatting.add(f"W{first}:W{last}", CellIsRule(operator="notEqual", formula=['"OK"'], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"F{first}:F{last}", CellIsRule(operator="greaterThan", formula=[TGT], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"O{first}:P{tot}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"U{first}:U{tot}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))

    # 月間収支サマリー
    b = tot + 3
    pr.cell(row=b - 1, column=1, value="■ 自販機の月間収支（想定）").font = Font(name=FONT, size=11, bold=True)
    S, T = f"$S${tot}", f"$T${tot}"
    rows = [
        ("月間売上（税抜）", f"={S}", '#,##0', "sub"),
        ("① 材料原価", f"=SUMPRODUCT(E{first}:E{last},R{first}:R{last})", '#,##0', "calc"),
        ("② 包材", f"=SUMPRODUCT(H{first}:H{last},R{first}:R{last})", '#,##0', "calc"),
        ("粗利（売上−①−②）", f"={T}", '#,##0', "total"),
        ("③ 販売手数料（設置場所歩合＋決済手数料）", f"={S}*{FEE}", '#,##0', "calc"),
        ("④ 固定費（設備・電気代・場所代・人件費など）", f"={FIXTOT}", '#,##0', "calc"),
        ("営業利益（粗利−③−④）", f"=B{b + 3}-B{b + 4}-B{b + 5}", '#,##0;[Red]-#,##0', "total"),
    ]
    for i, (label, f, fmt, kind) in enumerate(rows):
        sty(pr.cell(row=b + i, column=1, value=label), "sub" if kind != "total" else "total", bold=True)
        sty(pr.cell(row=b + i, column=2, value=f), kind, fmt, True)
        sty(pr.cell(row=b + i, column=3, value=f"=IFERROR(B{b + i}/$B${b},0)"), kind, '0.0%;[Red]-0.0%')
    op_row = b + 6
    r2 = b + len(rows)
    extra = [
        ("1個あたり平均の限界利益（粗利−③）", f"=IFERROR((B{b + 3}-B{b + 4})/$R${tot},0)", '#,##0'),
        ("損益分岐点の販売数（1日あたり）", f"=IFERROR({FIXTOT}/B{r2}/{DAYS},0)", '0.0'),
        ("現在の想定販売数（1日あたり）", f"=$Q${tot}", '0.0'),
    ]
    for i, (label, f, fmt) in enumerate(extra):
        sty(pr.cell(row=r2 + i, column=1, value=label), "sub", bold=True)
        sty(pr.cell(row=r2 + i, column=2, value=f), "total", fmt, True)
    pr.conditional_formatting.add(f"B{op_row}:C{op_row}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))

    # 販売数別シナリオ
    sc = r2 + len(extra) + 2
    pr.cell(row=sc - 1, column=1, value="■ 1日の販売数ごとの月間営業利益（メニュー構成比は上表のまま）").font = Font(name=FONT, size=11, bold=True)
    for i, h in enumerate(["1日の販売数", "月間売上（税抜）", "月間粗利", "月間営業利益", "営業利益率", "1個あたり固定費"], start=1):
        sty(pr.cell(row=sc, column=i, value=h), "head")
    for i, d in enumerate([5, 8, 10, 12, 15, 20, 25]):
        r = sc + 1 + i
        k = f"IFERROR(A{r}/$Q${tot},0)"
        sty(pr.cell(row=r, column=1, value=d), "input", '#,##0')
        sty(pr.cell(row=r, column=2, value=f"={S}*{k}"), "calc", '#,##0')
        sty(pr.cell(row=r, column=3, value=f"={T}*{k}"), "calc", '#,##0')
        sty(pr.cell(row=r, column=4, value=f"=C{r}-B{r}*{FEE}-{FIXTOT}"), "total", '#,##0;[Red]-#,##0', True)
        sty(pr.cell(row=r, column=5, value=f"=IFERROR(D{r}/B{r},0)"), "calc", '0.0%;[Red]-0.0%')
        sty(pr.cell(row=r, column=6, value=f"=IFERROR({FIXTOT}/(A{r}*{DAYS}),0)"), "calc", '#,##0')
    pr.conditional_formatting.add(f"D{sc + 1}:E{sc + 7}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))

    n = sc + 9
    for i, t in enumerate([
        "※ 粗利＝税抜価格−①材料原価−②包材。営業利益＝粗利−③販売手数料−④固定費。",
        "※ ④固定費（1個あたり）＝月間の固定費合計÷月間の総販売数。販売数が増えるほど1個あたりの固定費は下がります。",
        "※ 原価率35%の判定は材料原価率（生地＋トッピング）で行っています。",
        "※ 単価・経費・販売数はすべて想定値です。実際の数値に置き換えると自動で再計算されます。",
    ]):
        pr.cell(row=n + i, column=1, value=t).font = Font(name=FONT, size=9, color="595959")
    pr.freeze_panes = "B5"
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    print(build(ap.parse_args().out))
