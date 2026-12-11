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

    # --- 価格設定 ---
    title(pr, "自販機メニュー 価格設定（チョコクリームをベースに設定）",
          "黄色＝販売価格（税込）。原価率＝材料原価÷税抜価格。材料単価は想定値のため、実際の仕入単価に置き換えて確認してください。")
    heads = ["メニュー", "価格帯", "販売価格\n(税込)", "ベースとの\n差額", "税抜価格", "材料原価\n(円/個)", "材料\n原価率",
             "判定\n(35%以内)", "包材込み\n原価", "包材込み\n原価率", "35%を守る\n最低価格(税込)", "価格上限\nチェック", "備考"]
    for i, h in enumerate(heads, start=1):
        sty(pr.cell(row=4, column=i, value=h), "head")
    for c, w in zip("ABCDEFGHIJKLM", [32, 20, 11, 10, 10, 11, 9, 10, 10, 10, 13, 13, 44]):
        pr.column_dimensions[c].width = w
    pr.row_dimensions[4].height = 34
    notes = {
        "チョコクリーム": "ベース。学生が手に取りやすいワンコイン以下",
        "チョコバナナ": "1番人気。ベース＋バナナ",
        "モンブラン": "現行レシピは材料費が高く、650円でも35%を超える",
        "モンブラン（調整案）": "ペースト・甘露煮・生クリームを減量して600円で35%以内",
    }
    base_r = 5
    for i, (name, note, _rec) in enumerate(RECIPES):
        r = 5 + i
        price = PRICES[name]
        vals = [
            (name, "sub", None, True),
            (TIER[price] if "モンブラン" not in name else "スペシャル（＋150円）", "calc", None, False),
            (price, "input", '#,##0', True),
            (f"=C{r}-$C${base_r}", "calc", '+#,##0;-#,##0;0', False),
            (f"=C{r}/(1+{TAX})", "calc", '#,##0', False),
            (f"='レシピ'!{costc}{RRow[name]}", "calc", '#,##0.0', False),
            (f"=IFERROR(F{r}/E{r},0)", "total", '0.0%', True),
            (f'=IF(G{r}<={TGT},"OK","超過")', "calc", None, True),
            (f"=F{r}+{PACK}", "calc", '#,##0.0', False),
            (f"=IFERROR(I{r}/E{r},0)", "calc", '0.0%', False),
            (f"=CEILING(F{r}/{TGT}*(1+{TAX}),10)", "calc", '#,##0', False),
            (f'=IF(C{r}>{MAX},"650円超",IF(C{r}>{HOPE},"600円超","OK"))', "calc", None, False),
            (notes.get(name, note), "calc", None, False),
        ]
        for c, (v, kind, fmt, bold) in enumerate(vals, start=1):
            sty(pr.cell(row=r, column=c, value=v), kind, fmt, bold)
    last = 4 + len(RECIPES)
    for rng in (f"H5:H{last}",):
        pr.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"超過"'], fill=FILL["warn"]))
        pr.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'], fill=FILL["good"]))
    pr.conditional_formatting.add(f"L5:L{last}", CellIsRule(operator="notEqual", formula=['"OK"'], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"G5:G{last}", CellIsRule(operator="greaterThan", formula=[TGT], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"J5:J{last}", CellIsRule(operator="greaterThan", formula=[TGT], fill=FILL["warn"]))
    n = last + 2
    for i, t in enumerate([
        "※ 原価率の判定は『材料原価率』（生地＋トッピング）で行っています。『包材込み原価率』は容器・ラベル等（想定30円/個）を足した参考値です。",
        "※ 35%を守る最低価格＝材料原価÷35%×1.08（10円単位で切り上げ）。この価格以上なら材料原価率35%以内に収まります。",
        "※ 単価・レシピ量はすべて想定値です。仕入先の請求書の単価に置き換えると、価格と原価率が自動で再計算されます。",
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
