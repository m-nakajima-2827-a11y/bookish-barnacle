#!/usr/bin/env python3
"""自販機メニューの適正価格・粗利・営業利益シート（Excel / Googleスプレッドシート対応）を生成する。

前提（ユーザー提供の事実）
- 設置場所：高校、店舗前の2か所（設置場所代は無料）
- 補充：オーナー自身が実施（人件費は計上しない）
- 電気代：高校 2,000円/月（学校へ支払い）、店舗前 約1,500円/月
- 賞味期限1週間。自販機内に5日ほど残ったら撤収（＝廃棄ロス）
それ以外（材料単価、包材、自販機の取得価額、販売数、廃棄率など）は想定値で、黄色セルで変更できる。

適正価格（推奨）＝ 次の2つの高いほう（10円単位で切り上げ）
  ① 原価率基準：実質原価（材料＋包材＋廃棄ロス）÷ 目標原価率35% × 1.08
  ② 利益基準：（実質原価＋1個あたり固定費）÷（1 − 決済手数料率 − 目標営業利益率）× 1.08

使い方: python build_vending_pricing.py --out vending_menu_pricing.xlsx
"""
from __future__ import annotations

import argparse

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

FONT = "Meiryo"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
FILL = {k: PatternFill("solid", fgColor=v) for k, v in {
    "head": "1F4E79", "sub": "DDEBF7", "input": "FFF2CC", "calc": "F2F2F2", "total": "E2EFDA",
    "warn": "F8CBAD", "good": "C6EFCE", "key": "FCE4D6", "fact": "FFFFFF"}.items()}
NOTE = Font(name=FONT, size=9, color="595959")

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
RECIPES = [
    ("チョコクリーム", {"batter": 1, "cream": 50, "choco": 12.5}),
    ("チョコバナナ", {"batter": 1, "cream": 50, "banana": 45, "choco": 12.5}),
    ("キャラメルバナナ", {"batter": 1, "cream": 50, "banana": 45, "caramel": 10}),
    ("いちごチョコ", {"batter": 1, "cream": 50, "strawberry": 20, "choco": 12.5}),
    ("いちごクリーム（カスタード入り）", {"batter": 1, "cream": 25, "custard": 25, "strawberry": 20}),
    ("ミックス（いちご＋バナナ）", {"batter": 1, "cream": 50, "banana": 25, "strawberry": 25}),
    ("抹茶チョコ", {"batter": 1, "matcha": "M", "cream": 50, "choco": 12.5}),
    ("ティラミス", {"batter": 1, "cream": 37.5, "mascarpone": 15, "custard": 12.5, "cocoa": 2}),
    ("抹茶あずき（求肥入り）", {"batter": 1, "matcha": "M", "cream": 40, "azuki": 25, "gyuhi": 15}),
    ("モンブラン", {"batter": 1, "montblanc": 60, "kanroni": 0.5, "cream": 50}),
    ("モンブラン（調整案）", {"batter": 1, "montblanc": 45, "kanroni": 0.25, "cream": 45}),
    ("モンブラン（調整案2）", {"batter": 1, "montblanc": 40, "kanroni": 0.25, "cream": 40}),
    ("モンブラン（調整案3）", {"batter": 1, "montblanc": 35, "kanroni": 0.25, "cream": 35}),
]
MIX = {"チョコクリーム": 10, "チョコバナナ": 20, "キャラメルバナナ": 10, "いちごチョコ": 10,
       "いちごクリーム（カスタード入り）": 10, "ミックス（いちご＋バナナ）": 10, "抹茶チョコ": 10, "ティラミス": 10,
       "抹茶あずき（求肥入り）": 5, "モンブラン": 0, "モンブラン（調整案）": 0, "モンブラン（調整案2）": 5,
       "モンブラン（調整案3）": 0}
# 販売価格案（50円刻み・適正価格以上で最も近い価格）
SELL = {"チョコクリーム": 450, "チョコバナナ": 500, "キャラメルバナナ": 500, "いちごチョコ": 500,
        "いちごクリーム（カスタード入り）": 450, "ミックス（いちご＋バナナ）": 500, "抹茶チョコ": 550, "ティラミス": 550,
        "抹茶あずき（求肥入り）": 600, "モンブラン": 850, "モンブラン（調整案）": 700, "モンブラン（調整案2）": 600,
        "モンブラン（調整案3）": 600}

MACHINES = ["高校", "店舗前"]
# (キー, 項目, [高校, 店舗前], 書式, 種別, 根拠)  種別: fact=ご提供, assume=想定, calc=計算
MACHINE_ROWS = [
    ("rent_pct", "設置場所代（売上歩合）", [0, 0], '0.0%', "fact", "設置費は無料"),
    ("rent_fix", "設置場所代（定額・月）", [0, 0], '#,##0', "fact", "設置費は無料"),
    ("elec", "電気代（月）", [2000, 1500], '#,##0', "fact", "高校：電気代として2,000円を支払い／店舗前：約1,500円"),
    ("labor", "補充の人件費（月）", [0, 0], '#,##0', "fact", "補充はご自身で実施。外部に頼む場合は金額を入力"),
    ("cost", "自販機の取得価額", [1000000, 1000000], '#,##0', "assume", "購入金額を入力（リースなら0にして『その他固定費』にリース料を入力）"),
    ("life", "耐用年数（年）", [5, 5], '0', "assume", "減価償却の計算用"),
    ("dep", "減価償却費（月）", None, '#,##0', "calc", "取得価額÷耐用年数÷12"),
    ("other", "その他固定費（月）：通信・保守・清掃用品・厨房の光熱費按分など", [2000, 2000], '#,##0', "assume", "キャッシュレス端末の月額やリース料があればここに加算"),
    ("fixed", "固定費 合計（月）", None, '#,##0', "calc", "電気代＋場所代（定額）＋人件費＋減価償却費＋その他"),
    ("fee", "キャッシュレス決済手数料（実効）", [0.02, 0.02], '0.0%', "assume", "現金のみなら0%"),
    ("days", "月間の販売日数", [20, 30], '0', "assume", "高校は授業日（土日・長期休みを除く）、店舗前は毎日"),
    ("daily", "1日あたりの販売数", [10, 5], '0.0', "assume", "実績が出たら置き換え"),
    ("units", "月間販売数", None, '#,##0', "calc", "1日の販売数×販売日数"),
]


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
    ws["A2"].font = NOTE
    ws.sheet_view.showGridLines = False


def build(out):
    wb = Workbook()
    wb.remove(wb.active)
    pr = wb.create_sheet("適正価格")
    ex = wb.create_sheet("自販機の条件")
    up = wb.create_sheet("単価（想定）")
    rc = wb.create_sheet("レシピ")

    # ---------- 単価 ----------
    title(up, "材料の仕入単価（税抜）と価格設定の基準", "黄色セルを実際の値に置き換えてください。材料単価の初期値は業務用の一般的な価格帯から置いた想定値です。")
    for i, h in enumerate(["材料", "単位", "単価（円/単位）", "想定の根拠"], start=1):
        sty(up.cell(row=4, column=i, value=h), "head")
    for c, w in zip("ABCD", [34, 8, 14, 76]):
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
    P = {}
    for i, (key, label, v, fmt, memo) in enumerate([
        ("matcha_g", "抹茶生地の抹茶使用量（g/枚）", 4, '0.0', "想定：粉250gで10枚焼くバッチで粉40g→抹茶40g＝1枚4g。バッチの枚数に合わせて変更"),
        ("pack", "自販機用包材（円/個）", 30, '#,##0', "想定：容器・ラベル・スプーン"),
        ("waste", "廃棄率（売れ残り÷製造数）", 0.05, '0.0%', "想定：賞味期限1週間・5日で撤収のルールで、目標の5%以内に収める前提"),
        ("tax", "消費税率（自販機＝持ち帰り）", 0.08, '0%', "軽減税率"),
        ("tgt_cost", "目標原価率（上限）", 0.35, '0%', "ご指定：35%以内（実質原価＝材料＋包材＋廃棄ロスで判定）"),
        ("mb_tgt", "モンブランの原価率上限（例外）", 0.38, '0%', "ご決定：ペースト40g・600円で原価率約37%を許容（上限38%で判定）"),
        ("tgt_op", "目標営業利益率（下限）", 0.10, '0%', "収支管理ブックの【C】営業利益の目標下限（10%）"),
        ("max", "価格の上限（税込）", 650, '#,##0', "ご指定：650円以内"),
        ("hope", "価格の希望上限（税込）", 600, '#,##0', "ご希望：600円以内"),
    ]):
        rr = r + i
        P[key] = f"'単価（想定）'!$C${rr}"
        sty(up.cell(row=rr, column=1, value=label), "sub", bold=True)
        sty(up.cell(row=rr, column=2, value=""), "calc")
        sty(up.cell(row=rr, column=3, value=v), "input", fmt)
        sty(up.cell(row=rr, column=4, value=memo), "calc")

    # ---------- レシピ ----------
    title(rc, "レシピ（1個あたりの使用量）", "範囲で指定された量は中央値（例：チョコソース10〜15g→12.5g）。抹茶は単価シートの使用量を参照します。")
    sty(rc.cell(row=4, column=1, value="メニュー"), "head")
    rc.column_dimensions["A"].width = 32
    for j, (k, name, unit, *_r) in enumerate(MATERIALS):
        sty(rc.cell(row=4, column=2 + j, value=f"{name}\n({unit})"), "head")
        rc.column_dimensions[get_column_letter(2 + j)].width = 11
    lastc = get_column_letter(1 + len(MATERIALS))
    costc = get_column_letter(2 + len(MATERIALS))
    sty(rc.cell(row=4, column=2 + len(MATERIALS), value="材料原価\n(円/個)"), "head")
    rc.row_dimensions[4].height = 44
    sty(rc.cell(row=3, column=1, value="単価（単価シート参照）"), "sub", bold=True)
    for j, k in enumerate(MKEYS):
        sty(rc.cell(row=3, column=2 + j, value=f"='単価（想定）'!$C${URow[k]}"), "calc", '#,##0.00')
    RRow = {}
    for i, (name, rec) in enumerate(RECIPES):
        r = 5 + i
        RRow[name] = r
        sty(rc.cell(row=r, column=1, value=name), "sub", bold=True)
        for j, k in enumerate(MKEYS):
            v = rec.get(k)
            if v == "M":
                sty(rc.cell(row=r, column=2 + j, value=f"={P['matcha_g']}"), "calc", '0.0')
            else:
                sty(rc.cell(row=r, column=2 + j, value=v), "input", '0.0#')
        sty(rc.cell(row=r, column=2 + len(MATERIALS), value=f"=SUMPRODUCT(B{r}:{lastc}{r},$B$3:${lastc}$3)"),
            "total", '#,##0.0', True)
    rc.freeze_panes = "B5"

    # ---------- 自販機の条件 ----------
    title(ex, "自販機の条件（設置場所別・月額・税抜）", "白＝ご提供いただいた事実、黄色＝想定値（実際の値に置き換えてください）、灰色・緑＝計算。")
    for i, h in enumerate(["項目"] + MACHINES + ["合計", "根拠"], start=1):
        sty(ex.cell(row=4, column=i, value=h), "head")
    for c, w in zip("ABCDE", [50, 13, 13, 13, 80]):
        ex.column_dimensions[c].width = w
    MR = {key: 5 + i for i, (key, *_r) in enumerate(MACHINE_ROWS)}
    for key, label, vals, fmt, kind, memo in MACHINE_ROWS:
        r = MR[key]
        big = key in ("fixed", "units")
        sty(ex.cell(row=r, column=1, value=label), "total" if big else "sub", bold=True)
        for j, c in enumerate("BC"):
            if key == "dep":
                v, k2 = f"=IFERROR({c}{MR['cost']}/{c}{MR['life']}/12,0)", "calc"
            elif key == "fixed":
                v = f"={c}{MR['rent_fix']}+{c}{MR['elec']}+{c}{MR['labor']}+{c}{MR['dep']}+{c}{MR['other']}"
                k2 = "total"
            elif key == "units":
                v, k2 = f"={c}{MR['daily']}*{c}{MR['days']}", "total"
            else:
                v, k2 = vals[j], ("fact" if kind == "fact" else "input")
            sty(ex[f"{c}{r}"], k2, fmt, big)
            ex[f"{c}{r}"] = v
        if key in ("rent_pct", "fee"):
            tv = f"=IFERROR((B{r}*B{MR['units']}+C{r}*C{MR['units']})/D{MR['units']},0)"
        elif key in ("life", "days"):
            tv = "-"
        else:
            tv = f"=B{r}+C{r}"
        sty(ex[f"D{r}"], "total" if big else "calc", fmt, True)
        ex[f"D{r}"] = tv
        sty(ex[f"E{r}"], "calc")
        ex[f"E{r}"] = {"fact": "【ご提供】", "assume": "【想定】", "calc": "【計算】"}[kind] + memo
    n = 5 + len(MACHINE_ROWS) + 1
    for i, t in enumerate([
        "※ 減価償却費は、すでに所有している自販機でも『機械の代金を毎月少しずつ回収する費用』として価格に含めています。",
        "※ 高校は土日・長期休み（夏・冬・春）に売れないため、休み前の補充量を絞り、長期休み中は撤収・電源オフを検討してください。",
        "※ ご自身の補充作業は人件費0円で計算しています。作業時間を時給に換算した参考値は『適正価格』シートの下段に表示します。",
    ]):
        ex.cell(row=n + i, column=1, value=t).font = NOTE
    FIX = f"'自販機の条件'!$D${MR['fixed']}"
    UNITS = f"'自販機の条件'!$D${MR['units']}"
    FEE = f"('自販機の条件'!$D${MR['fee']}+'自販機の条件'!$D${MR['rent_pct']})"

    # ---------- 適正価格 ----------
    title(pr, "自販機メニューの適正価格・粗利・営業利益（高校＋店舗前の合計）",
          "適正価格＝『実質原価率35%以内』と『営業利益率10%以上』の両方を満たす最低価格（10円単位）。販売価格案（黄色）は変更可。粗利・営業利益は販売価格案で計算。単価・販売数などは想定値です。")
    heads = ["メニュー", "材料原価", "包材", "廃棄ロス\n(1個あたり)", "実質原価\n(材料+包材+ロス)", "固定費\n(1個あたり)",
             "①原価率基準\nの価格", "②利益基準\nの価格", "適正価格\n(最低・税込)", "販売価格案\n(50円刻み)", "適正価格\nとの差",
             "上限\nチェック", "税抜価格\n(販売価格案)", "実質\n原価率", "粗利\n(1個)", "粗利率", "決済\n手数料", "営業利益\n(1個)",
             "営業\n利益率", "販売\n構成比", "月間\n販売数", "月間売上\n(税抜)", "月間粗利", "月間\n営業利益"]
    for i, h in enumerate(heads, start=1):
        sty(pr.cell(row=4, column=i, value=h), "head")
    widths = [30, 9, 7, 9, 12, 10, 11, 11, 11, 9, 11, 9, 10, 8, 9, 8, 8, 10, 8, 8, 8, 11, 11, 11]
    for i, w in enumerate(widths, start=1):
        pr.column_dimensions[get_column_letter(i)].width = w
    pr.row_dimensions[4].height = 44
    first, last = 5, 4 + len(RECIPES)
    tot = last + 1
    W, TAX, TC, TO = P["waste"], P["tax"], P["tgt_cost"], P["tgt_op"]
    for i, (name, _rec) in enumerate(RECIPES):
        r = first + i
        v = {
            1: (name, "sub", None),
            2: (f"='レシピ'!{costc}{RRow[name]}", "calc", '#,##0'),
            3: (f"={P['pack']}", "calc", '#,##0'),
            4: (f"=(B{r}+C{r})*{W}/(1-{W})", "calc", '#,##0'),
            5: (f"=B{r}+C{r}+D{r}", "calc", '#,##0'),
            6: (f"=IFERROR({FIX}/{UNITS},0)", "calc", '#,##0'),
            7: (f"=CEILING(E{r}/{TC}*(1+{TAX}),10)", "calc", '#,##0'),
            8: (f"=CEILING((E{r}+F{r})/(1-{FEE}-{TO})*(1+{TAX}),10)", "calc", '#,##0'),
            9: (f"=MAX(G{r},H{r})", "key", '#,##0'),
            10: (SELL[name], "input", '#,##0'),
            11: (f"=J{r}-I{r}", "calc", '+#,##0;[Red]-#,##0;0'),
            12: (f'=IF(J{r}>{P["max"]},"650円超",IF(J{r}>{P["hope"]},"600円超","OK"))', "calc", None),
            13: (f"=J{r}/(1+{TAX})", "calc", '#,##0'),
            14: (f"=IFERROR(E{r}/M{r},0)", "calc", '0.0%'),
            15: (f"=M{r}-E{r}", "total", '#,##0'),
            16: (f"=IFERROR(O{r}/M{r},0)", "total", '0.0%'),
            17: (f"=M{r}*{FEE}", "calc", '#,##0'),
            18: (f"=O{r}-Q{r}-F{r}", "total", '#,##0;[Red]-#,##0'),
            19: (f"=IFERROR(R{r}/M{r},0)", "total", '0.0%;[Red]-0.0%'),
            20: (MIX[name] / 100, "input", '0%'),
            21: (f"={UNITS}*T{r}", "calc", '#,##0'),
            22: (f"=M{r}*U{r}", "calc", '#,##0'),
            23: (f"=O{r}*U{r}", "calc", '#,##0'),
            24: (f"=R{r}*U{r}", "calc", '#,##0;[Red]-#,##0'),
        }
        for c, (val, kind, fmt) in v.items():
            sty(pr.cell(row=r, column=c, value=val), kind, fmt, c in (1, 9, 15, 18))
    sty(pr.cell(row=tot, column=1, value="合計（月間）"), "total", bold=True)
    for c in range(2, 25):
        sty(pr.cell(row=tot, column=c), "total", None, True)
    for c, fmt in (("T", '0%'), ("U", '#,##0'), ("V", '#,##0'), ("W", '#,##0'), ("X", '#,##0;[Red]-#,##0')):
        pr[f"{c}{tot}"] = f"=SUM({c}{first}:{c}{last})"
        pr[f"{c}{tot}"].number_format = fmt
    pr.conditional_formatting.add(f"L{first}:L{last}", CellIsRule(operator="notEqual", formula=['"OK"'], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"N{first}:N{last}", CellIsRule(operator="greaterThan", formula=[TC], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"K{first}:K{last}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))
    pr.conditional_formatting.add(f"R{first}:S{last}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))

    # 設置場所別の月間収支
    b = tot + 3
    pr.cell(row=b - 1, column=1, value="■ 設置場所別の月間収支（販売価格案・販売構成比は上表の通り）").font = Font(name=FONT, size=11, bold=True)
    for i, h in enumerate(["項目"] + MACHINES + ["合計"], start=1):
        sty(pr.cell(row=b, column=i, value=h), "head")
    avg_price = f"IFERROR($V${tot}/$U${tot},0)"
    avg_cost = f"IFERROR(SUMPRODUCT($E${first}:$E${last},$U${first}:$U${last})/$U${tot},0)"
    R = {k: b + 1 + i for i, k in enumerate(["units", "sales", "cost", "cost_rate", "gross", "fee", "fixed", "op",
                                             "op_rate", "bep_m", "bep_d"])}
    lines = [
        ("units", "月間販売数", lambda c: f"='自販機の条件'!{c}{MR['units']}", "sum", '#,##0', "calc"),
        ("sales", "月間売上（税抜）", lambda c: f"={c}{R['units']}*{avg_price}", "sum", '#,##0', "calc"),
        ("cost", "実質原価（材料＋包材＋廃棄ロス）", lambda c: f"={c}{R['units']}*{avg_cost}", "sum", '#,##0', "calc"),
        ("cost_rate", "実質原価率（全メニュー平均）", lambda c: f"=IFERROR({c}{R['cost']}/{c}{R['sales']},0)", "crate",
         '0.0%', "calc"),
        ("gross", "粗利", lambda c: f"={c}{R['sales']}-{c}{R['cost']}", "sum", '#,##0', "total"),
        ("fee", "決済手数料・場所代（歩合）",
         lambda c: f"={c}{R['sales']}*('自販機の条件'!{c}{MR['fee']}+'自販機の条件'!{c}{MR['rent_pct']})",
         "sum", '#,##0', "calc"),
        ("fixed", "固定費（電気代・減価償却・その他）", lambda c: f"='自販機の条件'!{c}{MR['fixed']}", "sum", '#,##0', "calc"),
        ("op", "営業利益", lambda c: f"={c}{R['gross']}-{c}{R['fee']}-{c}{R['fixed']}", "sum", '#,##0;[Red]-#,##0', "total"),
        ("op_rate", "営業利益率", lambda c: f"=IFERROR({c}{R['op']}/{c}{R['sales']},0)", "rate", '0.0%;[Red]-0.0%', "total"),
        ("bep_m", "損益分岐点の販売数（月）",
         lambda c: f"=IFERROR({c}{R['fixed']}/(({c}{R['gross']}-{c}{R['fee']})/{c}{R['units']}),0)", "bep", '#,##0', "calc"),
        ("bep_d", "損益分岐点の販売数（1日あたり）",
         lambda c: f"=IFERROR({c}{R['bep_m']}/'自販機の条件'!{c}{MR['days']},0)", "-", '0.0', "calc"),
    ]
    for key, label, fn, agg, fmt, kind in lines:
        r = R[key]
        sty(pr.cell(row=r, column=1, value=label), "total" if kind == "total" else "sub", bold=True)
        for j, c in enumerate("BC"):
            sty(pr.cell(row=r, column=2 + j, value=fn(c)), kind, fmt)
        dv = {"sum": f"=B{r}+C{r}", "rate": f"=IFERROR(D{R['op']}/D{R['sales']},0)",
              "crate": f"=IFERROR(D{R['cost']}/D{R['sales']},0)",
              "bep": f"=IFERROR(D{R['fixed']}/((D{R['gross']}-D{R['fee']})/D{R['units']}),0)", "-": "-"}[agg]
        sty(pr.cell(row=r, column=4, value=dv), kind, fmt, True)
    pr.conditional_formatting.add(f"B{R['op']}:D{R['op_rate']}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))

    # 参考：ご自身の作業時間
    rr = R["bep_d"] + 3
    pr.cell(row=rr - 1, column=1, value="■ 参考：ご自身の作業時間を時給に換算した場合").font = Font(name=FONT, size=11, bold=True)
    sty(pr.cell(row=rr, column=1, value="製造・補充・撤収の作業時間（月・想定）"), "sub", bold=True)
    sty(pr.cell(row=rr, column=2, value=20), "input", '0.0')
    sty(pr.cell(row=rr + 1, column=1, value="1時間あたりの営業利益（＝ご自身の実質時給）"), "total", bold=True)
    sty(pr.cell(row=rr + 1, column=2, value=f"=IFERROR(D{R['op']}/B{rr},0)"), "total", '#,##0;[Red]-#,##0', True)
    pr.cell(row=rr + 2, column=1, value="※ 作業時間はご自身で入力してください（20時間は想定）。").font = NOTE

    n = rr + 4
    for i, t in enumerate([
        "※ ①原価率基準＝実質原価÷35%×1.08。②利益基準＝（実質原価＋1個あたり固定費）÷（1−決済手数料率−目標営業利益率10%）×1.08。どちらも10円単位で切り上げ。",
        "※ 廃棄ロス（1個あたり）＝（材料＋包材）×廃棄率÷（1−廃棄率）。撤収した売れ残りの原価を、売れた1個ずつに上乗せしています。",
        "※ 固定費（1個あたり）＝2台の固定費合計÷2台の月間販売数。販売数が増えるほど下がり、適正価格も下がります。",
    ]):
        pr.cell(row=n + i, column=1, value=t).font = NOTE
    pr.freeze_panes = "B5"
    build_compare(wb, first, P, FIX, UNITS, FEE)
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    return out


# 比較シナリオ（メニュー, 前回の希望価格案, 適正価格の50円刻み, 600円以内の推奨案）
COMPARE_MENUS = ["チョコクリーム", "チョコバナナ", "キャラメルバナナ", "いちごチョコ", "いちごクリーム（カスタード入り）",
                 "ミックス（いちご＋バナナ）", "抹茶チョコ", "ティラミス", "抹茶あずき（求肥入り）", "モンブラン"]
SCENARIOS = [
    ("A. 前回の希望価格案", {"チョコクリーム": 450, "チョコバナナ": 500, "キャラメルバナナ": 500, "いちごチョコ": 500,
                       "いちごクリーム（カスタード入り）": 500, "ミックス（いちご＋バナナ）": 500, "抹茶チョコ": 500,
                       "ティラミス": 550, "抹茶あずき（求肥入り）": 550, "モンブラン": 600}, "モンブラン（調整案）"),
    ("B. 適正価格（50円刻み）", {"チョコクリーム": 450, "チョコバナナ": 500, "キャラメルバナナ": 500, "いちごチョコ": 500,
                         "いちごクリーム（カスタード入り）": 450, "ミックス（いちご＋バナナ）": 500, "抹茶チョコ": 550,
                         "ティラミス": 550, "抹茶あずき（求肥入り）": 600, "モンブラン": 650}, "モンブラン（調整案2）"),
    ("C. 600円以内の確定案", {"チョコクリーム": 450, "チョコバナナ": 500, "キャラメルバナナ": 500, "いちごチョコ": 500,
                        "いちごクリーム（カスタード入り）": 450, "ミックス（いちご＋バナナ）": 500, "抹茶チョコ": 550,
                        "ティラミス": 550, "抹茶あずき（求肥入り）": 600, "モンブラン": 600}, "モンブラン（調整案2）"),
]
MB_RECIPE_NOTE = {"モンブラン（調整案）": "ペースト45g・甘露煮1/4・生クリーム45g",
                  "モンブラン（調整案2）": "ペースト40g・甘露煮1/4・生クリーム40g",
                  "モンブラン（調整案3）": "ペースト35g・甘露煮1/4・生クリーム35g"}


def build_compare(wb, first, P, FIX, UNITS, FEE):
    ws = wb.create_sheet("希望価格との比較", 1)
    title(ws, "希望価格（一番高い商品でも600円以内）との比較",
          "3つの価格案を、実質原価率（材料＋包材＋廃棄ロス）35%・600円以内・月間収支で比較します。価格（黄色）は変更可。原価・販売数は想定値です。")
    names = [n for n, _r in RECIPES]
    row_of = {n: first + i for i, n in enumerate(names)}
    TAX, TC, HOPE = P["tax"], P["tgt_cost"], P["hope"]
    # 見出し（2段）
    ws.merge_cells(start_row=4, start_column=1, end_row=5, end_column=1)
    ws.merge_cells(start_row=4, start_column=2, end_row=5, end_column=2)
    ws.merge_cells(start_row=4, start_column=3, end_row=5, end_column=3)
    for c, h in ((1, "メニュー"), (2, "販売\n構成比"), (3, "適正価格\n(最低・税込)")):
        sty(ws.cell(row=4, column=c, value=h), "head")
        sty(ws.cell(row=5, column=c), "head")
    sub = ["価格\n(税込)", "実質原価", "実質\n原価率", "判定"]
    for k, (sname, _p, _mb) in enumerate(SCENARIOS):
        c0 = 4 + k * 4
        ws.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 3)
        sty(ws.cell(row=4, column=c0, value=sname), "head")
        for j, h in enumerate(sub):
            sty(ws.cell(row=5, column=c0 + j, value=h), "head")
            if j:
                sty(ws.cell(row=4, column=c0 + j), "head")
    ws.row_dimensions[5].height = 32
    ws.column_dimensions["A"].width = 30
    for c in range(2, 4 + 4 * len(SCENARIOS) + 1):
        ws.column_dimensions[get_column_letter(c)].width = 10
    r1 = 6
    for i, name in enumerate(COMPARE_MENUS):
        r = r1 + i
        src = row_of[name]
        mix = f"='適正価格'!T{src}" if name != "モンブラン" else (
            "=" + "+".join(f"'適正価格'!T{row_of[n]}" for n in names if n.startswith("モンブラン")))
        sty(ws.cell(row=r, column=1, value=name), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=mix), "calc", '0%')
        sty(ws.cell(row=r, column=3, value=f"='適正価格'!I{src}"), "calc", '#,##0')
        for k, (_s, prices, mb) in enumerate(SCENARIOS):
            c0 = 4 + k * 4
            L = [get_column_letter(c0 + j) for j in range(4)]
            cost_src = row_of[mb] if name == "モンブラン" else src
            lim = P["mb_tgt"] if name == "モンブラン" else TC
            sty(ws.cell(row=r, column=c0, value=prices[name]), "input", '#,##0', True)
            sty(ws.cell(row=r, column=c0 + 1, value=f"='適正価格'!E{cost_src}"), "calc", '#,##0')
            sty(ws.cell(row=r, column=c0 + 2, value=f"=IFERROR({L[1]}{r}/({L[0]}{r}/(1+{TAX})),0)"), "calc", '0.0%')
            sty(ws.cell(row=r, column=c0 + 3,
                        value=(f'=IF({L[2]}{r}>{lim},"原価率超過",IF({L[0]}{r}>{HOPE},"600円超","OK"))')), "calc")
    last = r1 + len(COMPARE_MENUS) - 1
    for k in range(len(SCENARIOS)):
        c0 = 4 + k * 4
        J = get_column_letter(c0 + 3)
        ws.conditional_formatting.add(f"{J}{r1}:{J}{last}", CellIsRule(operator="notEqual", formula=['"OK"'], fill=FILL["warn"]))
        ws.conditional_formatting.add(f"{J}{r1}:{J}{last}", CellIsRule(operator="equal", formula=['"OK"'], fill=FILL["good"]))
    # モンブランのレシピ注記
    rn = last + 1
    sty(ws.cell(row=rn, column=1, value="モンブランのレシピ"), "calc")
    for k, (_s, _p, mb) in enumerate(SCENARIOS):
        c0 = 4 + k * 4
        ws.merge_cells(start_row=rn, start_column=c0, end_row=rn, end_column=c0 + 3)
        sty(ws.cell(row=rn, column=c0, value=MB_RECIPE_NOTE[mb]), "calc")

    # サマリー
    b = rn + 3
    ws.cell(row=b - 1, column=1, value="■ 3案の比較（月350個・2台合計の想定）").font = Font(name=FONT, size=11, bold=True)
    sty(ws.cell(row=b, column=1, value="項目"), "head")
    for k, (sname, _p, _mb) in enumerate(SCENARIOS):
        sty(ws.cell(row=b, column=2 + k, value=sname), "head")
        ws.column_dimensions[get_column_letter(2 + k)].width = 16
    items = [
        ("最高価格（税込）", lambda P_, C_, R_: f"=MAX({P_}{r1}:{P_}{last})", '#,##0'),
        ("平均販売単価（税込・構成比加重）", lambda P_, C_, R_: f"=SUMPRODUCT({P_}{r1}:{P_}{last},$B${r1}:$B${last})", '#,##0'),
        ("月間売上（税抜）", lambda P_, C_, R_: f"=SUMPRODUCT({P_}{r1}:{P_}{last},$B${r1}:$B${last})/(1+{TAX})*{UNITS}", '#,##0'),
        ("実質原価（材料＋包材＋廃棄ロス）", lambda P_, C_, R_: f"=SUMPRODUCT({C_}{r1}:{C_}{last},$B${r1}:$B${last})*{UNITS}", '#,##0'),
        ("実質原価率（全メニュー平均）", None, '0.0%'),
        ("粗利", None, '#,##0'),
        ("決済手数料", None, '#,##0'),
        ("固定費（電気代・減価償却・その他）", lambda P_, C_, R_: f"={FIX}", '#,##0'),
        ("営業利益", None, '#,##0;[Red]-#,##0'),
        ("営業利益率", None, '0.0%'),
        ("原価率の上限を超えるメニュー数", lambda P_, C_, R_: (f'=COUNTIF({get_column_letter(column_index_from_string(R_) + 1)}{r1}:'
                                                      f'{get_column_letter(column_index_from_string(R_) + 1)}{last},"原価率超過")'), '0'),
        ("600円を超えるメニュー数", lambda P_, C_, R_: f'=COUNTIF({P_}{r1}:{P_}{last},">"&{HOPE})', '0'),
    ]
    rows = {lab: b + 1 + i for i, (lab, *_x) in enumerate(items)}
    for i, (lab, fn, fmt) in enumerate(items):
        r = b + 1 + i
        key = lab in ("粗利", "営業利益")
        sty(ws.cell(row=r, column=1, value=lab), "total" if key else "sub", bold=True)
        for k in range(len(SCENARIOS)):
            c0 = 4 + k * 4
            P_, C_, R_ = (get_column_letter(c0 + j) for j in range(3))
            col_ = get_column_letter(2 + k)
            if fn:
                f = fn(P_, C_, R_)
            elif lab.startswith("実質原価率"):
                f = f"=IFERROR({col_}{rows['実質原価（材料＋包材＋廃棄ロス）']}/{col_}{rows['月間売上（税抜）']},0)"
            elif lab == "粗利":
                f = f"={col_}{rows['月間売上（税抜）']}-{col_}{rows['実質原価（材料＋包材＋廃棄ロス）']}"
            elif lab == "決済手数料":
                f = f"={col_}{rows['月間売上（税抜）']}*{FEE}"
            elif lab == "営業利益":
                f = (f"={col_}{rows['粗利']}-{col_}{rows['決済手数料']}"
                     f"-{col_}{rows['固定費（電気代・減価償却・その他）']}")
            else:
                f = f"=IFERROR({col_}{rows['営業利益']}/{col_}{rows['月間売上（税抜）']},0)"
            sty(ws.cell(row=r, column=2 + k, value=f), "total" if key else "calc", fmt, key)
    for lab in ("原価率の上限を超えるメニュー数", "600円を超えるメニュー数"):
        r = rows[lab]
        ws.conditional_formatting.add(f"B{r}:D{r}", CellIsRule(operator="greaterThan", formula=["0"], fill=FILL["warn"]))
        ws.conditional_formatting.add(f"B{r}:D{r}", CellIsRule(operator="equal", formula=["0"], fill=FILL["good"]))
    n = b + len(items) + 2
    for i, t in enumerate([
        "※ 実質原価率＝（材料＋包材＋廃棄ロス）÷税抜価格。判定は上限（35%、モンブランのみ例外38%）を超えると『原価率超過』、価格が600円を超えると『600円超』。",
        "※ 月間収支は、適正価格シートの販売構成比と販売数（高校10個×20日＋店舗前5個×30日＝月350個・想定）で計算。",
    ]):
        ws.cell(row=n + i, column=1, value=t).font = NOTE
    ws.freeze_panes = "B6"


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    print(build(ap.parse_args().out))
