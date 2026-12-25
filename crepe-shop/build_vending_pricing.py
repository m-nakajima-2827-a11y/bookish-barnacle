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
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

FONT = "Meiryo"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
FILL = {k: PatternFill("solid", fgColor=v) for k, v in {
    "head": "1F4E79", "sub": "DDEBF7", "input": "FFF2CC", "calc": "F2F2F2", "total": "E2EFDA",
    "warn": "F8CBAD", "good": "C6EFCE", "key": "FCE4D6", "fact": "FFFFFF"}.items()}
NOTE = Font(name=FONT, size=9, color="595959")

# 材料（キー, 名称, 単位, 単価 or "@仕込み原価のキー", 区分, 根拠）  区分: fact=ご提供, assume=想定, calc=仕込み原価から計算
MATERIALS = [
    ("batter", "生地（通常・1枚50g）", "枚", "@batter", "calc", "仕込み原価シート：通常生地1回分÷40枚"),
    ("matcha_batter", "抹茶生地（1枚50g）", "枚", "@matcha_batter", "calc", "仕込み原価シート：抹茶生地1回分÷40枚"),
    ("cream", "ホイップクリーム（リキュール・安定剤入り）", "g", "@cream", "calc", "仕込み原価シート：生クリーム250g＋グラニュー糖15g・キビ糖10g・安定剤2g・リキュール少々"),
    ("banana", "バナナ（皮をむいた後）", "g", 99 / (3 * 65 * 0.70), "fact",
     "99円/3本（税抜）・皮付き1本約60〜70g（65gで換算）・可食部70%（ご提供）→ 約0.73円/g"),
    ("choco", "チョコソース（チョコ＋サラダ油）", "g", "@choco", "calc", "仕込み原価シート：チョコ1kg 2,915円を溶かしサラダ油を追加"),
    ("caramel", "キャラメル", "g", 0.79, "fact", "1kg 790円"),
    ("strawberry", "いちご（冷凍）", "g", 0.6, "fact", "1袋500g 300円（税抜）"),
    ("strawberry_fresh", "いちご（生・期間限定）", "g", 4.0, "assume", "1パック600円・10粒程度（ご提供・仮）。1粒15gと想定 → 4.0円/g"),
    ("custard", "カスタード", "g", 0.79, "fact", "1kg 790円"),
    ("mascarpone", "マスカルポーネ", "g", 0.97, "fact", "1L 970円（1g≒1mlで換算）"),
    ("cocoa", "ココアパウダー", "g", 4.64, "fact", "1kg 4,640円"),
    ("mb_base", "モンブラン（ペースト）", "g", 1.25, "fact", "2kg 2,500円"),
    ("marron", "マロンペースト", "g", 2.57, "fact", "1kg 2,570円"),
    ("kanroni", "栗の甘露煮（固形量）", "g", 2.072, "fact", "固形量250g 518円。半分量で約5g"),
    ("azuki", "小倉（あずき）", "g", 0.66, "fact", "1kg 660円"),
    ("gyuhi", "求肥", "g", 1.55, "fact", "500g 775円"),
]
MKEYS = [m[0] for m in MATERIALS]
RECIPES = [
    ("チョコクリーム", {"batter": 1, "cream": 50, "choco": 12.5}),
    ("チョコバナナ", {"batter": 1, "cream": 50, "banana": 45, "choco": 10}),
    ("キャラメルバナナ", {"batter": 1, "cream": 50, "banana": 45, "caramel": 10}),
    ("いちごチョコ", {"batter": 1, "cream": 50, "strawberry": 20, "choco": 12.5}),
    ("いちごクリーム（カスタード入り）", {"batter": 1, "cream": 25, "custard": 25, "strawberry": 20}),
    ("ミックス（いちご＋バナナ）", {"batter": 1, "cream": 50, "banana": 25, "strawberry": 25}),
    ("抹茶チョコ", {"matcha_batter": 1, "cream": 50, "choco": 12.5}),
    ("ティラミス", {"batter": 1, "cream": 37.5, "mascarpone": 15, "custard": 12.5, "cocoa": 2}),
    ("抹茶あずき（求肥入り）", {"matcha_batter": 1, "cream": 40, "azuki": 25, "gyuhi": 15}),
    ("モンブラン", {"batter": 1, "mb_base": "MBB", "marron": "MBM", "kanroni": 5, "cream": 50}),
    ("いちごチョコ（生いちご）", {"batter": 1, "cream": 50, "strawberry_fresh": 20, "choco": 12.5}),
    ("いちごクリーム（生いちご）", {"batter": 1, "cream": 25, "custard": 25, "strawberry_fresh": 20}),
    ("ミックス（生いちご）", {"batter": 1, "cream": 50, "banana": 25, "strawberry_fresh": 25}),
]
MIX = {"チョコクリーム": 10, "チョコバナナ": 20, "キャラメルバナナ": 10, "いちごチョコ": 10,
       "いちごクリーム（カスタード入り）": 10, "ミックス（いちご＋バナナ）": 10, "抹茶チョコ": 10, "ティラミス": 10,
       "抹茶あずき（求肥入り）": 5, "モンブラン": 5,
       "いちごチョコ（生いちご）": 0, "いちごクリーム（生いちご）": 0, "ミックス（生いちご）": 0}
SELL = {"チョコクリーム": 450, "チョコバナナ": 500, "キャラメルバナナ": 500, "いちごチョコ": 500,
        "いちごクリーム（カスタード入り）": 450, "ミックス（いちご＋バナナ）": 500, "抹茶チョコ": 500, "ティラミス": 500,
        "抹茶あずき（求肥入り）": 500, "モンブラン": 600,
        "いちごチョコ（生いちご）": 600, "いちごクリーム（生いちご）": 500, "ミックス（生いちご）": 550}

MACHINES = ["高校", "店舗前"]
# (キー, 項目, [高校, 店舗前], 書式, 種別, 根拠)  種別: fact=ご提供, assume=想定, calc=計算
MACHINE_ROWS = [
    ("rent_pct", "設置場所代（売上歩合）", [0, 0], '0.0%', "fact", "設置費は無料"),
    ("rent_fix", "設置場所代（定額・月）", [0, 0], '#,##0', "fact", "設置費は無料"),
    ("elec", "電気代（月）", [2000, 1500], '#,##0', "fact", "高校：電気代として2,000円を支払い／店舗前：約1,500円"),
    ("labor", "補充の人件費（月）", [0, 0], '#,##0', "fact", "補充はご自身で実施。外部に頼む場合は金額を入力"),
    ("lease", "自販機のリース料（契約額・月・税抜）", [34900, 34900], '#,##0', "fact", "店舗前：34,900円/月・72か月（ご提供の契約書）／高校：同条件でリース予定（ご提供）"),
    ("lease_share", "うち自販機が負担するリース料（月）", None, '#,##0', "calc", "契約額×自販機の負担割合（下の『リース料の配分』）。残りは実店舗の利益で負担"),
    ("cost", "自販機の取得価額（購入した場合）", [0, 0], '#,##0', "fact", "リースのため0。購入した自販機があれば金額を入力"),
    ("life", "耐用年数（年）", [5, 5], '0', "assume", "購入した場合の減価償却の計算用"),
    ("dep", "減価償却費（月）", None, '#,##0', "calc", "取得価額÷耐用年数÷12"),
    ("ship", "送料の按分（月）", [900, 900], '#,##0', "assume", "業者からの仕入れの送料1,800円/回（ご提供）×月4回（想定）×自販機分25%（想定）を2台で按分"),
    ("other", "その他固定費（月）：消毒・手袋・キッチンペーパー・厨房の光熱費按分など", [2000, 2000], '#,##0', "assume", "キャッシュレス端末の月額やリース料があればここに加算"),
    ("fixed", "固定費 合計（月）", None, '#,##0', "calc", "電気代＋場所代（定額）＋人件費＋リース料＋減価償却費＋送料＋その他"),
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


# 仕込み原価（ブロック名, キー, 割る数の説明, 割る数, 行[(材料, 仕入価格, 仕入量, 単位, 使用量, 区分, 根拠)]）
BATCH_COMMON = [
    ("卵", 4500, 8000, "g", 700, "fact", "160個 4,500円（ご提供）。1個の可食部50gで換算（想定）"),
    ("ベーキングパウダー", 1000, 500, "g", 10, "assume", "一覧に無いため想定"),
    ("グラニュー糖", 300, 1000, "g", 355, "assume", "一覧に無いため想定"),
    ("紅茶", 20, 1, "パック", 1, "assume", "一覧に無いため想定"),
    ("バニラオイル", 4400, 1000, "g", 10, "fact", "1kg 4,400円"),
    ("サラダ油", 400, 1000, "g", 17, "assume", "一覧に無いため想定"),
    ("はちみつ", 1500, 1000, "g", 30, "assume", "一覧に無いため想定"),
    ("水", 0, 1, "g", 280, "fact", ""),
]
BATCHES = [
    ("通常生地（1回分）", "batter", "焼ける枚数（50g/枚）", 40,
     [("薄力粉", 9100, 25000, "g", 635, "fact", "25kg 9,100円。抹茶生地より粉40g多い")] + BATCH_COMMON),
    ("抹茶生地（1回分）", "matcha_batter", "焼ける枚数（50g/枚）", 40,
     [("薄力粉", 9100, 25000, "g", 595, "fact", "25kg 9,100円"),
      ("抹茶", 10731, 1000, "g", 40, "fact", "1kg 10,731円。1枚あたり約1g")] + BATCH_COMMON),
    ("ホイップクリーム（1回分）", "cream", "出来上がり重量（g）", None,
     [("生クリーム", 950, 1000, "g", 250, "fact", "1L 950円（1ml≒1gで換算）。配合250g（ご提供）"),
      ("グラニュー糖", 300, 1000, "g", 15, "fact", "配合15g（ご提供）。価格は想定（1kg 300円）"),
      ("キビ糖", 600, 1000, "g", 10, "fact", "配合10g（ご提供）。価格は想定（1kg 600円）"),
      ("安定剤", 1870, 1000, "g", 2, "fact", "配合2g（ご提供）。1kg 1,870円"),
      ("リキュール", 2726, 700, "ml", 2.5, "assume", "『少々』を2.5ml（小さじ1/2）と想定。700ml 2,726円")]),
    ("チョコソース（1回分）", "choco", "出来上がり重量（g）", None,
     [("チョコ", 2915, 1000, "g", 1000, "fact", "1kg 2,915円"),
      ("サラダ油", 400, 1000, "g", 100, "assume", "『少し足す』の量を100gと想定")]),
    ("自販機用包材（1個分）", "pack", "個数", 1,
     [("クレープ包装紙", 19610, 3000, "枚", 1, "fact", "3,000枚 19,610円"),
      ("デリバリー/自販機用クレープパック", 4620, 50, "個", 1, "fact", "50個入り 4,620円（袋にあたる容器）"),
      ("自動販売機メニュー表（種類ラベル）", 1041, 100, "枚", 1, "fact", "100枚 1,041円。1個に1枚使う前提"),
      ("ラベル（成分表）", 300, 100, "枚", 1, "assume", "単価未確認のため想定（3円/枚）"),
      ("口止めセロハン", 100, 100, "枚", 1, "assume", "単価未確認のため想定（1円/枚）")]),
]


def build_batch(wb):
    ws = wb.create_sheet("仕込み原価")
    title(ws, "仕込み原価（生地・クリーム・ソース・包材）", "白＝ご提供いただいた価格・配合、黄色＝想定（実際の値に置き換えてください）。単価＝仕入価格÷仕入量。")
    for c, w in zip("ABCDEFGH", [26, 12, 10, 8, 12, 10, 11, 60]):
        ws.column_dimensions[c].width = w
    refs = {}
    r = 4
    for bname, key, div_label, div, rows in BATCHES:
        ws.cell(row=r, column=1, value=f"■ {bname}").font = Font(name=FONT, size=11, bold=True)
        r += 1
        for i, h in enumerate(["材料", "仕入価格(税抜)", "仕入量", "単位", "単価", "使用量", "金額", "根拠"], start=1):
            sty(ws.cell(row=r, column=i, value=h), "head")
        r += 1
        r0 = r
        for name, price, qty, unit, use, kind, memo in rows:
            k = "fact" if kind == "fact" else "input"
            sty(ws.cell(row=r, column=1, value=name), "sub", bold=True)
            sty(ws.cell(row=r, column=2, value=price), k, '#,##0')
            sty(ws.cell(row=r, column=3, value=qty), k, '#,##0')
            sty(ws.cell(row=r, column=4, value=unit), "calc")
            sty(ws.cell(row=r, column=5, value=f"=IFERROR(B{r}/C{r},0)"), "calc", '#,##0.000')
            sty(ws.cell(row=r, column=6, value=use), k, '#,##0.0')
            sty(ws.cell(row=r, column=7, value=f"=E{r}*F{r}"), "calc", '#,##0.0')
            sty(ws.cell(row=r, column=8, value=("【ご提供】" if kind == "fact" else "【想定】") + memo), "calc")
            r += 1
        r1 = r - 1
        sty(ws.cell(row=r, column=1, value="合計"), "total", bold=True)
        sty(ws.cell(row=r, column=6, value=f"=SUM(F{r0}:F{r1})"), "total", '#,##0.0')
        sty(ws.cell(row=r, column=7, value=f"=SUM(G{r0}:G{r1})"), "total", '#,##0.0', True)
        tot = r
        r += 1
        sty(ws.cell(row=r, column=1, value=div_label), "sub", bold=True)
        if div is None:
            sty(ws.cell(row=r, column=6, value=f"=F{tot}"), "calc", '#,##0')
        else:
            sty(ws.cell(row=r, column=6, value=div), "fact" if key != "pack" else "calc", '#,##0')
        dv = r
        r += 1
        unit_label = {"batter": "1枚あたり", "matcha_batter": "1枚あたり", "pack": "1個あたり"}.get(key, "1gあたり")
        sty(ws.cell(row=r, column=1, value=f"→ {unit_label}の原価"), "key", bold=True)
        sty(ws.cell(row=r, column=7, value=f"=IFERROR(G{tot}/F{dv},0)"), "key", '#,##0.000', True)
        refs[key] = f"'仕込み原価'!$G${r}"
        r += 3
    ws.cell(row=r, column=1, value="※ 抹茶生地は卵700g・抹茶40g・BP10g・グラニュー糖355g・薄力粉595g・紅茶1パック・バニラオイル10g・サラダ油17g・はちみつ30g・水280gで約40枚（ご提供）。通常生地は抹茶40gの代わりに粉を40g多く使います。").font = NOTE
    ws.cell(row=r + 1, column=1, value="※ 1回の仕込みで使う量が違う場合も、黄色・白のセルを直せば1枚・1gあたりの原価が自動で変わります。").font = NOTE
    return refs


def add_mb_block(wb, P, URow):
    """仕込み原価シートの末尾に、モンブランペースト60gの内訳（モンブラン：マロン＝40：45）を追加する。"""
    ws = wb["仕込み原価"]
    r = ws.max_row + 3
    ws.cell(row=r, column=1, value="■ モンブランペースト（1個分）").font = Font(name=FONT, size=11, bold=True)
    r += 1
    for i, h in enumerate(["材料", "配合の割合", "", "", "仕入単価(円/g)", "使用量(g)", "原価(税抜)", "根拠"], start=1):
        sty(ws.cell(row=r, column=i, value=h), "head")
    r += 1
    r0 = r
    tot, rb, rm = P["mb_total"], P["mb_ratio_base"], P["mb_ratio_marron"]
    for name, ratio, key, memo in [("モンブラン", rb, "mb_base", "2kg 2,500円＝1.25円/g"),
                                   ("マロンペースト", rm, "marron", "1kg 2,570円＝2.57円/g")]:
        sty(ws.cell(row=r, column=1, value=name), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=f"={ratio}"), "calc", '0')
        for c in (3, 4):
            sty(ws.cell(row=r, column=c), "calc")
        sty(ws.cell(row=r, column=5, value=f"='材料単価'!$C${URow[key]}"), "calc", '#,##0.00')
        sty(ws.cell(row=r, column=6, value=f"={tot}*{ratio}/({rb}+{rm})"), "calc", '#,##0.00')
        sty(ws.cell(row=r, column=7, value=f"=ROUND(E{r}*F{r},2)"), "calc", '#,##0.00')
        sty(ws.cell(row=r, column=8, value="【ご提供】" + memo + "。ペースト60gを40：45で配分"), "calc")
        r += 1
    sty(ws.cell(row=r, column=1, value="ペースト合計"), "key", bold=True)
    for c in (2, 3, 4, 5, 8):
        sty(ws.cell(row=r, column=c), "key")
    sty(ws.cell(row=r, column=6, value=f"=SUM(F{r0}:F{r - 1})"), "key", '#,##0.00', True)
    sty(ws.cell(row=r, column=7, value=f"=SUM(G{r0}:G{r - 1})"), "key", '#,##0.00', True)
    ws.cell(row=r + 1, column=1, value="※ 量と配合は『材料単価』シートの『モンブランペースト1個の量』『ペーストの配合』で変更できます。").font = NOTE


def build(out):
    wb = Workbook()
    wb.remove(wb.active)
    pr = wb.create_sheet("適正価格")
    ex = wb.create_sheet("自販機の条件")
    up = wb.create_sheet("材料単価")
    rc = wb.create_sheet("レシピ")
    BREF = build_batch(wb)

    # ---------- 単価 ----------
    title(up, "材料の単価（税抜）と価格設定の基準", "白＝ご提供いただいた仕入単価、緑＝仕込み原価シートから計算、黄色＝想定（実際の値に置き換えてください）。")
    for i, h in enumerate(["材料", "単位", "単価（円/単位）", "根拠"], start=1):
        sty(up.cell(row=4, column=i, value=h), "head")
    for c, w in zip("ABCD", [34, 8, 14, 76]):
        up.column_dimensions[c].width = w
    URow = {}
    for i, (k, name, unit, price, kind, memo) in enumerate(MATERIALS):
        r = 5 + i
        URow[k] = r
        sty(up.cell(row=r, column=1, value=name), "sub", bold=True)
        sty(up.cell(row=r, column=2, value=unit), "calc")
        if isinstance(price, str) and price.startswith("@"):
            sty(up.cell(row=r, column=3, value=f"={BREF[price[1:]]}"), "total", '#,##0.00')
        else:
            sty(up.cell(row=r, column=3, value=price), "fact" if kind == "fact" else "input", '#,##0.00')
        sty(up.cell(row=r, column=4, value={"fact": "【ご提供】", "assume": "【想定】", "calc": "【計算】"}[kind] + memo), "calc")
    r = 6 + len(MATERIALS)
    P = {}
    for i, (key, label, v, fmt, memo) in enumerate([
        ("pack", "自販機用包材（円/個）", f"={BREF['pack']}", '#,##0.0', "仕込み原価シート：包装紙（ご提供）＋袋・ラベル2種・口止めセロハン（想定）"),
        ("waste", "廃棄率（売れ残り÷製造数）", 0.05, '0.0%', "想定：賞味期限1週間・5日で撤収のルールで、目標の5%以内に収める前提"),
        ("tax", "消費税率（自販機＝持ち帰り）", 0.08, '0%', "軽減税率"),
        ("tgt_cost", "目標原価率（上限）", 0.35, '0%', "ご指定：35%以内（実質原価＝材料＋包材＋廃棄ロスで判定）"),
        ("mb_tgt", "モンブランの原価率上限（例外）", 0.41, '0%', "ご決定：モンブランは実際の配合（ペースト60g）を優先し、原価率の上昇を許容（上限41%で判定）"),
        ("mb_total", "モンブランペースト1個の量（g）", 60, '0.0', "ご提供：60g"),
        ("mb_ratio_base", "ペーストの配合：モンブラン（割合）", 40, '0.0', "ご提供：モンブラン40g：マロンペースト45gの割合"),
        ("mb_ratio_marron", "ペーストの配合：マロンペースト（割合）", 45, '0.0', "ご提供：モンブラン40g：マロンペースト45gの割合"),
        ("tgt_op", "目標営業利益率（下限）", 0.10, '0%', "収支管理ブックの【C】営業利益の目標下限（10%）"),
        ("basis", "適正価格の決め方", "利益基準", None, "『利益基準』＝営業利益10%を確保する価格／『両方』＝原価率35%と利益の両方を満たす価格（高い方）"),
        ("max", "価格の上限（税込）", 650, '#,##0', "ご指定：650円以内"),
        ("hope", "価格の希望上限（税込）", 600, '#,##0', "ご希望：600円以内"),
    ]):
        rr = r + i
        P[key] = f"'材料単価'!$C${rr}"
        sty(up.cell(row=rr, column=1, value=label), "sub", bold=True)
        sty(up.cell(row=rr, column=2, value=""), "calc")
        sty(up.cell(row=rr, column=3, value=v), "input", fmt)
        sty(up.cell(row=rr, column=4, value=memo), "calc")

    add_mb_block(wb, P, URow)

    # ---------- レシピ ----------
    title(rc, "レシピ（1個あたりの使用量）", "範囲で指定された量は中央値（例：チョコソース10〜15g→12.5g）。モンブランのペーストは60gを40：45で配分（材料単価シートで変更可）、甘露煮は半分量＝約5g。")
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
        sty(rc.cell(row=3, column=2 + j, value=f"='材料単価'!$C${URow[k]}"), "calc", '#,##0.00')
    RRow = {}
    for i, (name, rec) in enumerate(RECIPES):
        r = 5 + i
        RRow[name] = r
        sty(rc.cell(row=r, column=1, value=name), "sub", bold=True)
        for j, k in enumerate(MKEYS):
            v = rec.get(k)
            if v in ("MBB", "MBM"):
                part = P["mb_ratio_base"] if v == "MBB" else P["mb_ratio_marron"]
                f = f"={P['mb_total']}*{part}/({P['mb_ratio_base']}+{P['mb_ratio_marron']})"
                sty(rc.cell(row=r, column=2 + j, value=f), "calc", '0.0')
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
    a0 = 5 + len(MACHINE_ROWS) + 6  # リース料の配分ブロックの先頭行
    SHARE = f"$B${a0 + 5}"
    for key, label, vals, fmt, kind, memo in MACHINE_ROWS:
        r = MR[key]
        big = key in ("fixed", "units")
        sty(ex.cell(row=r, column=1, value=label), "total" if big else "sub", bold=True)
        for j, c in enumerate("BC"):
            if key == "dep":
                v, k2 = f"=IFERROR({c}{MR['cost']}/{c}{MR['life']}/12,0)", "calc"
            elif key == "fixed":
                v = (f"={c}{MR['rent_fix']}+{c}{MR['elec']}+{c}{MR['labor']}+{c}{MR['lease_share']}+{c}{MR['dep']}"
                     f"+{c}{MR['ship']}+{c}{MR['other']}")
                k2 = "total"
            elif key == "units":
                v, k2 = f"={c}{MR['daily']}*{c}{MR['days']}", "total"
            elif key == "lease_share":
                v, k2 = f"={c}{MR['lease']}*{SHARE}", "calc"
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
        "※ リース料は契約額のうち『自販機の負担割合』の分だけを自販機の固定費に入れ、残りは実店舗の利益で負担します（会社全体の利益は変わりません）。",
        "※ 自販機はカビ防止のため長期休み中も止めません（ご提供）。高校は休み前の補充量を絞り、休み中の在庫は最小限にします。",
        "※ ご自身の補充作業は人件費0円で計算しています。作業時間を時給に換算した参考値は『適正価格』シートの下段に表示します。",
    ]):
        ex.cell(row=n + i, column=1, value=t).font = NOTE
    # リース料の配分（自販機2台と実店舗で負担）
    ex.cell(row=a0, column=1, value="■ リース料の配分（自販機2台の売上と実店舗の売上で負担）").font = Font(name=FONT, size=11, bold=True)
    vend_sales = f"'適正価格'!$V${5 + len(RECIPES)}"
    FEE_X = f"('自販機の条件'!$D${MR['fee']}+'自販機の条件'!$D${MR['rent_pct']})"
    TGT_OP_X = P["tgt_op"]
    alloc = [("実店舗の月間売上（税抜）", 700000, '#,##0', "input", "【想定】実店舗（店頭販売）の月の売上を入力してください"),
             ("自販機2台の月間売上（税抜）", f"={vend_sales}", '#,##0', "calc", "【計算】適正価格シートの販売価格案・販売数から"),
             ("配分の方法", "売上比", None, "input", "『売上比』＝売上の割合で配分／『手入力』＝下の割合で配分"),
             ("手入力時の自販機の負担割合", 0.5, '0%', "input", "配分の方法が『手入力』のときに使用"),
             ("自販機の負担割合", f'=IF(B{a0 + 3}="手入力",B{a0 + 4},IFERROR(B{a0 + 2}/(B{a0 + 1}+B{a0 + 2}),1))', '0.0%', "total",
              "【計算】売上比＝自販機2台の売上÷（実店舗＋自販機2台の売上）"),
             ("自販機が負担するリース料（2台・月）", f"=D{MR['lease_share']}", '#,##0', "calc", "【計算】自販機の固定費に入る額"),
             ("実店舗が負担するリース料（月）", f"=D{MR['lease']}-D{MR['lease_share']}", '#,##0', "key",
              "【計算】実店舗の利益で回収する額（収支管理ブックでは『共通』の経費として配賦）"),
             ("実店舗の売上に対する負担率", f"=IFERROR(B{a0 + 7}/B{a0 + 1},0)", '0.0%', "calc", "【計算】実店舗の売上の何%をリース料に回すか"),
             ("参考：販売価格案で営業利益率10%になる自販機の負担割合",
              (f"=IFERROR(((B{a0 + 2}*(1-{FEE_X}-{TGT_OP_X})"
               f"-SUMPRODUCT('適正価格'!$E$5:$E${4 + len(RECIPES)},'適正価格'!$U$5:$U${4 + len(RECIPES)}))"
               f"-(D{MR['fixed']}-D{MR['lease_share']}))/D{MR['lease']},0)"), '0.0%', "key",
              "【計算】この割合にすると、販売価格案＝利益基準の適正価格（平均）になります。残りを実店舗が負担"),
             ("参考：そのときの実店舗の負担額（月）", f"=D{MR['lease']}*(1-B{a0 + 9})", '#,##0', "calc", "【計算】")]
    for i, (lab, v, fmt, kind, memo) in enumerate(alloc):
        r = a0 + 1 + i
        sty(ex.cell(row=r, column=1, value=lab), "sub", bold=True)
        sty(ex.cell(row=r, column=2, value=v), kind, fmt, kind in ("total", "key"))
        ex.cell(row=r, column=5, value=memo).font = NOTE
    FIX = f"'自販機の条件'!$D${MR['fixed']}"
    UNITS = f"'自販機の条件'!$D${MR['units']}"
    FEE = f"('自販機の条件'!$D${MR['fee']}+'自販機の条件'!$D${MR['rent_pct']})"

    # ---------- 適正価格 ----------
    title(pr, "自販機メニューの適正価格・粗利・営業利益（高校＋店舗前の合計）",
          "適正価格＝材料単価シートの『適正価格の決め方』で計算（利益基準＝営業利益率10%を確保する最低価格、両方＝原価率35%も満たす価格）。10円単位。販売価格案（黄色）は変更可。単価・販売数などは想定値です。")
    heads = ["メニュー", "材料原価", "包材", "廃棄ロス\n(1個あたり)", "実質原価\n(材料+包材+ロス)", "固定費\n(1個あたり)",
             "①原価率基準\nの価格（参考）", "②利益基準\nの価格", "適正価格\n(最低・税込)", "販売価格案\n(50円刻み)", "適正価格\nとの差",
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
            9: (f'=IF({P["basis"]}="両方",MAX(G{r},H{r}),H{r})', "key", '#,##0'),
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
    waste_link = build_sales_plan(wb, first, last, tot, MR, FEE, P['waste'])
    info = build_total_plan(wb, MR, P['tax'])
    build_summary(wb, info, MR, P)
    wr = int(P['waste'].split('$')[-1])
    up.cell(row=wr, column=3, value=f"={waste_link}")
    sty(up.cell(row=wr, column=3), "total", '0.0%')
    up.cell(row=wr, column=4, value="【計算】販売数計画シートの5日ごとの入れ替え計画から計算した見込みの廃棄率（売れ残り÷補充数）")
    build_methods(wb, first, P)
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    return out


def _find(ws, label, start=1, col=1):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().startswith(label):
            return r
    raise KeyError(f"{ws.title}：{label}")


def build_methods(wb, first, P):
    """計算方法シート：主な計算式の説明と、チョコクリームでの計算例（別の式で再計算し、シートの値と一致するか表示）"""
    ws = wb.create_sheet("計算方法")
    title(ws, "計算方法（価格・原価・原価率・廃棄率など）",
          "D列は説明どおりの式で計算し直した値、E列は各シートの値です。F列が『一致』なら、シートの計算式が説明どおりに動いています（例：チョコクリーム）。")
    for c, w in zip("ABCDEF", (30, 62, 34, 14, 14, 8)):
        ws.column_dimensions[c].width = w
    T, X, U, PL, N = "'適正価格'!", "'自販機の条件'!", "'材料単価'!", "'販売数計画'!", "'店舗＋自販機の必要数'!"
    xs, pl, ns, up, bt = wb["自販機の条件"], wb["販売数計画"], wb["店舗＋自販機の必要数"], wb["材料単価"], wb["仕込み原価"]
    f = first
    xr = {k: _find(xs, k) for k in ("自販機のリース料", "うち自販機が負担するリース料", "固定費 合計", "キャッシュレス決済手数料",
                                    "月間販売数", "実店舗の月間売上", "自販機2台の月間売上", "自販機の負担割合")}
    ur = {k: _find(up, k) for k in ("生地（通常", "ホイップクリーム", "チョコソース", "自販機用包材", "廃棄率", "消費税率", "目標原価率", "目標営業利益率")}
    s6 = _find(pl, "補充数（自販機に入れる数）")
    pk = _find(bt, "クレープ包装紙")
    nr = {k: _find(ns, k) for k in ("店舗クレープの平均価格（税抜", "店舗クレープ1個の材料", "店舗クレープ1個の包材", "ドリンクの平均価格",
                                    "ドリンク1杯の原価", "キャッシュレス決済手数料", "店舗クレープ1個あたりの限界利益", "ドリンク1杯あたりの限界利益",
                                    "会社全体の固定費", "自販機1個あたりの限界利益", "自販機2台の月間販売数", "店舗の1日あたりドリンク",
                                    "店舗の月間営業日数")}
    be = _find(ns, "自販機は現状（月350個）→ 店舗に必要な数（損益分岐点）")
    rate = f"{U}$C${ur['廃棄率']}"
    tax = f"{U}$C${ur['消費税率']}"
    fee = f"{X}$D${xr['キャッシュレス決済手数料']}"
    rows = [
        ("■ 自販機クレープ1個の原価", None, None, None, None, None),
        ("材料原価", "各材料の使用量×材料の単価の合計。単価＝仕入価格÷仕入量（仕込み品は1回分の材料費÷枚数・重量）",
         "生地1枚＋ホイップ50g＋チョコソース12.5g",
         f"='レシピ'!B{f}*{U}C{ur['生地（通常']}+'レシピ'!D{f}*{U}C{ur['ホイップクリーム']}+'レシピ'!F{f}*{U}C{ur['チョコソース']}",
         f"={T}B{f}", '#,##0.00'),
        ("包材", "包装紙＋自販機用パック＋メニューラベル＋成分表ラベル＋口止めセロハン（各1個分）", "5点の1個あたり単価の合計",
         f"=SUM('仕込み原価'!G{pk}:G{pk + 4})", f"={T}C{f}", '#,##0.00'),
        ("廃棄率", "5日ごとの入れ替えで撤収する売れ残り÷補充数（販売数計画の4パターンの合計）", "売れ残りの合計÷補充数の合計",
         f"=SUM({PL}B{s6 + 2}:E{s6 + 2})/SUM({PL}B{s6}:E{s6})", f"={rate}", '0.00%'),
        ("廃棄ロス（1個あたり）", "（材料＋包材）×廃棄率÷（1−廃棄率）。売れ残りの原価を、売れた1個ずつに上乗せ", "（材料＋包材）×廃棄率÷（1−廃棄率）",
         f"=({T}B{f}+{T}C{f})*{rate}/(1-{rate})", f"={T}D{f}", '#,##0.00'),
        ("実質原価", "材料原価＋包材＋廃棄ロス", "材料＋包材＋廃棄ロス", f"={T}B{f}+{T}C{f}+{T}D{f}", f"={T}E{f}", '#,##0.00'),
        ("■ 価格・原価率", None, None, None, None, None),
        ("税抜価格", "税込の販売価格÷（1＋消費税率8%）※自販機は持ち帰り", "450円÷1.08", f"={T}J{f}/(1+{tax})", f"={T}M{f}", '#,##0.00'),
        ("実質原価率", "実質原価÷税抜価格。上限35%（モンブランのみ41%）と比較", "実質原価÷税抜価格", f"={T}E{f}/{T}M{f}", f"={T}N{f}", '0.0%'),
        ("1個あたり固定費", "自販機2台の固定費合計（リース料は負担割合の分）÷2台の月間販売数", "固定費合計÷月350個",
         f"={X}D{xr['固定費 合計']}/{X}D{xr['月間販売数']}", f"={T}F{f}", '#,##0.00'),
        ("①原価率基準の価格（参考）", "実質原価÷目標原価率35%×1.08 を10円単位で切り上げ", "CEILING(実質原価÷35%×1.08, 10)",
         f"=CEILING({T}E{f}/{U}C{ur['目標原価率']}*(1+{tax}),10)", f"={T}G{f}", '#,##0'),
        ("②利益基準の価格＝適正価格（最低）", "（実質原価＋1個あたり固定費）÷（1−決済手数料率−目標営業利益率10%）×1.08 を10円単位で切り上げ",
         "（実質原価＋固定費）÷（1−2%−10%）×1.08",
         f"=CEILING(({T}E{f}+{T}F{f})/(1-{fee}-{U}C{ur['目標営業利益率']})*(1+{tax}),10)", f"={T}H{f}", '#,##0'),
        ("粗利（1個）", "税抜価格−実質原価", "税抜価格−実質原価", f"={T}M{f}-{T}E{f}", f"={T}O{f}", '#,##0.00'),
        ("決済手数料（1個）", "税抜価格×決済手数料率2%", "税抜価格×2%", f"={T}M{f}*{fee}", f"={T}Q{f}", '#,##0.00'),
        ("営業利益（1個）", "粗利−決済手数料−1個あたり固定費", "粗利−手数料−固定費", f"={T}O{f}-{T}Q{f}-{T}F{f}", f"={T}R{f}", '#,##0.00'),
        ("■ 販売数・リース料（自販機全体）", None, None, None, None, None),
        ("1個あたり限界利益（平均）", "平均税抜単価×（1−決済手数料率）−平均実質原価（販売構成比で加重平均）", "全メニュー平均",
         f"={PL}B5*(1-{PL}B7)-{PL}B6", f"={PL}B8", '#,##0.00'),
        ("損益分岐点の販売数（高校・月）", "高校の固定費÷1個あたり限界利益", "固定費÷限界利益", f"={PL}B9/{PL}B8", f"={PL}B17", '#,##0.0'),
        ("営業利益率10%に必要な販売数（高校・月）", "固定費÷（1個あたり限界利益−10%×平均税抜単価）", "固定費÷（限界利益−10%×単価）",
         f"={PL}B9/({PL}B8-0.1*{PL}B5)", f"={PL}B18", '#,##0.0'),
        ("リース料の自販機負担割合", "自販機2台の売上÷（実店舗の売上＋自販機2台の売上）（売上比で配分）", "自販機売上÷（店舗＋自販機）",
         f"={X}B{xr['自販機2台の月間売上']}/({X}B{xr['実店舗の月間売上']}+{X}B{xr['自販機2台の月間売上']})", f"={X}B{xr['自販機の負担割合']}", '0.00%'),
        ("自販機が負担するリース料（1台）", "リース契約額×自販機の負担割合（残りは実店舗が負担。会社全体の利益は同じ）", "34,900円×負担割合",
         f"={X}B{xr['自販機のリース料']}*{X}B{xr['自販機の負担割合']}", f"={X}B{xr['うち自販機が負担するリース料']}", '#,##0'),
        ("■ 店舗", None, None, None, None, None),
        ("店舗クレープ1個の限界利益", "平均税抜価格×（1−決済手数料率）−材料原価−包材", "税抜平均×0.98−材料−包材",
         f"={N}B{nr['店舗クレープの平均価格（税抜']}*(1-{N}B{nr['キャッシュレス決済手数料']})-{N}B{nr['店舗クレープ1個の材料']}-{N}B{nr['店舗クレープ1個の包材']}",
         f"={N}B{nr['店舗クレープ1個あたりの限界利益']}", '#,##0.00'),
        ("ドリンク1杯の限界利益", "税込価格÷1.08×（1−決済手数料率）−原価", "300円÷1.08×0.98−80円",
         f"={N}B{nr['ドリンクの平均価格']}/(1+{tax})*(1-{N}B{nr['キャッシュレス決済手数料']})-{N}B{nr['ドリンク1杯の原価']}",
         f"={N}B{nr['ドリンク1杯あたりの限界利益']}", '#,##0.00'),
        ("店舗に必要なクレープ数（損益分岐点・月）", "（会社全体の固定費−ドリンクの限界利益−自販機の限界利益）÷店舗クレープ1個の限界利益",
         "自販機は月350個のまま",
         f"=({N}B{nr['会社全体の固定費']}-{N}B{nr['店舗の1日あたりドリンク']}*{N}B{nr['店舗の月間営業日数']}*{N}B{nr['ドリンク1杯あたりの限界利益']}"
         f"-{N}B{nr['自販機2台の月間販売数']}*{N}B{nr['自販機1個あたりの限界利益']})/{N}B{nr['店舗クレープ1個あたりの限界利益']}",
         f"={N}C{be}", '#,##0.0'),
    ]
    r = 4
    for i, h in enumerate(["項目", "計算方法", "例（チョコクリーム 450円）", "説明どおりに\n再計算", "シートの値", "照合"], start=1):
        sty(ws.cell(row=r, column=i, value=h), "head")
    ws.row_dimensions[r].height = 30
    for lab, how, ex, d, e, fmt in rows:
        r += 1
        if how is None:
            ws.cell(row=r, column=1, value=lab).font = Font(name=FONT, size=11, bold=True)
            continue
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        for c, v in ((2, how), (3, ex)):
            sty(ws.cell(row=r, column=c, value=v), "calc")
            ws.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="center")
        sty(ws.cell(row=r, column=4, value=d), "calc", fmt)
        sty(ws.cell(row=r, column=5, value=e), "total", fmt, True)
        sty(ws.cell(row=r, column=6, value=f'=IF(ABS(D{r}-E{r})<=0.005,"一致","不一致")'), "calc")
        ws.row_dimensions[r].height = 30
    ws.conditional_formatting.add(f"F5:F{r}", CellIsRule(operator="equal", formula=['"不一致"'], fill=FILL["warn"]))
    ws.conditional_formatting.add(f"F5:F{r}", CellIsRule(operator="equal", formula=['"一致"'], fill=FILL["good"]))
    for i, t in enumerate([
        "※ 収支管理ブックの計算方法（①〜【C】、FL比率、損益分岐点など）は calculation_methods.md にまとめています。",
        "※ 計算式の検証：check_formulas.py が全シートの式を独立に計算し直して照合します（更新のたびに実行）。",
    ]):
        ws.cell(row=r + 2 + i, column=1, value=t).font = NOTE
    ws.freeze_panes = "B5"


# 比較シナリオ（メニュー, 前回の希望価格案, 適正価格の50円刻み, 600円以内の推奨案）
COMPARE_MENUS = ["チョコクリーム", "チョコバナナ", "キャラメルバナナ", "いちごチョコ", "いちごクリーム（カスタード入り）",
                 "ミックス（いちご＋バナナ）", "抹茶チョコ", "ティラミス", "抹茶あずき（求肥入り）", "モンブラン"]
SCENARIOS = [
    ("A. 前回の確定案（据え置き）", {"チョコクリーム": 450, "チョコバナナ": 500, "キャラメルバナナ": 500, "いちごチョコ": 500,
                           "いちごクリーム（カスタード入り）": 450, "ミックス（いちご＋バナナ）": 500, "抹茶チョコ": 550,
                           "ティラミス": 550, "抹茶あずき（求肥入り）": 600, "モンブラン": 600}, "モンブラン"),
    ("B. 最安の適正価格（10円単位）", {n: "FLOOR" for n in ["チョコクリーム", "チョコバナナ", "キャラメルバナナ", "いちごチョコ",
                                                   "いちごクリーム（カスタード入り）", "ミックス（いちご＋バナナ）", "抹茶チョコ",
                                                   "ティラミス", "抹茶あずき（求肥入り）", "モンブラン"]}, "モンブラン"),
    # C は適正価格シートの『販売価格案』（J列）を参照し、価格を二重に持たない
    ("C. 推奨案（実際の仕入単価）", {n: "SELL" for n in ["チョコクリーム", "チョコバナナ", "キャラメルバナナ", "いちごチョコ",
                                                "いちごクリーム（カスタード入り）", "ミックス（いちご＋バナナ）", "抹茶チョコ",
                                                "ティラミス", "抹茶あずき（求肥入り）", "モンブラン"]}, "モンブラン"),
]
MB_RECIPE_NOTE = {"モンブラン": "ペースト60g（モンブラン：マロン＝40：45 → 約28.2g＋約31.8g）・甘露煮5g・生クリーム50g"}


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
            pv = prices[name]
            if pv == "FLOOR":  # 適正価格シートの最安の適正価格を参照（単価が変わると自動で追従）
                sty(ws.cell(row=r, column=c0, value=f"='適正価格'!I{cost_src}"), "calc", '#,##0', True)
            elif pv == "SELL":  # 適正価格シートの販売価格案を参照
                sty(ws.cell(row=r, column=c0, value=f"='適正価格'!J{cost_src}"), "calc", '#,##0', True)
            else:
                sty(ws.cell(row=r, column=c0, value=pv), "input", '#,##0', True)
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
        f"=\"※ 実質原価率＝（材料＋包材＋廃棄ロス）÷税抜価格。判定は上限（\"&TEXT({TC},\"0%\")&\"、モンブランのみ例外\"&TEXT({P['mb_tgt']},\"0%\")&\"）を超えると『原価率超過』、価格が\"&TEXT({HOPE},\"#,##0\")&\"円を超えると『600円超』。\"",
        "※ 月間収支は、適正価格シートの販売構成比と販売数（高校10個×20日＋店舗前5個×30日＝月350個・想定）で計算。",
    ]):
        ws.cell(row=n + i, column=1, value=t).font = NOTE
    ws.freeze_panes = "B6"


# 販売数計画（高校は学校の年間行事に合わせた授業日数の想定。実際の年間予定で置き換える）
PLAN_MONTHS = ["4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月", "1月", "2月", "3月"]
SCHOOL_DAYS = [18, 19, 21, 14, 3, 20, 21, 19, 15, 16, 19, 14]
PLAN_HS = [10, 10, 10, 13, 13, 13, 16, 16, 16, 16, 16, 16]
PLAN_ST = [7, 7, 7, 8, 8, 8, 11, 11, 11, 11, 11, 11]
PHASE = ["第1段階"] * 3 + ["第2段階（夏休みを含む）"] * 3 + ["第3段階"] * 6


def build_sales_plan(wb, first, last, tot, MR, FEE, waste_ref):
    ws = wb.create_sheet("販売数計画", 2)
    title(ws, "販売数計画（販売価格を変えずに黒字にするための販売数）",
          "黄色＝入力（授業日数・1日の目標販売数）。1個あたりの限界利益は『適正価格』シートの販売価格案・販売構成比から計算。数値は試算です。")
    ws.column_dimensions["A"].width = 34
    for i in range(2, 16):
        ws.column_dimensions[get_column_letter(i)].width = 12
    A = "'適正価格'!"
    # ① 1個あたり
    ws["A4"] = "① 1個あたりの平均（販売構成比どおり）"
    ws["A4"].font = Font(name=FONT, size=11, bold=True)
    rows = [("平均販売単価（税抜）", f"=IFERROR({A}$V${tot}/{A}$U${tot},0)", '#,##0.0'),
            ("平均実質原価（材料＋包材＋廃棄ロス）",
             f"=IFERROR(SUMPRODUCT({A}$E${first}:$E${last},{A}$U${first}:$U${last})/{A}$U${tot},0)", '#,##0.0'),
            ("決済手数料率", f"={FEE}", '0.0%'),
            ("1個あたりの限界利益（売上−原価−手数料）", "=B5*(1-B7)-B6", '#,##0.0'),
            ("高校の固定費（月）", f"='自販機の条件'!$B${MR['fixed']}", '#,##0'),
            ("店舗前の固定費（月）", f"='自販機の条件'!$C${MR['fixed']}", '#,##0'),
            ("高校の標準的な月の授業日数", 20, '0'),
            ("店舗前の月の販売日数", 30, '0'),
            ("高校の年間授業日数（下の月別計画の合計）", None, '0')]
    for i, (lab, f, fmt) in enumerate(rows):
        r = 5 + i
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        kind = "input" if isinstance(f, (int, float)) else ("key" if r == 8 else "calc")
        sty(ws.cell(row=r, column=2, value=f), kind, fmt, r == 8)
    P_, C_, FH, FS, DH, DS, SD = "$B$5", "$B$8", "$B$9", "$B$10", "$B$11", "$B$12", "$B$13"

    # ② 目標別の必要販売数
    b = 16
    ws.cell(row=b - 1, column=1, value="② 目標別の必要販売数（販売価格・販売構成比は今のまま）").font = Font(name=FONT, size=11, bold=True)
    heads = ["目標", "高校\n月間（個）", "高校\n1日（授業日20日の月）", "高校\n年間（個）", "高校\n1授業日あたり\n（年間で回収）",
             "店舗前\n月間（個）", "店舗前\n1日"]
    for i, h in enumerate(heads, start=1):
        sty(ws.cell(row=b, column=i, value=h), "head")
    ws.row_dimensions[b].height = 46
    targets = [("損益分岐点（営業利益0円）", 0, 0), ("営業利益率10%", 0.10, 0), ("営業利益率18%", 0.18, 0),
               ("営業利益 月3万円/台", 0, 30000)]
    for i, (lab, m, amt) in enumerate(targets):
        r = b + 1 + i
        den = f"({C_}-{m}*{P_})"
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        vals = [f"=IFERROR(({FH}+{amt})/{den},0)", f"=IFERROR(B{r}/{DH},0)", f"=IFERROR(12*({FH}+{amt})/{den},0)",
                f"=IFERROR(D{r}/{SD},0)", f"=IFERROR(({FS}+{amt})/{den},0)", f"=IFERROR(F{r}/{DS},0)"]
        for j, f in enumerate(vals):
            sty(ws.cell(row=r, column=2 + j, value=f), "key" if j in (3, 5) else "calc", '#,##0.0' if j in (1, 3, 5) else '#,##0',
                j in (3, 5))
    ws.cell(row=b + 6, column=1, value="※ 高校は長期休み（特に8月）も リース料がかかるため、『年間で回収』の1授業日あたりの数が実際の目標になります。").font = NOTE

    # ③ 月別の販売計画
    t = b + 9
    ws.cell(row=t - 1, column=1, value="③ 月別の販売計画（3段階で販売数を増やす）").font = Font(name=FONT, size=11, bold=True)
    heads = ["月", "段階", "高校\n授業日数", "高校\n1日の目標", "高校\n月間販売数", "高校\n営業利益", "店舗前\n販売日数",
             "店舗前\n1日の目標", "店舗前\n月間販売数", "店舗前\n営業利益", "2台合計\n販売数", "2台合計\n売上（税抜）",
             "2台合計\n営業利益", "累計\n営業利益", "参考：リース料\n全額の場合の\n営業利益", "参考：リース料\n全額の場合の\n営業利益率"]
    for i, h in enumerate(heads, start=1):
        sty(ws.cell(row=t, column=i, value=h), "head")
    ws.row_dimensions[t].height = 46
    ws.column_dimensions["O"].width = 14
    ws.column_dimensions["P"].width = 14
    LEASE_REST = f"('自販機の条件'!$D${MR['lease']}-'自販機の条件'!$D${MR['lease_share']})"
    ws.column_dimensions["B"].width = 24
    r1 = t + 1
    global PLAN_ROW1
    PLAN_ROW1 = r1
    for k in range(12):
        r = r1 + k
        vals = [(PLAN_MONTHS[k], "sub", None), (PHASE[k], "calc", None), (SCHOOL_DAYS[k], "input", '0'),
                (PLAN_HS[k], "input", '0.0'), (f"=C{r}*D{r}", "calc", '#,##0'), (f"=E{r}*{C_}-{FH}", "total", '#,##0;[Red]-#,##0'),
                (f"={DS}", "input", '0'), (PLAN_ST[k], "input", '0.0'), (f"=G{r}*H{r}", "calc", '#,##0'),
                (f"=I{r}*{C_}-{FS}", "total", '#,##0;[Red]-#,##0'), (f"=E{r}+I{r}", "calc", '#,##0'),
                (f"=K{r}*{P_}", "calc", '#,##0'), (f"=F{r}+J{r}", "key", '#,##0;[Red]-#,##0'),
                (f"=M{r}" if k == 0 else f"=N{r - 1}+M{r}", "calc", '#,##0;[Red]-#,##0'),
                (f"=M{r}-{LEASE_REST}", "calc", '#,##0;[Red]-#,##0'), (f"=IFERROR(O{r}/L{r},0)", "calc", '0.0%;[Red]-0.0%')]
        for c, (v, kind, fmt) in enumerate(vals, start=1):
            sty(ws.cell(row=r, column=c, value=v), kind, fmt, c in (13,))
    r2 = r1 + 11
    tr = r2 + 1
    sty(ws.cell(row=tr, column=1, value="年間合計"), "total", bold=True)
    sty(ws.cell(row=tr, column=2), "total")
    for c in "CEFGIJKLMO":
        ws[f"{c}{tr}"] = f"=SUM({c}{r1}:{c}{r2})"
        sty(ws[f"{c}{tr}"], "total", '#,##0;[Red]-#,##0', True)
    for c in "DH":
        sty(ws[f"{c}{tr}"], "total")
    ws[f"N{tr}"] = f"=N{r2}"
    sty(ws[f"N{tr}"], "total", '#,##0;[Red]-#,##0', True)
    rr = tr + 1
    sty(ws.cell(row=rr, column=1, value="年間の営業利益率"), "total", bold=True)
    for c, num, den in (("F", f"F{tr}", f"E{tr}*{P_}"), ("J", f"J{tr}", f"I{tr}*{P_}"), ("M", f"M{tr}", f"L{tr}"), ("O", f"O{tr}", f"L{tr}")):
        ws[f"{c}{rr}"] = f"=IFERROR({num}/({den}),0)"
        sty(ws[f"{c}{rr}"], "total", '0.0%;[Red]-0.0%', True)
    ws[f"C{tr}"].number_format = '0'
    ws["B13"] = f"=C{tr}"
    sty(ws["B13"], "calc", '0')
    ws.conditional_formatting.add(f"F{r1}:P{tr}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))
    ws.cell(row=rr + 1, column=1, value="※ 高校・店舗前の営業利益は、リース料のうち『自販機の負担割合』の分だけを固定費に入れた値です。右の2列（参考）は、リース料2台分の全額を自販機が負担した場合の値です。").font = NOTE

    # ④ メニュー別の限界利益
    q = rr + 3
    ws.cell(row=q - 1, column=1, value="④ メニュー別の1個あたり限界利益（売れるほど固定費の回収が早いメニュー）").font = Font(name=FONT, size=11, bold=True)
    for i, h in enumerate(["メニュー", "販売価格（税込）", "実質原価", "限界利益/個", "販売構成比"], start=1):
        sty(ws.cell(row=q, column=i, value=h), "head")
    names = [n for n, _r in RECIPES][:10]
    for i, n in enumerate(names):
        r = q + 1 + i
        src = first + i
        sty(ws.cell(row=r, column=1, value=f"={A}A{src}"), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=f"={A}J{src}"), "calc", '#,##0')
        sty(ws.cell(row=r, column=3, value=f"={A}E{src}"), "calc", '#,##0')
        sty(ws.cell(row=r, column=4, value=f"={A}M{src}*(1-{FEE})-{A}E{src}"), "key", '#,##0', True)
        sty(ws.cell(row=r, column=5, value=f"={A}T{src}"), "calc", '0%')
    # ⑤ 5日に1回の入れ替え（補充）の設計
    z = q + 13
    ws.cell(row=z - 1, column=1, value="⑤ 5日に1回の入れ替え（補充）の設計").font = Font(name=FONT, size=11, bold=True)
    params = [("1種類あたりの収納数（個）", 10, "ご提供：10種類×10個＝100個"),
              ("入れ替えの周期（日）", 5, "ご決定：5日に1回まとめて入れ替え（消費期限管理のため）。高校は月曜補充→金曜入れ替え（5授業日）"),
              ("補充の余裕率（5日分の販売見込みに上乗せ）", 0.05, "品切れを防ぐための上乗せ。余った分は入れ替え時に廃棄"),
              ("生地1回の仕込み枚数", 40, "ご提供：1回約40枚")]
    for i, (lab, v, memo) in enumerate(params):
        r = z + i
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=v), "input", '0%' if isinstance(v, float) else '0')
        ws.cell(row=r, column=3, value=memo).font = NOTE
    CAP, CYCLE, BUF, BATCH = (f"$B${z + i}" for i in range(4))
    h = z + 5
    heads = ["メニュー", "販売構成比"]
    groups = [("高校 第1段階", "D", r1), ("高校 第3段階", "D", r1 + 6), ("店舗前 第1段階", "H", r1), ("店舗前 第3段階", "H", r1 + 6)]
    for gname, _c, _r in groups:
        heads += [f"{gname}\n5日分の販売見込み", "補充数\n（個）", "枠に入りきらない数"]
    for i, hd in enumerate(heads, start=1):
        sty(ws.cell(row=h, column=i, value=hd), "head")
        ws.column_dimensions[get_column_letter(i)].width = max(ws.column_dimensions[get_column_letter(i)].width or 0, 11)
    ws.row_dimensions[h].height = 46
    for i in range(10):
        r = h + 1 + i
        sty(ws.cell(row=r, column=1, value=f"=A{q + 1 + i}"), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=f"=E{q + 1 + i}"), "calc", '0%')
        for j, (_g, colp, rowp) in enumerate(groups):
            c = 3 + j * 3
            Ls, Lq = get_column_letter(c), get_column_letter(c + 1)
            sty(ws.cell(row=r, column=c, value=f"=${colp}${rowp}*B{r}*{CYCLE}"), "calc", '0.0')
            sty(ws.cell(row=r, column=c + 1, value=f"=MIN({CAP},ROUND({Ls}{r}*(1+{BUF}),0))"), "key", '0', True)
            sty(ws.cell(row=r, column=c + 2, value=f"=MAX(0,ROUND({Ls}{r}*(1+{BUF}),0)-{CAP})"), "calc", '0')
    tr2 = h + 11
    sty(ws.cell(row=tr2, column=1, value="合計"), "total", bold=True)
    sty(ws.cell(row=tr2, column=2), "total")
    for c in range(3, 15):
        L = get_column_letter(c)
        sty(ws.cell(row=tr2, column=c, value=f"=SUM({L}{h + 1}:{L}{h + 10})"), "total", '0.0' if (c - 3) % 3 == 0 else '0', True)
    for j in range(4):
        L = get_column_letter(5 + j * 3)
        ws.conditional_formatting.add(f"{L}{h + 1}:{L}{tr2}", CellIsRule(operator="greaterThan", formula=["0"], fill=FILL["warn"]))

    # ⑥ 1回の入れ替えあたりの見込み
    k = tr2 + 3
    ws.cell(row=k - 1, column=1, value="⑥ 1回の入れ替え（5日）あたりの見込み").font = Font(name=FONT, size=11, bold=True)
    for i, hd in enumerate(["項目", "高校 第1段階", "高校 第3段階", "店舗前 第1段階", "店舗前 第3段階"], start=1):
        sty(ws.cell(row=k, column=i, value=hd), "head")
    lines = [
        ("補充数（自販機に入れる数）", lambda j: f"={get_column_letter(4 + j * 3)}{tr2}", '0'),
        ("5日分の販売見込み（入りきる範囲）",
         lambda j: (f"=SUMPRODUCT((({get_column_letter(3 + j * 3)}{h + 1}:{get_column_letter(3 + j * 3)}{h + 10})"
                    f"<({get_column_letter(4 + j * 3)}{h + 1}:{get_column_letter(4 + j * 3)}{h + 10}))*"
                    f"({get_column_letter(3 + j * 3)}{h + 1}:{get_column_letter(3 + j * 3)}{h + 10}))"
                    f"+SUMPRODUCT((({get_column_letter(3 + j * 3)}{h + 1}:{get_column_letter(3 + j * 3)}{h + 10})"
                    f">=({get_column_letter(4 + j * 3)}{h + 1}:{get_column_letter(4 + j * 3)}{h + 10}))*"
                    f"({get_column_letter(4 + j * 3)}{h + 1}:{get_column_letter(4 + j * 3)}{h + 10}))"), '0.0'),
        ("入れ替え時の廃棄（見込み）", lambda j: f"={get_column_letter(2 + j)}{k + 1}-{get_column_letter(2 + j)}{k + 2}", '0.0'),
        ("廃棄率（見込み）", lambda j: f"=IFERROR({get_column_letter(2 + j)}{k + 3}/{get_column_letter(2 + j)}{k + 1},0)", '0.0%'),
        ("入りきらず売り逃す数（見込み）", lambda j: f"={get_column_letter(5 + j * 3)}{tr2}", '0'),
        ("生地の仕込み回数（40枚/回）", lambda j: f"=ROUNDUP({get_column_letter(2 + j)}{k + 1}/{BATCH},0)", '0'),
    ]
    for i, (lab, fn, fmt) in enumerate(lines):
        r = k + 1 + i
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        for j in range(4):
            sty(ws.cell(row=r, column=2 + j, value=fn(j)), "key" if i in (3, 5) else "calc", fmt, i in (3, 5))
    ws.conditional_formatting.add(f"B{k + 4}:E{k + 4}", CellIsRule(operator="greaterThan", formula=["0.05"], fill=FILL["warn"]))
    ws.conditional_formatting.add(f"B{k + 5}:E{k + 5}", CellIsRule(operator="greaterThan", formula=["0"], fill=FILL["warn"]))
    r = k + 1 + len(lines)
    sty(ws.cell(row=r, column=1, value="廃棄率（4つの平均・原価計算に使用）"), "total", bold=True)
    sty(ws.cell(row=r, column=2, value=f"=IFERROR(SUM(B{k + 3}:E{k + 3})/SUM(B{k + 1}:E{k + 1}),0)"), "total", '0.0%', True)
    return f"'販売数計画'!$B${r}"
    n = k + 10
    for i, tx in enumerate([
        "※ 限界利益＝税抜価格×（1−決済手数料率）−実質原価（材料＋包材＋廃棄ロス）。固定費（リース料・電気代など）を回収する原資です。",
        "※ 授業日数は一般的な高校の年間予定から置いた想定です。学校の年間行事予定に合わせて入力してください。",
        "※ 自販機はカビ防止のため長期休み中も止めません（ご提供）。リース料・電気代は毎月の固定費に含めています。",
        "※ 入れ替え方式：5日に1回まとめて補充し、次の入れ替え時に売れ残りを撤収（廃棄）。補充数＝5日分の販売見込み×（1＋余裕率）を四捨五入、1種類10個まで。",
        "※ 原価計算の廃棄率（材料単価シート）は、⑥の『廃棄率（4つの平均）』と連動しています。補充数や余裕率を変えると、適正価格・収支も自動で変わります。",
    ]):
        ws.cell(row=n + i, column=1, value=tx).font = NOTE
    ws.freeze_panes = "B5"


# 店舗メニュー（画像①の掲載価格・税込）
STORE_MENU = [("生クリーム", 400), ("チョコ生クリーム", 450), ("カスタード生クリーム", 450), ("レアチーズ生クリーム", 450),
              ("いちご生クリーム", 600), ("バナナ生クリーム", 600), ("ブルーベリー生クリーム", 600),
              ("いちごバナナ生クリーム", 650), ("バナナブルーベリー生クリーム", 650), ("いちごブルーベリー生クリーム", 650),
              ("キャラメル生クリーム", 450), ("バナナキャラメル生クリーム", 650), ("ティラミス", 600), ("モンブラン", 650),
              ("小倉生クリーム", 550), ("紅イモ生クリーム", 550)]


def build_total_plan(wb, MR, TAX):
    ws = wb.create_sheet("店舗＋自販機の必要数", 3)
    title(ws, "店舗＋自販機：会社全体で黒字にするための販売数",
          "店舗の経費（家賃・ガス・電気）と自販機の経費（リース料2台分の全額など）を合わせて、店舗と自販機で何個売れば黒字になるかを計算します。黄色＝入力、白＝ご提供、数値は試算です。")
    ws.column_dimensions["A"].width = 44
    for c in "BCDEFGH":
        ws.column_dimensions[c].width = 14
    # 店舗メニュー
    ws["A4"] = "① 店舗のクレープ（掲載価格・税込）"
    ws["A4"].font = Font(name=FONT, size=11, bold=True)
    for i, h in enumerate(["メニュー", "価格（税込）", "販売構成比"], start=1):
        sty(ws.cell(row=5, column=i, value=h), "head")
    m1 = 6
    for i, (n, pr) in enumerate(STORE_MENU):
        r = m1 + i
        sty(ws.cell(row=r, column=1, value=n), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=pr), "fact", '#,##0')
        sty(ws.cell(row=r, column=3, value=round(1 / len(STORE_MENU), 4)), "input", '0.0%')
    m2 = m1 + len(STORE_MENU) - 1
    # 前提
    b = m2 + 3
    ws.cell(row=b - 1, column=1, value="② 前提").font = Font(name=FONT, size=11, bold=True)
    V = "'販売数計画'!"
    E = "'自販機の条件'!"
    rows = [
        ("s_days_wd", "店舗の営業日数（平日・月）", 17, '0', "input", "【目安】週6日（火曜定休）のうち月・水・木・金。年約200日÷12＝約17日"),
        ("s_days_we", "店舗の営業日数（土日祝・月）", 9, '0', "input", "【目安】土・日と祝日（火曜の祝日は除く）。年約113日÷12＝約9日"),
        ("s_days", "店舗の月間営業日数（合計）", None, '0', "calc", "週6日営業（火曜定休）。年末年始などの休みは含めていません"),
        ("s_hours_wd", "営業時間（平日）", 4, '0"時間"', "fact", "13:00〜17:00（ご提供）"),
        ("s_hours_we", "営業時間（土日祝）", 7, '0"時間"', "fact", "10:00〜17:00（ご提供）"),
        ("s_hours", "月間の営業時間（合計）", None, '#,##0"時間"', "calc", ""),
        ("s_crepe_wd", "平日1日あたりクレープ販売数（現状）", 20, '0.0', "input", "ご提供の実績1日20個を当てはめ"),
        ("s_crepe_we", "土日祝1日あたりクレープ販売数（現状）", 20, '0.0', "input", "【想定】控えめに20個。営業時間に比例すれば35個（7/4倍）"),
        ("s_crepe", "店舗の1日あたりクレープ販売数（現状・平均）", None, '0.0', "calc", "平日と土日祝の加重平均"),
        ("s_drink", "店舗の1日あたりドリンク販売数（現状）", 2, '0.0', "fact", "ご提供"),
        ("s_price", "店舗クレープの平均価格（税込・構成比加重）", f"=SUMPRODUCT(B{m1}:B{m2},C{m1}:C{m2})/SUM(C{m1}:C{m2})", '#,##0', "calc", "上表の掲載価格（50円引きなし）"),
        ("s_net", "店舗クレープの平均価格（税抜）", None, '#,##0.0', "calc", "持ち帰り8%で税抜換算"),
        ("s_mat", "店舗クレープ1個の材料原価（平均）", 120, '#,##0', "input", "【想定】紅茶生地・クリーム・トッピング。店舗レシピの確認後に置き換え"),
        ("s_pack", "店舗クレープ1個の包材（包装紙＋紙ナプキン）", 7, '#,##0.0', "input", "包装紙6.54円（ご提供）＋紙ナプキン0.5円（1,000枚499円）"),
        ("d_price", "ドリンクの平均価格（税込）", 300, '#,##0', "input", "【想定】ジュース200円〜ミルク系400円の平均"),
        ("d_cost", "ドリンク1杯の原価（材料＋カップ等）", 80, '#,##0', "input", "【想定】"),
        ("fee", "キャッシュレス決済手数料（実効）", f"={E}$D${MR['fee']}", '0.0%', "calc", "自販機と同じ"),
        ("rent", "店舗の家賃（月）", 155000, '#,##0', "fact", "ご提供"),
        ("gas", "店舗のガス代（月）", 2500, '#,##0', "fact", "ご提供"),
        ("elec", "店舗の電気代（月）", 46000, '#,##0', "fact", "ご提供"),
        ("labor", "店舗の人件費（月）", 0, '#,##0', "fact", "ご提供：従業員なし"),
        ("s_other", "店舗のその他経費（月）", 0, '#,##0', "input", "通信・消耗品・保険など。わかれば入力"),
        ("s_fixed", "店舗の固定費 合計（月）", None, '#,##0', "total", ""),
        ("v_fixed", "自販機2台の固定費（リース料は2台分の全額）", f"={E}$D${MR['fixed']}-{E}$D${MR['lease_share']}+{E}$D${MR['lease']}", '#,##0', "total", "リース料69,800円＋電気代・送料・消耗品など"),
        ("all_fixed", "会社全体の固定費（月）", None, '#,##0', "key", "店舗＋自販機2台"),
        ("v_unit", "自販機1個あたりの限界利益", f"={V}$B$8", '#,##0.0', "calc", "販売数計画シート"),
        ("v_price", "自販機1個あたりの平均売上（税抜）", f"={V}$B$5", '#,##0.0', "calc", "販売数計画シート"),
        ("v_month", "自販機2台の月間販売数（現状の想定）", f"={E}$D${MR['units']}", '#,##0', "calc", "自販機の条件シート（高校10個×20日＋店舗前5個×30日）"),
        ("s_unit", "店舗クレープ1個あたりの限界利益", None, '#,##0.0', "key", "税抜価格×（1−手数料）−材料−包材"),
        ("d_unit", "ドリンク1杯あたりの限界利益", None, '#,##0.0', "calc", ""),
        ("tgt", "目標営業利益率（会社全体）", 0.10, '0%', "input", "収支目標【C】の下限"),
    ]
    R = {k: b + i for i, (k, *_x) in enumerate(rows)}
    for k, lab, v, fmt, kind, memo in rows:
        r = R[k]
        if k == "s_days":
            v = f"=B{R['s_days_wd']}+B{R['s_days_we']}"
        elif k == "s_hours":
            v = f"=B{R['s_days_wd']}*B{R['s_hours_wd']}+B{R['s_days_we']}*B{R['s_hours_we']}"
        elif k == "s_crepe":
            v = f"=IFERROR((B{R['s_days_wd']}*B{R['s_crepe_wd']}+B{R['s_days_we']}*B{R['s_crepe_we']})/B{R['s_days']},0)"
        elif k == "s_net":
            v = f"=B{R['s_price']}/(1+{TAX})"
        elif k == "s_fixed":
            v = f"=SUM(B{R['rent']}:B{R['s_other']})"
        elif k == "all_fixed":
            v = f"=B{R['s_fixed']}+B{R['v_fixed']}"
        elif k == "s_unit":
            v = f"=B{R['s_net']}*(1-B{R['fee']})-B{R['s_mat']}-B{R['s_pack']}"
        elif k == "d_unit":
            v = f"=B{R['d_price']}/(1+{TAX})*(1-B{R['fee']})-B{R['d_cost']}"
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=v), kind, fmt, kind in ("total", "key"))
        ws.cell(row=r, column=3, value=memo).font = NOTE
    g = lambda k: f"$B${R[k]}"  # noqa: E731
    d_month = f"({g('s_drink')}*{g('s_days')})"
    d_net = f"({g('d_price')}/(1+{TAX}))"

    # ③ 現状の月間収支
    c0 = R["tgt"] + 3
    ws.cell(row=c0 - 1, column=1, value="③ 現状の月間収支（店舗：1日20個×週6日営業（月26日）、自販機：月350個の想定）").font = Font(name=FONT, size=11, bold=True)
    for i, h in enumerate(["項目", "店舗", "自販機2台", "会社全体"], start=1):
        sty(ws.cell(row=c0, column=i, value=h), "head")
    s_cnt = f"({g('s_crepe')}*{g('s_days')})"
    lines = [
        ("クレープ・ドリンクの販売数（月）", f"={s_cnt}+{d_month}", f"={g('v_month')}", '#,##0'),
        ("売上（税抜）", f"={s_cnt}*{g('s_net')}+{d_month}*{d_net}", f"={g('v_month')}*{g('v_price')}", '#,##0'),
        ("限界利益（売上−原価−手数料）", f"={s_cnt}*{g('s_unit')}+{d_month}*{g('d_unit')}", f"={g('v_month')}*{g('v_unit')}", '#,##0'),
        ("固定費", f"={g('s_fixed')}", f"={g('v_fixed')}", '#,##0'),
        ("営業利益", None, None, '#,##0;[Red]-#,##0'),
    ]
    for i, (lab, fs, fv, fmt) in enumerate(lines):
        r = c0 + 1 + i
        sty(ws.cell(row=r, column=1, value=lab), "total" if lab == "営業利益" else "sub", bold=True)
        if lab == "営業利益":
            fs, fv = f"=B{r - 2}-B{r - 1}", f"=C{r - 2}-C{r - 1}"
        sty(ws.cell(row=r, column=2, value=fs), "calc", fmt)
        sty(ws.cell(row=r, column=3, value=fv), "calc", fmt)
        sty(ws.cell(row=r, column=4, value=f"=B{r}+C{r}"), "total", fmt, True)
    op_r = c0 + len(lines)
    ws.conditional_formatting.add(f"B{op_r}:D{op_r}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))

    # ④ 必要な販売数
    k0 = op_r + 3
    ws.cell(row=k0 - 1, column=1, value="④ 必要な販売数（ドリンクは店舗1日2杯のまま）").font = Font(name=FONT, size=11, bold=True)
    for i, h in enumerate(["ケース", "店舗クレープ\n1日（個）", "店舗クレープ\n月間（個）", "自販機2台\n1日平均（個）", "自販機2台\n月間（個）",
                           "会社全体の\n営業利益（月）"], start=1):
        sty(ws.cell(row=k0, column=i, value=h), "head")
    ws.row_dimensions[k0].height = 34
    # 店舗が必要な月間クレープ数（自販機の月間数 V、利益率 m）
    def store_need(vm, m):
        return (f"=MAX(0,({g('all_fixed')}+{m}*({d_month}*{d_net}+{vm}*{g('v_price')})-{d_month}*{g('d_unit')}"
                f"-{vm}*{g('v_unit')})/({g('s_unit')}-{m}*{g('s_net')}))")

    def vend_need(sm, m):
        return (f"=MAX(0,({g('all_fixed')}+{m}*({d_month}*{d_net}+{sm}*{g('s_net')})-{d_month}*{g('d_unit')}"
                f"-{sm}*{g('s_unit')})/({g('v_unit')}-{m}*{g('v_price')}))")
    cases = [
        ("店舗単体で店舗の経費を回収（損益分岐点）", "store_only"),
        ("自販機は現状（月350個）→ 店舗に必要な数（損益分岐点）", ("s", g("v_month"), 0)),
        ("自販機は現状（月350個）→ 店舗に必要な数（営業利益率10%）", ("s", g("v_month"), g("tgt"))),
        ("店舗は現状（1日20個）→ 自販機に必要な数（損益分岐点）", ("v", s_cnt, 0)),
        ("店舗は現状（1日20個）→ 自販機に必要な数（営業利益率10%）", ("v", s_cnt, g("tgt"))),
        ("自販機が第3段階（月約650個）→ 店舗に必要な数（損益分岐点）", ("s", 650, 0)),
        ("自販機が第3段階（月約650個）→ 店舗に必要な数（営業利益率10%）", ("s", 650, g("tgt"))),
    ]
    for i, (lab, cs) in enumerate(cases):
        r = k0 + 1 + i
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        if cs == "store_only":
            sm = f"=MAX(0,({g('s_fixed')}-{d_month}*{g('d_unit')})/{g('s_unit')})"
            vm = "=0"
        elif cs[0] == "s":
            vm = f"={cs[1]}"
            sm = store_need(cs[1], cs[2])
        else:
            sm = f"={cs[1]}"
            vm = vend_need(cs[1], cs[2])
        sty(ws.cell(row=r, column=3, value=sm), "calc", '#,##0')
        sty(ws.cell(row=r, column=2, value=f"=C{r}/{g('s_days')}"), "key", '#,##0.0', True)
        sty(ws.cell(row=r, column=5, value=vm), "calc", '#,##0')
        sty(ws.cell(row=r, column=4, value=f"=E{r}/30"), "key", '#,##0.0', True)
        if cs == "store_only":
            opf = f"=C{r}*{g('s_unit')}+{d_month}*{g('d_unit')}-{g('s_fixed')}"
        else:
            opf = (f"=C{r}*{g('s_unit')}+{d_month}*{g('d_unit')}+E{r}*{g('v_unit')}-{g('all_fixed')}")
        sty(ws.cell(row=r, column=6, value=opf), "calc", '#,##0;[Red]-#,##0')
    # ⑤ 組み合わせ表
    t0 = k0 + len(cases) + 3
    ws.cell(row=t0 - 1, column=1, value="⑤ 組み合わせ表：自販機の1日の販売数ごとに、店舗で1日何個必要か（週6日営業・月26日）").font = Font(name=FONT, size=11, bold=True)
    for i, h in enumerate(["自販機2台の1日平均（個）", "自販機の月間（個）", "店舗1日（損益分岐点）", "店舗1日（営業利益率10%）"], start=1):
        sty(ws.cell(row=t0, column=i, value=h), "head")
    for i, vd in enumerate([10, 15, 20, 25, 30, 40]):
        r = t0 + 1 + i
        sty(ws.cell(row=r, column=1, value=vd), "input", '0', True)
        sty(ws.cell(row=r, column=2, value=f"=A{r}*30"), "calc", '#,##0')
        sty(ws.cell(row=r, column=3, value=store_need(f"B{r}", 0) + f"/{g('s_days')}"), "key", '#,##0.0', True)
        sty(ws.cell(row=r, column=4, value=store_need(f"B{r}", g("tgt")) + f"/{g('s_days')}"), "key", '#,##0.0', True)
    # ⑥ 店舗の販売計画（月別）
    p0 = t0 + 10
    ws.cell(row=p0 - 1, column=1, value="⑥ 店舗の販売計画（自販機の価格は最高600円・店舗価格も変えず、店舗で利益をとる）").font = Font(name=FONT, size=11, bold=True)
    heads = ["月", "段階", "自販機2台\n月間販売数", "店舗\n営業日数", "店舗クレープ\n1日の目標", "店舗クレープ\n月間", "会社全体\n売上（税抜）",
             "会社全体\n営業利益", "営業利益率", "累計\n営業利益", "参考：黒字に\n必要な店舗1日", "参考：利益率10%に\n必要な店舗1日"]
    for i, h in enumerate(heads, start=1):
        sty(ws.cell(row=p0, column=i, value=h), "head")
        ws.column_dimensions[get_column_letter(i)].width = max(ws.column_dimensions[get_column_letter(i)].width or 0, 12)
    ws.row_dimensions[p0].height = 44
    ws.column_dimensions["B"].width = 22
    phase_store = [22, 22, 22, 24, 24, 24, 25, 25, 25, 25, 25, 25]
    phase_name = ["第1段階：黒字化"] * 3 + ["第2段階：夏休みも黒字"] * 3 + ["第3段階：営業利益率10%"] * 6
    q1 = p0 + 1
    for k in range(12):
        r = q1 + k
        vm = f"'販売数計画'!$K${PLAN_ROW1 + k}"
        dmo = f"({g('s_drink')}*D{r})"
        vals = [
            (PLAN_MONTHS[k], "sub", None), (phase_name[k], "calc", None), (f"={vm}", "calc", '#,##0'),
            (f"={g('s_days')}", "input", '0'), (phase_store[k], "input", '0'), (f"=D{r}*E{r}", "calc", '#,##0'),
            (f"=F{r}*{g('s_net')}+{dmo}*{d_net}+C{r}*{g('v_price')}", "calc", '#,##0'),
            (f"=F{r}*{g('s_unit')}+{dmo}*{g('d_unit')}+C{r}*{g('v_unit')}-{g('all_fixed')}", "key", '#,##0;[Red]-#,##0'),
            (f"=IFERROR(H{r}/G{r},0)", "calc", '0.0%;[Red]-0.0%'),
            (f"=H{r}" if k == 0 else f"=J{r - 1}+H{r}", "calc", '#,##0;[Red]-#,##0'),
            (f"=IFERROR(({g('all_fixed')}-{dmo}*{g('d_unit')}-C{r}*{g('v_unit')})/{g('s_unit')}/D{r},0)", "calc", '0.0'),
            (f"=IFERROR(({g('all_fixed')}+{g('tgt')}*({dmo}*{d_net}+C{r}*{g('v_price')})-{dmo}*{g('d_unit')}-C{r}*{g('v_unit')})"
             f"/({g('s_unit')}-{g('tgt')}*{g('s_net')})/D{r},0)", "calc", '0.0'),
        ]
        for c, (v, kind, fmt) in enumerate(vals, start=1):
            sty(ws.cell(row=r, column=c, value=v), kind, fmt, c in (5, 8))
    q2 = q1 + 11
    tq = q2 + 1
    sty(ws.cell(row=tq, column=1, value="年間合計"), "total", bold=True)
    for c in range(2, 13):
        sty(ws.cell(row=tq, column=c), "total", None, True)
    for c in "CDFGH":
        ws[f"{c}{tq}"] = f"=SUM({c}{q1}:{c}{q2})"
        ws[f"{c}{tq}"].number_format = '#,##0;[Red]-#,##0'
    ws[f"E{tq}"] = f"=IFERROR(F{tq}/D{tq},0)"
    ws[f"E{tq}"].number_format = '0.0'
    ws[f"I{tq}"] = f"=IFERROR(H{tq}/G{tq},0)"
    ws[f"I{tq}"].number_format = '0.0%;[Red]-0.0%'
    ws[f"J{tq}"] = f"=J{q2}"
    ws[f"J{tq}"].number_format = '#,##0;[Red]-#,##0'
    ws.conditional_formatting.add(f"H{q1}:J{tq}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))
    ws.conditional_formatting.add(f"E{q1}:E{q2}", CellIsRule(operator="lessThan", formula=[f"K{q1}"], fill=FILL["warn"]))
    n = tq + 2
    for i, tx in enumerate([
        "※ 自販機の月間販売数は『販売数計画』シートの3段階の計画を参照しています。店舗の1日の目標（黄色）を変えると、営業利益が再計算されます。",
        "※ 店舗クレープの1日の目標が『参考：黒字に必要な店舗1日』を下回る月は赤字です（黄色セルが赤くなります）。",
    ]):
        ws.cell(row=n + i, column=1, value=tx).font = NOTE
    n += 3
    for i, tx in enumerate([
        "※ 自販機の1日平均は2台合計を30日で割った値です（高校は授業日のみ販売のため、実際は授業日に多く売る必要があります）。",
        "※ 店舗クレープの材料原価（120円）・ドリンクの価格と原価・メニューの販売構成比（均等）は想定です。店舗のレシピをいただければ正確に計算します。",
        "※ 会社全体で見るため、自販機のリース料は2台分の全額（69,800円）を固定費に入れています（配分しても全体の結果は同じです）。",
    ]):
        ws.cell(row=n + i, column=1, value=tx).font = NOTE
    ws.freeze_panes = "B4"
    SN = "'店舗＋自販機の必要数'!"
    return {"G": {k: f"{SN}$B${R[k]}" for k in R}, "q1": q1, "q2": q2, "SN": SN}


def build_summary(wb, info, MR, P):
    ws = wb.create_sheet("全体サマリー", 0)
    title(ws, "全体サマリー：店舗＋自販機2台の年間損益（計画）",
          "各シートの計算結果を1ページにまとめたものです。数値はすべて試算（税抜）で、想定値を含みます（下の『主な想定値』を参照）。")
    for c, w in zip("ABCDEFGHIJKLMN", [34, 13, 13, 13, 3, 7, 12, 12, 12, 4, 30, 14, 4, 4]):
        ws.column_dimensions[c].width = w
    G, SN, q1, q2 = info["G"], info["SN"], info["q1"], info["q2"]
    TAX = P["tax"]
    H = lambda t, r, c: (ws.cell(row=r, column=c, value=t), ws.cell(row=r, column=c).__setattr__("font", Font(name=FONT, size=11, bold=True)))  # noqa: E731

    # ① 方針
    H("① 方針", 3, 1)
    pol = [("自販機の価格（高校・店舗前）", "450円／500円／600円（最高600円を維持）"),
           ("店舗の価格", "メニュー表の掲載価格のまま（400〜650円）"),
           ("利益をとる場所", "店舗（自販機は固定費の回収と集客）"),
           ("店舗の営業日", f"=\"週6日（火曜定休）・月約\"&{G['s_days']}&\"日\""),
           ("店舗の営業時間", "平日13:00-17:00・土日祝10:00-17:00")]
    for i, (k, v) in enumerate(pol):
        sty(ws.cell(row=4 + i, column=1, value=k), "sub", bold=True)
        ws.merge_cells(start_row=4 + i, start_column=2, end_row=4 + i, end_column=4)
        sty(ws.cell(row=4 + i, column=2, value=v), "calc")
        for c in (3, 4):
            sty(ws.cell(row=4 + i, column=c), "calc")

    # ② 年間損益
    r0 = 9
    H("② 年間損益（計画）", r0, 1)
    for i, hd in enumerate(["項目", "店舗", "自販機2台", "会社全体"], start=1):
        sty(ws.cell(row=r0 + 1, column=i, value=hd), "head")
    cre = f"SUM({SN}$F${q1}:$F${q2})"
    drk = f"({G['s_drink']}*SUM({SN}$D${q1}:$D${q2}))"
    vun = f"SUM({SN}$C${q1}:$C${q2})"
    dnet = f"({G['d_price']}/(1+{TAX}))"
    vfee = f"('自販機の条件'!$D${MR['fee']}+'自販機の条件'!$D${MR['rent_pct']})"
    lines = [
        ("販売数（個・杯）", f"={cre}+{drk}", f"={vun}", '#,##0'),
        ("売上（税抜）", f"={cre}*{G['s_net']}+{drk}*{dnet}", f"={vun}*{G['v_price']}", '#,##0'),
        ("原価（材料・包材・廃棄）", f"={cre}*({G['s_mat']}+{G['s_pack']})+{drk}*{G['d_cost']}",
         f"={vun}*{G['v_price']}*(1-{vfee})-{vun}*{G['v_unit']}", '#,##0'),
        ("決済手数料", f"=C{0}*{G['fee']}", f"=D{0}*{vfee}", '#,##0'),
        ("限界利益", f"={cre}*{G['s_unit']}+{drk}*{G['d_unit']}", f"={vun}*{G['v_unit']}", '#,##0'),
        ("固定費（家賃・電気・リース料など）", f"=12*{G['s_fixed']}", f"=12*{G['v_fixed']}", '#,##0'),
        ("営業利益", None, None, '#,##0;[Red]-#,##0'),
        ("営業利益率", None, None, '0.0%;[Red]-0.0%'),
    ]
    RR = {}
    for i, (lab, fs, fv, fmt) in enumerate(lines):
        r = r0 + 2 + i
        RR[lab] = r
    for lab, fs, fv, fmt in lines:
        r = RR[lab]
        if lab == "決済手数料":
            fs = f"=B{RR['売上（税抜）']}*{G['fee']}"
            fv = f"=C{RR['売上（税抜）']}*{vfee}"
        if lab == "営業利益":
            fs = f"=B{RR['限界利益']}-B{RR['固定費（家賃・電気・リース料など）']}"
            fv = f"=C{RR['限界利益']}-C{RR['固定費（家賃・電気・リース料など）']}"
        if lab == "営業利益率":
            fs = f"=IFERROR(B{RR['営業利益']}/B{RR['売上（税抜）']},0)"
            fv = f"=IFERROR(C{RR['営業利益']}/C{RR['売上（税抜）']},0)"
        key = lab in ("営業利益", "営業利益率")
        sty(ws.cell(row=r, column=1, value=lab), "total" if key else "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=fs), "calc", fmt)
        sty(ws.cell(row=r, column=3, value=fv), "calc", fmt)
        tv = (f"=IFERROR(D{RR['営業利益']}/D{RR['売上（税抜）']},0)" if lab == "営業利益率" else f"=B{r}+C{r}")
        sty(ws.cell(row=r, column=4, value=tv), "key" if key else "total", fmt, True)
    ws.conditional_formatting.add(f"B{RR['営業利益']}:D{RR['営業利益率']}", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))
    # 現状との比較
    c0 = RR["営業利益率"] + 2
    sty(ws.cell(row=c0, column=1, value="参考：現状（店舗20個/日×月26日・自販機350個/月）の月間営業利益"), "sub", bold=True)
    ws.merge_cells(start_row=c0, start_column=1, end_row=c0, end_column=3)
    sty(ws.cell(row=c0, column=4, value=(f"={G['s_crepe']}*{G['s_days']}*{G['s_unit']}+{G['s_drink']}*{G['s_days']}*{G['d_unit']}"
                                          f"+{G['v_month']}*{G['v_unit']}-{G['all_fixed']}")), "calc", '#,##0;[Red]-#,##0', True)

    # ③ 段階別の目標
    t0 = c0 + 3
    H("③ 段階別の販売目標", t0, 1)
    for i, hd in enumerate(["段階（期間）", "店舗クレープ\n1日", "高校\n1授業日", "店舗前\n1日"], start=1):
        sty(ws.cell(row=t0 + 1, column=i, value=hd), "head")
    ws.row_dimensions[t0 + 1].height = 30
    phases = [("第1段階（4〜6月）", 0), ("第2段階（7〜9月）", 3), ("第3段階（10〜3月）", 6)]
    for i, (lab, k) in enumerate(phases):
        r = t0 + 2 + i
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=f"={SN}$E${q1 + k}"), "key", '0"個"', True)
        sty(ws.cell(row=r, column=3, value=f"='販売数計画'!$D${PLAN_ROW1 + k}"), "calc", '0"個"')
        sty(ws.cell(row=r, column=4, value=f"='販売数計画'!$H${PLAN_ROW1 + k}"), "calc", '0"個"')

    # ④ 月別の推移（右側）
    H("④ 月別の推移（会社全体）", 3, 7)
    for i, hd in enumerate(["月", "売上（税抜）", "営業利益", "累計"], start=6):
        sty(ws.cell(row=4, column=i, value=hd), "head")
    for k in range(12):
        r = 5 + k
        sty(ws.cell(row=r, column=6, value=PLAN_MONTHS[k]), "sub", bold=True)
        sty(ws.cell(row=r, column=7, value=f"={SN}$G${q1 + k}"), "calc", '#,##0')
        sty(ws.cell(row=r, column=8, value=f"={SN}$H${q1 + k}"), "key", '#,##0;[Red]-#,##0')
        sty(ws.cell(row=r, column=9, value=f"={SN}$J${q1 + k}"), "calc", '#,##0;[Red]-#,##0')
    ws.conditional_formatting.add("H5:I16", CellIsRule(operator="lessThan", formula=["0"], fill=FILL["warn"]))
    ch = BarChart()
    ch.type = "col"
    ch.title = "月別の営業利益（会社全体）"
    ch.add_data(Reference(ws, min_col=8, min_row=4, max_row=16), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=6, min_row=5, max_row=16))
    ch.legend = None
    ch.height, ch.width = 6.5, 13
    ws.add_chart(ch, "F18")

    # ⑤ 主な課題と次のアクション（右下）
    H("⑤ 主な課題と次のアクション", 32, 6)
    issues = [
        "1. 店舗の販売数：週6日・月26日営業で1日20個→22〜25個。営業は月約131時間なので1時間あたり約5個が目安",
        "2. 自販機の包材：クレープパック1個92.4円で原価率が約51%。容器を1個20円程度にできれば約35%",
        "3. 8月（高校の夏休み）：自販機は止めずに在庫を最小限にし、店舗の販売で黒字を保つ",
        "4. 自販機の補充：5日に1回の入れ替え。人気のチョコバナナは第3段階から2列に",
        "5. 想定値の確定：店舗のレシピ・メニュー構成比・ドリンクの原価・実店舗の実績",
    ]
    for i, tx in enumerate(issues):
        ws.merge_cells(start_row=33 + i, start_column=6, end_row=33 + i, end_column=12)
        c = ws.cell(row=33 + i, column=6, value=tx)
        c.font = Font(name=FONT, size=9)
        c.alignment = Alignment(wrap_text=True, vertical="top")

    # ⑥ 主な想定値（左下）
    a0 = t0 + 7
    H("⑥ 主な前提・想定値", a0, 1)
    assume = [("店舗クレープの平均価格（税込）", f"={G['s_price']}", '#,##0"円"', "掲載価格・16品均等"),
              ("店舗クレープの材料＋包材", f"={G['s_mat']}+{G['s_pack']}", '#,##0"円"', "材料120円は想定"),
              ("店舗の固定費（月）", f"={G['s_fixed']}", '#,##0"円"', "家賃・ガス・電気（ご提供）"),
              ("自販機2台の固定費（月）", f"={G['v_fixed']}", '#,##0"円"', "リース料2台分を含む"),
              ("自販機の平均単価（税抜）", f"={G['v_price']}", '#,##0"円"', ""),
              ("自販機の廃棄率", f"={P['waste']}", '0.0%', "5日入れ替え計画から"),
              ("ドリンク（1日・平均価格）", f"={G['s_drink']}&\"杯・\"&TEXT({G['d_price']},\"#,##0\")&\"円\"", None, "価格・原価は想定"),
              ("高校の年間授業日数", "='販売数計画'!$B$13", '0"日"', "想定（学校の予定で置き換え）")]
    for i, (lab, f, fmt, memo) in enumerate(assume):
        r = a0 + 1 + i
        sty(ws.cell(row=r, column=1, value=lab), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=f), "calc", fmt)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        sty(ws.cell(row=r, column=3, value=memo), "calc")
        sty(ws.cell(row=r, column=4), "calc")
    # 印刷設定（A4横・1ページ）
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_area = f"A1:L{max(a0 + 1 + len(assume), 38)}"


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    print(build(ap.parse_args().out))
