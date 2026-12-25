#!/usr/bin/env python3
"""お店専用の収支管理ブックを作成し、自販機メニューの確定価格・材料・レシピを登録する。

- ブックの構成は Skill（skills/crepe-shop-accounting/scripts/build_workbook.py）と同じ。
- 生地・ホイップクリーム・チョコソースは、価格設定ブック（build_vending_pricing.py）の
  仕込み原価と同じ配合・単価から「1回分の原価÷出来上がり量」で材料マスタに登録する。
- 確定価格：450円（チョコクリーム・いちごクリーム）／500円（その他7品）／600円（モンブラン）、
  期間限定の生いちご：いちごチョコ600円・いちごクリーム500円・ミックス550円。

使い方: python build_accounting_book.py --out crepe_accounting_book.xlsx --fy-start 2027-01-01 --shop "店舗名"
"""
from __future__ import annotations

import argparse
import datetime as dt
import importlib.util
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.join(HERE, "..", "skills", "crepe-shop-accounting", "scripts", "build_workbook.py")


def load(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


book = load(SKILL, "crepe_book")
pricing = load(os.path.join(HERE, "build_vending_pricing.py"), "vending_pricing")

# 仕込み品（1回分の原価と出来上がり量）を価格設定ブックの配合から計算
BATCH = {}
for bname, key, _label, div, rows in pricing.BATCHES:
    cost = sum(price / qty * use for _n, price, qty, _u, use, _k, _m in rows if qty)
    amount = div if div is not None else sum(r[4] for r in rows)
    BATCH[key] = (cost, amount)  # 丸めない（価格設定ブックの単価と完全に一致させる）

# 材料マスタ（材料名, 区分, 仕入先・メモ, 購入価格(税抜), 購入量, 単位）
MATERIALS = [
    ("通常生地（1枚50g）", "食材", "仕込み品（1回分の原価÷40枚）", BATCH["batter"][0], BATCH["batter"][1], "枚"),
    ("抹茶生地（1枚50g）", "食材", "仕込み品（1回分の原価÷40枚）", BATCH["matcha_batter"][0], BATCH["matcha_batter"][1], "枚"),
    ("ホイップクリーム", "食材", "仕込み品（生クリーム250g＋グラニュー糖15g・キビ糖10g・安定剤2g・リキュール少々）", BATCH["cream"][0], BATCH["cream"][1], "g"),
    ("チョコソース", "食材", "仕込み品（チョコ1kg＋サラダ油）", BATCH["choco"][0], BATCH["choco"][1], "g"),
    ("バナナ", "食材", "99円/3本・皮付き1本約65g・可食部70%", 99, 195, "g", 0.70),
    ("キャラメル", "食材", "1kg 790円", 790, 1000, "g"),
    ("いちご（冷凍）", "食材", "1袋500g 300円", 300, 500, "g"),
    ("いちご（生・期間限定）", "食材", "1パック600円・10粒程度（仮）。1粒15gと想定", 600, 150, "g"),
    ("カスタード", "食材", "1kg 790円", 790, 1000, "g"),
    ("マスカルポーネ", "食材", "1L 970円", 970, 1000, "g"),
    ("ココアパウダー", "食材", "1kg 4,640円", 4640, 1000, "g"),
    ("モンブラン（ペースト）", "食材", "2kg 2,500円", 2500, 2000, "g"),
    ("マロンペースト", "食材", "1kg 2,570円", 2570, 1000, "g"),
    ("栗の甘露煮（固形量）", "食材", "固形量250g 518円", 518, 250, "g"),
    ("小倉", "食材", "1kg 660円", 660, 1000, "g"),
    ("求肥", "食材", "500g 775円", 775, 500, "g"),
    ("クレープ包装紙", "包材", "3,000枚 19,610円", 19610, 3000, "枚"),
    ("デリバリー/自販機用クレープパック", "包材", "50個入り 4,620円", 4620, 50, "個"),
    ("自動販売機メニュー表", "包材", "100枚 1,041円（1個に1枚使う前提）", 1041, 100, "枚"),
    ("ラベル（成分表）", "包材", "【想定】単価未確認", 300, 100, "枚"),
    ("口止めセロハン", "包材", "【想定】単価未確認", 100, 100, "枚"),
    # 店舗・キッチンカーのメニュー用（自販機メニューでは未使用）
    ("レタス", "食材", "1玉159〜300円（中央値230円で登録）", 230, 1, "個"),
    ("氷", "食材", "1kg 159円", 159, 1000, "g"),
    ("ソーセージ", "食材", "475g 699円", 699, 475, "g"),
    ("パイシート", "食材", "1袋 399円（入り数未確認）", 399, 1, "袋"),
    ("牛乳", "食材", "1L 199円", 199, 1000, "ml"),
    ("ハム", "食材", "34g（4枚）×4袋 279円", 279, 136, "g"),
    ("オレンジジュース", "食材", "1L 199円", 199, 1000, "ml"),
    ("アップルジュース", "食材", "1L 199円", 199, 1000, "ml"),
]
# 価格設定ブックの材料キー → 材料マスタの材料名
KEYMAP = {"batter": "通常生地（1枚50g）", "matcha_batter": "抹茶生地（1枚50g）", "cream": "ホイップクリーム",
          "banana": "バナナ", "choco": "チョコソース", "caramel": "キャラメル", "strawberry": "いちご（冷凍）",
          "strawberry_fresh": "いちご（生・期間限定）", "custard": "カスタード", "mascarpone": "マスカルポーネ",
          "cocoa": "ココアパウダー", "mb_base": "モンブラン（ペースト）", "marron": "マロンペースト",
          "kanroni": "栗の甘露煮（固形量）", "azuki": "小倉", "gyuhi": "求肥"}
PACK = [("クレープ包装紙", 1), ("デリバリー/自販機用クレープパック", 1), ("自動販売機メニュー表", 1), ("ラベル（成分表）", 1),
        ("口止めセロハン", 1)]
MB_TOTAL, MB_BASE, MB_MARRON = 60, 40, 45  # モンブランペースト60g＝モンブラン40：マロン45

VPREFIX = "自販機 "  # 店舗の同名商品と区別する
# 店舗の商品（メニュー表の掲載価格・税込。価格の変更なし＝ご提供）
STORE_PRODUCTS = [
    ("生クリーム", "シンプル系", 400), ("チョコ生クリーム", "シンプル系", 450), ("カスタード生クリーム", "シンプル系", 450),
    ("レアチーズ生クリーム", "シンプル系", 450),
    ("いちご生クリーム", "フルーツ系", 600), ("バナナ生クリーム", "フルーツ系", 600), ("ブルーベリー生クリーム", "フルーツ系", 600),
    ("いちごバナナ生クリーム", "フルーツ系", 650), ("バナナブルーベリー生クリーム", "フルーツ系", 650),
    ("いちごブルーベリー生クリーム", "フルーツ系", 650),
    ("キャラメル生クリーム", "キャラメル系", 450), ("バナナキャラメル生クリーム", "キャラメル系", 650),
    ("ティラミス", "ごほうびシリーズ", 600), ("モンブラン", "ごほうびシリーズ", 650),
    ("小倉生クリーム", "和の味わい", 550), ("紅イモ生クリーム", "和の味わい", 550),
    ("ジュース（オレンジ・りんご・ぶどう）", "ドリンク", 200), ("ホットコーヒー", "ドリンク", 250),
    ("ホットカフェオレ", "ドリンク", 300), ("バナナオレ", "ドリンク", 400), ("いちごみるく", "ドリンク", 400),
    ("黒糖ミルク", "ドリンク", 400),
]
# 確定価格（税込）
PRODUCTS = [
    ("チョコクリーム", "自販機", 450), ("いちごクリーム（カスタード入り）", "自販機", 450),
    ("チョコバナナ", "自販機", 500), ("キャラメルバナナ", "自販機", 500), ("いちごチョコ", "自販機", 500),
    ("ミックス（いちご＋バナナ）", "自販機", 500), ("抹茶チョコ", "自販機", 500), ("ティラミス", "自販機", 500),
    ("抹茶あずき（求肥入り）", "自販機", 500), ("モンブラン", "自販機", 600),
    ("いちごチョコ（生いちご）", "自販機・期間限定", 600), ("いちごクリーム（生いちご）", "自販機・期間限定", 500),
    ("ミックス（生いちご）", "自販機・期間限定", 550),
]


def recipe_rows():
    rec = dict(pricing.RECIPES)
    rows = []
    for name, _cat, _price in PRODUCTS:
        for key, qty in rec[name].items():
            if qty == "MBB":
                qty = MB_TOTAL * MB_BASE / (MB_BASE + MB_MARRON)  # 丸めない（価格設定ブックと一致）
            elif qty == "MBM":
                qty = MB_TOTAL * MB_MARRON / (MB_BASE + MB_MARRON)
            rows.append((VPREFIX + name, KEYMAP[key], qty))
        rows += [(VPREFIX + name, m, q) for m, q in PACK]
    return rows


def fill(wb):
    ws = wb[book.S_MAT]
    for i, (n, kind, memo, price, qty, unit, *rest) in enumerate(MATERIALS):
        r = 4 + i
        for c, v in ((1, n), (2, kind), (3, memo), (4, price), (5, qty), (6, unit)):
            ws.cell(row=r, column=c, value=v)
        if rest:  # 歩留まり率
            ws.cell(row=r, column=7, value=rest[0])
    ws = wb[book.S_REC]
    for i, (prod, mat, qty) in enumerate(recipe_rows()):
        r = 4 + i
        ws.cell(row=r, column=1, value=prod)
        ws.cell(row=r, column=2, value=mat)
        ws.cell(row=r, column=3, value=qty)
    ws = wb[book.S_PRD]
    allp = [(VPREFIX + n, "自販機", cat, pr) for n, cat, pr in PRODUCTS] + \
           [(n, "実店舗", cat, pr) for n, cat, pr in STORE_PRODUCTS]
    names = [p[0] for p in allp]
    assert len(names) == len(set(names)), "商品名が重複しています"
    for i, (name, ch, cat, price) in enumerate(allp):
        r = 4 + i
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=ch)
        ws.cell(row=r, column=3, value=cat)
        ws.cell(row=r, column=4, value=price)
    note_r = 4 + book.N_PRODUCT + 3
    ws.cell(row=note_r, column=1, value="※ 自販機メニューの確定価格（価格設定ブック vending_menu_pricing.xlsx の推奨案）。"
            "モンブランはペースト60g（モンブラン40：マロン45＝約28.24g＋約31.76g）で原価率41%まで許容（ご決定）。").font = book.F_NOTE
    ws.cell(row=note_r + 1, column=1, value="※ 店舗の商品はメニュー表の掲載価格（税込）。店舗のレシピは未登録のため判定は『レシピ未登録』になります。"
            "自販機の商品は店舗の同名商品（ティラミス・モンブランなど）と区別するため、名前の先頭に『自販機』を付けています。").font = book.F_NOTE


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    ap.add_argument("--fy-start", default="2027-01-01")
    ap.add_argument("--shop", default="（店舗名）")
    a = ap.parse_args()
    print(book.build(a.out, sample=False, shop=a.shop, fy=dt.date.fromisoformat(a.fy_start), fill=fill))


if __name__ == "__main__":
    main()
