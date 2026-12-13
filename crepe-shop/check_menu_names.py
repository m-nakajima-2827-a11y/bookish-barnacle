#!/usr/bin/env python3
"""商品名の検収：メニュー表・自販機ラベルの画像で確認した正しい商品名と、ブック・資料の商品名を照合する。

使い方: python check_menu_names.py   （問題がなければ「検収OK」、あれば一覧を表示して終了コード1）
"""
import glob
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
# 画像①（店舗の掲載価格）で確認した正しい商品名と価格（税込）
STORE = {"生クリーム": 400, "チョコ生クリーム": 450, "カスタード生クリーム": 450, "レアチーズ生クリーム": 450,
         "いちご生クリーム": 600, "バナナ生クリーム": 600, "ブルーベリー生クリーム": 600,
         "いちごバナナ生クリーム": 650, "バナナブルーベリー生クリーム": 650, "いちごブルーベリー生クリーム": 650,
         "キャラメル生クリーム": 450, "バナナキャラメル生クリーム": 650, "ティラミス": 600, "モンブラン": 650,
         "小倉生クリーム": 550, "紅イモ生クリーム": 550}
DRINKS = ["ジュース（オレンジ・りんご・ぶどう）", "ホットコーヒー", "ホットカフェオレ", "バナナオレ", "いちごみるく", "黒糖ミルク"]
# 自販機ラベル画像で確認した正しい商品名
VEND = ["チョコバナナ", "モンブラン", "ティラミス", "キャラメルバナナ", "いちごチョコ", "いちごクリーム（カスタード入り）",
        "チョコクリーム", "抹茶チョコ", "抹茶あずき（求肥入り）", "ミックス（いちご＋バナナ）"]
NG = ["はなな", "ハナナ"]  # 過去に混入した誤記

problems = []
for path in sorted(glob.glob(os.path.join(HERE, "*.md")) + glob.glob(os.path.join(HERE, "*.py"))):
    if os.path.basename(path) == "check_menu_names.py":
        continue
    for i, line in enumerate(open(path, encoding="utf-8"), 1):
        for w in NG:
            if w in line:
                problems.append(f"{os.path.basename(path)}:{i} 誤記「{w}」")
for path in glob.glob(os.path.join(HERE, "*.xlsx")):
    wb = openpyxl.load_workbook(path)
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and any(w in c.value for w in NG):
                    problems.append(f"{os.path.basename(path)} {ws.title}!{c.coordinate} 誤記：{c.value}")
# 価格設定ブック：店舗16品（名前と価格）、自販機10品
wb = openpyxl.load_workbook(os.path.join(HERE, "vending_menu_pricing.xlsx"))
ws = wb["店舗＋自販機の必要数"]
got = {ws.cell(row=r, column=1).value: ws.cell(row=r, column=2).value for r in range(6, 6 + len(STORE))}
if got != STORE:
    problems.append(f"価格設定ブック 店舗メニューが画像と不一致：{set(got.items()) ^ set(STORE.items())}")
ws = wb["適正価格"]
vn = [ws.cell(row=r, column=1).value for r in range(5, 5 + len(VEND))]
if sorted(vn) != sorted(VEND):
    problems.append(f"価格設定ブック 自販機メニューが画像と不一致：{set(vn) ^ set(VEND)}")
# 収支管理ブック：商品マスタ
wb = openpyxl.load_workbook(os.path.join(HERE, "crepe_accounting_book.xlsx"))
names = {c.value for row in wb["商品マスタ"].iter_rows() for c in row if isinstance(c.value, str)}
for n in list(STORE) + DRINKS:
    if n not in names:
        problems.append(f"収支管理ブック 商品マスタに「{n}」がない")
for n in VEND:
    if "自販機 " + n not in names:
        problems.append(f"収支管理ブック 商品マスタに「自販機 {n}」がない")

if problems:
    print("検収NG：")
    print("\n".join("- " + p for p in problems))
    sys.exit(1)
print(f"検収OK：店舗クレープ{len(STORE)}品・ドリンク{len(DRINKS)}品・自販機{len(VEND)}品の商品名が画像と一致、誤記なし")
