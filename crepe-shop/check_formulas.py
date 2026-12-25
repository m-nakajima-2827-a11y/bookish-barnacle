#!/usr/bin/env python3
"""Excelの計算式の検証（更新のたびに必ず実行する）。

検証の内容
  1. 再計算エラー：LibreOfficeで再計算し、#DIV/0!・#REF!・#VALUE!・#NAME? などのエラーがないか
  2. 式の点検：存在しないシート・空白セルへの参照、同じ列（行）の式と食い違う式（参照ずれ）
  3. 独立計算（価格設定ブック）：仕込み原価→材料単価→レシピ→適正価格→原価率→販売数計画→
     希望価格との比較→店舗＋自販機の必要数→全体サマリーを、Excelの式を使わずPythonで計算し直して全セル照合
     さらに「必要な販売数」は、求めた数を収支に代入して本当に損益0円・利益率10%になるかを逆算で確認
  4. 収支管理ブック：材料単価・材料原価・包材原価が価格設定ブックと一致するか、
     テスト用の売上・経費・棚卸・設備・日報を入れて再計算し、月次収支・年間推移・チャネル分析・
     出店場所分析を独立計算と照合（元のファイルは変更しない）

使い方: python check_formulas.py   （問題がなければ「検証OK」、あれば一覧を表示して終了コード1）
"""
from __future__ import annotations

import datetime as dt
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile

import openpyxl
from openpyxl.formula import Tokenizer
from openpyxl.utils import column_index_from_string as cidx
from openpyxl.utils import get_column_letter as cl

HERE = os.path.dirname(os.path.abspath(__file__))
# 引数でファイルを指定することもできます： python check_formulas.py 価格設定.xlsx 収支管理.xlsx
PRICING = sys.argv[1] if len(sys.argv) > 2 else os.path.join(HERE, "vending_menu_pricing.xlsx")
BOOK = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, "crepe_accounting_book.xlsx")
TOL = 1e-6
NG: list[str] = []
COUNT = {"cells": 0}


def ng(msg):
    NG.append(msg)


def close(a, b, tol=TOL):
    if not isinstance(a, (int, float)) or not isinstance(b, (int, float)):
        return a == b
    return abs(a - b) <= max(tol, abs(b) * 1e-9)


def eq(ws, addr, expected, what="", tol=TOL):
    """再計算した値 ws[addr] と独立計算の値 expected を照合する"""
    COUNT["cells"] += 1
    got = ws[addr].value
    if isinstance(expected, str) or expected is None:
        ok = got == expected
    else:
        ok = isinstance(got, (int, float)) and close(got, expected, tol)
    if not ok:
        ng(f"{ws.title}!{addr} {what}：Excel={got!r} 独立計算={expected!r}")


def xround(x, n=0):  # ExcelのROUND（0.5は切り上げ）
    q = 10 ** n
    return math.copysign(math.floor(abs(x) * q + 0.5) / q, x)


def ceil10(x):  # ExcelのCEILING(x,10)（正の数）
    return math.ceil(round(x / 10, 9)) * 10


def recalc(paths, out):
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", out, *paths],
                   capture_output=True, check=False, timeout=600)
    res = []
    for p in paths:
        q = os.path.join(out, os.path.basename(p))
        if not os.path.exists(q):
            sys.exit(f"再計算に失敗しました：{p}")
        res.append(openpyxl.load_workbook(q, data_only=True))
    return res


def row_of(ws, label, col=1, start=1):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().startswith(label):
            return r
    raise KeyError(f"{ws.title}：『{label}』の行が見つかりません")


# ---------------------------------------------------------------- 1・2. エラーと式の点検
REF = re.compile(r"^(?:(?P<sh>'[^']+'|[^'!:]+)!)?(?P<c1>\$?[A-Z]{1,3})(?P<r1>\$?\d+)(?::(?P<c2>\$?[A-Z]{1,3})(?P<r2>\$?\d+))?$")


def scan_errors(wb, name):
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and (re.match(r"^#(DIV/0!|REF!|VALUE!|NAME\?|N/A|NUM!|NULL!)", c.value) or c.value.startswith("Err:")):
                    ng(f"{name} {ws.title}!{c.coordinate} 計算エラー {c.value}")


def r1c1(f, row, col):
    out = []
    for t in Tokenizer(f).items:
        v = t.value
        if t.type == "OPERAND" and t.subtype == "RANGE":
            m = REF.match(v)
            if m:
                def cv(c, r):
                    cc, rr = cidx(c.replace("$", "")), int(r.replace("$", ""))
                    return (f"C{cc}" if "$" in c else f"C[{cc - col}]") + (f"R{rr}" if "$" in r else f"R[{rr - row}]")
                v = (m["sh"] or "") + "!" + cv(m["c1"], m["r1"]) + (":" + cv(m["c2"], m["r2"]) if m["c2"] else "")
        out.append(v)
    return "".join(out)


# 意図して隣と違う式にしているセル（合計・比率など）。確認済みのものだけを登録する
INTENTIONAL = {("シミュレーション", "F50")}  # 販管費＝⑤〜⑧の合計


def lint(wb, name, check_empty=True):
    for ws in wb:
        F = {(c.row, c.column): c.value for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("=")}
        for (r, c), f in F.items():
            for t in Tokenizer(f).items:
                if not (t.type == "OPERAND" and t.subtype == "RANGE"):
                    continue
                m = REF.match(t.value)
                if not m:
                    continue
                sh = m["sh"].strip("'") if m["sh"] else ws.title
                if sh not in wb.sheetnames:
                    ng(f"{name} {ws.title}!{cl(c)}{r} 存在しないシートを参照：{t.value}")
                    continue
                if check_empty and not m["c2"]:
                    tgt = wb[sh][m["c1"].replace("$", "") + m["r1"].replace("$", "")]
                    if tgt.value is None:
                        ng(f"{name} {ws.title}!{cl(c)}{r} 空白セルを参照：{t.value}")
            # 上下（左右）が同じ形の式なのに、このセルだけ違う → 参照ずれの疑い
            lab = str(ws.cell(r, 1).value or "")
            me = r1c1(f, r, c)
            for (a, b) in (((r - 1, c), (r + 1, c)), ((r, c - 1), (r, c + 1))):
                fa, fb = F.get(a), F.get(b)
                if fa and fb:
                    sa, sb = r1c1(fa, *a), r1c1(fb, *b)
                    if (sa == sb and me != sa and not any(k in lab for k in ("合計", "率", "平均"))
                            and (ws.title, f"{cl(c)}{r}") not in INTENTIONAL):
                        ng(f"{name} {ws.title}!{cl(c)}{r} 隣と形の違う式（参照ずれの疑い）：{f[:80]}")


# ---------------------------------------------------------------- 3. 価格設定ブックの独立計算
def check_pricing(F, V):
    S = {n: V[n] for n in V.sheetnames}
    val = lambda sh, a: F[sh][a].value  # 入力値（定数）は式のファイルから読む  # noqa: E731

    # 3-1 仕込み原価
    ws, wv = F["仕込み原価"], S["仕込み原価"]
    batch, r = {}, 1
    while r <= ws.max_row:
        a = ws.cell(r, 1).value
        if isinstance(a, str) and a.startswith("■") and "モンブランペースト" not in a:
            name = a.strip("■ ").split("（")[0]
            r += 2
            first = r
            tot_amt = tot_use = 0.0
            while ws.cell(r, 1).value != "合計":
                price, qty, use = ws.cell(r, 2).value, ws.cell(r, 3).value, ws.cell(r, 6).value
                unit = price / qty if qty else 0
                eq(wv, f"E{r}", unit, "単価＝仕入価格÷仕入量")
                eq(wv, f"G{r}", unit * use, "金額＝単価×使用量")
                tot_amt += unit * use
                tot_use += use
                r += 1
            eq(wv, f"F{r}", tot_use, f"{name} 使用量の合計")
            eq(wv, f"G{r}", tot_amt, f"{name} 金額の合計")
            div_cell = ws.cell(r + 1, 6).value
            div = tot_use if (isinstance(div_cell, str) and div_cell.startswith("=")) else div_cell
            eq(wv, f"F{r + 1}", div, f"{name} 割る数")
            eq(wv, f"G{r + 2}", tot_amt / div, f"{name} 1単位あたりの原価")
            batch[name] = tot_amt / div
            if r - first < 1:
                ng(f"仕込み原価 {name} の材料行がありません")
            r += 3
        else:
            r += 1
    mp = F["材料単価"]
    mb_total, mb_b, mb_m = val("材料単価", f"C{row_of(mp, 'モンブランペースト1個の量')}"), \
        val("材料単価", f"C{row_of(mp, 'ペーストの配合：モンブラン')}"), val("材料単価", f"C{row_of(mp, 'ペーストの配合：マロン')}")
    g_b, g_m = mb_total * mb_b / (mb_b + mb_m), mb_total * mb_m / (mb_b + mb_m)
    rb = row_of(ws, "モンブラン", start=row_of(ws, "■ モンブランペースト"))
    eq(wv, f"F{rb}", g_b, "モンブランペーストの量")
    eq(wv, f"F{rb + 1}", g_m, "マロンペーストの量")
    eq(wv, f"G{rb}", xround(g_b * 1.25 if False else g_b * S["材料単価"][f"C{row_of(mp, 'モンブラン（ペースト）')}"].value, 2), "モンブランペーストの原価")

    # 3-2 材料単価
    mv = S["材料単価"]
    unit_of = {}
    link = {"生地（通常": "通常生地", "抹茶生地": "抹茶生地", "ホイップクリーム": "ホイップクリーム", "チョコソース": "チョコソース"}
    r = 5
    while mp.cell(r, 1).value:
        nm, c = mp.cell(r, 1).value, mp.cell(r, 3).value
        exp = next((batch[b] for k, b in link.items() if nm.startswith(k)), None)
        if exp is not None:
            eq(mv, f"C{r}", exp, f"{nm}＝仕込み原価シートの1単位あたり")
        unit_of[nm] = exp if exp is not None else c
        r += 1
    pack = batch["自販機用包材"]
    eq(mv, f"C{row_of(mp, '自販機用包材')}", pack, "自販機用包材＝仕込み原価シート")
    waste = mv[f"C{row_of(mp, '廃棄率')}"].value
    tax = val("材料単価", f"C{row_of(mp, '消費税率')}")
    tc = val("材料単価", f"C{row_of(mp, '目標原価率')}")
    mbt = val("材料単価", f"C{row_of(mp, 'モンブランの原価率上限')}")
    tgt = val("材料単価", f"C{row_of(mp, '目標営業利益率')}")
    basis = val("材料単価", f"C{row_of(mp, '適正価格の決め方')}")
    pmax = val("材料単価", f"C{row_of(mp, '価格の上限')}")
    hope = val("材料単価", f"C{row_of(mp, '価格の希望上限')}")

    # 3-3 レシピ
    rs, rv = F["レシピ"], S["レシピ"]
    heads = {c: str(rs.cell(4, c).value).split("\n")[0] for c in range(2, rs.max_column + 1)}
    cost_col = next(c for c, h in heads.items() if h.startswith("材料原価"))
    units = {}
    for c in range(2, cost_col):
        units[c] = unit_of[heads[c]]
        eq(rv, f"{cl(c)}3", units[c], f"{heads[c]} の単価")
    recipe = {}
    for r in range(5, rs.max_row + 1):
        nm = rs.cell(r, 1).value
        if not nm:
            continue
        tot = 0.0
        for c in range(2, cost_col):
            q = rs.cell(r, c).value
            if isinstance(q, str):  # モンブランのペースト量（式）
                q = g_b if heads[c].startswith("モンブラン") else g_m
                eq(rv, f"{cl(c)}{r}", q, f"{nm} {heads[c]}の量")
            tot += (q or 0) * units[c]
        eq(rv, f"{cl(cost_col)}{r}", tot, f"{nm} 材料原価")
        recipe[nm] = tot

    # 3-4 自販機の条件
    es, ev = F["自販機の条件"], S["自販機の条件"]
    R = {k: row_of(es, k) for k in ["設置場所代（売上歩合）", "設置場所代（定額", "電気代", "補充の人件費", "自販機のリース料",
                                     "うち自販機が負担するリース料", "自販機の取得価額", "耐用年数", "減価償却費", "送料の按分",
                                     "その他固定費", "固定費 合計", "キャッシュレス決済手数料", "月間の販売日数", "1日あたりの販売数",
                                     "月間販売数", "実店舗の月間売上", "自販機2台の月間売上", "配分の方法", "手入力時",
                                     "自販機の負担割合", "参考：販売価格案で営業利益率10%"]}
    g = lambda k, col="B": ev[f"{col}{R[k]}"].value  # noqa: E731
    gi = lambda k, col="B": es[f"{col}{R[k]}"].value  # noqa: E731
    units_m = {c: gi("1日あたりの販売数", c) * gi("月間の販売日数", c) for c in "BC"}
    for c in "BC":
        eq(ev, f"{c}{R['月間販売数']}", units_m[c], "月間販売数＝1日×日数")
    U = units_m["B"] + units_m["C"]
    eq(ev, f"D{R['月間販売数']}", U, "月間販売数 合計")
    tp_sales = None  # 後で適正価格から
    lease = {c: gi("自販機のリース料", c) for c in "BC"}

    # 3-5 適正価格
    ts, tv = F["適正価格"], S["適正価格"]
    first = 5
    last = row_of(ts, "合計（月間）") - 1
    mix = {r: ts[f"T{r}"].value for r in range(first, last + 1)}
    if not close(sum(mix.values()), 1.0):
        ng(f"適正価格 販売構成比の合計が100%ではありません（{sum(mix.values()):.4f}）")
    v_sales = sum(ts[f"J{r}"].value / (1 + tax) * U * mix[r] for r in mix)
    eq(ev, f"B{R['自販機2台の月間売上']}", v_sales, "自販機2台の月間売上（税抜）")
    store_sales = gi("実店舗の月間売上")
    share = gi("手入力時") if gi("配分の方法") == "手入力" else (v_sales / (store_sales + v_sales))
    eq(ev, f"B{R['自販機の負担割合']}", share, "リース料の自販機負担割合")
    fixed = {}
    for c in "BC":
        eq(ev, f"{c}{R['うち自販機が負担するリース料']}", lease[c] * share, "負担するリース料")
        dep = (gi("自販機の取得価額", c) / gi("耐用年数", c) / 12) if gi("耐用年数", c) else 0
        eq(ev, f"{c}{R['減価償却費']}", dep, "減価償却費")
        fixed[c] = (gi("設置場所代（定額", c) + gi("電気代", c) + gi("補充の人件費", c) + lease[c] * share + dep
                    + gi("送料の按分", c) + gi("その他固定費", c))
        eq(ev, f"{c}{R['固定費 合計']}", fixed[c], "固定費 合計（リース料は負担分のみ）")
    FIX = fixed["B"] + fixed["C"]
    eq(ev, f"D{R['固定費 合計']}", FIX, "固定費 合計（2台）")
    fee = ((gi("キャッシュレス決済手数料", "B") + gi("設置場所代（売上歩合）", "B")) * units_m["B"]
           + (gi("キャッシュレス決済手数料", "C") + gi("設置場所代（売上歩合）", "C")) * units_m["C"]) / U
    eq(ev, f"D{R['キャッシュレス決済手数料']}", gi("キャッシュレス決済手数料", "B") * units_m["B"] / U
       + gi("キャッシュレス決済手数料", "C") * units_m["C"] / U, "手数料率（加重平均）")
    fpu = FIX / U
    tot = dict(U=0, V=0, W=0, X=0)
    E = {}
    for r in mix:
        nm = ts[f"A{r}"].value
        b = recipe[nm]
        d = (b + pack) * waste / (1 - waste)
        e = b + pack + d
        E[r] = e
        gg = ceil10(e / tc * (1 + tax))
        hh = ceil10((e + fpu) / (1 - fee - tgt) * (1 + tax))
        ii = max(gg, hh) if basis == "両方" else hh
        j = ts[f"J{r}"].value
        m = j / (1 + tax)
        o = m - e
        q = m * fee
        rr_ = o - q - fpu
        u = U * mix[r]
        for col, x, w in [("B", b, "材料原価"), ("C", pack, "包材"), ("D", d, "廃棄ロス"), ("E", e, "実質原価"), ("F", fpu, "固定費/個"),
                          ("G", gg, "原価率基準の価格"), ("H", hh, "利益基準の価格"), ("I", ii, "適正価格"), ("K", j - ii, "適正価格との差"),
                          ("L", "650円超" if j > pmax else ("600円超" if j > hope else "OK"), "上限チェック"),
                          ("M", m, "税抜価格"), ("N", e / m, "原価率"), ("O", o, "粗利"), ("P", o / m, "粗利率"), ("Q", q, "手数料"),
                          ("R", rr_, "営業利益/個"), ("S", rr_ / m, "営業利益率"), ("U", u, "販売数"), ("V", m * u, "売上"),
                          ("W", o * u, "粗利"), ("X", rr_ * u, "営業利益")]:
            eq(tv, f"{col}{r}", x, f"{nm} {w}")
        # 適正価格の意味の確認：利益基準の価格（税抜）なら営業利益率が目標以上になる
        m2 = hh / (1 + tax)
        if (m2 * (1 - fee) - e - fpu) / m2 < tgt - 1e-9:
            ng(f"適正価格 {nm}：利益基準の価格{hh}円で営業利益率が{tgt:.0%}に届きません")
        for k, x in (("U", u), ("V", m * u), ("W", o * u), ("X", rr_ * u)):
            tot[k] += x
    tr = last + 1
    for k in tot:
        eq(tv, f"{k}{tr}", tot[k], f"合計 {k}")
    v_avg = tot["V"] / tot["U"]
    e_avg = sum(E[r] * U * mix[r] for r in mix) / tot["U"]
    # 設置場所別の表
    pr = row_of(ts, "月間販売数")
    for c, k in (("B", "B"), ("C", "C")):
        n_ = units_m[k]
        s_ = n_ * v_avg
        cst = n_ * e_avg
        fe = s_ * (gi("キャッシュレス決済手数料", k) + gi("設置場所代（売上歩合）", k))
        op = s_ - cst - fe - fixed[k]
        for off, x, w in [(0, n_, "販売数"), (1, s_, "売上"), (2, cst, "実質原価"), (3, cst / s_, "原価率"), (4, s_ - cst, "粗利"),
                          (5, fe, "手数料"), (6, fixed[k], "固定費"), (7, op, "営業利益"), (8, op / s_, "営業利益率"),
                          (9, fixed[k] / ((s_ - cst - fe) / n_), "損益分岐点の販売数")]:
            eq(tv, f"{c}{pr + off}", x, f"設置場所別 {w}")
    # 参考：販売価格案で営業利益率10%になる負担割合 → 代入して確認
    s10 = ev[f"B{R['参考：販売価格案で営業利益率10%']}"].value
    nonlease = FIX - (lease["B"] + lease["C"]) * share
    prof = tot["V"] * (1 - fee) - sum(E[r] * U * mix[r] for r in mix) - nonlease - (lease["B"] + lease["C"]) * s10
    if not close(prof, tgt * tot["V"], 1e-3):
        ng(f"自販機の条件：参考の負担割合{s10:.4f}を代入しても営業利益率が{tgt:.0%}になりません（{prof / tot['V']:.4%}）")

    # 3-6 販売数計画
    ps, pv = F["販売数計画"], S["販売数計画"]
    unit_profit = v_avg * (1 - fee) - e_avg
    for a, x, w in [("B5", v_avg, "平均単価"), ("B6", e_avg, "平均実質原価"), ("B7", fee, "手数料率"), ("B8", unit_profit, "限界利益/個"),
                    ("B9", fixed["B"], "高校の固定費"), ("B10", fixed["C"], "店舗前の固定費")]:
        eq(pv, a, x, w)
    hs_days, st_days = ps["B11"].value, ps["B12"].value
    r0 = row_of(ps, "月", start=row_of(ps, "③")) + 1
    rows12 = list(range(r0, r0 + 12))
    yr_days = sum(ps[f"C{r}"].value for r in rows12)
    eq(pv, "B13", yr_days, "年間授業日数")
    for lab, m_, amt in [("損益分岐点", 0, 0), ("営業利益率10%", 0.10, 0), ("営業利益率18%", 0.18, 0), ("営業利益 月3万円", 0, 30000)]:
        r = row_of(ps, lab, start=16)
        den = unit_profit - m_ * v_avg
        for col, x in [("B", (fixed["B"] + amt) / den), ("C", (fixed["B"] + amt) / den / hs_days), ("D", 12 * (fixed["B"] + amt) / den),
                       ("E", 12 * (fixed["B"] + amt) / den / yr_days), ("F", (fixed["C"] + amt) / den), ("G", (fixed["C"] + amt) / den / st_days)]:
            eq(pv, f"{col}{r}", x, f"目標別 {lab}")
        # 代入して確認：必要数を売ると目標どおりの利益になる
        n_ = (fixed["B"] + amt) / den
        if not close(n_ * unit_profit - fixed["B"], m_ * n_ * v_avg + amt, 1e-6):
            ng(f"販売数計画 {lab}：必要数を代入しても目標の利益になりません")
    lease_rest = (lease["B"] + lease["C"]) * (1 - share)
    cum = 0.0
    tot12 = dict(C=0, E=0, F=0, G=0, I=0, J=0, K=0, L=0, M=0, O=0)
    plan_units = []
    for r in rows12:
        c_, d_, g_, h_ = ps[f"C{r}"].value, ps[f"D{r}"].value, st_days, ps[f"H{r}"].value
        e_ = c_ * d_
        f_ = e_ * unit_profit - fixed["B"]
        i_ = g_ * h_
        j_ = i_ * unit_profit - fixed["C"]
        k_ = e_ + i_
        l_ = k_ * v_avg
        m2 = f_ + j_
        cum += m2
        o_ = m2 - lease_rest
        plan_units.append(k_)
        for col, x in [("E", e_), ("F", f_), ("G", g_), ("I", i_), ("J", j_), ("K", k_), ("L", l_), ("M", m2), ("N", cum), ("O", o_), ("P", o_ / l_)]:
            eq(pv, f"{col}{r}", x, f"月別計画 {ps[f'A{r}'].value} {ps.cell(r0 - 1, cidx(col)).value!s:.10}")
        for k, x in (("C", c_), ("E", e_), ("F", f_), ("G", g_), ("I", i_), ("J", j_), ("K", k_), ("L", l_), ("M", m2), ("O", o_)):
            tot12[k] += x
    tr = r0 + 12
    for k, x in tot12.items():
        eq(pv, f"{k}{tr}", x, f"年間合計 {k}")
    eq(pv, f"M{tr + 1}", tot12["M"] / tot12["L"], "年間の営業利益率")
    eq(pv, f"O{tr + 1}", tot12["O"] / tot12["L"], "年間の営業利益率（リース全額）")
    # ④ メニュー別と ⑤ 入れ替え
    q0 = row_of(ps, "メニュー", start=row_of(ps, "④")) + 1
    menu_rows = [r for r in range(q0, q0 + 20) if ps[f"A{r}"].value]
    menu_rows = [r for r in menu_rows if str(ps[f"A{r}"].value).startswith("='適正価格'")]
    names10 = []
    for r in menu_rows:
        src = int(re.findall(r"\d+", ps[f"A{r}"].value)[-1])
        names10.append(src)
        eq(pv, f"D{r}", ts[f"J{src}"].value / (1 + tax) * (1 - fee) - E[src], f"{ts[f'A{src}'].value} 限界利益/個")
    if not close(sum(mix[s] for s in names10), sum(mix.values())):
        ng("販売数計画 ④・⑤：販売構成比が0%でないメニューが表から漏れています")
    cap, cyc, buf, lot = ps["B55"].value, ps["B56"].value, ps["B57"].value, ps["B58"].value
    rep0 = row_of(ps, "メニュー", start=row_of(ps, "⑤")) + 1
    daily = {"C": pv[f"D{rows12[0]}"].value, "F": pv[f"D{rows12[6]}"].value, "I": pv[f"H{rows12[0]}"].value, "L": pv[f"H{rows12[6]}"].value}
    agg = {}
    for col, dly in daily.items():
        c2, c3 = cl(cidx(col) + 1), cl(cidx(col) + 2)
        stock = sold = over = 0.0
        for i, src in enumerate(names10):
            r = rep0 + i
            need = dly * mix[src] * cyc
            put = min(cap, xround(need * (1 + buf)))
            ov = max(0, xround(need * (1 + buf)) - cap)
            eq(pv, f"{col}{r}", need, "5日分の販売見込み")
            eq(pv, f"{c2}{r}", put, "補充数")
            eq(pv, f"{c3}{r}", ov, "入りきらない数")
            stock += put
            sold += min(need, put)
            over += ov
        agg[col] = (stock, sold, over)
    s6 = row_of(ps, "補充数（自販機に入れる数）")
    tw = ts_ = 0.0
    for col6, key in zip("BCDE", "CFIL"):
        stock, sold, over = agg[key]
        eq(pv, f"{col6}{s6}", stock, "補充数")
        eq(pv, f"{col6}{s6 + 1}", sold, "販売見込み")
        eq(pv, f"{col6}{s6 + 2}", stock - sold, "廃棄")
        eq(pv, f"{col6}{s6 + 3}", (stock - sold) / stock, "廃棄率")
        eq(pv, f"{col6}{s6 + 4}", over, "売り逃し")
        eq(pv, f"{col6}{s6 + 5}", math.ceil(stock / lot), "生地の仕込み回数")
        tw += stock - sold
        ts_ += stock
    eq(pv, f"B{s6 + 6}", tw / ts_, "廃棄率（原価計算に使用）")
    if not close(waste, tw / ts_):
        ng("材料単価の廃棄率が販売数計画の廃棄率と一致しません")

    # 3-7 希望価格との比較
    cs, cv = F["希望価格との比較"], S["希望価格との比較"]
    row_src = {ts[f"A{r}"].value: r for r in mix}
    tots = {k: dict(rev=0, cost=0, mx=0, over=0, hope=0, wsum=0) for k in range(3)}
    for r in range(6, row_of(cs, "モンブランのレシピ")):
        nm = cs[f"A{r}"].value
        src = row_src[nm]
        eq(cv, f"B{r}", mix[src], f"{nm} 構成比")
        eq(cv, f"C{r}", tv[f"I{src}"].value, f"{nm} 適正価格")
        lim = mbt if nm == "モンブラン" else tc
        for k in range(3):
            c0 = 4 + 4 * k
            pc = cs.cell(r, c0).value
            price = (tv[f"I{src}"].value if "!I" in str(pc) else ts[f"J{src}"].value if "!J" in str(pc) else pc)
            if k == 2 and price != ts[f"J{src}"].value:
                ng(f"希望価格との比較 {nm}：推奨案の価格が適正価格シートの販売価格案と違います")
            rate = E[src] / (price / (1 + tax))
            eq(cv, f"{cl(c0)}{r}", price, f"{nm} 案{k} 価格")
            eq(cv, f"{cl(c0 + 1)}{r}", E[src], f"{nm} 案{k} 実質原価")
            eq(cv, f"{cl(c0 + 2)}{r}", rate, f"{nm} 案{k} 原価率")
            eq(cv, f"{cl(c0 + 3)}{r}", "原価率超過" if rate > lim else ("600円超" if price > hope else "OK"), f"{nm} 案{k} 判定")
            t = tots[k]
            t["rev"] += price * mix[src]
            t["cost"] += E[src] * mix[src]
            t["mx"] = max(t["mx"], price)
            t["over"] += rate > lim
            t["hope"] += price > hope
    rr0 = row_of(cs, "最高価格")
    for k in range(3):
        c = cl(2 + k)
        t = tots[k]
        sales_ = t["rev"] / (1 + tax) * U
        cost_ = t["cost"] * U
        fe = sales_ * fee
        op = sales_ - cost_ - fe - FIX
        for off, x in enumerate([t["mx"], t["rev"], sales_, cost_, cost_ / sales_, sales_ - cost_, fe, FIX, op, op / sales_, t["over"], t["hope"]]):
            eq(cv, f"{c}{rr0 + off}", x, f"3案の比較 {cs.cell(rr0 + off, 1).value}")

    # 3-8 店舗＋自販機の必要数
    ns, nv = F["店舗＋自販機の必要数"], S["店舗＋自販機の必要数"]
    m1, m2_ = 6, row_of(ns, "② 前提") - 2
    while not ns[f"A{m2_}"].value:
        m2_ -= 1
    prices = [ns[f"B{r}"].value for r in range(m1, m2_ + 1)]
    ws_ = [ns[f"C{r}"].value for r in range(m1, m2_ + 1)]
    P = {}
    labels = {"s_days_wd": "店舗の営業日数（平日", "s_days_we": "店舗の営業日数（土日祝", "s_days": "店舗の月間営業日数",
              "s_hours_wd": "営業時間（平日", "s_hours_we": "営業時間（土日祝", "s_hours": "月間の営業時間",
              "s_crepe_wd": "平日1日あたり", "s_crepe_we": "土日祝1日あたり", "s_crepe": "店舗の1日あたりクレープ販売数",
              "s_drink": "店舗の1日あたりドリンク", "s_price": "店舗クレープの平均価格（税込", "s_net": "店舗クレープの平均価格（税抜",
              "s_mat": "店舗クレープ1個の材料", "s_pack": "店舗クレープ1個の包材", "d_price": "ドリンクの平均価格",
              "d_cost": "ドリンク1杯の原価", "fee": "キャッシュレス決済手数料", "rent": "店舗の家賃", "gas": "店舗のガス代",
              "elec": "店舗の電気代", "labor": "店舗の人件費", "s_other": "店舗のその他経費", "s_fixed": "店舗の固定費 合計",
              "v_fixed": "自販機2台の固定費", "all_fixed": "会社全体の固定費", "v_unit": "自販機1個あたりの限界利益",
              "v_price": "自販機1個あたりの平均売上", "v_month": "自販機2台の月間販売数", "s_unit": "店舗クレープ1個あたりの限界利益",
              "d_unit": "ドリンク1杯あたりの限界利益", "tgt": "目標営業利益率"}
    RN = {k: row_of(ns, v, start=m2_ + 1) for k, v in labels.items()}
    inp = lambda k: ns[f"B{RN[k]}"].value  # noqa: E731
    P["s_days"] = inp("s_days_wd") + inp("s_days_we")
    P["s_hours"] = inp("s_days_wd") * inp("s_hours_wd") + inp("s_days_we") * inp("s_hours_we")
    P["s_crepe"] = (inp("s_days_wd") * inp("s_crepe_wd") + inp("s_days_we") * inp("s_crepe_we")) / P["s_days"]
    P["s_price"] = sum(p * w for p, w in zip(prices, ws_)) / sum(ws_)
    P["s_net"] = P["s_price"] / (1 + tax)
    P["fee"] = gi("キャッシュレス決済手数料", "B") * units_m["B"] / U + gi("キャッシュレス決済手数料", "C") * units_m["C"] / U
    P["s_fixed"] = sum(inp(k) for k in ("rent", "gas", "elec", "labor", "s_other"))
    P["v_fixed"] = FIX - (lease["B"] + lease["C"]) * share + lease["B"] + lease["C"]
    P["all_fixed"] = P["s_fixed"] + P["v_fixed"]
    P["v_unit"], P["v_price"], P["v_month"] = unit_profit, v_avg, U
    P["s_unit"] = P["s_net"] * (1 - P["fee"]) - inp("s_mat") - inp("s_pack")
    P["d_unit"] = inp("d_price") / (1 + tax) * (1 - P["fee"]) - inp("d_cost")
    for k, x in P.items():
        eq(nv, f"B{RN[k]}", x, labels[k])
    for k in ("s_drink", "s_mat", "s_pack", "d_price", "d_cost", "tgt"):
        P[k] = inp(k)
    d_m = P["s_drink"] * P["s_days"]
    d_net = P["d_price"] / (1 + tax)

    def company(sm, vm, dm=d_m):  # 店舗クレープ月sm個・自販機月vm個のときの会社全体（売上, 営業利益）
        sales_ = sm * P["s_net"] + dm * d_net + vm * P["v_price"]
        op = sm * P["s_unit"] + dm * P["d_unit"] + vm * P["v_unit"] - P["all_fixed"]
        return sales_, op
    # ③ 現状
    c0 = row_of(ns, "クレープ・ドリンクの販売数（月）")
    s_cnt = P["s_crepe"] * P["s_days"]
    st = [s_cnt + d_m, s_cnt * P["s_net"] + d_m * d_net, s_cnt * P["s_unit"] + d_m * P["d_unit"], P["s_fixed"]]
    vd = [U, U * v_avg, U * unit_profit, P["v_fixed"]]
    st.append(st[2] - st[3])
    vd.append(vd[2] - vd[3])
    for i in range(5):
        eq(nv, f"B{c0 + i}", st[i], f"現状 店舗 {ns[f'A{c0 + i}'].value}")
        eq(nv, f"C{c0 + i}", vd[i], f"現状 自販機 {ns[f'A{c0 + i}'].value}")
        eq(nv, f"D{c0 + i}", st[i] + vd[i], f"現状 全体 {ns[f'A{c0 + i}'].value}")
    # ④ 必要な販売数：求めた数を代入して損益0円・利益率10%になるか（逆算確認）
    k0 = row_of(ns, "ケース") + 1
    for r in range(k0, k0 + 7):
        lab = ns[f"A{r}"].value
        sm, vm, op_x = nv[f"C{r}"].value, nv[f"E{r}"].value, nv[f"F{r}"].value
        eq(nv, f"B{r}", sm / P["s_days"], f"{lab} 店舗1日")
        if lab.startswith("店舗単体"):
            op = sm * P["s_unit"] + d_m * P["d_unit"] - P["s_fixed"]
            if not close(op, 0, 1e-3):
                ng(f"{lab}：求めた数で店舗の営業利益が0円になりません（{op:,.0f}円）")
            continue
        sales_, op = company(sm, vm)
        m_ = P["tgt"] if "10%" in lab else 0
        if not close(op, m_ * sales_, 1e-3):
            ng(f"{lab}：代入すると営業利益{op:,.0f}円（売上の{m_:.0%}={m_ * sales_:,.0f}円になるはず）")
        eq(nv, f"F{r}", op, f"{lab} 営業利益", 1e-3)
        eq(nv, f"D{r}", vm / 30, f"{lab} 自販機1日")
    # ⑤ 組み合わせ表
    t0 = row_of(ns, "自販機2台の1日平均（個）") + 1
    for r in range(t0, t0 + 6):
        vm = ns[f"A{r}"].value * 30
        eq(nv, f"B{r}", vm, "組み合わせ 自販機の月間")
        for col, m_ in (("C", 0), ("D", P["tgt"])):
            sm = nv[f"{col}{r}"].value * P["s_days"]
            sales_, op = company(sm, vm)
            if sm > 0 and not close(op, m_ * sales_, 1e-3):
                ng(f"組み合わせ表 {ns[f'A{r}'].value}個/日・{col}列：代入しても目標の利益になりません")
    # ⑥ 店舗の販売計画
    p0 = row_of(ns, "月", start=row_of(ns, "⑥")) + 1
    tt = dict(C=0, D=0, F=0, G=0, H=0)
    plan = []
    for i, r in enumerate(range(p0, p0 + 12)):
        vm = plan_units[i]
        days, per_day = P["s_days"], ns[f"E{r}"].value
        sm = days * per_day
        dm = P["s_drink"] * days
        sales_, op = company(sm, vm, dm)
        cum = (plan[-1][3] if plan else 0) + op
        plan.append((sm, dm, vm, cum, sales_, op))
        for col, x in [("C", vm), ("D", days), ("F", sm), ("G", sales_), ("H", op), ("I", op / sales_), ("J", cum)]:
            eq(nv, f"{col}{r}", x, f"店舗の販売計画 {ns[f'A{r}'].value} {col}")
        for col, m_ in (("K", 0), ("L", P["tgt"])):
            need = nv[f"{col}{r}"].value * days
            s2, o2 = company(need, vm, dm)
            if not close(o2, m_ * s2, 1e-3):
                ng(f"店舗の販売計画 {ns[f'A{r}'].value} {col}列：代入しても目標の利益になりません")
        for k, x in (("C", vm), ("D", days), ("F", sm), ("G", sales_), ("H", op)):
            tt[k] += x
    tq = p0 + 12
    for k, x in tt.items():
        eq(nv, f"{k}{tq}", x, f"店舗の販売計画 年間合計 {k}")
    eq(nv, f"I{tq}", tt["H"] / tt["G"], "店舗の販売計画 年間の営業利益率")

    # 3-9 全体サマリー（⑥の計画から独立に年間損益を計算）
    sv = S["全体サマリー"]
    cre = tt["F"]
    drk = P["s_drink"] * tt["D"]
    vun = tt["C"]
    st_sales = cre * P["s_net"] + drk * d_net
    vd_sales = vun * v_avg
    st_cost = cre * (P["s_mat"] + P["s_pack"]) + drk * P["d_cost"]
    vd_cost = vun * e_avg
    st_fee, vd_fee = st_sales * P["fee"], vd_sales * fee
    st_cm, vd_cm = st_sales - st_cost - st_fee, vd_sales - vd_cost - vd_fee
    st_fx, vd_fx = 12 * P["s_fixed"], 12 * P["v_fixed"]
    rows_ = [("販売数", cre + drk, vun), ("売上（税抜）", st_sales, vd_sales), ("原価（材料・包材・廃棄）", st_cost, vd_cost),
             ("決済手数料", st_fee, vd_fee), ("限界利益", st_cm, vd_cm), ("固定費", st_fx, vd_fx),
             ("営業利益", st_cm - st_fx, vd_cm - vd_fx)]
    for lab, a, b in rows_:
        r = row_of(F["全体サマリー"], lab, start=10)
        eq(sv, f"B{r}", a, f"年間損益 店舗 {lab}", 1e-4)
        eq(sv, f"C{r}", b, f"年間損益 自販機 {lab}", 1e-4)
        eq(sv, f"D{r}", a + b, f"年間損益 全体 {lab}", 1e-4)
    r = row_of(F["全体サマリー"], "営業利益率", start=10)
    eq(sv, f"D{r}", (st_cm - st_fx + vd_cm - vd_fx) / (st_sales + vd_sales), "年間の営業利益率")
    if not close(st_cm - st_fx + vd_cm - vd_fx, tt["H"], 1e-4):
        ng("全体サマリーの年間営業利益が『店舗＋自販機の必要数』⑥の合計と一致しません")
    if not close(vd_cm - vd_fx, tot12["O"], 1e-4):
        ng("全体サマリーの自販機の営業利益が『販売数計画』のリース全額の場合の合計と一致しません")
    for k in range(12):
        eq(sv, f"G{5 + k}", plan[k][4], f"月別の推移 売上 {k + 1}")
        eq(sv, f"H{5 + k}", plan[k][5], f"月別の推移 営業利益 {k + 1}")
        eq(sv, f"I{5 + k}", plan[k][3], f"月別の推移 累計 {k + 1}")
    # 計算方法シート：説明どおりの式で再計算した値とシートの値の照合
    mv = S["計算方法"]
    for r in range(5, mv.max_row + 1):
        if mv[f"F{r}"].value is not None:
            COUNT["cells"] += 1
            if mv[f"F{r}"].value != "一致":
                ng(f"計算方法!{mv[f'A{r}'].value}：説明どおりの計算{mv[f'D{r}'].value}とシートの値{mv[f'E{r}'].value}が一致しません")
    r = row_of(F["全体サマリー"], "参考：現状")
    eq(sv, f"D{r}", company(s_cnt, U)[1], "参考：現状の月間営業利益", 1e-3)
    return {"recipe": recipe, "batch": batch, "pack": pack}


# ---------------------------------------------------------------- 4. 収支管理ブック
def check_book_vs_pricing(BV, info):
    mv = BV["材料マスタ"]
    names = {"通常生地（1枚50g）": "通常生地", "抹茶生地（1枚50g）": "抹茶生地", "ホイップクリーム": "ホイップクリーム", "チョコソース": "チョコソース"}
    for r in range(4, mv.max_row + 1):
        n = mv[f"A{r}"].value
        if n in names:
            eq(mv, f"H{r}", info["batch"][names[n]], f"{n} の使用単価（価格設定ブックと一致）")
    pm = BV["商品マスタ"]
    for r in range(4, pm.max_row + 1):
        n = pm[f"A{r}"].value
        if not n:
            continue
        if n.startswith("自販機 "):
            base = n[len("自販機 "):]
            eq(pm, f"F{r}", info["recipe"][base], f"{n} 材料原価（価格設定ブックのレシピと一致）")
            eq(pm, f"G{r}", info["pack"], f"{n} 包材原価（価格設定ブックと一致）")
            price = pm[f"D{r}"].value
            eq(pm, f"I{r}", price / 1.08, f"{n} 税抜価格")
            eq(pm, f"K{r}", (info["recipe"][base] + info["pack"]) / (price / 1.08), f"{n} 原価率（材料＋包材）")


def blackbox_book(src, work):
    """テストデータを入れたコピーで、収支管理ブックの集計式を独立計算と照合する（元のファイルは変更しない）"""
    D = dt.datetime
    wb = openpyxl.load_workbook(src)
    FY = wb["設定"]["B4"].value
    M = D(FY.year + FY.month // 12, FY.month % 12 + 1, 1)  # 事業年度の2か月目
    wb["設定"]["B5"] = M
    prev = D(FY.year, FY.month, 1)
    nxt = D(M.year + M.month // 12, M.month % 12 + 1, 1)
    mend = nxt - dt.timedelta(days=1)
    day = lambda d: D(M.year, M.month, d)  # noqa: E731
    pm = [r[0].value for r in wb["商品マスタ"].iter_rows(min_row=4) if r[0].value]
    store = next(p for p in pm if not p.startswith("自販機"))
    vend = next(p for p in pm if p.startswith("自販機"))
    vend2 = [p for p in pm if p.startswith("自販機")][-1]
    sales = [(day(5), "実店舗", "", "持ち帰り", store, 10, 0, None, None, None),
             (day(5), "実店舗", "", "イートイン", store, 4, 0, 100, None, None),
             (day(10), "自販機", "高校", "持ち帰り", vend, 8, 2, None, None, None),
             (day(11), "自販機", "高校", "持ち帰り", vend2, 3, 1, None, None, None),
             (day(12), "キッチンカー", "公園", "持ち帰り", "", None, None, None, None, 33000),
             (day(20), "Uber Eats", "", "持ち帰り", store, 3, 0, None, 600, None),
             (D(prev.year, prev.month, 28), "実店舗", "", "持ち帰り", store, 5, 0, None, None, None),
             (nxt, "実店舗", "", "持ち帰り", store, 1, 0, None, None, None)]
    for i, row in enumerate(sales):
        for j, v in enumerate(row):
            wb["売上入力"].cell(4 + i, 1 + j, v)
    exps = [(day(1), "店舗家賃", "共通", "", 167400, None), (day(2), "食材仕入", "共通", "", 54000, None),
            (day(3), "決済手数料", "実店舗", "", 1200, None), (day(4), "自販機用容器・ラベル", "自販機", "", 5082, None),
            (day(5), "出店料", "キッチンカー", "公園", 5500, None), (day(6), "仕込み人件費", "共通", "", 30000, None),
            (day(7), "現場人件費", "キッチンカー", "", 20000, None), (day(8), "水道光熱費", "共通", "", 50600, None),
            (day(9), "広告宣伝費", "共通", "", 3300, None), (day(10), "燃料費", "キッチンカー", "", 2200, None),
            (day(11), "食材仕入", "共通", "", 10000, 0.10), (D(prev.year, prev.month, 15), "食材仕入", "共通", "", 21600, None)]
    for i, (d, it, ch, pl, amt, rate) in enumerate(exps):
        for j, v in zip((1, 2, 3, 4, 7, 8), (d, it, ch, pl, amt, rate)):
            wb["経費入力"].cell(4 + i, j, v)
    wb["棚卸"]["A4"], wb["棚卸"]["B4"] = D(prev.year, prev.month, 28), 20000
    wb["棚卸"]["A5"], wb["棚卸"]["B5"] = mend, 15000
    for a, v in zip("ABCDE", ("冷凍庫", "実店舗", D(FY.year, FY.month, 15), 120000, 5)):
        wb["設備"][f"{a}4"] = v
    for i, row in enumerate([(day(5), "実店舗", "", "晴れ", 20, 2, 4, 0), (day(12), "キッチンカー", "公園", "雨", 30, 3, 5, 1),
                             (day(10), "自販機", "高校", "晴れ", 12, 1, 0, 0.5)]):
        for j, v in enumerate(row):
            wb["稼働日報"].cell(4 + i, 1 + j, v)
    wb["出店場所分析"]["A7"], wb["出店場所分析"]["B7"] = "公園", "キッチンカー"
    wb["出店場所分析"]["A8"], wb["出店場所分析"]["B8"] = "高校", "自販機"
    t = os.path.join(work, "blackbox.xlsx")
    wb.save(t)
    out = os.path.join(work, "bb")
    os.makedirs(out, exist_ok=True)
    (R,) = recalc([t], out)
    scan_errors(R, "収支管理ブック（テストデータ入り）")
    master = {r[0].value: dict(price=r[3].value, mat=r[5].value, pack=r[6].value, tot=r[7].value)
              for r in R["商品マスタ"].iter_rows(min_row=4) if r[0].value}
    taxr = {"イートイン": R["設定"]["B6"].value, "持ち帰り": R["設定"]["B7"].value}
    inm = lambda d: M <= d <= mend  # noqa: E731
    S = []
    for d, ch, pl, k, p, q, w, disc, ov, direct in sales:
        if p:
            unit = ov if ov is not None else master[p]["price"]
            gross = q * unit - (disc or 0)
            mat, pack, wc = q * master[p]["mat"], q * master[p]["pack"], w * master[p]["tot"]
        else:
            gross, mat, pack, wc = direct, 0, 0, 0
        S.append(dict(d=d, ch=ch, pl=pl, net=xround(gross / (1 + taxr[k])), q=q or 0, w=w or 0, mat=mat, pack=pack, wc=wc))
    em = {r[0].value: (r[1].value, r[2].value, r[3].value) for r in R["費目マスタ"].iter_rows(min_row=4) if r[0].value}
    E = []
    for d, it, ch, pl, amt, rate in exps:
        kind, fv, r0 = em[it]
        E.append(dict(d=d, kind=kind, fv=fv, ch=ch, pl=pl, net=xround(amt / (1 + (rate if rate is not None else r0)))))
    sal = lambda f: sum(s["net"] for s in S if inm(s["d"]) and f(s))  # noqa: E731
    ex = lambda kind, f=lambda e: True: sum(e["net"] for e in E if inm(e["d"]) and e["kind"] == kind and f(e))  # noqa: E731
    dep = xround(120000 / (5 * 12))
    chs = [R["設定"][f"A{r}"].value for r in range(13, 17)]
    mv = R["月次収支"]
    for i, ch in enumerate(chs):
        c = "BCDE"[i]
        a6 = sal(lambda s: s["ch"] == ch)
        a7 = ex("②販路手数料・出店料", lambda e: e["ch"] == ch)
        a8 = ex("③専用包材・消耗品費", lambda e: e["ch"] == ch)
        eq(mv, f"{c}6", a6, f"{ch} ①売上")
        eq(mv, f"{c}7", a7, f"{ch} ②")
        eq(mv, f"{c}8", a8, f"{ch} ③")
        eq(mv, f"{c}9", a6 - a7 - a8, f"{ch} 【A】")
    F6 = sal(lambda s: True)
    F7 = sum(ex("②販路手数料・出店料", lambda e, ch=ch: e["ch"] == ch) for ch in chs)
    F8 = sum(ex("③専用包材・消耗品費", lambda e, ch=ch: e["ch"] == ch) for ch in chs)
    food = 20000 + ex("④仕込み材料費") - 15000
    prep = ex("④仕込み人件費")
    F11 = food + prep
    F13, F14, F15, F16 = ex("⑤現場人件費"), ex("⑥家賃・車両・機材費") + dep, ex("⑦水道光熱費・通信費"), ex("⑧広告宣伝費・雑費")
    F17 = F6 - F7 - F8 - F11 - F13 - F14 - F15 - F16
    var = F7 + F8 + food + sum(ex(k, lambda e: e["fv"] == "変動") for k in
                               ["④仕込み人件費", "⑤現場人件費", "⑥家賃・車両・機材費", "⑦水道光熱費・通信費", "⑧広告宣伝費・雑費"])
    fixed = F6 - var - F17
    for a, x, w in [("F6", F6, "①"), ("F7", F7, "②"), ("F8", F8, "③"), ("F9", F6 - F7 - F8, "【A】"), ("F11", F11, "④"),
                    ("F12", F6 - F7 - F8 - F11, "【B】"), ("F13", F13, "⑤"), ("F14", F14, "⑥（減価償却を含む）"), ("F15", F15, "⑦"),
                    ("F16", F16, "⑧"), ("F17", F17, "【C】"), ("G17", F17 / F6, "【C】率"), ("G20", (F11 + F13) / F6, "FL比率"),
                    ("G21", (F8 + F11 + F13) / F6, "実質FL比率"), ("F22", food, "食材原価"), ("F23", prep, "仕込み人件費"),
                    ("F24", var, "変動費"), ("F25", fixed, "固定費"), ("F26", fixed / (1 - var / F6), "損益分岐点売上"),
                    ("F28", fixed / (1 - var / F6 - R["設定"]["B30"].value), "目標利益率に必要な売上"),
                    ("F30", food - sum(s["mat"] for s in S if inm(s["d"])), "原価差異"), ("F31", 0, "入力チェック")]:
        eq(mv, a, x, f"月次収支 {w}")
    yv = R["年間推移"]
    yr = 7
    for col, x in zip("BCDFHIJKL", [F6, F7, F8, F11, F13, F14, F15, F16, F17]):
        eq(yv, f"{col}{yr}", x, f"年間推移 2か月目 {yv[f'{col}5'].value}")
    eq(yv, "B6", sum(s["net"] for s in S if s["d"].year == prev.year and s["d"].month == prev.month), "年間推移 1か月目 ①")
    eq(yv, "F6", 20000 - 20000, "年間推移 1か月目 ④（仕入−月末在庫）")
    eq(yv, "I6", dep, "年間推移 1か月目 ⑥（減価償却）")
    eq(yv, "L18", sum(yv[f"L{r}"].value for r in range(6, 18)), "年間推移 【C】年間合計")
    cv = R["チャネル分析"]
    tm = sum(s["mat"] for s in S if inm(s["d"]))
    for i, ch in enumerate(chs):
        c = "BCDE"[i]
        mat = sum(s["mat"] for s in S if inm(s["d"]) and s["ch"] == ch)
        for a, x, w in [(7, sal(lambda s: s["ch"] == ch), "売上"), (8, sum(s["q"] for s in S if inm(s["d"]) and s["ch"] == ch), "販売数"),
                        (21, mat, "理論材料費"), (22, F11 * mat / tm, "④按分"),
                        (33, sum(s["w"] for s in S if inm(s["d"]) and s["ch"] == ch), "廃棄数"),
                        (35, sum(s["wc"] for s in S if inm(s["d"]) and s["ch"] == ch), "廃棄原価")]:
            eq(cv, f"{c}{a}", x, f"チャネル分析 {ch} {w}")
    eq(cv, "D9", (mend - M).days + 1, "チャネル分析 自販機の稼働日数（暦日）")
    eq(cv, "B9", 1, "チャネル分析 実店舗の稼働日数（日報）")
    eq(cv, "F27", F17, "チャネル分析 推定営業利益の合計＝月次収支【C】")
    pv = R["出店場所分析"]
    fy_end = D(FY.year + 1, FY.month, FY.day) - dt.timedelta(days=1)
    for r, (pl, ch) in {7: ("公園", "キッチンカー"), 8: ("高校", "自販機")}.items():
        f = lambda s: FY <= s["d"] <= fy_end and s["ch"] == ch and s["pl"] == pl  # noqa: E731
        e_ = sum(s["net"] for s in S if f(s))
        f_ = sum(e["net"] for e in E if FY <= e["d"] <= fy_end and e["kind"] == "②販路手数料・出店料" and e["ch"] == ch and e["pl"] == pl)
        g_ = sum(s["pack"] for s in S if f(s))
        j_ = sum(s["mat"] for s in S if f(s))
        for col, x in (("D", 1), ("E", e_), ("F", f_), ("G", g_), ("H", e_ - f_ - g_), ("J", j_), ("K", e_ - f_ - g_ - j_)):
            eq(pv, f"{col}{r}", x, f"出店場所分析 {pl} {pv[f'{col}6'].value}")


def main():
    work = tempfile.mkdtemp(prefix="formula_check_")
    try:
        PF, BF = openpyxl.load_workbook(PRICING), openpyxl.load_workbook(BOOK)
        PV, BV = recalc([PRICING, BOOK], work)
        scan_errors(PV, "価格設定ブック")
        scan_errors(BV, "収支管理ブック")
        lint(PF, "価格設定ブック")
        lint(BF, "収支管理ブック", check_empty=False)  # 入力欄（空白）を参照する式が多数あるため空白参照は対象外
        # 途中で計算エラー値（#VALUE! など）に当たっても止めずに、NGとして記録して続ける
        info = None
        for step, fn in (("価格設定ブックの独立計算", lambda: check_pricing(PF, PV)),
                         ("ブック間の一致", lambda: info and check_book_vs_pricing(BV, info)),
                         ("収支管理ブックのテストデータ照合", lambda: blackbox_book(BOOK, work))):
            try:
                res = fn()
                if step.startswith("価格"):
                    info = res
            except Exception as e:  # noqa: BLE001
                ng(f"{step}を最後まで実行できません（上のエラーが原因の可能性）：{type(e).__name__} {e}")
    finally:
        shutil.rmtree(work, ignore_errors=True)
    n_f = sum(1 for wb in (PF, BF) for ws in wb for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith("="))
    if NG:
        print(f"検証NG：{len(NG)}件")
        print("\n".join("- " + x for x in NG[:200]))
        sys.exit(1)
    print(f"検証OK：式{n_f:,}個に計算エラー・参照ずれなし／独立計算との照合{COUNT['cells']:,}セルすべて一致")


if __name__ == "__main__":
    main()
