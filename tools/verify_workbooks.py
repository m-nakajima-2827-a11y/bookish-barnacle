"""Excel計算式の検証スクリプト（ブックを更新するたびに必ず実行する）。

検査は3段階です。
  1. 静的検査：エラー値、存在しないシート・空セル・文字セルの参照、
     行内で数式の形が1つだけ違うセル、数式に直接書かれた数値（許可した定数以外）
  2. 独立検算：入力セルの値だけを読み、Python で計算をやり直して
     Excel（LibreOffice で再計算した値）と1セルずつ突き合わせる
  3. ブック間の整合：シミュレーターの食材原価・包材費が、メニュー価格設定ブックと一致するか

使い方: python3 tools/verify_workbooks.py   （誤りがあれば一覧を表示し、終了コード1）
※ 先に recalc（LibreOffice での再計算）を済ませたファイルに対して実行してください。
"""
import math
import re
import sys

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils import range_boundaries, get_column_letter as L, column_index_from_string as CI

MENU = "deliverables/くるっとドルチェ_メニュー価格設定.xlsx"
SIM = "deliverables/冷蔵クレープ自販機_収支シミュレーター_2拠点版.xlsx"

ERR = []
CHECKED = [0]


def err(msg):
    ERR.append(msg)


def close(a, b, tol=1e-6):
    if isinstance(a, str) or isinstance(b, str):
        return a == b
    if a is None or b is None:
        return a == b
    return abs(a - b) <= tol * max(1.0, abs(a), abs(b))


def chk(wv, sheet, ref, expected, label=""):
    CHECKED[0] += 1
    got = wv[sheet][ref].value
    if not close(got, expected):
        err(f"[独立検算] {sheet}!{ref} {label}: Excel={got!r} / 検算={expected!r}")


def num(ws, ref):
    """入力セルの値（数値）。単純な四則演算の数式は評価する。"""
    v = ws[ref].value
    if isinstance(v, str) and v.startswith("="):
        body = v[1:]
        if re.fullmatch(r"[0-9.+\-*/() ]+", body):
            return eval(body)  # 数字と演算子だけの式
        raise ValueError(f"{ws.title}!{ref} は入力セルではありません: {v}")
    return v


# ---------------------------------------------------------------- 1. 静的検査
ALLOWED_CONST = {"0", "1", "2", "12", "0.5"}


# 意図して形を変えているセル（独立検算で正しさを確認済み）
PATTERN_OK = {("店舗＋自販機の損益分岐", "B67")}


def static_check(path, allowed_extra):
    wb = load_workbook(path)
    wv = load_workbook(path, data_only=True)
    for ws in wb:
        sigs = {}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                cv = wv[ws.title][c.coordinate].value
                if isinstance(cv, str) and cv.startswith("#"):
                    err(f"[静的] {path}［{ws.title}!{c.coordinate}］エラー値 {cv}: {v}")
                if cv is None:
                    err(f"[静的] {path}［{ws.title}!{c.coordinate}］計算結果が空（未再計算の可能性）: {v}")
                toks = Tokenizer(v).items
                for t in toks:
                    if t.type == "OPERAND" and t.subtype == "RANGE":
                        s = t.value
                        sh, rng = (s.rsplit("!", 1) if "!" in s else (ws.title, s))
                        sh = sh.strip("'")
                        if sh not in wb.sheetnames:
                            err(f"[静的] {path}［{ws.title}!{c.coordinate}］存在しないシート参照 {sh}")
                            continue
                        try:
                            c1, r1, c2, r2 = range_boundaries(rng.replace("$", ""))
                        except ValueError:
                            continue
                        if c1 == c2 and r1 == r2:
                            tv = wb[sh].cell(row=r1, column=c1).value
                            if tv is None:
                                err(f"[静的] {path}［{ws.title}!{c.coordinate}］空セル参照 {sh}!{L(c1)}{r1}: {v}")
                            elif isinstance(tv, str) and not tv.startswith("=") and "\"" not in v:
                                err(f"[静的] {path}［{ws.title}!{c.coordinate}］文字セルを計算に使用 {sh}!{L(c1)}{r1}={tv[:15]}: {v}")
                    if t.type == "OPERAND" and t.subtype == "NUMBER":
                        if t.value not in ALLOWED_CONST and (ws.title, c.coordinate) not in allowed_extra:
                            err(f"[静的] {path}［{ws.title}!{c.coordinate}］数式に数値 {t.value} が直接書かれています（入力セルにすべき）: {v}")

                def rel(m):
                    ca, col, ra, rw = re.match(r"(\$?)([A-Z]{1,3})(\$?)(\d+)", m.group(0)).groups()
                    return (col if ca else f"C[{CI(col) - c.column}]") + (rw if ra else f"R[{int(rw) - c.row}]")
                sigs.setdefault(c.row, []).append((c.column, re.sub(r"\$?[A-Z]{1,3}\$?\d+(?![\d(])", rel, v)))
        for r, lst in sigs.items():
            lst.sort()
            for i in range(1, len(lst) - 1):
                (a, sa), (b, sb), (d, sd) = lst[i - 1], lst[i], lst[i + 1]
                if b - a == 1 and d - b == 1 and sa == sd and sb != sa:
                    err(f"[静的] {path}［{ws.title}!{L(b)}{r}］行内で数式の形が両隣と違います")
        # 列方向：表の中で同じ列の数式の形がそろっているか（上下が同じで自分だけ違う）
        cols = {}
        for r, lst in sigs.items():
            for col, sg in lst:
                cols.setdefault(col, []).append((r, sg))
        for col, lst in cols.items():
            lst.sort()
            for i in range(1, len(lst) - 1):
                (a, sa), (b, sb), (d, sd) = lst[i - 1], lst[i], lst[i + 1]
                if b - a == 1 and d - b == 1 and sa == sd and sb != sa and (ws.title, f"{L(col)}{b}") not in PATTERN_OK:
                    err(f"[静的] {path}［{ws.title}!{L(col)}{b}］列内で数式の形が上下と違います")


# 意図して数式に書いている定数（検算で正しさを確認済みのもの）
MENU_ALLOWED = {("仕入単価", "B28")} | {("生地・ソースの配合", x) for x in ("B60", "B61")} \
    | {("仕入単価", x) for x in ("B40", "B41")} \
    | {("メニュー原価と価格", f"AA{r}") for r in range(6, 30)} | {("メニュー原価と価格", f"AD{r}") for r in range(6, 30)} \
    | {("計算方法", "C25")}
SIM_ALLOWED = {("前提条件", "B8")} \
    | {("販売数の目標案", f"{c}{r}") for c in "BC" for r in (14, 21, 28)}


# ---------------------------------------------------------------- 2-a. メニュー価格設定の独立検算
def find_row(ws, label, col=1, start=1, exact=True):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(row=r, column=col).value
        if isinstance(v, str) and ((v == label) if exact else v.startswith(label)):
            return r
    raise KeyError(f"{ws.title} に「{label}」の行がありません")


def verify_menu():
    wb = load_workbook(MENU)
    wv = load_workbook(MENU, data_only=True)
    S = wb["仕入単価"]
    g = lambda lab: num(S, f"B{find_row(S, lab, exact=False)}")
    ship, order = g("送料（1回あたり）"), g("1回あたりの業者発注額")
    shiprate = ship / order if order else 0
    chk(wv, "仕入単価", f"B{find_row(S, '送料率', exact=False)}", shiprate, "送料率")
    bag, pack, seal = g("クレープ包装紙"), g("デリバリー・自販機用クレープパック"), g("成分表示ラベル")
    packaging = bag + pack + seal
    chk(wv, "仕入単価", f"B{find_row(S, '包材費合計', exact=False)}", packaging, "包材費合計")
    cap, maxp, tax = g("原価率の上限"), g("価格の上限"), g("消費税率")
    basis = S[f"B{find_row(S, '原価率の基準', exact=False)}"].value
    if basis not in ("税抜", "税込"):
        err(f"[入力] 仕入単価 原価率の基準が「税抜」「税込」以外です: {basis!r}")
    fee, waste = g("決済手数料"), g("撤収率")
    lease, loc, sdays = g("自販機リース料"), g("月の電気代・場所代"), g("店舗の月間営業日数")
    hi = g("「案が高め」と判定する差額")
    egg_w, ban_w, ban_r = g("卵1個あたりの正味重量"), g("バナナ1本の重量"), g("バナナの可食部率")
    pb = 1.0 if basis == "税込" else 1 / (1 + tax)

    unit = {}
    r = 5
    while S[f"A{r}"].value:
        name = S[f"A{r}"].value
        q = S[f"B{r}"].value
        if name == "バナナ":
            q_exp = 3 * ban_w * ban_r
            chk(wv, "仕入単価", f"B{r}", q_exp, "バナナの可食部量")
            q = q_exp
        price = num(S, f"D{r}")
        e = price / q if q else 0
        chk(wv, "仕入単価", f"E{r}", e, name)
        i = e * (1 + (shiprate if S[f"H{r}"].value == "業者" else 0))
        chk(wv, "仕入単価", f"I{r}", i, name + " 送料込み")
        unit[name] = i
        r += 1
    unit["卵g"] = unit["卵"] / egg_w

    def item_cost(label):
        base = re.split(r"[（(]", label)[0]
        if base == "卵":
            return unit["卵g"]
        if base == "水":
            return 0.0
        for k in unit:
            if k == label or re.split(r"[（(]", k)[0] == base:
                return unit[k]
        raise KeyError(label)

    R = wb["生地・ソースの配合"]
    comp = {}
    r = 1
    while r <= R.max_row:
        h = R[f"A{r}"].value
        if isinstance(h, str) and h.startswith("■"):
            blk = re.sub(r"[（(].*", "", h[1:].strip())
            rr = r + 2
            tot_qty = tot_amt = 0.0
            while R[f"A{rr}"].value != "合計":
                lab = R[f"A{rr}"].value
                qv = R[f"B{rr}"].value
                qty = num(R, f"B{rr}") if not (isinstance(qv, str) and "SUM" in qv) else None
                d = item_cost(lab)
                chk(wv, R.title, f"D{rr}", d, f"{blk}・{lab} の単価（参照先の材料が正しいか）")
                chk(wv, R.title, f"E{rr}", qty * d, f"{blk}・{lab} の金額")
                tot_qty += qty
                tot_amt += qty * d
                rr += 1
            chk(wv, R.title, f"E{rr}", tot_amt, f"{blk} 合計")
            yr = rr + 1
            yv = R[f"B{yr}"].value
            y = tot_qty if (isinstance(yv, str) and yv.startswith("=")) else yv
            if isinstance(yv, str) and yv.startswith("="):
                chk(wv, R.title, f"B{yr}", tot_qty, f"{blk} 仕上がり重量")
            chk(wv, R.title, f"E{yr + 1}", tot_amt / y if y else 0, f"{blk} 1単位あたりの原価")
            comp[blk] = tot_amt / y if y else 0
            r = yr + 1
        r += 1

    M = wb["メニュー原価と価格"]
    hdr = {}
    for c in range(1, M.max_column + 1):
        v = M.cell(row=4, column=c).value
        if isinstance(v, str):
            hdr[v.split("\n")[0]] = c
    rcol = hdr["食材原価（送料込み）"]
    comps = [(n, c) for n, c in hdr.items() if 3 <= c < rcol]
    cu = {}
    for n, c in comps:
        exp = comp[n] if n in comp else item_cost(n)
        chk(wv, M.title, f"{L(c)}5", exp, f"{n} の単価（参照先が正しいか）")
        cu[c] = exp
    col = lambda name: L(hdr[name])
    fix_row = find_row(M, "自販機が負担する固定費", exact=False)
    first = 6
    base_T = None
    W = []
    r = first
    while M[f"A{r}"].value and not str(M[f"A{r}"].value).startswith("※"):
        name = M[f"A{r}"].value
        Rv = sum(num(M, f"{L(c)}{r}") * cu[c] for _, c in comps)
        T = Rv + packaging
        U = num(M, f"{col('販売価格案（税込）')}{r}")
        if r == first:
            base_T, base_U = T, U
            FIX = base_U / (1 + tax) - base_U * fee - base_T / (1 - waste)
        V = T / (U * pb) if U else 0
        Wv = U / (1 + tax) - T - U * fee - T * waste / (1 - waste)
        Z = (T / (1 - waste) + FIX) / (1 / (1 + tax) - fee)
        AA = math.ceil(round(Z, 2) / 50 - 1e-12) * 50
        AB = U - AA
        AC = "希望上限超え" if U > maxp else ("案が低い（要検討）" if AB < 0 else ("案が高め" if AB >= hi else "適正"))
        AD = math.ceil(round(T / cap / pb, 2) / 10 - 1e-12) * 10
        for h, e in [("食材原価（送料込み）", Rv), ("包材費", packaging), ("原価合計", T),
                     ("原価率（包材込み・税抜価格比）", V), ("1個あたりの利益（固定費負担前）", Wv),
                     ("固定費の負担（1個あたり）", FIX), ("固定費負担後の利益", Wv - FIX), ("適正価格（理論）", Z),
                     ("適正価格（50円単位）", AA), ("販売価格案−適正価格", AB), ("判定", AC),
                     ("原価率35%に収まる価格（税込・参考）", AD)]:
            chk(wv, M.title, f"{col(h)}{r}", e, f"{name}・{h}")
        if r < first + 10:
            W.append(Wv)
        r += 1
    chk(wv, M.title, f"B{fix_row}", FIX, "自販機が負担する固定費（1個あたり）")
    fixed = lease + loc
    chk(wv, M.title, f"B{fix_row + 1}", fixed, "月の固定費")
    sp = num(M, f"B{fix_row + 2}")
    sr = num(M, f"B{fix_row + 3}")
    sprofit = sp / (1 + tax) - sp * pb * sr
    chk(wv, M.title, f"B{fix_row + 4}", sprofit, "店頭販売1個あたりの利益")
    avgW = sum(W) / len(W)
    th = find_row(M, "自販機の月販売数（2拠点）")
    for rr in range(th + 1, th + 5):
        av = M[f"A{rr}"].value
        vol = math.ceil(fixed / avgW - 1e-12) if isinstance(av, str) else av
        if isinstance(av, str):
            chk(wv, M.title, f"A{rr}", vol, "損益分岐の販売数")
        F = vol * avgW
        C = max(0, fixed - F)
        D = C / sprofit
        for cc, e in [("B", min(fixed, F)), ("C", C), ("D", D), ("E", D / sdays), ("F", F), ("G", F - fixed)]:
            chk(wv, M.title, f"{cc}{rr}", e, f"リース分担（{vol}個）")
    avg_food = sum(num_safe for num_safe in [wv[M.title][f"{col('食材原価（送料込み）')}{x}"].value for x in range(first, first + 10)]) / 10
    return {"avg_food": avg_food, "packaging": packaging, "tax": tax, "fee": fee, "waste": waste, "basis": basis}


# ---------------------------------------------------------------- 2-b. 収支シミュレーターの独立検算
def verify_sim(menu):
    wb = load_workbook(SIM)
    wv = load_workbook(SIM, data_only=True)
    P = wb["前提条件"]
    n = lambda ref: num(P, ref)
    price_store, tax, food, pack = n("B5"), n("B6"), n("B7"), n("B8")
    cl, fr, w, share, init, srate = n("B9"), n("B10"), n("B11"), n("B12"), n("B13"), n("B16")
    basis = P["B29"].value
    if basis not in ("税抜", "税込"):
        err(f"[入力] 前提条件!B29 原価率の基準が「税抜」「税込」以外です: {basis!r}")
    pb = 1.0 if basis == "税込" else 1 / (1 + tax)
    chk(wv, "前提条件", "B14", food, "原価")
    # 計算方法シートの原価率（参考）
    Cm = wb["計算方法"]
    rr_ = find_row(Cm, "原価率（参考）")
    chk(wv, "計算方法", f"C{rr_}", (food + pack) / (n("B18") * pb), "計算方法の原価率")
    chk(wv, "前提条件", "B15", price_store / (1 + tax), "店頭税抜価格")
    site = {}
    for c in "BC":
        site[c] = dict(price=n(f"{c}18"), daily=n(f"{c}19"), days=n(f"{c}20"), elec=n(f"{c}21"), lease=n(f"{c}22"),
                       refills=n(f"{c}23"), hrs=n(f"{c}24"), capa=n(f"{c}25"), fill=n(f"{c}26"), now=n(f"{c}27"))
    # ブック間の整合
    if not close(food, menu["avg_food"], 1e-4):
        err(f"[ブック間] 前提条件!B7 食材原価 {food} ≠ メニュー価格設定の10品平均 {menu['avg_food']:.4f}")
    if not close(pack, menu["packaging"], 1e-9):
        err(f"[ブック間] 前提条件!B8 包材費 {pack} ≠ メニュー価格設定の包材費 {menu['packaging']}")
    for k, v in (("tax", tax), ("waste", w), ("basis", basis)):
        if not close(v, menu[k]):
            err(f"[ブック間] {k} がブック間で不一致: シミュレーター={v} / メニュー={menu[k]}")
    if not close(cl * fr, menu["fee"]):
        err(f"[ブック間] 決済手数料率 {cl}×{fr}={cl*fr} ≠ メニュー価格設定 {menu['fee']}")

    Rn = "収支（拠点別）"
    waste_u = (food + pack - share * (price_store / (1 + tax))) * w / (1 - w)
    res = {}
    for c in "BC":
        s = site[c]
        net = s["price"] / (1 + tax)
        feeu = s["price"] * cl * fr
        u11 = net - food - pack - feeu
        u13 = u11 - waste_u
        m16 = s["daily"] * s["days"]
        m17 = m16 / (1 - w)
        m20 = m16 * u13
        m23 = m20 - s["elec"] - s["lease"]
        hrs = s["refills"] * s["hrs"]
        res[c] = dict(u13=u13, m16=m16, m17=m17, m20=m20, m23=m23, hrs=hrs, fixed=s["elec"] + s["lease"])
        for ref, e in [(6, s["price"]), (7, net), (8, food), (9, pack), (10, feeu), (11, u11), (12, waste_u), (13, u13),
                       (16, m16), (17, m17), (18, m17 - m16), (19, m16 * s["price"]), (20, m20), (21, s["elec"]),
                       (22, s["lease"]), (23, m23), (24, m23 * 12), (27, res[c]["fixed"] / u13),
                       (28, res[c]["fixed"] / u13 / s["days"]), (29, hrs), (30, m23 / hrs)]:
            chk(wv, Rn, f"{c}{ref}", e, f"{c}列 {ref}行")
    for ref, key in [(16, "m16"), (17, "m17"), (20, "m20"), (23, "m23"), (29, "hrs")]:
        chk(wv, Rn, f"D{ref}", res["B"][key] + res["C"][key], f"合計 {ref}行")
    D23 = res["B"]["m23"] + res["C"]["m23"]
    D21 = site["B"]["elec"] + site["C"]["elec"]
    D22 = site["B"]["lease"] + site["C"]["lease"]
    D17 = res["B"]["m17"] + res["C"]["m17"]
    chk(wv, Rn, "D30", D23 / res["B"]["hrs"] if False else D23 / (res["B"]["hrs"] + res["C"]["hrs"]), "合計 補充1時間あたり")
    sp_profit = price_store / (1 + tax) - price_store * pb * srate

    B = wb["店舗＋自販機の損益分岐"]
    bn = lambda ref: num(B, ref)
    wd, wdh, we, weh = bn("B75"), bn("C75"), bn("B76"), bn("C76")
    sdays = wd + we
    hours = wd * wdh + we * weh
    chk(wv, B.title, "B77", sdays, "月の営業日数")
    chk(wv, B.title, "D77", hours, "月の営業時間")
    for c in "BC":
        short = max(0, res[c]["fixed"] - res[c]["m20"])
        chk(wv, Rn, f"{c}36", short, "店頭で補う額")
        chk(wv, Rn, f"{c}37", sp_profit, "店頭販売1個あたりの利益")
        chk(wv, Rn, f"{c}38", short / sp_profit, "店頭で必要な数")
        chk(wv, Rn, f"{c}39", short / sp_profit / sdays, "店頭で必要な数（1日）")

    # 価格比較
    for r in range(5, 11):
        A = num(wb["価格比較"], f"A{r}")
        u = A / (1 + tax) - food - pack - A * cl * fr - waste_u
        chk(wv, "価格比較", f"B{r}", u, f"{A}円の1個利益")
        chk(wv, "価格比較", f"C{r}", res["B"]["m16"] * u - res["B"]["fixed"], f"{A}円 店舗前")
        chk(wv, "価格比較", f"D{r}", res["C"]["m16"] * u - res["C"]["fixed"], f"{A}円 高校")
        chk(wv, "価格比較", f"E{r}", res["B"]["u13"] / u - 1, f"{A}円 必要な販売増")
    # 販売数別
    for r in range(5, 13):
        A = num(wb["販売数別"], f"A{r}")
        b = A * site["B"]["days"] * res["B"]["u13"] - res["B"]["fixed"]
        c_ = A * site["C"]["days"] * res["C"]["u13"] - res["C"]["fixed"]
        chk(wv, "販売数別", f"B{r}", b, f"1日{A}個 店舗前")
        chk(wv, "販売数別", f"C{r}", c_, f"1日{A}個 高校")
        chk(wv, "販売数別", f"D{r}", b + c_, f"1日{A}個 合計")
    # 販売数の目標案
    G = wb["販売数の目標案"]
    for base in (9, 16, 23):
        tB, tC = num(G, f"B{base + 1}"), num(G, f"C{base + 1}")
        need = {}
        for c, t in (("B", tB), ("C", tC)):
            need[c] = math.ceil((res[c]["fixed"] + t) / res[c]["u13"] - 1e-9)
            chk(wv, G.title, f"{c}{base + 2}", need[c], "必要な月の販売数")
            daily = need[c] / site[c]["days"]
            chk(wv, G.title, f"{c}{base + 3}", daily, "1日の販売数")
            chk(wv, G.title, f"{c}{base + 4}", need[c] / site[c]["now"], "現在の見込みとの比")
            chk(wv, G.title, f"{c}{base + 5}", min(site[c]["capa"], max(10, math.ceil(daily * site[c]["fill"] - 1e-9))), "補充量の目安")
        chk(wv, G.title, f"D{base + 2}", need["B"] + need["C"], "合計")
        chk(wv, G.title, f"D{base + 4}", (need["B"] + need["C"]) / (site["B"]["now"] + site["C"]["now"]), "合計の比")

    # 店舗＋自販機の損益分岐
    crepes = [num(B, f"H{r}") for r in range(5, 21)]
    drinks = [num(B, f"H{r}") for r in range(23, 29)]
    cp = sum(crepes) / len(crepes)
    dp = sum(drinks) / len(drinks)
    sd_in, sn, dn = sdays, bn("B6"), bn("B7")
    drate = bn("B11")
    exp_ = sum(bn(f"B{r}") for r in range(12, 17))
    u19 = cp / (1 + tax) - cp * pb * srate
    u20 = dp / (1 + tax) - dp * pb * drate
    u21 = u19 + (dn / sn) * u20
    for ref, e in [("B5", sd_in), ("B8", cp), ("B9", srate), ("B10", dp), ("B19", u19), ("B20", u20), ("B21", u21),
                   ("B22", sd_in * (sn * cp + dn * dp)), ("B23", sd_in * sn * u21), ("B24", exp_),
                   ("B25", sd_in * sn * u21 - exp_), ("B26", D23), ("B27", sd_in * sn * u21 - exp_ + D23),
                   ("B30", res["B"]["u13"]), ("B31", D21 + D22), ("B32", site["B"]["days"] + site["C"]["days"]),
                   ("B78", sd_in * sn / hours), ("B79", (sd_in * sn * u21 - exp_) / hours)]:
        chk(wv, B.title, ref, e, ref)
    tgt = bn("B33")
    need_all = exp_ + D21 + D22 + tgt
    vdays = site["B"]["days"] + site["C"]["days"]
    for r in range(37, 43):
        a = bn(f"A{r}")
        x = max(0, (need_all - sd_in * a * u21) / (res["B"]["u13"] * vdays))
        chk(wv, B.title, f"B{r}", x, f"店舗{a}個のとき自販機1台1日")
        chk(wv, B.title, f"C{r}", x * vdays, "月の合計")
        lim = site["B"]["capa"] / site["B"]["fill"]
        chk(wv, B.title, f"D{r}", "店舗だけで達成" if x == 0 else ("収納数を超える" if x > lim else "補充で対応可"), "判定")
    for r in range(46, 51):
        a = bn(f"A{r}")
        x = max(0, (need_all - a * vdays * res["B"]["u13"]) / (sd_in * u21))
        chk(wv, B.title, f"B{r}", x, f"自販機{a}個のとき店舗1日")
        chk(wv, B.title, f"C{r}", x * sd_in, "月の合計")
    for r in range(54, 58):
        a = bn(f"A{r}")
        chk(wv, B.title, f"B{r}", (exp_ + tgt) / (a * u21), f"営業{a}日 店舗だけ")
        chk(wv, B.title, f"C{r}", max(0, (exp_ + tgt - D23) / (a * u21)), f"営業{a}日 自販機と合わせて")
    now_v = site["B"]["now"] * res["B"]["u13"] + site["C"]["now"] * res["C"]["u13"] - D21 - D22
    stage = {}
    for r, v in ((66, D23), (67, now_v), (68, D23), (69, D23)):
        e = max(0, (exp_ + bn(f"E{r}") - v) / (sd_in * u21))
        stage[r] = e
        chk(wv, B.title, f"B{r}", e, f"段階{r - 65}")
        chk(wv, B.title, f"C{r}", e / sn, f"段階{r - 65} 比")

    # 12か月計画
    T = wb["12か月計画"]
    tot = dict(r7=0, r10=0, r11=0, r12=0, r19=0, r20=0, r14=0, w=0, d=0)
    cum = cum2 = 0
    for i in range(12):
        c = L(2 + i)
        t = lambda rr: num(T, f"{c}{rr}")
        r7 = t(5) * t(6) * res["B"]["u13"] - site["B"]["elec"] - site["B"]["lease"]
        r10 = t(8) * t(9) * res["C"]["u13"] - site["C"]["elec"] - site["C"]["lease"]
        r11 = init if i == 0 else t(11)
        if i == 0:
            chk(wv, T.title, f"{c}11", init, "初期準備費")
        r12 = r7 + r10 - r11
        cum += r12
        r19 = t(17) * t(18) * u21 - exp_
        r20 = r12 + r19
        cum2 += r20
        for rr, e in ((7, r7), (10, r10), (12, r12), (13, cum), (14, t(5) * t(6) + t(8) * t(9)), (19, r19), (20, r20),
                      (21, cum2), (22, (exp_ - r12) / (t(18) * u21))):
            chk(wv, T.title, f"{c}{rr}", e, f"{c}列 {rr}行")
        for k, e in (("r7", r7), ("r10", r10), ("r11", r11), ("r12", r12), ("r19", r19), ("r20", r20), ("r14", t(5) * t(6) + t(8) * t(9))):
            tot[k] += e
        tot["w"] += t(17) * t(18)
        tot["d"] += t(18)
        if r20 < -1e-6:
            err(f"[計画] 12か月計画 {c}列：全体の月の損益がマイナス（{r20:,.0f}円）。店舗の計画数を見直してください")
    for rr, k in ((7, "r7"), (10, "r10"), (11, "r11"), (12, "r12"), (14, "r14"), (19, "r19"), (20, "r20")):
        chk(wv, T.title, f"N{rr}", tot[k], f"合計 {rr}行")
    chk(wv, T.title, "B15", cum, "自販機の累計")
    chk(wv, T.title, "B23", cum2, "全体の累計")

    # 全体サマリー
    Sm = "全体サマリー"
    wavg = tot["w"] / tot["d"]
    davg = tot["d"] / 12
    cols = {"B": (sn, sd_in, site["B"]["now"] + site["C"]["now"], now_v),
            "C": (sn, sd_in, res["B"]["m16"] + res["C"]["m16"], D23),
            "D": (wavg, davg, tot["r14"] / 12, (tot["r7"] + tot["r10"]) / 12)}
    for c, (pd, dd, vol, vp) in cols.items():
        sales = dd * pd * (cp + (dn / sn) * dp)
        prof = dd * pd * u21
        hrs_c = hours / sdays * dd
        for rr, e in ((5, pd), (6, dd), (7, sales), (8, prof), (9, exp_), (10, prof - exp_), (11, vol), (12, vp),
                      (13, prof - exp_ + vp), (15, hrs_c), (16, pd * dd / hrs_c)):
            chk(wv, Sm, f"{c}{rr}", e, f"{c}列 {rr}行")
    chk(wv, Sm, "B14", (sn * sd_in * u21 - exp_ + now_v) * 12, "今 年間")
    chk(wv, Sm, "C14", (sn * sd_in * u21 - exp_ + D23) * 12, "計画 年間")
    chk(wv, Sm, "D14", tot["r20"], "12か月計画 年間")
    if not close((cols["D"][1] * cols["D"][0] * u21 - exp_ + cols["D"][3]) * 12, tot["r20"] + tot["r11"]):
        err("[整合] 全体サマリーの月平均×12 と 12か月計画の年間合計が一致しません")
    for k, r in enumerate((66, 67, 68, 69)):
        chk(wv, Sm, f"B{20 + k}", stage[r], "段階の店舗数")
        chk(wv, Sm, f"C{20 + k}", bn(f"E{r}"), "段階の目標利益")
        chk(wv, Sm, f"D{20 + k}", stage[r] / sn, "段階の比")
    chk(wv, Sm, "B27", D23 - now_v, "自販機を目標まで")
    chk(wv, Sm, "B28", sd_in * u21, "店舗1日1個")
    chk(wv, Sm, "B29", (num(wb[Sm], "B32") - num(wb[Sm], "B33")) * D17, "パック見直し")
    chk(wv, Sm, "B30", wd * (sn * sd_in / hours) * u21, "平日1時間延長")


if __name__ == "__main__":
    static_check(MENU, MENU_ALLOWED)
    static_check(SIM, SIM_ALLOWED)
    m = verify_menu()
    verify_sim(m)
    print(f"独立検算したセル: {CHECKED[0]}")
    if ERR:
        print(f"誤り・要確認: {len(ERR)}件")
        print("\n".join(ERR))
        sys.exit(1)
    print("検証OK：静的検査・独立検算・ブック間の整合に誤りはありません")
