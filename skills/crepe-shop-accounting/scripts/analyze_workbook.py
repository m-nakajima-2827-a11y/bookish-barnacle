#!/usr/bin/env python3
"""入力済みの収支管理ブックを読み取り、月次収支・チャネル分析・年間推移・要注意ポイントを Markdown で出力する。

使い方:
    python analyze_workbook.py 入力済み.xlsx                 # 設定シートの表示月で集計
    python analyze_workbook.py 入力済み.xlsx --month 2027-05  # 対象月を指定（元のブックは書き換えない）

openpyxl で書いたブックや Googleスプレッドシートからダウンロードした .xlsx には計算結果が
保存されていないことがあるため、LibreOffice（soffice）があれば一時フォルダで再計算してから読み取ります。
"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import shutil
import subprocess
import sys
import tempfile

from openpyxl import load_workbook


def recalc(path, month):
    tmp = tempfile.mkdtemp(prefix="crepe_")
    src = os.path.join(tmp, "src.xlsx")
    shutil.copy(path, src)
    if month:
        wb = load_workbook(src)
        y, m = map(int, month.split("-"))
        wb["設定"]["B5"] = dt.date(y, m, 1)
        wb.save(src)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("警告: LibreOffice が見つからないため、保存済みの計算結果をそのまま読み取ります。", file=sys.stderr)
        return src
    out = os.path.join(tmp, "out")
    os.makedirs(out)
    subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", out, src],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=600)
    return os.path.join(out, "src.xlsx")


def isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def yen(v):
    return f"{v:,.0f}円" if isnum(v) else (v if isinstance(v, str) else "-")


def pct(v):
    return f"{v * 100:.1f}%" if isnum(v) else (v if isinstance(v, str) else "-")


def num(v):
    return f"{v:,.1f}" if isnum(v) and v != int(v) else (f"{v:,.0f}" if isnum(v) else (v or "-"))


def rows_by_label(ws, first, last_col):
    out = {}
    for r in range(first, ws.max_row + 1):
        label = ws.cell(row=r, column=1).value
        if isinstance(label, str) and label and not label.startswith("■"):
            out[label] = [ws.cell(row=r, column=c).value for c in range(2, last_col + 1)]
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("path")
    ap.add_argument("--month", help="YYYY-MM")
    a = ap.parse_args()
    wb = load_workbook(recalc(a.path, a.month), data_only=True)

    pl, ch, yr = wb["月次収支"], wb["チャネル分析"], wb["年間推移"]
    month, shop = pl["B3"].value, wb["設定"]["B3"].value
    chs = [pl.cell(row=5, column=c).value for c in range(2, 6)]
    P = rows_by_label(pl, 6, 9)  # B..I : 4ch, 合計, 比率, 目標, 判定
    out = [f"# 収支レポート：{shop}　{month:%Y年%m月}" if isinstance(month, dt.datetime) else "# 収支レポート", "",
           "> 金額は税抜。ブックの入力値から自動集計した結果です。チャネル別の推定粗利・推定営業利益は按分による参考値です。", ""]

    out += ["## 1. 月次収支", "", "| 項目 | " + " | ".join(chs) + " | 全体合計 | 対売上比率 | 目標比率 | 判定 |",
            "|---|" + "---:|" * 5 + "---:|:---:|:---:|"]
    for label, v in P.items():
        if label.startswith(("①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧", "【")):
            f = pct if "率" in label else yen
            out.append(f"| {label} | " + " | ".join(f(x) for x in v[:5]) + f" | {pct(v[5])} | {pct(v[6])} | {v[7] or '-'} |")
    for label in ("FL比率（④＋⑤＋⑤'）", "実質FL比率（③＋④＋⑤＋⑤'）"):
        if label in P:
            v = P[label]
            out.append(f"| {label} | - | - | - | - | - | {pct(v[5])} | {v[6]} | {v[7]} |")
    out += ["", "| 指標 | 値 |", "|---|---:|"]
    for label in ("損益分岐点売上（月）", "安全余裕率", "営業利益率の目標下限に必要な売上（月）", "目標営業利益（設定）に必要な売上（月）",
                  "原価差異（④実際 − 理論材料費）", "入力チェック（0なら正常）"):
        if label in P:
            v = P[label][4]
            out.append(f"| {label} | {pct(v) if '率' in label and '売上' not in label else yen(v)} |")

    C = rows_by_label(ch, 6, 7)
    out += ["", "## 2. チャネル分析", "", "| 項目 | " + " | ".join(chs) + " | 全体 |", "|---|" + "---:|" * 5]
    show = ["① 売上高（税抜）", "稼働日数", "1日あたり売上", "② 販路手数料・出店料率", "③ 専用包材・消耗品費率", "【A】販路別手取り額",
            "販路別手取り率", "目標手取り率", "判定", "1日あたり手取り額", "推定粗利（A−④按分）", "推定粗利率", "推定営業利益",
            "推定営業利益率", "1日あたり損益分岐点売上", "廃棄率（廃棄÷（販売＋廃棄））", "1時間あたり製造個数",
            "仕込み1時間あたり推定粗利", "人時粗利（推定粗利÷総労働時間）", "仕込み差異（月間の製造−販売−廃棄・個）"]
    for label in show:
        if label not in C:
            continue
        v = C[label][:5]
        f = pct if "率" in label else (num if ("日数" in label or "個数" in label or "差異" in label) else
                                       (lambda x: x or "-") if label == "判定" else yen)
        out.append(f"| {label} | " + " | ".join(str(f(x)) for x in v) + " |")

    # 要注意ポイント
    alerts = []
    for label, v in P.items():
        if len(v) > 7 and v[7] in ("要改善", "範囲外"):
            alerts.append(f"{label}：対売上比率 {pct(v[5])}（目標 {v[6]}）→ {v[7]}")
    if "判定" in C:
        for name, j, r, t in zip(chs, C["判定"], C["販路別手取り率"], C["目標手取り率"]):
            if j == "要改善":
                alerts.append(f"{name} の手取り率 {pct(r)} が目標 {pct(t)} を下回っています")
    if "推定営業利益" in C:
        for name, v in zip(chs, C["推定営業利益"]):
            if isnum(v) and v < 0:
                alerts.append(f"{name} の推定営業利益がマイナス（{yen(v)}）。按分前の推定粗利と直接経費を確認してください")
    w = C.get("廃棄率（廃棄÷（販売＋廃棄））")
    if w and isnum(w[2]) and isnum(w[5]) and w[2] > w[5]:
        alerts.append(f"自販機の廃棄率 {pct(w[2])} が目標上限 {pct(w[5])} を超えています")
    chk = P.get("入力チェック（0なら正常）")
    if chk and isnum(chk[4]) and abs(chk[4]) > 0.5:
        alerts.append(f"経費入力に収支へ計上されていない金額が {yen(chk[4])} あります（費目未登録・②③のチャネル未指定）")
    prd = wb["商品マスタ"]
    for r in range(4, prd.max_row + 1):
        n, j = prd.cell(row=r, column=1).value, prd.cell(row=r, column=16).value
        if n and j and j != "OK":
            alerts.append(f"商品『{n}』：{str(j).strip()}")
    out += ["", "## 3. 要注意ポイント（自動判定・目標値は設定シートの目安）", ""]
    out += [f"- {x}" for x in alerts] or ["- 自動判定で検出された項目はありません。"]

    out += ["", "## 4. 年間推移", "", "| 月 | ①売上高 | 【A】手取り | 【B】粗利 | 【C】営業利益 | C率 | 実質FL | 累計営業利益 |",
            "|---|---:|---:|---:|---:|---:|---:|---:|"]
    hdr = {yr.cell(row=5, column=c).value: c for c in range(1, yr.max_column + 1)}
    cum_key = next(k for k in hdr if isinstance(k, str) and k.startswith("累計"))
    for r in range(6, 18):
        s = yr.cell(row=r, column=hdr["①売上高"]).value
        if not isnum(s) or s == 0:
            continue
        g = lambda k: yr.cell(row=r, column=hdr[k]).value  # noqa: E731
        out.append(f"| {g('月'):%Y/%m} | {yen(s)} | {yen(g('【A】手取り'))} | {yen(g('【B】粗利'))} | {yen(g('【C】営業利益'))} | "
                   f"{pct(g('C率'))} | {pct(g('実質FL'))} | {yen(g(cum_key))} |")
    print("\n".join(out))


if __name__ == "__main__":
    main()
