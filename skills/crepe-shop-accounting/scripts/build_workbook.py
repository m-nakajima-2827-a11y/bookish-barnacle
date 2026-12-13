#!/usr/bin/env python3
"""クレープ店 収支管理ワークブック（Excel / Googleスプレッドシート対応）を生成する。

収支構造（月次収支シート）:
  ① チャネル別売上高                     … 実店舗／キッチンカー／自販機／Uber Eats
  ② 販路手数料・出店料（チャネル別）     … 目安 9〜12%
  ③ 専用包材・消耗品費（チャネル別）     … 目安 5〜7%
  【A】販路別手取り額 ＝ ①−②−③          … 目安 81〜86%（手取り率目標：店舗93/KC80/自販機82/Uber58%）
  ④ 仕込み材料費（一括）＝月初在庫＋食材仕入−月末在庫＋仕込み人件費 … 目安 26〜30%
  【B】事業全体の粗利 ＝ A−④              … 目安 51〜60%
  ⑤ 現場稼働・店舗人件費（仕込み除く）    … 目安 22〜26%
  ⑥ 店舗家賃・車両・機材費（減価償却含む）… 目安 10〜15%
  ⑦ 水道光熱費・通信費                     … 目安 5〜8%
  ⑧ 広告宣伝費・雑費                       … 目安 2〜5%
  【C】営業利益 ＝ B−（⑤〜⑧）              … 目安 10〜18%
  参考：FL比率（④＋⑤）45〜53%、実質FL比率（③＋④＋⑤）50〜55%
目標値はすべて設定シートで変更できます。

使い方:
    python build_workbook.py --out crepe_accounting.xlsx
    python build_workbook.py --out crepe_sample.xlsx --sample      # 架空のサンプルデータ入り
    python build_workbook.py --out x.xlsx --shop "〇〇クレープ" --fy-start 2027-04-01
"""
from __future__ import annotations

import argparse
import datetime as dt
import random

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# 基本定義
# ---------------------------------------------------------------------------
CHANNELS = ["実店舗", "キッチンカー", "自販機", "Uber Eats"]
CH_TAKE = [0.93, 0.80, 0.82, 0.58]  # 目標手取り率
CH_DAYS = ["日報", "日報", "暦日", "日報"]
CH_MEMO = ["店頭販売（イートイン・テイクアウト）", "移動販売・イベント出店", "店舗設置型冷蔵自販機", "デリバリー"]
COMMON = "共通"
IDX_STORE, IDX_KC, IDX_VM, IDX_DL = 0, 1, 2, 3

K2, K3, K4 = "②販路手数料・出店料", "③専用包材・消耗品費", "④仕込み材料費"
K4L, K5 = "④仕込み人件費", "⑤現場人件費"
K6, K7, K8 = "⑥家賃・車両・機材費", "⑦水道光熱費・通信費", "⑧広告宣伝費・雑費"
KINDS = [K2, K3, K4, K4L, K5, K6, K7, K8]
SGA = [K5, K6, K7, K8]  # 販管費

# 費目マスタ（費目, 収支区分, 固変, 既定税率, 説明）
EXPENSE_ITEMS = [
    ("決済手数料", K2, "変動", 0.0, "実店舗・キッチンカーのキャッシュレス決済手数料"),
    ("出店料", K2, "変動", 0.10, "キッチンカーの出店料（売上歩合・定額）。出店場所列も入力"),
    ("自販機設置場所代（歩合）", K2, "変動", 0.10, "自販機の設置場所への売上歩合。設置場所列も入力"),
    ("自販機設置場所代（定額）", K2, "固定", 0.10, "自販機の設置場所への月額場所代"),
    ("デリバリー手数料", K2, "変動", 0.10, "Uber Eats等のサービス手数料（月次明細の手数料合計）"),
    ("包材・消耗品", K3, "変動", 0.10, "巻紙・カップ・スプーン・保冷剤・持ち帰り袋"),
    ("自販機用容器・ラベル", K3, "変動", 0.10, "自販機専用の容器・ラベル・個包装"),
    ("デリバリー専用包材", K3, "変動", 0.10, "デリバリー用の密閉容器・封緘シール・袋"),
    ("食材仕入", K4, "変動", 0.08, "生地・生クリーム・季節のフルーツ・チョコソース等（店舗で一括仕込み）"),
    ("冷凍・冷蔵加工費", K4, "変動", 0.10, "自販機用クレープの冷凍・冷蔵加工の外注費など"),
    ("現場人件費", K5, "固定", 0.0, "実店舗・キッチンカーの販売・接客の人件費（仕込み時間は除く）"),
    ("法定福利費", K5, "固定", 0.0, "社会保険料の会社負担など"),
    ("仕込み人件費", K4L, "固定", 0.0, "一括仕込み・自販機用製造・補充の人件費（④仕込み材料費に含めて集計）"),
    ("店舗家賃", K6, "固定", 0.10, "店舗家賃・共益費"),
    ("キッチンカー維持費", K6, "固定", 0.10, "車検・整備・車両保険・タイヤ等"),
    ("燃料費", K6, "変動", 0.10, "キッチンカーのガソリン・発電機燃料・ガスボンベ"),
    ("駐車場代", K6, "固定", 0.10, "キッチンカーの保管駐車場"),
    ("自販機リース料", K6, "固定", 0.10, "自販機のリース・レンタル料（購入した場合は設備シートへ）"),
    ("機材リース・修繕", K6, "固定", 0.10, "厨房機器のリース・修理"),
    ("水道光熱費", K7, "固定", 0.10, "店舗の電気・ガス・水道"),
    ("自販機電気代", K7, "固定", 0.10, "自販機の電気代（設置先へ支払う場合を含む）"),
    ("通信費", K7, "固定", 0.10, "電話・ネット・POS・決済端末の月額"),
    ("広告宣伝費", K8, "固定", 0.10, "SNS広告・チラシ・のぼり・ノベルティ"),
    ("衛生消耗品", K8, "変動", 0.10, "手袋・洗剤・ペーパー等"),
    ("保険料", K8, "固定", 0.0, "火災保険・PL保険"),
    ("営業許可・衛生費", K8, "固定", 0.0, "営業許可・検便・害虫駆除等"),
    ("支払報酬", K8, "固定", 0.10, "税理士等への報酬"),
    ("雑費", K8, "固定", 0.10, "上記に当てはまらない少額経費"),
]

# 目標（キー, 指標名, 下限, 上限, 判定方法, メモ）
TARGETS = [
    ("fee", "② 販路手数料・出店料", 0.09, 0.12, "上限以下", ""),
    ("pack", "③ 専用包材・消耗品費", 0.05, 0.07, "上限以下", ""),
    ("take", "【A】販路別手取り額", 0.81, 0.86, "下限以上", ""),
    ("food", "④ 仕込み材料費", 0.26, 0.30, "上限以下", "仕込み人件費を含む"),
    ("gross", "【B】事業全体の粗利", 0.51, 0.60, "下限以上", ""),
    ("labor", "⑤ 現場稼働・店舗人件費", 0.22, 0.26, "上限以下", "仕込み時間を除く"),
    ("rent", "⑥ 店舗家賃・車両・機材費", 0.10, 0.15, "上限以下", ""),
    ("util", "⑦ 水道光熱費・通信費", 0.05, 0.08, "上限以下", ""),
    ("ad", "⑧ 広告宣伝費・雑費", 0.02, 0.05, "上限以下", ""),
    ("op", "【C】営業利益", 0.10, 0.18, "下限以上", ""),
    ("fl", "FL比率（④＋⑤）", 0.45, 0.53, "上限以下", "一般的な飲食店（60%前後）より低い水準"),
    ("real_fl", "実質FL比率（③＋④＋⑤）", 0.50, 0.55, "上限以下", "包材込み"),
    ("waste_vm", "自販機 廃棄率", 0.0, 0.05, "上限以下", "廃棄数÷（販売数＋廃棄数）"),
    ("markup", "Uber Eats 価格の上乗せ率", 0.20, 0.30, "範囲内", "店頭・キッチンカー価格に対する上乗せ"),
]
SET_CH_ROW0 = 13  # チャネル表（13〜16）、共通=17
T_ROW0 = 21       # 目標表の先頭行
T_ROW = {k: T_ROW0 + i for i, (k, *_r) in enumerate(TARGETS)}
SET_SHOP, SET_FY, SET_MONTH, SET_TAX_STD, SET_TAX_RED, SET_DLFEE, SET_TARGET = (
    "$B$3", "$B$4", "$B$5", "$B$6", "$B$7", "$B$8", "$B$9")

N_MATERIAL, N_RECIPE, N_PRODUCT, N_EXM, N_EQUIP = 200, 800, 150, 50, 50
N_DAILY, N_SALES, N_EXPENSE, N_STOCK, N_PLACE = 1500, 4000, 2000, 120, 50

S_GUIDE, S_SET = "使い方", "設定"
S_PL, S_CH, S_PLACE, S_YR, S_SIM = "月次収支", "チャネル分析", "出店場所分析", "年間推移", "シミュレーション"
S_DAY, S_SAL, S_EXP, S_STK = "稼働日報", "売上入力", "経費入力", "棚卸"
S_MAT, S_REC, S_PRD, S_EXM, S_EQP = "材料マスタ", "レシピ", "商品マスタ", "費目マスタ", "設備"

FONT = "Meiryo"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
F_TITLE = Font(name=FONT, size=14, bold=True, color="1F4E79")
F_HEAD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_BOLD = Font(name=FONT, size=10, bold=True)
F_BASE = Font(name=FONT, size=10)
F_NOTE = Font(name=FONT, size=9, color="595959")
FILL = {k: PatternFill("solid", fgColor=v) for k, v in {
    "head": "1F4E79", "sub": "DDEBF7", "input": "FFF2CC", "calc": "F2F2F2", "total": "E2EFDA", "warn": "F8CBAD",
    "good": "C6EFCE", "key": "FCE4D6"}.items()}
FMT_YEN, FMT_YEN1 = '#,##0;[Red]-#,##0', '#,##0.0;[Red]-#,##0.0'
FMT_PCT, FMT_DATE, FMT_MONTH, FMT_NUM, FMT_HOUR = '0.0%', 'yyyy/mm/dd', 'yyyy"年"m"月"', '#,##0', '#,##0.0'


# ---------------------------------------------------------------------------
# 参照ヘルパー
# ---------------------------------------------------------------------------
def q(s):
    return f"'{s}'!"


def col(s, c):
    return f"{q(s)}${c}:${c}"


def ch_name(i):
    return f"{q(S_SET)}$A${SET_CH_ROW0 + i}"


def ch_list(common=False):
    return f"{q(S_SET)}$A${SET_CH_ROW0}:$A${SET_CH_ROW0 + len(CHANNELS) - (0 if common else 1)}"


def t_ref(key, which):
    return f"{q(S_SET)}${ {'lo': 'B', 'hi': 'C', 'method': 'D'}[which] }${T_ROW[key]}"


def judge(v, key=None, lo=None, hi=None, method=None):
    lo = lo or t_ref(key, "lo")
    hi = hi or t_ref(key, "hi")
    m = method or t_ref(key, "method")
    return (f'=IF(NOT(ISNUMBER({v})),"-",IF({m}="上限以下",IF({v}<={hi},"達成","要改善"),'
            f'IF({m}="下限以上",IF({v}>={lo},"達成","要改善"),IF(AND({v}>={lo},{v}<={hi}),"達成","範囲外"))))')


def target_text(key):
    return f'=TEXT({t_ref(key, "lo")},"0%")&"〜"&TEXT({t_ref(key, "hi")},"0%")'


def per(d, ms, me):
    return f'{d},">="&{ms},{d},"<="&{me}'


# 集計式（期間 ms〜me、チャネル ch は式 or None）
def f_sales(letter, ms, me, ch=None):
    c = f"{col(S_SAL, 'B')},{ch}," if ch else ""
    return f"SUMIFS({col(S_SAL, letter)},{c}{per(col(S_SAL, 'A'), ms, me)})"


def f_exp(ms, me, kind=None, ch=None, item=None, place=None, fv=None):
    crit = []
    if kind:
        crit.append(f'{col(S_EXP, "J")},"{kind}"')
    if ch:
        crit.append(f"{col(S_EXP, 'C')},{ch}")
    if item:
        crit.append(f"{col(S_EXP, 'B')},{item}")
    if place:
        crit.append(f"{col(S_EXP, 'D')},{place}")
    if fv:
        crit.append(f'{col(S_EXP, "K")},"{fv}"')
    pre = ",".join(crit) + "," if crit else ""
    return f"SUMIFS({col(S_EXP, 'I')},{pre}{per(col(S_EXP, 'A'), ms, me)})"


def f_food(ms, me):
    stk_a, stk_b = col(S_STK, "A"), col(S_STK, "B")
    return (f"SUMIFS({stk_b},{per(stk_a, f'EDATE({ms},-1)', f'{ms}-1')})+{f_exp(ms, me, K4)}"
            f"-SUMIFS({stk_b},{per(stk_a, ms, me)})")


def f_dep(ms, me, ch=None):
    c = f"{col(S_EQP, 'B')},{ch}," if ch else ""
    return f'SUMIFS({col(S_EQP, "F")},{c}{col(S_EQP, "C")},"<="&{me},{col(S_EQP, "G")},">="&{ms})'


def f_daily(letter, ms, me, ch=None):
    c = f"{col(S_DAY, 'B')},{ch}," if ch else ""
    return f"SUMIFS({col(S_DAY, letter)},{c}{per(col(S_DAY, 'A'), ms, me)})"


def f_days(ms, me, ch_expr):
    rng = f"{q(S_SET)}$A${SET_CH_ROW0}:$D${SET_CH_ROW0 + len(CHANNELS) - 1}"
    return (f'IF(VLOOKUP({ch_expr},{rng},4,FALSE)="暦日",DAY({me}),'
            f'COUNTIFS({col(S_DAY, "B")},{ch_expr},{per(col(S_DAY, "A"), ms, me)}))')


# ---------------------------------------------------------------------------
# スタイル
# ---------------------------------------------------------------------------
def title(ws, text, note=None):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if note:
        ws["A2"] = note
        ws["A2"].font = F_NOTE
    ws.sheet_view.showGridLines = False


def header(ws, row, labels, widths=None):
    for i, label in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font, c.fill, c.border = F_HEAD, FILL["head"], BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32
    for i, w in enumerate(widths or [], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def sty(cell, kind="calc", fmt=None, bold=False):
    cell.font = F_BOLD if bold else F_BASE
    cell.border = BORDER
    if kind in FILL:
        cell.fill = FILL[kind]
    if fmt:
        cell.number_format = fmt


def sty_range(ws, r1, r2, spec):
    for r in range(r1, r2 + 1):
        for c, (kind, fmt) in spec.items():
            sty(ws.cell(row=r, column=c), kind, fmt)


def dv_list(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    dv.error, dv.errorTitle = "リストから選択してください", "入力エラー"
    ws.add_data_validation(dv)
    dv.add(rng)


def cf(ws, rng, op, formula, fill="warn"):
    ws.conditional_formatting.add(rng, CellIsRule(operator=op, formula=[formula], fill=FILL[fill]))


def cf_judge(ws, rng):
    cf(ws, rng, "equal", '"要改善"')
    cf(ws, rng, "equal", '"範囲外"')
    cf(ws, rng, "equal", '"達成"', "good")


# ---------------------------------------------------------------------------
# 使い方・設定
# ---------------------------------------------------------------------------
def build_guide(wb, sample):
    ws = wb.create_sheet(S_GUIDE)
    title(ws, "クレープ店 収支管理ブック ― 使い方")
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 104
    rows = [
        ("■ 管理のポイント", ""),
        ("目標①", "チャネル別の収益構造を把握する：販路別手取り額【A】＝売上①−販路手数料・出店料②−専用包材③ をチャネルごとに毎月確認"),
        ("目標②", "全体で FL比率（④＋⑤）45〜53%、実質FL比率（包材込み）50〜55%以下、営業利益率【C】10〜18% を目指す"),
        ("チャネル特有の経費", "包材・デリバリー手数料・自販機の場所代・出店料は、経費入力で必ずチャネルを付けて入力（②③の集計に使います）"),
        ("", ""),
        ("■ 基本ルール", ""),
        ("黄色のセル", "入力セルです。灰色・緑色のセルは計算式なので上書きしないでください。"),
        ("金額", "集計はすべて税抜。売上・経費は税込で入力し、税率から自動換算します。"),
        ("目標値", "設定シートで下限・上限を変更できます（初期値は管理上の目安）。"),
        ("", ""),
        ("■ 初期設定（最初に1回）", ""),
        ("1. 設定", "店舗名・事業年度・表示月・目標値・チャネル別の目標手取り率を確認します。"),
        ("2. 材料マスタ・レシピ", "食材と包材を分けて登録し、商品ごとの使用量を入力（理論原価・原価差異・場所別粗利の計算に使用）。"),
        ("3. 商品マスタ", "販売価格を登録。Uber Eats商品は『基準商品』を入れると上乗せ率（目安20〜30%）と手数料控除後の粗利を判定します。"),
        ("4. 設備", "購入した焼き機・冷蔵庫・キッチンカー・自販機を登録すると、減価償却費を⑥に毎月計上します。"),
        ("5. 出店場所分析", "A列にキッチンカーの出店場所・自販機の設置場所を登録します。"),
        ("", ""),
        ("■ 毎日・都度・月末", ""),
        ("6. 売上入力（毎日）", "チャネル・出店場所・商品・販売数・廃棄数を入力。商品別に入れない場合は『売上直接入力』に税込売上を入れても①に集計されます。"),
        ("7. 稼働日報（毎日）", "天候・製造（仕込み）数・仕込み時間・現場時間を入力。仕込み差異と人時生産性（1時間あたり製造個数・粗利）を計算します。"),
        ("8. 経費入力（都度）", "費目・チャネル・税込金額。②③はチャネル必須。出店料・場所代は出店場所も入力。Uber Eatsの手数料は月次明細から。"),
        ("9. 棚卸（月末）", "仕込み材料（食材）の月末在庫を税抜で入力。④＝月初在庫＋食材仕入−月末在庫＋仕込み人件費。"),
        ("", ""),
        ("■ 確認する", ""),
        ("月次収支", "①〜【C】の収支表。対売上比率と目標比率を比較し、達成／要改善を表示。"),
        ("チャネル分析", "チャネル別の手取り率（目標：店舗93%／KC80%／自販機82%／Uber58%）、推定粗利・推定営業利益、1日あたり損益分岐点売上、廃棄率、人時生産性。"),
        ("出店場所分析", "出店場所・設置場所ごとの手取り・推定粗利・1日あたり粗利・天候別の平均売上。"),
        ("年間推移", "12か月の①〜【C】と比率の推移（目標未達は赤）、チャネル別手取り率の推移。"),
        ("シミュレーション", "価格×原価の原価率表、Uber Eatsの価格設定、月次収支の試算。"),
        ("", ""),
        ("■ 注意", ""),
        ("税務", "このブックは経営管理用の概算です。消費税・減価償却・申告の最終判断は税理士にご確認ください。"),
    ]
    if sample:
        rows.insert(0, ("★ サンプルデータ", "このファイルの数値はすべて動作確認用の架空データです。実データに置き換えてご利用ください。"))
    for i, (b, c) in enumerate(rows, start=3):
        cb = ws.cell(row=i, column=2, value=b)
        cb.font = F_BOLD if b.startswith(("■", "★", "目標")) else F_BASE
        cc = ws.cell(row=i, column=3, value=c)
        cc.font = F_BASE
        cc.alignment = Alignment(wrap_text=True, vertical="top")
        if b.startswith("★"):
            cb.fill = cc.fill = FILL["warn"]
    r = len(rows) + 5
    ws.cell(row=r, column=2, value="凡例").font = F_BOLD
    for i, (k, label) in enumerate([("input", "入力セル"), ("calc", "計算セル（触らない）"), ("total", "合計・重要指標"),
                                    ("good", "目標達成"), ("warn", "目標未達・要確認")]):
        sty(ws.cell(row=r + 1 + i, column=2, value=label), k)


def build_settings(wb, shop, fy, sample):
    ws = wb.create_sheet(S_SET)
    title(ws, "設定", "黄色のセルを入力。ここの値が全シートの集計・判定に使われます。")
    for c, w in zip("ABCDE", [34, 14, 14, 14, 60]):
        ws.column_dimensions[c].width = w
    for r, label, v, fmt, note in [
        (3, "店舗名", shop, None, "表示用"),
        (4, "事業年度の開始日", fy, FMT_DATE, "年間推移・出店場所分析の起点"),
        (5, "表示する月（1日を入力）", fy, FMT_DATE, "月次収支・チャネル分析の対象月"),
        (6, "標準税率", 0.10, FMT_PCT, "イートイン"),
        (7, "軽減税率", 0.08, FMT_PCT, "持ち帰り・キッチンカー・自販機・デリバリー"),
        (8, "Uber Eats 手数料率（想定）", 0.35, FMT_PCT, "商品マスタ・シミュレーションの試算用（約35%前後。契約内容に合わせて変更）"),
        (9, "目標営業利益（月・税抜）", 300000 if sample else 0, FMT_YEN, "月次収支の『目標営業利益に必要な売上』に使用"),
    ]:
        sty(ws.cell(row=r, column=1, value=label), "sub", bold=True)
        sty(ws.cell(row=r, column=2, value=v), "input", fmt)
        ws.cell(row=r, column=5, value=note).font = F_NOTE

    for i, label in enumerate(["チャネル", "目標手取り率", "既定の販売区分", "稼働日数の数え方", "メモ"], start=1):
        c = ws.cell(row=SET_CH_ROW0 - 1, column=i, value=label)
        c.font, c.fill, c.border = F_HEAD, FILL["head"], BORDER
    for i, ch in enumerate(CHANNELS):
        r = SET_CH_ROW0 + i
        for c, (v, fmt) in enumerate([(ch, None), (CH_TAKE[i], FMT_PCT), ("持ち帰り", None), (CH_DAYS[i], None),
                                      (CH_MEMO[i], None)], start=1):
            sty(ws.cell(row=r, column=c, value=v), "input", fmt, bold=(c == 1))
    r = SET_CH_ROW0 + len(CHANNELS)
    for c, v in enumerate([COMMON, "―", "―", "―", "経費・設備専用（チャネルに紐づかない経費）"], start=1):
        sty(ws.cell(row=r, column=c, value=v), "calc", bold=(c == 1))
    dv_list(ws, '"持ち帰り,イートイン"', f"C{SET_CH_ROW0}:C{r - 1}")
    dv_list(ws, '"日報,暦日"', f"D{SET_CH_ROW0}:D{r - 1}")
    ws.cell(row=r + 1, column=1, value="※ 稼働日数：日報＝稼働日報の行数（出店日数）、暦日＝月の日数（24時間稼働の自販機など）").font = F_NOTE

    for i, label in enumerate(["目標指標（対売上比率）", "下限", "上限", "判定方法", "メモ"], start=1):
        c = ws.cell(row=T_ROW0 - 1, column=i, value=label)
        c.font, c.fill, c.border = F_HEAD, FILL["head"], BORDER
    for k, name, lo, hi, m, memo in TARGETS:
        r = T_ROW[k]
        sty(ws.cell(row=r, column=1, value=name), "sub", bold=True)
        for c, (v, fmt) in enumerate([(lo, FMT_PCT), (hi, FMT_PCT), (m, None), (memo, None)], start=2):
            sty(ws.cell(row=r, column=c, value=v), "input", fmt)
    last = T_ROW0 + len(TARGETS) - 1
    dv_list(ws, '"上限以下,下限以上,範囲内"', f"D{T_ROW0}:D{last}")
    ws.cell(row=last + 2, column=1,
            value="※ 上限以下＝上限を超えると要改善（費用）／下限以上＝下限を下回ると要改善（利益）／範囲内＝範囲外なら要確認").font = F_NOTE


# ---------------------------------------------------------------------------
# マスタ
# ---------------------------------------------------------------------------
SAMPLE_MATERIALS = [
    ("薄力粉", "食材", 1800, 10000, "g", None), ("牛乳", "食材", 220, 1000, "ml", None),
    ("卵", "食材", 300, 10, "個", None), ("砂糖", "食材", 250, 1000, "g", None),
    ("バター", "食材", 550, 200, "g", None), ("生クリーム", "食材", 700, 1000, "ml", None),
    ("バナナ", "食材", 200, 600, "g", 0.65), ("いちご", "食材", 800, 300, "g", 0.95),
    ("チョコソース", "食材", 900, 1000, "g", None), ("カスタード", "食材", 1100, 1000, "g", None),
    ("ツナ", "食材", 1500, 1000, "g", None), ("チーズ", "食材", 1200, 1000, "g", None),
    ("レタス", "食材", 180, 300, "g", 0.8),
    ("クレープ巻紙", "包材", 1500, 500, "枚", None), ("持ち帰り袋", "包材", 1000, 200, "枚", None),
    ("スプーン", "包材", 600, 500, "本", None), ("保冷剤", "包材", 1500, 200, "個", None),
    ("自販機用容器", "包材", 3500, 100, "個", None), ("ラベルシール", "包材", 800, 500, "枚", None),
    ("デリバリー容器", "包材", 4500, 100, "個", None), ("封緘シール", "包材", 500, 500, "枚", None),
]
BATTER = [("薄力粉", 30), ("牛乳", 60), ("卵", 0.3), ("砂糖", 5), ("バター", 3)]
FILL_ = {
    "バナナチョコ生クリーム": [("生クリーム", 40), ("バナナ", 60), ("チョコソース", 15)],
    "いちご生クリーム": [("生クリーム", 40), ("いちご", 50)],
    "カスタードバナナ": [("カスタード", 50), ("バナナ", 60)],
    "ツナチーズ": [("ツナ", 40), ("チーズ", 20), ("レタス", 15)],
}
P_STORE = [("クレープ巻紙", 1), ("持ち帰り袋", 0.3)]
P_DL = [("デリバリー容器", 1), ("封緘シール", 1), ("スプーン", 1), ("保冷剤", 0.5)]
P_VM = [("自販機用容器", 1), ("ラベルシール", 1), ("スプーン", 1)]
SAMPLE_PRODUCTS = [
    ("バナナチョコ生クリーム", "", "スイーツ", 700, "", BATTER + FILL_["バナナチョコ生クリーム"] + P_STORE),
    ("いちご生クリーム", "", "スイーツ", 800, "", BATTER + FILL_["いちご生クリーム"] + P_STORE),
    ("カスタードバナナ", "", "スイーツ", 650, "", BATTER + FILL_["カスタードバナナ"] + P_STORE),
    ("ツナチーズ", "", "おかず", 750, "", BATTER + FILL_["ツナチーズ"] + P_STORE),
    ("冷やしクレープ いちご", "自販機", "自販機", 750, "", BATTER + [("生クリーム", 45), ("カスタード", 20), ("いちご", 35)] + P_VM),
    ("UE バナナチョコ生クリーム", "Uber Eats", "デリバリー", 890, "バナナチョコ生クリーム", BATTER + FILL_["バナナチョコ生クリーム"] + P_DL),
    ("UE いちご生クリーム", "Uber Eats", "デリバリー", 990, "いちご生クリーム", BATTER + FILL_["いちご生クリーム"] + P_DL),
]


def build_materials(wb, sample):
    ws = wb.create_sheet(S_MAT)
    title(ws, "材料マスタ", "区分で『食材』と『包材』を分けます。価格は税抜。歩留まり率＝実際に使える割合（空欄は100%）。")
    header(ws, 3, ["材料名", "区分", "仕入先", "購入価格\n(税抜)", "購入量", "単位", "歩留まり率", "使用単価\n(円/単位)", "メモ"],
           [22, 8, 16, 12, 10, 7, 10, 12, 30])
    r1, r2 = 4, 3 + N_MATERIAL
    for r in range(r1, r2 + 1):
        ws.cell(row=r, column=8, value=f'=IF(OR(A{r}="",N(E{r})=0),"",D{r}/(E{r}*IF(G{r}="",1,G{r})))')
    sty_range(ws, r1, r2, {1: ("input", None), 2: ("input", None), 3: ("input", None), 4: ("input", FMT_YEN),
                            5: ("input", FMT_NUM), 6: ("input", None), 7: ("input", FMT_PCT), 8: ("calc", '#,##0.000'),
                            9: ("input", None)})
    dv_list(ws, '"食材,包材"', f"B{r1}:B{r2}")
    dv_list(ws, '"g,ml,個,枚,本,袋"', f"F{r1}:F{r2}")
    ws.freeze_panes = "B4"
    if sample:
        for i, row in enumerate(SAMPLE_MATERIALS):
            for c, v in enumerate([row[0], row[1], "（サンプル）", *row[2:]], start=1):
                if v is not None:
                    ws.cell(row=r1 + i, column=c, value=v)


def build_recipes(wb, sample):
    ws = wb.create_sheet(S_REC)
    title(ws, "レシピ（1個あたりの理論原価）", "1行＝1商品×1材料。生地・トッピング・包材をすべて登録。チャネルで包材が違う商品は別商品として登録。")
    header(ws, 3, ["商品名", "材料名", "使用量", "単位", "区分", "使用単価", "原価\n(円/個)", "メモ"], [28, 18, 9, 7, 7, 11, 11, 24])
    r1, r2 = 4, 3 + N_RECIPE
    m = f"{q(S_MAT)}$A:$H"
    for r in range(r1, r2 + 1):
        ws.cell(row=r, column=4, value=f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{m},6,FALSE),"未登録"))')
        ws.cell(row=r, column=5, value=f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{m},2,FALSE),"未登録"))')
        ws.cell(row=r, column=6, value=f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{m},8,FALSE),0))')
        ws.cell(row=r, column=7, value=f'=IF(OR(B{r}="",C{r}=""),"",C{r}*N(F{r}))')
    sty_range(ws, r1, r2, {1: ("input", None), 2: ("input", None), 3: ("input", '#,##0.0'), 4: ("calc", None),
                            5: ("calc", None), 6: ("calc", '#,##0.000'), 7: ("calc", FMT_YEN1), 8: ("input", None)})
    dv_list(ws, f"{q(S_PRD)}$A$4:$A${3 + N_PRODUCT}", f"A{r1}:A{r2}")
    dv_list(ws, f"{q(S_MAT)}$A$4:$A${3 + N_MATERIAL}", f"B{r1}:B{r2}")
    cf(ws, f"D{r1}:E{r2}", "equal", '"未登録"')
    ws.freeze_panes = "A4"
    if sample:
        r = r1
        for name, *_x, recipe in SAMPLE_PRODUCTS:
            for mat, qty in recipe:
                ws.cell(row=r, column=1, value=name)
                ws.cell(row=r, column=2, value=mat)
                ws.cell(row=r, column=3, value=qty)
                r += 1


def build_products(wb, sample):
    ws = wb.create_sheet(S_PRD)
    title(ws, "商品マスタ", "原価率は持ち帰り（軽減税率）の税抜価格に対する割合。Uber Eats商品は『基準商品』を入れると上乗せ率と手数料控除後の粗利を判定。")
    header(ws, 3, ["商品名", "対象チャネル\n(空欄=全)", "カテゴリ", "販売価格\n(税込)", "基準商品\n(店頭の同じ商品)", "材料原価\n(円/個)",
                   "包材原価\n(円/個)", "実質原価\n(円/個)", "税抜価格", "材料\n原価率", "実質\n原価率", "粗利/個",
                   "上乗せ率\n(対基準)", "手数料控除後\n粗利/個", "基準商品の\n粗利/個", "判定"],
           [28, 12, 10, 10, 24, 10, 10, 10, 10, 8, 8, 10, 10, 12, 11, 30])
    r1, r2 = 4, 3 + N_PRODUCT
    red, fee, dl = f"{q(S_SET)}{SET_TAX_RED}", f"{q(S_SET)}{SET_DLFEE}", ch_name(IDX_DL)
    ra, re_, rg = col(S_REC, "A"), col(S_REC, "E"), col(S_REC, "G")
    for r in range(r1, r2 + 1):
        for c, v in {
            6: f'=IF(A{r}="","",SUMIF({ra},A{r},{rg})-G{r})',
            7: f'=IF(A{r}="","",SUMIFS({rg},{ra},A{r},{re_},"包材"))',
            8: f'=IF(A{r}="","",F{r}+G{r})',
            9: f'=IF(OR(A{r}="",D{r}=""),"",D{r}/(1+{red}))',
            10: f'=IF(N(I{r})=0,"",F{r}/I{r})',
            11: f'=IF(N(I{r})=0,"",H{r}/I{r})',
            12: f'=IF(N(I{r})=0,"",I{r}-H{r})',
            13: f'=IF(E{r}="","",IFERROR(D{r}/VLOOKUP(E{r},$A:$D,4,FALSE)-1,""))',
            14: f'=IF(OR(N(I{r})=0,B{r}<>{dl}),"",I{r}*(1-{fee})-H{r})',
            15: f'=IF(E{r}="","",IFERROR(VLOOKUP(E{r},$A:$L,12,FALSE),""))',
        }.items():
            ws.cell(row=r, column=c, value=v)
        iss = (f'IF(AND(E{r}<>"",ISNUMBER(M{r})),IF(M{r}<{t_ref("markup", "lo")},"上乗せ不足 ",'
               f'IF(M{r}>{t_ref("markup", "hi")},"上乗せ過大 ","")),"")'
               f'&IF(AND(ISNUMBER(N{r}),ISNUMBER(O{r})),IF(N{r}<O{r},"店頭より粗利小 ",""),"")')
        ws.cell(row=r, column=16, value=f'=IF(A{r}="","",IF(N(H{r})=0,"レシピ未登録",IF({iss}="","OK",{iss})))')
    spec = {1: ("input", None), 2: ("input", None), 3: ("input", None), 4: ("input", FMT_YEN), 5: ("input", None),
            10: ("calc", FMT_PCT), 11: ("calc", FMT_PCT), 13: ("calc", FMT_PCT), 16: ("calc", None)}
    spec.update({c: ("calc", FMT_YEN1) for c in (6, 7, 8, 9, 12, 14, 15)})
    sty_range(ws, r1, r2, spec)
    dv_list(ws, ch_list(), f"B{r1}:B{r2}")
    cf(ws, f"P{r1}:P{r2}", "notEqual", '"OK"')
    ws.freeze_panes = "B4"
    ws.cell(row=r2 + 2, column=1, value="※ 手数料控除後粗利/個＝税抜価格×（1−Uber Eats手数料率〈設定〉）−実質原価。基準商品（店頭）の粗利/個を下回ると『店頭より粗利小』。").font = F_NOTE
    if sample:
        for i, (n, ch, cat, p, base, _r) in enumerate(SAMPLE_PRODUCTS):
            for c, v in enumerate([n, ch or None, cat, p, base or None], start=1):
                if v is not None:
                    ws.cell(row=r1 + i, column=c, value=v)


def build_expense_master(wb):
    ws = wb.create_sheet(S_EXM)
    title(ws, "費目マスタ", "収支区分で月次収支の②〜⑧のどこに入るかが決まります。固変区分は損益分岐点の計算に使用。空欄行に追加できます。")
    header(ws, 3, ["費目", "収支区分", "固変区分", "既定税率", "説明・例"], [24, 22, 9, 9, 70])
    r1, r2 = 4, 3 + N_EXM
    for i, row in enumerate(EXPENSE_ITEMS):
        for c, v in enumerate(row, start=1):
            ws.cell(row=r1 + i, column=c, value=v)
    sty_range(ws, r1, r2, {1: ("input", None), 2: ("input", None), 3: ("input", None), 4: ("input", FMT_PCT),
                            5: ("input", None)})
    dv_list(ws, '"' + ",".join(KINDS) + '"', f"B{r1}:B{r2}")
    dv_list(ws, '"変動,固定"', f"C{r1}:C{r2}")
    ws.cell(row=r2 + 2, column=1, value="※ 減価償却費は設備シートから⑥に自動計上されます。費目に追加しないでください。").font = F_NOTE
    ws.freeze_panes = "A4"


def build_equipment(wb, fy, sample):
    ws = wb.create_sheet(S_EQP)
    title(ws, "設備（減価償却）", "購入した設備を登録すると、取得月から耐用年数の間、月額償却費を⑥店舗家賃・車両・機材費に計上します（定額法・残存価額なしの簡易計算）。")
    header(ws, 3, ["設備名", "チャネル", "取得日", "取得価額\n(税抜)", "耐用年数", "月額償却費", "償却終了日", "メモ"],
           [26, 13, 12, 13, 9, 12, 12, 40])
    r1, r2 = 4, 3 + N_EQUIP
    for r in range(r1, r2 + 1):
        ws.cell(row=r, column=6, value=f'=IF(OR(D{r}="",N(E{r})=0),"",ROUND(D{r}/(E{r}*12),0))')
        ws.cell(row=r, column=7, value=f'=IF(OR(C{r}="",N(E{r})=0),"",EDATE(C{r},E{r}*12)-1)')
    sty_range(ws, r1, r2, {1: ("input", None), 2: ("input", None), 3: ("input", FMT_DATE), 4: ("input", FMT_YEN),
                            5: ("input", '0'), 6: ("calc", FMT_YEN), 7: ("calc", FMT_DATE), 8: ("input", None)})
    dv_list(ws, ch_list(True), f"B{r1}:B{r2}")
    ws.cell(row=r2 + 2, column=1, value="※ 耐用年数・少額減価償却資産の特例などの税務判断は税理士にご確認ください。リース契約の自販機は経費入力の『自販機リース料』へ。").font = F_NOTE
    ws.freeze_panes = "A4"
    if sample:
        for i, row in enumerate([("クレープ焼き機（2台）", "実店舗", fy, 600000, 5), ("業務用冷蔵庫", "実店舗", fy, 400000, 6),
                                 ("キッチンカー車両・内装", "キッチンカー", fy, 3000000, 4)]):
            for c, v in enumerate([*row, None, None, "（サンプル）"], start=1):
                if v is not None:
                    ws.cell(row=r1 + i, column=c, value=v)


# ---------------------------------------------------------------------------
# 入力シート
# ---------------------------------------------------------------------------
def build_daily(wb):
    ws = wb.create_sheet(S_DAY)
    title(ws, "稼働日報", "1行＝日付×チャネル（×出店場所）。製造（仕込み）数・仕込み時間・現場時間を入力。販売数・廃棄数・売上は売上入力から自動集計。")
    header(ws, 3, ["日付", "チャネル", "出店場所\n設置場所", "天候", "製造・仕込み数\n(個)", "仕込み・製造\n時間(h)", "販売・接客\n時間(h)",
                   "補充・移動\n時間(h)", "総労働時間\n(h)", "販売数\n(自動)", "廃棄数\n(自動)", "仕込み差異\n(製造−販売−廃棄)",
                   "売上・税抜\n(自動)", "人時売上\n(円/h)", "製造生産性\n(個/h)", "メモ", "照合キー"],
           [11, 12, 20, 7, 11, 10, 10, 10, 10, 9, 9, 12, 12, 11, 10, 24, 6])
    r1, r2 = 4, 3 + N_DAILY
    sa, sb, sc = (col(S_SAL, x) for x in "ABC")

    def ssum(rng, r):
        return f'IF(C{r}="",SUMIFS({rng},{sa},A{r},{sb},B{r}),SUMIFS({rng},{sa},A{r},{sb},B{r},{sc},C{r}))'

    for r in range(r1, r2 + 1):
        for c, v in {
            9: f'=IF(B{r}="","",N(F{r})+N(G{r})+N(H{r}))',
            10: f'=IF(B{r}="","",{ssum(col(S_SAL, "F"), r)})',
            11: f'=IF(B{r}="","",{ssum(col(S_SAL, "G"), r)})',
            12: f'=IF(OR(B{r}="",E{r}=""),"",E{r}-J{r}-K{r})',
            13: f'=IF(B{r}="","",{ssum(col(S_SAL, "N"), r)})',
            14: f'=IF(N(I{r})=0,"",M{r}/I{r})',
            15: f'=IF(N(F{r})=0,"",N(E{r})/F{r})',
            17: f'=IF(B{r}="","",TEXT(A{r},"0")&"|"&B{r}&"|"&C{r})',
        }.items():
            ws.cell(row=r, column=c, value=v)
    sty_range(ws, r1, r2, {1: ("input", FMT_DATE), 2: ("input", None), 3: ("input", None), 4: ("input", None),
                            5: ("input", FMT_NUM), 6: ("input", FMT_HOUR), 7: ("input", FMT_HOUR), 8: ("input", FMT_HOUR),
                            9: ("calc", FMT_HOUR), 10: ("calc", FMT_NUM), 11: ("calc", FMT_NUM), 12: ("calc", FMT_NUM),
                            13: ("calc", FMT_YEN), 14: ("calc", FMT_YEN), 15: ("calc", FMT_HOUR), 16: ("input", None),
                            17: ("calc", None)})
    dv_list(ws, ch_list(), f"B{r1}:B{r2}")
    dv_list(ws, f"{q(S_PLACE)}$A$7:$A${6 + N_PLACE}", f"C{r1}:C{r2}")
    dv_list(ws, '"晴れ,曇り,雨,雪"', f"D{r1}:D{r2}")
    cf(ws, f"L{r1}:L{r2}", "notEqual", "0")
    ws.freeze_panes = "C4"
    ws.cell(row=r2 + 2, column=1, value="※ 店舗で自販機用クレープを製造した時間は、チャネル＝自販機の『仕込み・製造時間』に入力すると、自販機の人時生産性に反映されます。").font = F_NOTE


def build_sales(wb):
    ws = wb.create_sheet(S_SAL)
    title(ws, "売上入力", "1行＝日付×チャネル×商品。商品別に入れない場合は商品名を空欄にして『売上直接入力（税込）』に入力しても①に集計されます。")
    header(ws, 3, ["日付", "チャネル", "出店場所\n設置場所", "販売区分", "商品名", "販売数", "廃棄数", "値引額\n(税込)", "単価上書き\n(税込)",
                   "売上直接入力\n(税込)", "適用単価\n(税込)", "売上\n(税込)", "税率", "売上\n(税抜)", "材料原価\n(理論)",
                   "包材原価\n(理論)", "廃棄原価", "天候\n(日報から)"],
           [11, 12, 20, 9, 28, 8, 8, 9, 10, 12, 10, 11, 6, 11, 11, 10, 10, 8])
    r1, r2 = 4, 3 + N_SALES
    prd = f"{q(S_PRD)}$A:$H"
    std, red = f"{q(S_SET)}{SET_TAX_STD}", f"{q(S_SET)}{SET_TAX_RED}"
    for r in range(r1, r2 + 1):
        act = f'AND(E{r}="",J{r}="")'
        for c, v in {
            11: f'=IF(E{r}="","",IF(I{r}<>"",I{r},IFERROR(VLOOKUP(E{r},{prd},4,FALSE),0)))',
            12: f'=IF({act},"",IF(E{r}<>"",N(F{r})*K{r}-N(H{r}),N(J{r})))',
            13: f'=IF({act},"",IF(D{r}="イートイン",{std},{red}))',
            14: f'=IF({act},"",ROUND(L{r}/(1+M{r}),0))',
            15: f'=IF(E{r}="","",N(F{r})*IFERROR(VLOOKUP(E{r},{prd},6,FALSE),0))',
            16: f'=IF(E{r}="","",N(F{r})*IFERROR(VLOOKUP(E{r},{prd},7,FALSE),0))',
            17: f'=IF(E{r}="","",N(G{r})*IFERROR(VLOOKUP(E{r},{prd},8,FALSE),0))',
            18: f'=IF({act},"",IFERROR(INDEX({col(S_DAY, "D")},MATCH(TEXT(A{r},"0")&"|"&B{r}&"|"&C{r},{col(S_DAY, "Q")},0)),""))',
        }.items():
            ws.cell(row=r, column=c, value=v)
    spec = {1: ("input", FMT_DATE), 2: ("input", None), 3: ("input", None), 4: ("input", None), 5: ("input", None),
            6: ("input", FMT_NUM), 7: ("input", FMT_NUM), 8: ("input", FMT_YEN), 9: ("input", FMT_YEN),
            10: ("input", FMT_YEN), 13: ("calc", '0%'), 18: ("calc", None)}
    spec.update({c: ("calc", FMT_YEN) for c in (11, 12, 14, 15, 16, 17)})
    sty_range(ws, r1, r2, spec)
    dv_list(ws, ch_list(), f"B{r1}:B{r2}")
    dv_list(ws, f"{q(S_PLACE)}$A$7:$A${6 + N_PLACE}", f"C{r1}:C{r2}")
    dv_list(ws, '"持ち帰り,イートイン"', f"D{r1}:D{r2}")
    dv_list(ws, f"{q(S_PRD)}$A$4:$A${3 + N_PRODUCT}", f"E{r1}:E{r2}")
    ws.freeze_panes = "A4"


def build_expenses(wb):
    ws = wb.create_sheet(S_EXP)
    title(ws, "経費入力", "税込で入力（税率空欄＝費目マスタの既定税率）。②販路手数料・③専用包材はチャネル必須。出店料・場所代は出店場所も入力。")
    header(ws, 3, ["日付", "費目", "チャネル", "出店場所\n設置場所", "支払先", "摘要", "金額\n(税込)", "税率\n(空欄=既定)", "金額\n(税抜)",
                   "収支区分", "固変区分", "チェック"], [11, 22, 12, 20, 16, 24, 12, 9, 12, 20, 8, 16])
    r1, r2 = 4, 3 + N_EXPENSE
    exm = f"{q(S_EXM)}$A:$D"
    for r in range(r1, r2 + 1):
        ws.cell(row=r, column=9,
                value=f'=IF(G{r}="","",ROUND(G{r}/(1+IF(H{r}="",IFERROR(VLOOKUP(B{r},{exm},4,FALSE),0),H{r})),0))')
        ws.cell(row=r, column=10, value=f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{exm},2,FALSE),"未登録"))')
        ws.cell(row=r, column=11, value=f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{exm},3,FALSE),"未登録"))')
        ws.cell(row=r, column=12, value=(f'=IF(B{r}="","",IF(AND(OR(J{r}="{K2}",J{r}="{K3}"),'
                                         f'ISNA(MATCH(C{r},{ch_list()},0))),"チャネルを選択",""))'))
    sty_range(ws, r1, r2, {1: ("input", FMT_DATE), 2: ("input", None), 3: ("input", None), 4: ("input", None),
                            5: ("input", None), 6: ("input", None), 7: ("input", FMT_YEN), 8: ("input", '0%'),
                            9: ("calc", FMT_YEN), 10: ("calc", None), 11: ("calc", None), 12: ("calc", None)})
    dv_list(ws, f"{q(S_EXM)}$A$4:$A${3 + N_EXM}", f"B{r1}:B{r2}")
    dv_list(ws, ch_list(True), f"C{r1}:C{r2}")
    dv_list(ws, f"{q(S_PLACE)}$A$7:$A${6 + N_PLACE}", f"D{r1}:D{r2}")
    cf(ws, f"J{r1}:K{r2}", "equal", '"未登録"')
    cf(ws, f"L{r1}:L{r2}", "equal", '"チャネルを選択"')
    ws.freeze_panes = "A4"


def build_stock(wb):
    ws = wb.create_sheet(S_STK)
    title(ws, "棚卸（仕込み材料の月末在庫）", "店舗で一括管理している食材の月末在庫を税抜で入力。同じ月内の日付なら月末在庫として扱います。開業時の在庫は前月末の日付で入力。")
    header(ws, 3, ["棚卸日", "在庫金額\n(税抜)", "メモ"], [12, 14, 50])
    r1, r2 = 4, 3 + N_STOCK
    sty_range(ws, r1, r2, {1: ("input", FMT_DATE), 2: ("input", FMT_YEN), 3: ("input", None)})
    ws.freeze_panes = "A4"
    ws.cell(row=r2 + 2, column=1, value="※ 包材は購入時に③へ計上します（在庫調整なし）。包材の在庫も管理したい場合は、月末に増減分を経費入力で調整してください。").font = F_NOTE


# ---------------------------------------------------------------------------
# 月次収支（メイン表）
# ---------------------------------------------------------------------------
def month_header(ws):
    ws["A3"] = "対象月"
    sty(ws["A3"], "sub", bold=True)
    ws["B3"] = f"={q(S_SET)}{SET_MONTH}"
    sty(ws["B3"], "total", FMT_MONTH, True)
    ws["C3"], ws["D3"], ws["E3"], ws["F3"] = "月初", "=DATE(YEAR(B3),MONTH(B3),1)", "月末", "=EOMONTH(D3,0)"
    for a in ("C3", "E3"):
        sty(ws[a], "sub")
    for a in ("D3", "F3"):
        sty(ws[a], "calc", FMT_DATE)
    return "$D$3", "$F$3"


PL_ROWS = {}  # 月次収支の行番号（他シートから参照）


def build_pl(wb):
    ws = wb.create_sheet(S_PL)
    title(ws, "月次収支（チャネル別 → 全体）", "設定シートの『表示する月』で切り替わります。金額は税抜。対売上比率を目標比率（目安）と比較して判定します。")
    MS, ME = month_header(ws)
    header(ws, 5, ["項目"] + [f"={ch_name(i)}" for i in range(4)] + ["全体合計", "対売上比率", "目標比率\n(目安)", "判定",
                                                                    "備考・入力ルール"],
           [30, 14, 14, 14, 14, 15, 11, 12, 9, 62])
    ws.freeze_panes = "B6"
    CHC = ["B", "C", "D", "E"]
    rows = [
        # key, label, per-channel fn(c) or None, total fn or "sum", target key, note, style
        ("sales", "① チャネル別売上高", lambda c: f_sales("N", MS, ME, f"{c}$5"), "sum", None,
         "売上入力から自動集計（各販路の月間総売上）", "input_like"),
        ("fee", "② 販路手数料・出店料", lambda c: f_exp(MS, ME, K2, f"{c}$5"), "sum", "fee",
         "店舗:決済手数料 / KC:出店料 / 自販機:場所代 / Uber:手数料", None),
        ("pack", "③ 専用包材・消耗品費", lambda c: f_exp(MS, ME, K3, f"{c}$5"), "sum", "pack",
         "巻紙・容器・袋などチャネル別の包材コスト", None),
        ("take", "【A】販路別手取り額", "A", "sum", "take", "自動計算（売上 − 手数料 − 専用包材）", "key"),
        ("take_rate", "【参考】販路別手取り率", "rate", None, None, "", None),
        ("food", "④ 仕込み材料費（一括）", None, lambda: f"{f_food(MS, ME)}+{f_exp(MS, ME, K4L)}", "food",
         "店舗で一括仕込みした食材原価（月初在庫＋仕入−月末在庫）＋仕込み人件費", None),
        ("gross", "【B】事業全体の粗利", None, "B", "gross", "自動計算（販路別手取り合計 − 仕込み材料費）", "key"),
        ("labor", "⑤ 現場稼働・店舗人件費", None, lambda: f_exp(MS, ME, K5), "labor",
         "店舗・キッチンカーの現場人件費（※仕込み時間は除外）", None),
        ("rent", "⑥ 店舗家賃・車両・機材費", None, lambda: f"{f_exp(MS, ME, K6)}+{f_dep(MS, ME)}", "rent",
         "店舗家賃・キッチンカー維持費・自販機リース料・減価償却費", None),
        ("util", "⑦ 水道光熱費・通信費", None, lambda: f_exp(MS, ME, K7), "util", "店舗の電気・ガス・水道・ネット代など", None),
        ("ad", "⑧ 広告宣伝費・雑費", None, lambda: f_exp(MS, ME, K8), "ad", "SNS広告・チラシ・のぼり・その他雑費", None),
        ("op", "【C】営業利益", None, "C", "op", "自動計算（事業全体の粗利 − 販管費合計）", "key"),
    ]
    r = 6
    for key, *_ in rows:
        PL_ROWS[key] = r
        r += 1
    R = PL_ROWS
    for key, label, chfn, tot, tkey, note, style in rows:
        r = R[key]
        kind = "key" if style == "key" else ("sub" if style is None else "sub")
        sty(ws.cell(row=r, column=1, value=label), kind if style == "key" else "sub", bold=True)
        for c in CHC:
            cell = ws[f"{c}{r}"]
            if chfn is None:
                cell.value = "-"
                sty(cell, "calc")
                cell.alignment = Alignment(horizontal="center")
            elif chfn == "A":
                cell.value = f"={c}{R['sales']}-{c}{R['fee']}-{c}{R['pack']}"
                sty(cell, "key", FMT_YEN, True)
            elif chfn == "rate":
                cell.value = f"=IFERROR({c}{R['take']}/{c}{R['sales']},0)"
                sty(cell, "calc", FMT_PCT)
            else:
                cell.value = f"={chfn(c)}"
                sty(cell, "calc", FMT_YEN)
        g = ws[f"F{r}"]
        if tot == "sum":
            g.value = f"=SUM(B{r}:E{r})"
        elif tot == "B":
            g.value = f"=F{R['take']}-F{R['food']}"
        elif tot == "C":
            g.value = f"=F{R['gross']}-SUM(F{R['labor']}:F{R['ad']})"
        elif callable(tot):
            g.value = f"={tot()}"
        elif chfn == "rate":
            g.value = f"=IFERROR(F{R['take']}/F{R['sales']},0)"
        sty(g, "key" if style == "key" else "total", FMT_PCT if chfn == "rate" else FMT_YEN, True)
        ratio = ws[f"G{r}"]
        ratio.value = "-" if chfn == "rate" else f"=IFERROR(F{r}/$F${R['sales']},0)"
        sty(ratio, "total", FMT_PCT, True)
        tgt = ws[f"H{r}"]
        if key == "sales":
            tgt.value = 1
            sty(tgt, "calc", FMT_PCT)
        elif tkey:
            tgt.value = target_text(tkey)
            sty(tgt, "calc")
        else:
            tgt.value = "-"
            sty(tgt, "calc")
        jd = ws[f"I{r}"]
        jd.value = judge(f"G{r}", tkey) if tkey else "-"
        sty(jd, "calc")
        nt = ws[f"J{r}"]
        if chfn == "rate":
            nt.value = ('="目標："&' + '&" / "&'.join(
                f'{ch_name(i)}&TEXT({q(S_SET)}$B${SET_CH_ROW0 + i},"0%")' for i in range(4)) + '&"（チャネル分析で判定）"')
        else:
            nt.value = note
        nt.font = F_NOTE
        for a in ("H", "I"):
            ws[f"{a}{r}"].alignment = Alignment(horizontal="center")
    last = R["op"]
    # 参考指標
    r = last + 2
    ws.cell(row=r, column=1, value="■ 参考指標").font = F_BOLD
    extra = [
        ("fl", "FL比率（④＋⑤）", f"=IFERROR((F{R['food']}+F{R['labor']})/F{R['sales']},0)", "fl",
         "④（食材原価＋仕込み人件費）＋⑤現場人件費"),
        ("real_fl", "実質FL比率（③＋④＋⑤）",
         f"=IFERROR((F{R['pack']}+F{R['food']}+F{R['labor']})/F{R['sales']},0)", "real_fl",
         "包材込み。50〜55%以下が目標"),
        ("food_mat", "④の内訳：食材原価", f"=F{R['food']}-F{r + 4}", None, "月初在庫＋食材仕入−月末在庫"),
        ("food_lab", "④の内訳：仕込み人件費", f"={f_exp(MS, ME, K4L)}", None, "経費入力の『仕込み人件費』"),
    ]
    for i, (k, label, fml, tk, note) in enumerate(extra):
        rr = r + 1 + i
        PL_ROWS[k] = rr
        sty(ws.cell(row=rr, column=1, value=label), "sub", bold=True)
        if tk:
            sty(ws.cell(row=rr, column=7, value=fml), "total", FMT_PCT, True)
            sty(ws.cell(row=rr, column=8, value=target_text(tk)), "calc")
            sty(ws.cell(row=rr, column=9, value=judge(f"G{rr}", tk)), "calc")
        else:
            sty(ws.cell(row=rr, column=6, value=fml), "total", FMT_YEN, True)
            sty(ws.cell(row=rr, column=7, value=f"=IFERROR(F{rr}/$F${R['sales']},0)"), "calc", FMT_PCT)
        ws.cell(row=rr, column=10, value=note).font = F_NOTE
    rr = r + 1 + len(extra)
    # 損益分岐点・必要売上
    var_ = (f"F{R['fee']}+F{R['pack']}+F{PL_ROWS['food_mat']}+{f_exp(MS, ME, K4L, fv='変動')}+{f_exp(MS, ME, K5, fv='変動')}"
            f"+{f_exp(MS, ME, K6, fv='変動')}+{f_exp(MS, ME, K7, fv='変動')}+{f_exp(MS, ME, K8, fv='変動')}")
    calc_rows = [
        ("var", "変動費（②③・④食材原価＋変動の人件費・販管費）", f"={var_}", FMT_YEN, "費目マスタの固変区分＝変動"),
        ("fixed", "固定費", f"=F{R['sales']}-F{rr}-F{R['op']}", FMT_YEN, "売上−変動費−営業利益"),
        ("bep", "損益分岐点売上（月）", f'=IFERROR(F{rr + 1}/(1-F{rr}/F{R["sales"]}),"-")', FMT_YEN, "固定費÷限界利益率"),
        ("safety", "安全余裕率", f'=IFERROR((F{R["sales"]}-F{rr + 2})/F{R["sales"]},"-")', FMT_PCT, "売上があと何%減ると赤字か"),
        ("need_op", "営業利益率の目標下限に必要な売上（月）",
         f'=IFERROR(F{rr + 1}/(1-F{rr}/F{R["sales"]}-{t_ref("op", "lo")}),"-")', FMT_YEN,
         "固定費÷（限界利益率−目標営業利益率）"),
        ("need_amt", "目標営業利益（設定）に必要な売上（月）",
         f'=IFERROR((F{rr + 1}+{q(S_SET)}{SET_TARGET})/(1-F{rr}/F{R["sales"]}),"-")', FMT_YEN, ""),
        ("gap", "原価差異（④食材原価 − 理論材料費）", f"=F{PL_ROWS['food_mat']}-{f_sales('O', MS, ME)}", FMT_YEN,
         "プラスが大きい＝廃棄・盛りすぎ・まかない・記録漏れ・仕入値上がり"),
        ("check", "入力チェック（0なら正常）",
         (f"={f_exp(MS, ME)}-(F{R['fee']}+F{R['pack']}+F{R['food']}-F{PL_ROWS['food_mat']}+{f_exp(MS, ME, K4)}+F{R['labor']}"
          f"+F{R['rent']}-{f_dep(MS, ME)}+F{R['util']}+F{R['ad']})"), FMT_YEN,
         "0以外＝費目未登録、または②③のチャネル未指定の経費があります（経費入力のチェック列を確認）"),
    ]
    for i, (k, label, fml, fmt, note) in enumerate(calc_rows):
        row_ = rr + i
        PL_ROWS[k] = row_
        sty(ws.cell(row=row_, column=1, value=label), "sub", bold=True)
        sty(ws.cell(row=row_, column=6, value=fml), "total", fmt, True)
        ws.cell(row=row_, column=10, value=note).font = F_NOTE
    cf(ws, f"F{PL_ROWS['check']}", "notEqual", "0")
    cf(ws, f"B{R['op']}:F{R['op']}", "lessThan", "0")
    cf_judge(ws, f"I6:I{rr}")


# ---------------------------------------------------------------------------
# チャネル分析
# ---------------------------------------------------------------------------
def build_channel(wb):
    ws = wb.create_sheet(S_CH)
    title(ws, "チャネル分析", "月次収支と同じ対象月。④〜⑧のうちチャネルを付けずに入力した分は、推定値として按分します（④＝理論材料費比、販管費＝売上比）。")
    MS, ME = month_header(ws)
    header(ws, 5, ["項目"] + [f"={ch_name(i)}" for i in range(4)] + ["全体", "目標", "説明"], [36, 14, 14, 14, 14, 14, 10, 60])
    ws.freeze_panes = "B6"
    PL = PL_ROWS
    CHC = ["B", "C", "D", "E"]
    R = {}
    row = 6

    def section(label):
        nonlocal row
        for i in range(1, 9):
            c = ws.cell(row=row, column=i, value=label if i == 1 else None)
            c.fill, c.font, c.border = FILL["sub"], F_BOLD, BORDER
        row += 1

    def put(key, label, fn, total="sum", fmt=FMT_YEN, kind="calc", note="", target=None):
        nonlocal row
        sty(ws.cell(row=row, column=1, value=label), "total" if kind == "total" else "sub", bold=True)
        for i, c in enumerate(CHC):
            v = fn(c, i) if fn else None
            sty(ws[f"{c}{row}"], kind, fmt, kind == "total")
            ws[f"{c}{row}"] = ("=" + v) if isinstance(v, str) and not v.startswith("=") else v
        tv = f"=SUM(B{row}:E{row})" if total == "sum" else (("=" + total(row)) if callable(total) else total)
        sty(ws[f"F{row}"], "total", fmt, True)
        ws[f"F{row}"] = tv
        sty(ws[f"G{row}"], "calc", fmt if target == "fmt" else FMT_PCT)
        if target and target != "fmt":
            ws[f"G{row}"] = target
        ws[f"H{row}"] = note
        ws[f"H{row}"].font = F_NOTE
        R[key] = row
        row += 1

    section("■ 売上・稼働")
    put("sales", "① 売上高（税抜）", lambda c, i: f"{q(S_PL)}{c}{PL['sales']}", kind="total")
    put("qty", "販売数（個）", lambda c, i: f_sales("F", MS, ME, f"{c}$5"), fmt=FMT_NUM)
    put("days", "稼働日数", lambda c, i: f_days(MS, ME, f"{c}$5"), total=None, fmt=FMT_NUM,
        note="設定の『稼働日数の数え方』（日報の行数／暦日）")
    put("sales_day", "1日あたり売上", lambda c, i: f'IFERROR({c}{R["sales"]}/{c}{R["days"]},"-")', total=None)
    put("unit", "1個あたり売上（税抜）", lambda c, i: f'IFERROR({c}{R["sales"]}/{c}{R["qty"]},"-")',
        total=lambda r: f'IFERROR(F{R["sales"]}/F{R["qty"]},"-")')

    section("■ 販路別手取り（①−②−③）")
    put("fee_rate", "② 販路手数料・出店料率", lambda c, i: f'IFERROR({q(S_PL)}{c}{PL["fee"]}/{c}{R["sales"]},"-")',
        total=lambda r: f'IFERROR({q(S_PL)}F{PL["fee"]}/F{R["sales"]},"-")', fmt=FMT_PCT,
        note="Uber Eats列＝実績の手数料率（想定35%前後と比較）")
    put("pack_rate", "③ 専用包材・消耗品費率", lambda c, i: f'IFERROR({q(S_PL)}{c}{PL["pack"]}/{c}{R["sales"]},"-")',
        total=lambda r: f'IFERROR({q(S_PL)}F{PL["pack"]}/F{R["sales"]},"-")', fmt=FMT_PCT)
    put("take", "【A】販路別手取り額", lambda c, i: f"{q(S_PL)}{c}{PL['take']}", kind="total")
    put("take_rate", "販路別手取り率", lambda c, i: f'IFERROR({c}{R["take"]}/{c}{R["sales"]},"-")',
        total=lambda r: f'IFERROR(F{R["take"]}/F{R["sales"]},"-")', fmt=FMT_PCT, kind="total")
    put("take_target", "目標手取り率", lambda c, i: f"{q(S_SET)}$B${SET_CH_ROW0 + i}", total=None, fmt=FMT_PCT)
    put("take_judge", "判定", lambda c, i: judge(f"{c}{R['take_rate']}", lo=f"{c}{R['take_target']}",
                                              hi=f"{c}{R['take_target']}", method='"下限以上"')[1:], total=None, fmt=None)
    put("take_day", "1日あたり手取り額", lambda c, i: f'IFERROR({c}{R["take"]}/{c}{R["days"]},"-")', total=None)

    section("■ チャネル別の推定粗利・推定営業利益（按分による参考値）")
    put("theory", "理論材料費（レシピ×販売数）", lambda c, i: f_sales("O", MS, ME, f"{c}$5"))
    put("food_alloc", "④ 仕込み材料費の按分",
        lambda c, i: f'IFERROR({q(S_PL)}$F${PL["food"]}*{c}{R["theory"]}/$F${R["theory"]},0)',
        note="④実績（仕込み人件費を含む）を理論材料費の比率で按分")
    put("ch_gross", "推定粗利（A−④按分）", lambda c, i: f"{c}{R['take']}-{c}{R['food_alloc']}", kind="total")
    put("ch_gross_rate", "推定粗利率", lambda c, i: f'IFERROR({c}{R["ch_gross"]}/{c}{R["sales"]},"-")',
        total=lambda r: f'IFERROR(F{R["ch_gross"]}/F{R["sales"]},"-")', fmt=FMT_PCT,
        target=f"={t_ref('gross', 'lo')}", note="目標列＝【B】の目標下限")

    def direct(c, i):
        parts = [f_exp(MS, ME, k, f"{c}$5") for k in SGA] + [f_dep(MS, ME, f"{c}$5")]
        return "+".join(parts)
    put("sga_direct", "販管費（⑤〜⑧のチャネル直接分）", direct, note="経費入力でチャネルを指定した⑤〜⑧＋チャネルの設備償却")
    sga_total = "+".join(f"{q(S_PL)}$F${PL[k]}" for k in ("labor", "rent", "util", "ad"))
    put("sga_alloc", "販管費（共通分の按分）",
        lambda c, i: f'IFERROR(({sga_total}-$F${R["sga_direct"]})*{c}{R["sales"]}/$F${R["sales"]},0)', note="売上比で按分")
    put("ch_op", "推定営業利益", lambda c, i: f"{c}{R['ch_gross']}-{c}{R['sga_direct']}-{c}{R['sga_alloc']}", kind="total",
        note="合計は月次収支の【C】と一致します")
    put("ch_op_rate", "推定営業利益率", lambda c, i: f'IFERROR({c}{R["ch_op"]}/{c}{R["sales"]},"-")',
        total=lambda r: f'IFERROR(F{R["ch_op"]}/F{R["sales"]},"-")', fmt=FMT_PCT, target=f"={t_ref('op', 'lo')}")

    def var_(c, i):
        return (f"{q(S_PL)}{c}{PL['fee']}+{q(S_PL)}{c}{PL['pack']}+{c}{R['food_alloc']}"
                + "".join(f"+{f_exp(MS, ME, k, f'{c}$5', fv='変動')}" for k in SGA))
    put("ch_var", "変動費（②③④按分＋変動の販管費）", var_)
    put("ch_bep", "損益分岐点売上（月）",
        lambda c, i: f'IFERROR(({c}{R["sales"]}-{c}{R["ch_var"]}-{c}{R["ch_op"]})/(1-{c}{R["ch_var"]}/{c}{R["sales"]}),"-")',
        total=None, note="（売上−変動費−推定営業利益）÷限界利益率")
    put("ch_bep_day", "1日あたり損益分岐点売上", lambda c, i: f'IFERROR({c}{R["ch_bep"]}/{c}{R["days"]},"-")', total=None,
        kind="total", note="キッチンカーは出店1日あたり。天候・立地による1日の売上と比較")

    section("■ 廃棄ロス")
    put("waste", "廃棄数（個）", lambda c, i: f_sales("G", MS, ME, f"{c}$5"), fmt=FMT_NUM)
    put("waste_rate", "廃棄率（廃棄÷（販売＋廃棄））", lambda c, i: f'IFERROR({c}{R["waste"]}/({c}{R["qty"]}+{c}{R["waste"]}),"-")',
        total=lambda r: f'IFERROR(F{R["waste"]}/(F{R["qty"]}+F{R["waste"]}),"-")', fmt=FMT_PCT,
        target=f"={t_ref('waste_vm', 'hi')}", note="目標列＝自販機の廃棄率上限（5%）")
    put("waste_cost", "廃棄原価（廃棄数×実質原価）", lambda c, i: f_sales("Q", MS, ME, f"{c}$5"))

    section("■ 人時生産性・仕込み管理（稼働日報）")
    put("h_prep", "仕込み・製造時間（h）", lambda c, i: f_daily("F", MS, ME, f"{c}$5"), fmt=FMT_HOUR)
    put("h_field", "現場時間（販売・接客＋補充・移動）（h）",
        lambda c, i: f"{f_daily('G', MS, ME, f'{c}$5')}+{f_daily('H', MS, ME, f'{c}$5')}", fmt=FMT_HOUR)
    put("made", "製造・仕込み数（個）", lambda c, i: f_daily("E", MS, ME, f"{c}$5"), fmt=FMT_NUM)
    put("made_h", "1時間あたり製造個数", lambda c, i: f'IFERROR({c}{R["made"]}/{c}{R["h_prep"]},"-")',
        total=lambda r: f'IFERROR(F{R["made"]}/F{R["h_prep"]},"-")', fmt=FMT_HOUR)
    put("gross_h_prep", "仕込み1時間あたり推定粗利", lambda c, i: f'IFERROR({c}{R["ch_gross"]}/{c}{R["h_prep"]},"-")',
        total=lambda r: f'IFERROR(F{R["ch_gross"]}/F{R["h_prep"]},"-")', kind="total")
    put("gross_h", "人時粗利（推定粗利÷総労働時間）",
        lambda c, i: f'IFERROR({c}{R["ch_gross"]}/({c}{R["h_prep"]}+{c}{R["h_field"]}),"-")',
        total=lambda r: f'IFERROR(F{R["ch_gross"]}/(F{R["h_prep"]}+F{R["h_field"]}),"-")')
    put("prep_gap", "仕込み差異（月間の製造−販売−廃棄・個）",
        lambda c, i: f'IF({c}{R["made"]}=0,"-",{c}{R["made"]}-{c}{R["qty"]}-{c}{R["waste"]})', fmt=FMT_NUM,
        total=lambda r: f'SUM(B{r}:E{r})',
        note="0から離れる＝記録漏れ・まかない・在庫繰越。製造数を記録していないチャネルは「-」")

    for k in ("ch_op", "ch_gross", "take"):
        cf(ws, f"B{R[k]}:F{R[k]}", "lessThan", "0")
    cf_judge(ws, f"B{R['take_judge']}:E{R['take_judge']}")
    cf(ws, f"D{R['waste_rate']}", "greaterThan", f"$G${R['waste_rate']}")
    for k in ("take_judge",):
        for c in CHC:
            ws[f"{c}{R[k]}"].alignment = Alignment(horizontal="center")


# ---------------------------------------------------------------------------
# 出店場所分析
# ---------------------------------------------------------------------------
def build_places(wb, places):
    ws = wb.create_sheet(S_PLACE)
    title(ws, "出店場所・設置場所分析", "キッチンカーの出店場所、自販機の設置場所ごとに手取り・推定粗利を比較。材料・包材はレシピの理論値で計算。")
    ws["A3"], ws["C3"] = "集計期間（開始）", "（終了）"
    ws["B3"], ws["D3"] = f"={q(S_SET)}{SET_FY}", "=EDATE(B3,12)-1"
    for a in ("A3", "C3"):
        sty(ws[a], "sub", bold=True)
    for a in ("B3", "D3"):
        sty(ws[a], "input", FMT_DATE)
    ws["E3"] = "← 期間は上書きできます"
    ws["E3"].font = F_NOTE
    header(ws, 6, ["出店場所・設置場所", "チャネル", "出店料の形態\n(メモ)", "稼働日数", "売上\n(税抜)", "② 出店料\n場所代",
                   "③ 包材\n(理論)", "手取り額", "手取り率", "材料費\n(理論)", "推定粗利", "1日あたり\n売上", "1日あたり\n推定粗利",
                   "晴れの日\n平均売上", "雨の日\n平均売上", "総労働時間", "人時粗利"],
           [24, 12, 14, 9, 12, 11, 10, 12, 9, 11, 12, 11, 11, 11, 11, 10, 10])
    r1, r2 = 7, 6 + N_PLACE
    S = lambda x: col(S_SAL, x)  # noqa: E731
    D = lambda x: col(S_DAY, x)  # noqa: E731
    for r in range(r1, r2 + 1):
        ks = f"{S('B')},B{r},{S('C')},A{r},{per(S('A'), '$B$3', '$D$3')}"
        kd = f"{D('B')},B{r},{D('C')},A{r},{per(D('A'), '$B$3', '$D$3')}"
        for c, v in {
            4: f'=IF(A{r}="","",COUNTIFS({kd}))',
            5: f'=IF(A{r}="","",SUMIFS({S("N")},{ks}))',
            6: f'=IF(A{r}="","",{f_exp("$B$3", "$D$3", K2, f"B{r}", place=f"A{r}")})',
            7: f'=IF(A{r}="","",SUMIFS({S("P")},{ks}))',
            8: f'=IF(A{r}="","",E{r}-F{r}-G{r})',
            9: f'=IF(N(E{r})=0,"",H{r}/E{r})',
            10: f'=IF(A{r}="","",SUMIFS({S("O")},{ks}))',
            11: f'=IF(A{r}="","",H{r}-J{r})',
            12: f'=IF(N(D{r})=0,"",E{r}/D{r})',
            13: f'=IF(N(D{r})=0,"",K{r}/D{r})',
            14: f'=IF(A{r}="","",IFERROR(SUMIFS({S("N")},{ks},{S("R")},"晴れ")/COUNTIFS({kd},{D("D")},"晴れ"),"-"))',
            15: f'=IF(A{r}="","",IFERROR(SUMIFS({S("N")},{ks},{S("R")},"雨")/COUNTIFS({kd},{D("D")},"雨"),"-"))',
            16: f'=IF(A{r}="","",SUMIFS({D("I")},{kd}))',
            17: f'=IF(N(P{r})=0,"",K{r}/P{r})',
        }.items():
            ws.cell(row=r, column=c, value=v)
    spec = {1: ("input", None), 2: ("input", None), 3: ("input", None), 4: ("calc", FMT_NUM), 9: ("calc", FMT_PCT),
            16: ("calc", FMT_HOUR)}
    spec.update({c: ("calc", FMT_YEN) for c in (5, 6, 7, 8, 10, 11, 12, 13, 14, 15, 17)})
    sty_range(ws, r1, r2, spec)
    dv_list(ws, ch_list(), f"B{r1}:B{r2}")
    cf(ws, f"K{r1}:K{r2}", "lessThan", "0")
    ws.freeze_panes = "B7"
    ws.cell(row=r2 + 2, column=1, value="※ ②は経費入力で『出店場所』列に場所名を入れた販路手数料・出店料を集計。人件費は含みません（人時粗利で比較）。").font = F_NOTE
    for i, row in enumerate(places):
        for c, v in enumerate(row, start=1):
            ws.cell(row=r1 + i, column=c, value=v)


# ---------------------------------------------------------------------------
# 年間推移
# ---------------------------------------------------------------------------
def build_yearly(wb):
    ws = wb.create_sheet(S_YR)
    title(ws, "年間推移", "事業年度12か月の①〜【C】と対売上比率。比率が目標から外れた月は赤（費用は上限超、A・B・Cは下限未満）。")
    items = [("sales", "①売上高"), ("fee", "②手数料"), ("pack", "③包材"), ("take", "【A】手取り"), ("food", "④材料費"),
             ("gross", "【B】粗利"), ("labor", "⑤現場人件費"), ("rent", "⑥家賃・車両・機材"),
             ("util", "⑦光熱・通信"), ("ad", "⑧広告・雑費"), ("op", "【C】営業利益")]
    rates = [("fee", "fee"), ("pack", "pack"), ("take", "take"), ("food", "food"), ("gross", "gross"), ("labor", "labor"),
             ("rent", "rent"), ("util", "util"), ("ad", "ad"), ("op", "op"), ("fl", "fl"), ("real_fl", "real_fl")]
    labels = ["月"] + [lab for _k, lab in items] + ["②率", "③率", "A率", "④率", "B率", "⑤率", "⑥率", "⑦率", "⑧率", "C率",
                                                     "FL比率", "実質FL", "累計\n営業利益"]
    header(ws, 5, labels, [10] + [12] * len(items) + [8] * 12 + [13])
    C = {k: 2 + i for i, (k, _l) in enumerate(items)}
    RC = {k: 2 + len(items) + i for i, (k, _t) in enumerate(rates)}
    CUM = 2 + len(items) + len(rates)
    L = lambda n: get_column_letter(n)  # noqa: E731
    ws["A4"] = "目標"
    sty(ws["A4"], "sub", bold=True)
    for k, tk in rates:
        m = [t for t in TARGETS if t[0] == tk][0][4]
        sty(ws.cell(row=4, column=RC[k], value=f"={t_ref(tk, 'lo' if m == '下限以上' else 'hi')}"), "sub", FMT_PCT, True)
    r1 = 6
    for k in range(12):
        r = r1 + k
        ws.cell(row=r, column=1, value=f"={q(S_SET)}{SET_FY}" if k == 0 else f"=EDATE(A{r - 1},1)")
        ms, me = f"DATE(YEAR($A{r}),MONTH($A{r}),1)", f"EOMONTH($A{r},0)"
        v = {
            "sales": f_sales("N", ms, me), "fee": f_exp(ms, me, K2), "pack": f_exp(ms, me, K3),
            "take": f"{L(C['sales'])}{r}-{L(C['fee'])}{r}-{L(C['pack'])}{r}", "food": f"{f_food(ms, me)}+{f_exp(ms, me, K4L)}",
            "gross": f"{L(C['take'])}{r}-{L(C['food'])}{r}", "labor": f_exp(ms, me, K5),
            "rent": f"{f_exp(ms, me, K6)}+{f_dep(ms, me)}", "util": f_exp(ms, me, K7), "ad": f_exp(ms, me, K8),
            "op": f"{L(C['gross'])}{r}-SUM({L(C['labor'])}{r}:{L(C['ad'])}{r})",
        }
        for key, fml in v.items():
            ws.cell(row=r, column=C[key], value=f"={fml}")
        s = f"{L(C['sales'])}{r}"
        for key, _t in rates:
            if key == "fl":
                num = f"({L(C['food'])}{r}+{L(C['labor'])}{r})"
            elif key == "real_fl":
                num = f"({L(C['pack'])}{r}+{L(C['food'])}{r}+{L(C['labor'])}{r})"
            else:
                num = f"{L(C[key])}{r}"
            ws.cell(row=r, column=RC[key], value=f'=IFERROR({num}/{s},"-")')
        ws.cell(row=r, column=CUM, value=f"={L(C['op'])}{r}" if k == 0 else f"={L(CUM)}{r - 1}+{L(C['op'])}{r}")
    r2 = r1 + 11
    spec = {1: ("calc", FMT_MONTH), CUM: ("calc", FMT_YEN)}
    spec.update({c: ("calc", FMT_YEN) for c in C.values()})
    spec.update({c: ("calc", FMT_PCT) for c in RC.values()})
    sty_range(ws, r1, r2, spec)
    for c in C.values():
        if c in (C["take"], C["gross"], C["op"]):
            sty_range(ws, r1, r2, {c: ("key", FMT_YEN)})
    tr = r2 + 1
    ws.cell(row=tr, column=1, value="年間合計")
    for c in C.values():
        ws.cell(row=tr, column=c, value=f"=SUM({L(c)}{r1}:{L(c)}{r2})")
    s = f"{L(C['sales'])}{tr}"
    for key, _t in rates:
        if key == "fl":
            num = f"({L(C['food'])}{tr}+{L(C['labor'])}{tr})"
        elif key == "real_fl":
            num = f"({L(C['pack'])}{tr}+{L(C['food'])}{tr}+{L(C['labor'])}{tr})"
        else:
            num = f"{L(C[key])}{tr}"
        ws.cell(row=tr, column=RC[key], value=f'=IFERROR({num}/{s},"-")')
    ws.cell(row=tr, column=CUM, value=f"={L(CUM)}{r2}")
    for c in range(1, CUM + 1):
        sty(ws.cell(row=tr, column=c), "total", spec.get(c, ("", None))[1] if c > 1 else None, True)
    for key, tk in rates:
        m = [t for t in TARGETS if t[0] == tk][0][4]
        rng = f"{L(RC[key])}{r1}:{L(RC[key])}{tr}"
        cf(ws, rng, "lessThan" if m == "下限以上" else "greaterThan", f"${L(RC[key])}$4")
    cf(ws, f"{L(C['op'])}{r1}:{L(C['op'])}{tr}", "lessThan", "0")
    ws.cell(row=tr + 1, column=1, value="※ 棚卸未入力の月は④＝仕入額。売上のない月の比率は「-」。").font = F_NOTE

    # チャネル別 手取り・手取り率
    b0 = tr + 4
    ws.cell(row=b0 - 1, column=1, value="■ チャネル別 販路別手取り額【A】と手取り率の推移").font = F_BOLD
    n = len(CHANNELS)
    labs = ["月"] + [f"{c}\n手取り" for c in CHANNELS] + [f"{c}\n手取り率" for c in CHANNELS]
    for i, lab in enumerate(labs, start=1):
        cell = ws.cell(row=b0, column=i, value=lab)
        cell.font, cell.fill, cell.border = F_HEAD, FILL["head"], BORDER
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for j in range(n):
        ws.cell(row=b0, column=2 + j, value=f'={ch_name(j)}&"手取り"')
        ws.cell(row=b0, column=2 + n + j, value=f'={ch_name(j)}&"手取り率"')
        sty(ws.cell(row=b0 - 1, column=2 + n + j, value=f"={q(S_SET)}$B${SET_CH_ROW0 + j}"), "sub", FMT_PCT, True)
    for k in range(12):
        r = b0 + 1 + k
        ws.cell(row=r, column=1, value=f"=A{r1 + k}")
        ms, me = f"DATE(YEAR($A{r}),MONTH($A{r}),1)", f"EOMONTH($A{r},0)"
        for j in range(n):
            ch = ch_name(j)
            s = f_sales("N", ms, me, ch)
            ws.cell(row=r, column=2 + j, value=f"={s}-{f_exp(ms, me, K2, ch)}-{f_exp(ms, me, K3, ch)}")
            ws.cell(row=r, column=2 + n + j, value=f'=IFERROR({L(2 + j)}{r}/{s},"-")')
    spec2 = {1: ("calc", FMT_MONTH)}
    spec2.update({2 + j: ("calc", FMT_YEN) for j in range(n)})
    spec2.update({2 + n + j: ("calc", FMT_PCT) for j in range(n)})
    sty_range(ws, b0 + 1, b0 + 12, spec2)
    for j in range(n):
        Lc = L(2 + n + j)
        cf(ws, f"{Lc}{b0 + 1}:{Lc}{b0 + 12}", "lessThan", f"{Lc}${b0 - 1}")

    chart = BarChart()
    chart.type, chart.grouping, chart.overlap = "col", "stacked", 100
    chart.title = "チャネル別 手取り額【A】と営業利益【C】"
    chart.add_data(Reference(ws, min_col=2, max_col=1 + n, min_row=b0, max_row=b0 + 12), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=r1, max_row=r2))
    line = LineChart()
    line.add_data(Reference(ws, min_col=C["op"], max_col=C["op"], min_row=5, max_row=r2), titles_from_data=True)
    chart += line
    chart.height, chart.width = 9, 26
    ws.add_chart(chart, f"A{b0 + 15}")
    ws.freeze_panes = "B6"


# ---------------------------------------------------------------------------
# シミュレーション
# ---------------------------------------------------------------------------
def build_simulation(wb, sample):
    ws = wb.create_sheet(S_SIM)
    title(ws, "シミュレーション", "黄色セルを変えて試算します。実績とは連動しない試算用シートです（結果はすべて想定値）。")
    ws.column_dimensions["A"].width = 34
    for i in range(2, 13):
        ws.column_dimensions[get_column_letter(i)].width = 12
    red, fee = f"{q(S_SET)}{SET_TAX_RED}", f"{q(S_SET)}{SET_DLFEE}"

    # ① 材料費率早見表
    ws["A3"] = "① 販売価格（税込）× 1個の材料費 → 材料費率（④の目安と比較）"
    ws["A3"].font = F_BOLD
    ws["G4"], ws["H4"] = "④目標上限", f"={t_ref('food', 'hi')}"
    sty(ws["G4"], "sub")
    sty(ws["H4"], "sub", FMT_PCT)
    ws["A4"] = "材料費（円/個）＼販売価格（税込）"
    sty(ws["A4"], "sub", bold=True)
    for j, p in enumerate([650, 700, 750, 800]):
        sty(ws.cell(row=4, column=2 + j, value=p), "input", FMT_YEN, True)
    for i, cst in enumerate([120, 140, 160, 180, 200, 220, 240]):
        r = 5 + i
        sty(ws.cell(row=r, column=1, value=cst), "input", FMT_YEN, True)
        for j in range(4):
            Lc = get_column_letter(2 + j)
            sty(ws.cell(row=r, column=2 + j, value=f'=IFERROR($A{r}/({Lc}$4/(1+{red})),"-")'), "calc", FMT_PCT)
    cf(ws, "B5:E11", "greaterThan", "$H$4")

    # ② Uber Eats 価格設定
    b = 14
    ws.cell(row=b, column=1, value="② Uber Eats の価格設定：上乗せ率ごとの手数料控除後の粗利（店頭比）").font = F_BOLD
    for i, (label, v, fmt) in enumerate([("Uber Eats 手数料率", f"={fee}", FMT_PCT),
                                         ("材料費（円/個）", 150 if sample else None, FMT_YEN),
                                         ("店頭の包材費（円/個）", 6 if sample else None, FMT_YEN),
                                         ("デリバリー包材費（円/個）", 70 if sample else None, FMT_YEN)]):
        sty(ws.cell(row=b + 1 + i, column=1, value=label), "sub", bold=True)
        sty(ws.cell(row=b + 1 + i, column=2, value=v), "input", fmt)
    FEE, FOOD, PST, PDL = (f"$B${b + 1 + i}" for i in range(4))
    h = b + 7
    labels = ["店頭価格（税込）", "店頭 粗利/個"]
    for m in (0.2, 0.25, 0.3):
        labels += ["Uber価格", "手数料控除後\n粗利/個", "店頭との差"]
    for i, lab in enumerate(labels, start=1):
        c = ws.cell(row=h, column=i, value=lab)
        c.font, c.fill, c.border = F_HEAD, FILL["head"], BORDER
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[h].height = 32
    sty(ws.cell(row=h - 1, column=1, value="上乗せ率 →"), "sub", bold=True)
    for j, m in enumerate((0.2, 0.25, 0.3)):
        sty(ws.cell(row=h - 1, column=3 + j * 3, value=m), "input", FMT_PCT, True)
    for i, p in enumerate([650, 700, 750, 800]):
        r = h + 1 + i
        sty(ws.cell(row=r, column=1, value=p), "input", FMT_YEN, True)
        sty(ws.cell(row=r, column=2, value=f"=A{r}/(1+{red})-N({FOOD})-N({PST})"), "calc", FMT_YEN)
        for j in range(3):
            pc, gc, dc = (get_column_letter(3 + j * 3 + k) for k in range(3))
            sty(ws.cell(row=r, column=3 + j * 3, value=f"=ROUND(A{r}*(1+{pc}${h - 1}),-1)"), "calc", FMT_YEN)
            sty(ws.cell(row=r, column=4 + j * 3, value=f"={pc}{r}/(1+{red})*(1-{FEE})-N({FOOD})-N({PDL})"), "calc", FMT_YEN)
            sty(ws.cell(row=r, column=5 + j * 3, value=f"={gc}{r}-B{r}"), "calc", FMT_YEN)
            cf(ws, f"{dc}{r}", "lessThan", "0")
    ws.cell(row=h + 6, column=1, value="※ 店頭との差がマイナス（赤）＝店頭より1個の粗利が小さい。上乗せのほか、セット販売・トッピング追加で客単価を上げる方法も検討。").font = F_NOTE

    # ③ 月次収支シミュレーション
    b = h + 9
    ws.cell(row=b, column=1, value="③ 月次収支シミュレーション（想定値・月次収支と同じ構成）").font = F_BOLD
    hdr = ["項目"] + [f"={ch_name(i)}" for i in range(4)] + ["全体合計", "対売上比率", "目標比率", "判定"]
    for i, lab in enumerate(hdr, start=1):
        c = ws.cell(row=b + 1, column=i, value=lab)
        c.font, c.fill, c.border = F_HEAD, FILL["head"], BORDER
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ins = [("平均販売単価（税込）", [720, 730, 750, 920], FMT_YEN), ("1日あたり販売数（個）", [50, 70, 8, 15], FMT_NUM),
           ("稼働日数（日/月）", [26, 9, 30, 26], FMT_NUM), ("販路手数料・出店料率", [0.03, 0.15, 0.12, 0.35], FMT_PCT),
           ("包材費（円/個）", [8, 8, 45, 70], FMT_YEN), ("材料費（円/個）", [150, 150, 170, 150], FMT_YEN)]
    r0 = b + 2
    for i, (label, vals, fmt) in enumerate(ins):
        sty(ws.cell(row=r0 + i, column=1, value=label), "sub", bold=True)
        for j in range(4):
            sty(ws.cell(row=r0 + i, column=2 + j, value=vals[j] if sample else None), "input", fmt)
    P, Qd, D, FR, PK, FD = (r0 + i for i in range(6))
    s0 = r0 + len(ins)
    sga_in = [("④ 仕込み人件費（月・④に加算）", 60000), ("⑤ 現場人件費（月）", 330000), ("⑥ 家賃・車両・機材費（月）", 230000),
              ("⑦ 水道光熱費・通信費（月）", 75000), ("⑧ 広告宣伝費・雑費（月）", 50000)]
    for i, (label, v) in enumerate(sga_in):
        sty(ws.cell(row=s0 + i, column=1, value=label), "sub", bold=True)
        for j in range(4):
            sty(ws.cell(row=s0 + i, column=2 + j, value="-"), "calc")
        sty(ws.cell(row=s0 + i, column=6, value=v if sample else None), "input", FMT_YEN)
    o = s0 + len(sga_in) + 1
    out = [("sales", "① 売上高", lambda c: f"=N({c}{P})/(1+{red})*N({c}{Qd})*N({c}{D})", None),
           ("fee", "② 販路手数料・出店料", lambda c: f"=N({c}{FR})*{c}{o}", "fee"),
           ("pack", "③ 専用包材・消耗品費", lambda c: f"=N({c}{PK})*N({c}{Qd})*N({c}{D})", "pack"),
           ("take", "【A】販路別手取り額", lambda c: f"={c}{o}-{c}{o + 1}-{c}{o + 2}", "take"),
           ("food", "④ 仕込み材料費（材料＋仕込み人件費）", lambda c: f"=N({c}{FD})*N({c}{Qd})*N({c}{D})", "food"),
           ("gross", "【B】事業全体の粗利", None, "gross"),
           ("sga", "販管費（⑤〜⑧）", None, None),
           ("op", "【C】営業利益", None, "op")]
    for i, (k, label, fn, tk) in enumerate(out):
        r = o + i
        sty(ws.cell(row=r, column=1, value=label), "key" if k in ("take", "gross", "op") else "sub", bold=True)
        for j in range(4):
            c = get_column_letter(2 + j)
            sty(ws.cell(row=r, column=2 + j, value=fn(c) if fn else "-"), "calc", FMT_YEN)
        if k == "gross":
            tv = f"=F{o + 3}-F{o + 4}"
        elif k == "sga":
            tv = f"=SUM(F{s0 + 1}:F{s0 + len(sga_in) - 1})"
        elif k == "food":
            tv = f"=SUM(B{r}:E{r})+N(F{s0})"
        elif k == "op":
            tv = f"=F{o + 5}-F{o + 6}"
        else:
            tv = f"=SUM(B{r}:E{r})"
        sty(ws.cell(row=r, column=6, value=tv), "key" if k in ("take", "gross", "op") else "total", FMT_YEN, True)
        sty(ws.cell(row=r, column=7, value=f"=IFERROR(F{r}/$F${o},0)"), "total", FMT_PCT, True)
        sty(ws.cell(row=r, column=8, value=target_text(tk) if tk else "-"), "calc")
        sty(ws.cell(row=r, column=9, value=judge(f"G{r}", tk) if tk else "-"), "calc")
    rr = o + len(out)
    sty(ws.cell(row=rr, column=1, value="実質FL比率（③＋④＋⑤）"), "sub", bold=True)
    sty(ws.cell(row=rr, column=7, value=f"=IFERROR((F{o + 2}+F{o + 4}+F{s0 + 1})/F{o},0)"), "total", FMT_PCT, True)
    sty(ws.cell(row=rr, column=8, value=target_text("real_fl")), "calc")
    sty(ws.cell(row=rr, column=9, value=judge(f"G{rr}", "real_fl")), "calc")
    sty(ws.cell(row=rr + 1, column=1, value="チャネル別 手取り率"), "sub", bold=True)
    for j in range(4):
        c = get_column_letter(2 + j)
        sty(ws.cell(row=rr + 1, column=2 + j, value=f'=IFERROR({c}{o + 3}/{c}{o},"-")'), "calc", FMT_PCT)
    cf_judge(ws, f"I{o}:I{rr}")
    ws.cell(row=rr + 3, column=1, value="※ 入力値はすべて仮の想定です。月次収支の実績を転記すると精度が上がります。").font = F_NOTE
    if sample:
        ws.cell(row=rr + 4, column=1, value="※ サンプル値は動作確認用の架空の数値です。").font = F_NOTE


# ---------------------------------------------------------------------------
# サンプルデータ（架空）
# ---------------------------------------------------------------------------
KC_PLACES = [("駅前広場（サンプル）", "キッチンカー", "売上の15%"), ("公園イベント（サンプル）", "キッチンカー", "売上の15%")]
VM_PLACES = [("〇〇スーパー前（サンプル）", "自販機", "歩合10%＋定額")]


def fill_sample(wb, fy):
    rnd = random.Random(7)
    sal, day, exp, stk = wb[S_SAL], wb[S_DAY], wb[S_EXP], wb[S_STK]
    price = {p[0]: p[3] for p in SAMPLE_PRODUCTS}
    pos = {"s": 4, "d": 4, "e": 4}

    def put(ws, key, values):
        for c, v in enumerate(values, start=1):
            if v not in (None, ""):
                ws.cell(row=pos[key], column=c, value=v)
        pos[key] += 1

    months = [fy, (fy.replace(day=28) + dt.timedelta(days=4)).replace(day=1)]
    for m0 in months:
        m_end = (m0.replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1)
        kc = {p[0]: 0 for p in KC_PLACES}
        tot = {ch: 0 for ch in CHANNELS}
        d = m0
        while d <= m_end:
            wd = d.weekday()
            w = rnd.choice(["晴れ", "晴れ", "晴れ", "曇り", "雨"])
            wf = 0.6 if w == "雨" else 1.0
            if wd != 2:  # 実店舗：水曜定休
                sold = 0
                for n, base in [("バナナチョコ生クリーム", 16), ("いちご生クリーム", 13), ("カスタードバナナ", 8), ("ツナチーズ", 6)]:
                    qty = max(0, int(rnd.gauss(base * (1.5 if wd >= 5 else 1) * wf, base * 0.2)))
                    put(sal, "s", [d, "実店舗", None, "イートイン" if rnd.random() < 0.15 else "持ち帰り", n, qty])
                    tot["実店舗"] += qty * price[n]
                    sold += qty
                put(day, "d", [d, "実店舗", None, w, sold + rnd.choice([0, 1, 2, 3]), 0, 9.0, 0.5])
            if wd >= 5:  # キッチンカー：土日
                place = KC_PLACES[0][0] if wd == 5 else KC_PLACES[1][0]
                sold = 0
                for n, base in [("バナナチョコ生クリーム", 32), ("いちご生クリーム", 24), ("ツナチーズ", 10)]:
                    qty = max(0, int(rnd.gauss(base * wf * (1.2 if wd == 6 else 1), base * 0.2)))
                    put(sal, "s", [d, "キッチンカー", place, "持ち帰り", n, qty])
                    kc[place] += qty * price[n]
                    tot["キッチンカー"] += qty * price[n]
                    sold += qty
                put(day, "d", [d, "キッチンカー", place, w, sold + rnd.choice([0, 2, 4]), 2.0, 7.0, 2.0])
            vm = VM_PLACES[0][0]
            qty = max(0, int(rnd.gauss(8, 2)))
            put(sal, "s", [d, "自販機", vm, "持ち帰り", "冷やしクレープ いちご", qty, rnd.choice([0, 0, 0, 1]) or None])
            tot["自販機"] += qty * price["冷やしクレープ いちご"]
            if d.day % 3 == 1:
                put(day, "d", [d, "自販機", vm, w, 27, 1.5, 0, 1.0])
            if wd != 2:
                for n, base in [("UE バナナチョコ生クリーム", 7), ("UE いちご生クリーム", 5)]:
                    qty = max(0, int(rnd.gauss(base * (1.4 if w == "雨" else 1), 2)))
                    put(sal, "s", [d, "Uber Eats", None, "持ち帰り", n, qty])
                    tot["Uber Eats"] += qty * price[n]
                put(day, "d", [d, "Uber Eats", None, w, None, 0, 1.5, 0])
            d += dt.timedelta(days=1)
        e = lambda x: dt.date(m0.year, m0.month, x)  # noqa: E731
        rows = [
            (e(5), "食材仕入", COMMON, None, "食材卸（サンプル）", "一括仕込み用食材", 420000),
            (e(5), "包材・消耗品", "実店舗", None, "包材店（サンプル）", "巻紙・袋", 30000),
            (e(6), "包材・消耗品", "キッチンカー", None, "包材店（サンプル）", "巻紙・袋", 16000),
            (e(6), "自販機用容器・ラベル", "自販機", None, "包材店（サンプル）", "容器・ラベル・スプーン", 14000),
            (e(6), "デリバリー専用包材", "Uber Eats", None, "包材店（サンプル）", "デリバリー容器等", 26000),
            (e(28), "決済手数料", "実店舗", None, "決済代行", "キャッシュレス手数料", round(tot["実店舗"] * 0.02)),
            (e(28), "決済手数料", "キッチンカー", None, "決済代行", "キャッシュレス手数料", round(tot["キッチンカー"] * 0.02)),
            (e(28), "自販機設置場所代（歩合）", "自販機", VM_PLACES[0][0], "設置先", "売上歩合10%", round(tot["自販機"] * 0.10)),
            (e(28), "自販機設置場所代（定額）", "自販機", VM_PLACES[0][0], "設置先", "定額", 5500),
            (e(28), "デリバリー手数料", "Uber Eats", None, "デリバリー事業者", "月次明細の手数料", round(tot["Uber Eats"] * 0.35)),
            (e(25), "現場人件費", "実店舗", None, "", "店舗スタッフ", 240000),
            (e(25), "現場人件費", "キッチンカー", None, "", "キッチンカースタッフ", 90000),
            (e(25), "仕込み人件費", COMMON, None, "", "一括仕込み・自販機用製造・補充", 60000),
            (e(27), "店舗家賃", "実店舗", None, "家主（サンプル）", "店舗家賃", 165000),
            (e(27), "駐車場代", "キッチンカー", None, "月極（サンプル）", "保管場所", 16500),
            (e(27), "自販機リース料", "自販機", None, "リース会社（サンプル）", "月額リース", 22000),
            (e(28), "燃料費", "キッチンカー", None, "GS", "ガソリン・ガス", 15000),
            (e(20), "水道光熱費", "実店舗", None, "電力会社等", "電気・ガス・水道", 55000),
            (e(20), "自販機電気代", "自販機", None, "設置先", "電気代", 6600),
            (e(15), "通信費", COMMON, None, "通信会社", "ネット・POS月額", 11000),
            (e(15), "広告宣伝費", COMMON, None, "広告媒体", "SNS広告・チラシ", 22000),
            (e(15), "支払報酬", COMMON, None, "会計事務所", "顧問料", 22000),
        ]
        rows += [(e(28), "出店料", "キッチンカー", p, "主催者（サンプル）", "売上の15%", round(v * 0.15)) for p, v in kc.items()]
        for row in rows:
            put(exp, "e", list(row))
        # 店舗での一括仕込み時間（実店舗として記録）
        put(day, "d", [m_end, "実店舗", "", "", None, 40.0, 0, 0, "", "", "", "", "", "", "", "月間の一括仕込み時間（まとめて記録）"])
    r = 4
    for d, v in [(fy - dt.timedelta(days=1), 30000), (months[1] - dt.timedelta(days=1), 35000),
                 ((months[1].replace(day=28) + dt.timedelta(days=4)).replace(day=1) - dt.timedelta(days=1), 32000)]:
        for c, x in enumerate([d, v, "（サンプル）"], start=1):
            stk.cell(row=r, column=c, value=x)
        r += 1


# ---------------------------------------------------------------------------
def build(out, *, sample, shop, fy, fill=None):
    """fill: 保存前にブックへ実データを書き込む関数（wb を受け取る）。お店専用ブックの作成に使う。"""
    wb = Workbook()
    wb.remove(wb.active)
    build_guide(wb, sample)
    build_settings(wb, shop, fy, sample)
    build_pl(wb)
    build_channel(wb)
    build_places(wb, KC_PLACES + VM_PLACES if sample else [])
    build_yearly(wb)
    build_simulation(wb, sample)
    build_daily(wb)
    build_sales(wb)
    build_expenses(wb)
    build_stock(wb)
    build_materials(wb, sample)
    build_recipes(wb, sample)
    build_products(wb, sample)
    build_expense_master(wb)
    build_equipment(wb, fy, sample)
    if sample:
        fill_sample(wb, fy)
    if fill:
        fill(wb)
    colors = {S_GUIDE: "7F7F7F", S_SET: "7F7F7F", S_PL: "C00000", S_CH: "548235", S_PLACE: "548235", S_YR: "548235",
              S_SIM: "C55A11", S_DAY: "2E75B6", S_SAL: "2E75B6", S_EXP: "2E75B6", S_STK: "2E75B6", S_MAT: "BF8F00",
              S_REC: "BF8F00", S_PRD: "BF8F00", S_EXM: "BF8F00", S_EQP: "BF8F00"}
    for name, color in colors.items():
        wb[name].sheet_properties.tabColor = color
    wb.active = wb.sheetnames.index(S_PL)
    wb.calculation.fullCalcOnLoad = True
    wb.save(out)
    return out


def main():
    ap = argparse.ArgumentParser(description="クレープ店 収支管理ブックを生成")
    ap.add_argument("--out", required=True)
    ap.add_argument("--sample", action="store_true", help="動作確認用の架空データを入れる")
    ap.add_argument("--shop", default="（店舗名）")
    ap.add_argument("--fy-start", default=None, help="事業年度の開始日 YYYY-MM-DD（省略時は今年の1月1日）")
    a = ap.parse_args()
    fy = dt.date.fromisoformat(a.fy_start) if a.fy_start else dt.date(dt.date.today().year, 1, 1)
    print(build(a.out, sample=a.sample, shop=a.shop, fy=fy))


if __name__ == "__main__":
    main()
