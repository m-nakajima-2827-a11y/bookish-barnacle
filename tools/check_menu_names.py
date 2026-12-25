"""商品名の検収スクリプト。deliverables/ の全ファイル（xlsx・pptx）を検査します。
使い方: python3 tools/check_menu_names.py   （誤りがあれば一覧を表示し、終了コード1）"""
import glob, re, sys
from openpyxl import load_workbook
from pptx import Presentation

NG = {"はなな": "バナナ", "ばなな": "バナナ", "ハナナ": "バナナ"}
STORE = ["生クリーム", "チョコ生クリーム", "カスタード生クリーム", "レアチーズ生クリーム", "いちご生クリーム",
         "バナナ生クリーム", "ブルーベリー生クリーム", "いちごバナナ生クリーム", "バナナブルーベリー生クリーム",
         "いちごブルーベリー生クリーム", "キャラメル生クリーム", "バナナキャラメル生クリーム", "ティラミス",
         "モンブラン", "小倉生クリーム", "紅イモ生クリーム"]
DRINK = ["ジュース各種", "ホットコーヒー", "ホットカフェオレ", "バナナオレ", "いちごみるく", "黒糖ミルク"]


def texts():
    for p in sorted(glob.glob("deliverables/*.xlsx")):
        for ws in load_workbook(p):
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str):
                        yield f"{p}［{ws.title}!{c.coordinate}］", c.value
    for p in sorted(glob.glob("deliverables/*.pptx")):
        for i, sl in enumerate(Presentation(p).slides, 1):
            for sh in sl.shapes:
                if sh.has_text_frame:
                    yield f"{p}［スライド{i}］", sh.text_frame.text
                if sh.has_table:
                    for r in sh.table.rows:
                        for c in r.cells:
                            yield f"{p}［スライド{i}・表］", c.text
                if sh.has_chart:
                    for pl in sh.chart.plots:
                        for cat in pl.categories:
                            yield f"{p}［スライド{i}・グラフ］", str(cat)
            if sl.has_notes_slide:
                yield f"{p}［スライド{i}・ノート］", sl.notes_slide.notes_text_frame.text


errors = []
for loc, t in texts():
    for ng, ok in NG.items():
        if ng in t:
            errors.append(f"{loc}: 「{ng}」→「{ok}」")
    for m in re.finditer(r"[ぁ-んァ-ヶー一-龠]+生クリーム", t):
        if m.group(0) not in STORE:
            errors.append(f"{loc}: メニューにない商品名「{m.group(0)}」")
for p in glob.glob("deliverables/*2拠点版.xlsx"):
    ws = load_workbook(p)["店舗＋自販機の損益分岐"]
    if [ws[f"G{r}"].value for r in range(5, 21)] != STORE:
        errors.append(f"{p}: 店舗メニュー（クレープ16品）が公式名と一致しません")
    if [ws[f"G{r}"].value for r in range(23, 29)] != DRINK:
        errors.append(f"{p}: 店舗メニュー（ドリンク6品）が公式名と一致しません")
print("\n".join(errors) if errors else "検収OK：商品名の誤りはありません")
sys.exit(1 if errors else 0)
