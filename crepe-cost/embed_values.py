# -*- coding: utf-8 -*-
"""関数の計算結果（キャッシュ値）をブックに埋め込む。

openpyxl で作ったブックは関数だけが入り、計算結果が保存されない。
自動で再計算しないアプリ・プレビューでも値が見えるよう、
LibreOffice で再計算した値を元ブックの各セルに <v> として書き込む。
使い方: python embed_values.py <ブック.xlsx>
"""
import datetime
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl
from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
EPOCH = datetime.datetime(1899, 12, 30)


def recalc_values(path):
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", tmp, path],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    out = os.path.join(tmp, os.path.basename(path))
    wb = openpyxl.load_workbook(out, data_only=True)
    vals = {ws.title: {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None}
            for ws in wb}
    shutil.rmtree(tmp)
    return vals


def sheet_files(z):
    wbx = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = {r.get("Id"): r.get("Target") for r in rels.findall(f"{{{PNS}}}Relationship")}
    res = {}
    for s in wbx.find(f"{{{NS}}}sheets"):
        t = target[s.get(f"{{{RNS}}}id")]
        t = t.lstrip("/")
        res["xl/" + t if not t.startswith("xl/") else t] = s.get("name")
    return res


def main(path):
    vals = recalc_values(path)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
        smap = sheet_files(z)
    filled = 0
    for fname, sname in smap.items():
        root = etree.fromstring(files[fname])
        sv = vals.get(sname, {})
        for c in root.iter(f"{{{NS}}}c"):
            f = c.find(f"{{{NS}}}f")
            if f is None:
                continue
            for old in c.findall(f"{{{NS}}}v"):
                c.remove(old)
            v = sv.get(c.get("r"))
            if v is None:
                v = ""
            if isinstance(v, str) and v.startswith("#"):
                continue
            ve = etree.SubElement(c, f"{{{NS}}}v")
            if isinstance(v, bool):
                c.set("t", "b")
                ve.text = "1" if v else "0"
            elif isinstance(v, (int, float)):
                c.attrib.pop("t", None)
                ve.text = repr(float(v)) if isinstance(v, float) else str(v)
            elif isinstance(v, datetime.datetime):
                c.attrib.pop("t", None)
                ve.text = repr((v - EPOCH).total_seconds() / 86400)
            elif isinstance(v, datetime.date):
                c.attrib.pop("t", None)
                ve.text = str((datetime.datetime(v.year, v.month, v.day) - EPOCH).days)
            else:
                c.set("t", "str")
                ve.text = str(v)
            filled += 1
        files[fname] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    tmp = path + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in files.items():
            z.writestr(n, data)
    os.replace(tmp, path)
    print(f"embedded {filled} values")


if __name__ == "__main__":
    main(sys.argv[1])
