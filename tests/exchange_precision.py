import csv
from pathlib import Path
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from math import nextafter,inf
import re

runtime=Path(sys.argv[1]).resolve()
plugin=Path(sys.argv[2]).resolve()
ns={"x":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
with tempfile.TemporaryDirectory() as tmp:
    root=Path(tmp);p=root/"case.jp"
    def run(src):
        p.write_text(f'取り込む "{plugin}" として C\n'+src,encoding="utf8")
        r=subprocess.run([runtime,p],cwd=root,check=True,capture_output=True,text=True,timeout=30)
        assert not r.stderr,r
        return r.stdout.splitlines()
    n=nextafter(1.0,inf)
    assert run(f'''var book = C["新規作成"]()
var sh = C["シート追加"](book,"precision")
print(C["セル設定"](sh,"A1",{n:.17g}))
print(C["セル設定"](sh,"B1","\t=1+1"))
print(C["セル数式"](sh,"C1","=1+2"))
print(C["範囲を表計算CSVへ"](sh,"A1:C1","safe.csv"))
print(C["別名保存"](book,"value.xlsx"))
C["閉じる"](book)
var back = C["開く"]("value.xlsx")
var sheet_id = C["シート"](back,"precision")
print(C["セル取得"](sheet_id,"A1") == {n:.17g})
C["閉じる"](back)
''')==["真"]*6
    with zipfile.ZipFile(root/"value.xlsx") as z:
        members={name:z.read(name) for name in z.namelist()}
        xml=ET.fromstring(members["xl/worksheets/sheet1.xml"])
        assert float(xml.find(".//x:c[@r='A1']/x:v",ns).text)==n
        assert xml.find(".//x:c[@r='B1']",ns).attrib["t"]=="inlineStr"
    with (root/"safe.csv").open(newline="",encoding="utf8") as f:
        row=next(csv.reader(f));assert float(row[0])==n and row[1:]==["'\t=1+1","'=1+2"],row
    # 外部XLSXの数値欄に悪意ある式を入れても、<f>がなければ式に昇格しない。
    members["xl/worksheets/sheet1.xml"]=re.sub(rb'(<c\b[^>]*\br="A1"[^>]*><v>).*?(</v>)',rb'\g<1>=1+1\g<2>',members["xl/worksheets/sheet1.xml"])
    with zipfile.ZipFile(root/"external.xlsx","w",zipfile.ZIP_DEFLATED) as z:
        for name,data in members.items():z.writestr(name,data)
    assert run('''var book = C["開く"]("external.xlsx")
var sh = C["シート"](book,"precision")
print(C["セル型"](sh,"A1"))
print(C["セル取得"](sh,"A1"))
print(C["別名保存"](book,"external-safe.xlsx"))
C["閉じる"](book)
''')==["文字列","=1+1","真"]
    with zipfile.ZipFile(root/"external-safe.xlsx") as z:
        cell=ET.fromstring(z.read("xl/worksheets/sheet1.xml")).find(".//x:c[@r='A1']",ns)
        assert cell.attrib["t"]=="inlineStr" and cell.find("x:f",ns) is None
    # 安全な書出先検査: symlinkをたどらない
    (root/"keep.csv").write_text("original",encoding="utf8")
    if sys.platform!="win32":
        (root/"link.csv").symlink_to(root/"keep.csv")
        assert run('print(C["CSV書出"]("link.csv",[["changed"]]))')==["偽"]
        assert (root/"keep.csv").read_text()=="original"
    assert not list(root.glob(".jp-cel-*.tmp"))
print("PASS actual XLSX precision roundtrip, formula type safety, explicit CSV and atomic target")
