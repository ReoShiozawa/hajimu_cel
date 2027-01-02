"""Exercise two independent interpreter processes; inspect OOXML cells without the package."""
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import zipfile
import xml.etree.ElementTree as ET

runtime,plugin = map(lambda s: Path(s).resolve(),sys.argv[1:3])
ns={"s":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
def digest(path):return hashlib.sha256(path.read_bytes()).hexdigest()

with tempfile.TemporaryDirectory() as tmp:
    d=Path(tmp)
    def script(name,code):
        p=d/(name+".jp")
        p.write_text(f'取り込む "{plugin.as_posix()}" として C\n'+code+"\n",encoding="utf-8")
        return p
    def run(name,code):
        out=subprocess.run([runtime,script(name,code)],cwd=d,timeout=60,encoding="utf-8",capture_output=True)
        assert out.returncode==0 and not out.stderr,(out.returncode,out.stderr[-1200:])
        return out.stdout.splitlines()
    cells=[[i/8,("=2+2" if i==19 else f"部品{i}"), bool(i%2)] for i in range(1024)]
    jp=['var book=C["新規作成"]()', 'var sheet=C["シート追加"](book,"測定")',
        'var second=C["シート追加"](book,"説明")','print(C["行末追加"](second,0,[["元データ",null]]))']
    for n in range(0,len(cells),256):
        page=json.dumps(cells[n:n+256],ensure_ascii=False)
        jp.append(f'print(C["append_rows"](sheet,{n},{page}))')
    jp += ['print(C["append_rows"](sheet,1,[["stale"]])==false)',
           'print(C["append_rows"](sheet,1024,[["x"],["x","y"]])==false)',
           'print(C["append_rows"](sheet,1024,[[[1]]])==false)',
           'print(C["セル数式"](second,"B2","=1+7"))','print(C["新規ファイル保存"](book,"model.xlsx"))',
           'print(C["save_new"](book,"model.xlsx")==false)', 'print(C["閉じる"](book))']
    assert run("create","\n".join(jp))==["真"]*(len(jp)-3)
    target=d/'model.xlsx';initial=target.read_bytes()
    with zipfile.ZipFile(target) as z:
        xml=ET.fromstring(z.read("xl/worksheets/sheet1.xml")); entries={x.attrib["r"]:x for x in xml.findall(".//s:c",ns)}
        for i,(number,text,flag) in enumerate(cells,1):
            assert float(entries[f"A{i}"].find("s:v",ns).text)==number
            c=entries[f"B{i}"]; assert c.attrib["t"]=="inlineStr" and c.find(".//s:t",ns).text==text and c.find("s:f",ns) is None
            assert (entries[f"C{i}"].find("s:v",ns).text=="1")==flag
        xml=ET.fromstring(z.read("xl/worksheets/sheet2.xml")); assert xml.find(".//s:f",ns).text=="1+7"
    def holder(action):
        # A ready marker and blocking stdin give deterministic ordering (no sleeping to guess access).
        ready=d/"ready.csv";marker=ready if not ready.exists() else d/("ready-"+action+".csv")
        code='''var b=C["排他編集"]("model.xlsx")
print(b>0)
var s=C["シート"](b,"説明")
print(C["セル設定"](s,"A1","編集後"))
print(C["保存"](b)==false)
C["CSV書出"]("MARKER",[["ready"]])
入力()
print(C["排他確定"](b))
'''.replace("MARKER",marker.name)
        proc=subprocess.Popen([runtime,script("holder-"+action,code)],cwd=d,stdin=subprocess.PIPE,
                              stdout=subprocess.PIPE,stderr=subprocess.PIPE,encoding="utf-8")
        try:
            for _ in range(500):
                if marker.exists():break
                if proc.poll() is not None:raise AssertionError(proc.communicate())
                time.sleep(.01)
            assert marker.exists()
        except BaseException:
            proc.kill();proc.communicate();raise
        return proc
    proc=holder("commit")
    try:
        assert run("contend",'print(C["edit_open"]("model.xlsx")==0)')==["真"]
        out,err=proc.communicate("\n",timeout=15)
        assert proc.returncode==0 and not err and out.splitlines()==["真"]*4,(out,err)
    finally:
        if proc.poll() is None:proc.kill();proc.communicate()
    assert target.read_bytes()!=initial
    assert run("readback",'''var br=C["開く"]("model.xlsx")
var s=C["シート"](br,"説明")
print(C["セル取得"](s,"A1")=="編集後")
print(C["閉じる"](br))''')==["真","真"]
    proc=holder("stale")
    try:
        target.write_bytes(initial)  # A non-cooperating writer uses a different, valid workbook.
        out,err=proc.communicate("\n",timeout=15)
        assert proc.returncode==0 and not err and out.splitlines()==["真"]*3+["偽"],(out,err)
        assert target.read_bytes()==initial
    finally:
        if proc.poll() is None:proc.kill();proc.communicate()
    proc=holder("cancel")
    proc.kill();proc.communicate(timeout=15)
    assert target.read_bytes()==initial
    assert run("recover",'''var b=C["edit_open"]("model.xlsx")
print(b>0)
print(C["閉じる"](b))''')==["真","真"]
    assert (d/"model.xlsx.jp-cel.lock").stat().st_size==0
    if sys.platform!="win32":
        (d/"alias.xlsx").symlink_to(target)
        assert run("symlink",'var b=C["新規作成"]()\nprint(C["save_new"](b,"alias.xlsx")==false)\nprint(C["edit_open"]("alias.xlsx")==0)')==["真","真"]
        assert digest(target)==hashlib.sha256(initial).hexdigest()
    # Refuse aliases for the document and its locking inode, maintaining the original data.
    os.link(target,d/"hard.xlsx")
    assert run("hard-doc",'print(C["edit_open"]("model.xlsx")==0)')==["真"]
    (d/"hard.xlsx").unlink()
    os.link(d/"model.xlsx.jp-cel.lock",d/"alias-lock")
    assert run("hard-lock",'print(C["edit_open"]("model.xlsx")==0)')==["真"]
    (d/"alias-lock").unlink()
    assert digest(target)==hashlib.sha256(initial).hexdigest()
    assert not list(d.glob(".jp-cel-*.tmp"))
print("PASS guarded workbook: 3072 exact OOXML cells, formula/string, competing edit, stale bytes, worker exit, no-overwrite")
