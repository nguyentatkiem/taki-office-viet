# Kiểm tra cấu trúc a:tbl (thứ tự con tcPr/ln, phủ ô gộp, cờ hMerge/vMerge, txBody) + đọc lại bằng python-pptx.
# Dùng: python3 validate-table.py tep.pptx → dòng cuối "OK" hoặc "ERRORS:".
import sys, zipfile, re, json
from lxml import etree
from pptx import Presentation
A="{http://schemas.openxmlformats.org/drawingml/2006/main}"
TCPR=["lnL","lnR","lnT","lnB","lnTlToBr","lnBlToTr","cell3D","FILL","headers","extLst"]
FILLS={"noFill","solidFill","gradFill","blipFill","pattFill","grpFill"}
LN=["FILL","prstDash","custDash","round","bevel","miter","headEnd","tailEnd","extLst"]
def rank(order,n):
    n=etree.QName(n).localname
    return order.index("FILL" if n in FILLS else n)
errs=[]
f=sys.argv[1]
z=zipfile.ZipFile(f)
for name in z.namelist():
    if not re.match(r"ppt/slides/slide\d+\.xml$",name): continue
    root=etree.fromstring(z.read(name))
    for ti,tbl in enumerate(root.iter(A+"tbl")):
        cols=tbl.findall(A+"tblGrid/"+A+"gridCol")
        C=len(cols)
        trs=tbl.findall(A+"tr")
        R=len(trs)
        for c in cols:
            if not re.fullmatch(r"\d+",c.get("w","")): errs.append(f"{name} t{ti} gridCol w={c.get('w')}")
        cover=[[None]*C for _ in range(R)]
        for r,tr in enumerate(trs):
            if not re.fullmatch(r"\d+",tr.get("h","")): errs.append(f"{name} t{ti} r{r} h={tr.get('h')}")
            tcs=tr.findall(A+"tc")
            if len(tcs)!=C: errs.append(f"{name} t{ti} row{r} has {len(tcs)} tc, grid {C}")
            for c,tc in enumerate(tcs):
                kids=[etree.QName(k).localname for k in tc]
                tx=tc.find(A+"txBody")
                if tx is None: errs.append(f"{name} t{ti} ({r},{c}) no txBody")
                else:
                    tk=[etree.QName(k).localname for k in tx]
                    if not tk or tk[0]!="bodyPr" or "p" not in tk: errs.append(f"{name} t{ti} ({r},{c}) bad txBody {tk}")
                order=[k for k in kids]
                exp=[k for k in ["txBody","tcPr","extLst"] if k in order]
                if order!=exp: errs.append(f"{name} t{ti} ({r},{c}) tc child order {order}")
                pr=tc.find(A+"tcPr")
                if pr is not None:
                    rk=[rank(TCPR,k.tag) for k in pr]
                    if rk!=sorted(rk): errs.append(f"{name} t{ti} ({r},{c}) tcPr order {[etree.QName(k).localname for k in pr]}")
                    for ln in pr:
                        if etree.QName(ln).localname.startswith("ln"):
                            rk=[rank(LN,k.tag) for k in ln]
                            if rk!=sorted(rk): errs.append(f"{name} t{ti} ({r},{c}) ln order")
                gs=int(tc.get("gridSpan","1")); rs=int(tc.get("rowSpan","1"))
                hm=tc.get("hMerge") in ("1","true"); vm=tc.get("vMerge") in ("1","true")
                if not hm and not vm:
                    if r+rs>R or c+gs>C: errs.append(f"{name} t{ti} ({r},{c}) span out of table")
                    for i in range(r,min(R,r+rs)):
                        for j in range(c,min(C,c+gs)):
                            if cover[i][j] is not None and (i,j)!=(r,c): errs.append(f"{name} t{ti} ({i},{j}) double-covered")
                            cover[i][j]=(r,c)
        for r,tr in enumerate(trs):
            for c,tc in enumerate(tr.findall(A+"tc")):
                if c>=C: continue
                hm=tc.get("hMerge") in ("1","true"); vm=tc.get("vMerge") in ("1","true")
                a=cover[r][c]
                if a is None: errs.append(f"{name} t{ti} ({r},{c}) uncovered")
                elif a==(r,c):
                    if hm or vm: errs.append(f"{name} t{ti} ({r},{c}) anchor flagged merge")
                else:
                    if hm != (c>a[1]) or vm != (r>a[0]): errs.append(f"{name} t{ti} ({r},{c}) wrong merge flags hm={hm} vm={vm} anchor={a}")
                    if tc.get("gridSpan") or tc.get("rowSpan"): errs.append(f"{name} t{ti} ({r},{c}) covered cell has span")
        # frame ext vs sums
        gf=tbl.getparent().getparent().getparent()
        ext=gf.find("{http://schemas.openxmlformats.org/presentationml/2006/main}xfrm/"+A+"ext")
        if ext is not None:
            sw=sum(int(c.get("w")) for c in cols); sh=sum(int(t.get("h")) for t in trs)
            print(f"{name} t{ti}: ext {ext.get('cx')}x{ext.get('cy')} sum {sw}x{sh} grid {R}x{C}")
try:
    p=Presentation(f)
    for s in p.slides:
        for sh in s.shapes:
            if sh.has_table:
                print("py-pptx:", [[c.text for c in r.cells] for r in sh.table.rows])
except Exception as e: errs.append("python-pptx: "+repr(e))
print("ERRORS:" if errs else "OK", *errs, sep="\n  ")
