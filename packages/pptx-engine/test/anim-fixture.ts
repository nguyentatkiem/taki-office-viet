// Tệp mẫu hư cấu cho kiểm thử hoạt ảnh (dùng chung).
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import JSZip from "jszip";

export const tmp = () => mkdtempSync(path.join(os.tmpdir(), "pptanim-"));

/** Ba hình chữ nhật có chữ (spid 2, 3, 4) do python-pptx tạo. */
export function base(): Uint8Array {
  const f = path.join(tmp(), "a.pptx");
  execFileSync("python3", ["-c", `
import sys
from pptx import Presentation
from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE
p = Presentation()
s = p.slides.add_slide(p.slide_layouts[6])
for i, name in enumerate(["Tiêu đề", "Hình A", "Hình B"]):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1 + i * 2.5), Inches(2), Inches(2), Inches(1))
    sh.name = name
    sh.text_frame.text = name
p.save(sys.argv[1])
`, f]);
  return new Uint8Array(readFileSync(f));
}

const tgt = (id: number) => `<p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>`;
const vis = (id: number, n: number) => `<p:set><p:cBhvr><p:cTn id="${n}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>${tgt(id)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
// Như PowerPoint ghi: bấm 1 = Mờ dần (spid 2) + cùng lúc Bay vào từ trái (spid 3, trễ 0,25 s), sau đó Nhịp đập (spid 2);
// bấm 2 = Quét thoát từ trên (spid 3) và một đường chuyển động (không hỗ trợ → giữ nguyên); kèm chuỗi tương tác.
const TIMING = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
 <p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
  <p:par><p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${vis(2, 6)}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/>${tgt(2)}</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>
  <p:par><p:cTn id="8" presetID="2" presetClass="entr" presetSubtype="8" fill="hold" grpId="0" nodeType="withEffect"><p:stCondLst><p:cond delay="250"/></p:stCondLst><p:childTnLst>${vis(3, 9)}<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="10" dur="750" fill="hold"/>${tgt(3)}<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="0-#ppt_w/2"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim></p:childTnLst></p:cTn></p:par>
 </p:childTnLst></p:cTn></p:par>
 <p:par><p:cTn id="11" fill="hold"><p:stCondLst><p:cond delay="1000"/></p:stCondLst><p:childTnLst>
  <p:par><p:cTn id="12" presetID="26" presetClass="emph" presetSubtype="0" fill="hold" grpId="1" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animScale><p:cBhvr><p:cTn id="13" dur="250" autoRev="1" fill="hold"/>${tgt(2)}</p:cBhvr><p:by x="105000" y="105000"/></p:animScale></p:childTnLst></p:cTn></p:par>
 </p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:par>
<p:par><p:cTn id="14" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
 <p:par><p:cTn id="15" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
  <p:par><p:cTn id="16" presetID="22" presetClass="exit" presetSubtype="1" fill="hold" grpId="1" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animEffect transition="out" filter="wipe(down)"><p:cBhvr><p:cTn id="17" dur="500"/>${tgt(3)}</p:cBhvr></p:animEffect><p:set><p:cBhvr><p:cTn id="18" dur="1" fill="hold"><p:stCondLst><p:cond delay="499"/></p:stCondLst></p:cTn>${tgt(3)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="hidden"/></p:to></p:set></p:childTnLst></p:cTn></p:par>
  <p:par><p:cTn id="19" presetID="0" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" grpId="2" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animMotion origin="layout" path="M 0 0 L 0.25 0.1 E" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn id="20" dur="2000" fill="hold"/>${tgt(4)}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion></p:childTnLst></p:cTn></p:par>
 </p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="21" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0">${tgt(4)}</p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="22" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="23" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="24" presetID="26" presetClass="emph" presetSubtype="0" fill="hold" grpId="3" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animScale><p:cBhvr><p:cTn id="25" dur="250" autoRev="1" fill="hold"/>${tgt(2)}</p:cBhvr><p:by x="105000" y="105000"/></p:animScale></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="2" grpId="0" animBg="1"/><p:bldP spid="3" grpId="0" animBg="1"/></p:bldLst></p:timing>`.replace(/\n\s*/g, "");

export async function fixture(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(base());
  const p = "ppt/slides/slide1.xml";
  const xml = await zip.file(p)!.async("string");
  zip.file(p, xml.replace("</p:sld>", TIMING + "</p:sld>"));
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
}
