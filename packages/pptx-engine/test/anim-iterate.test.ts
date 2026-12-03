// Hoạt ảnh chạy chữ theo từ / chữ cái (p:iterate type="wd"/"lt", p:tmPct/p:tmAbs): đọc, sửa, ghi lại, khứ hồi; dữ liệu hư cấu.
import { execFileSync } from "node:child_process";
import { writeFileSync } from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { animationSteps, effectSpan, iterateGap, iterateUnits, loadPptx, savePptx, textUnitRanges, type SlideAnimation } from "../src/index";
import { base, tmp } from "./anim-fixture";

function has(cmd: string, args: string[]) {
  try {
    execFileSync(cmd, args, { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}
const PYPPTX = has("python3", ["-I", "-c", "import pptx"]);
const slideXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("ppt/slides/slide1.xml")!.async("string");

const tgt = (id: number) => `<p:tgtEl><p:spTgt spid="${id}"/></p:tgtEl>`;
const vis = (id: number, n: number) => `<p:set><p:cBhvr><p:cTn id="${n}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>${tgt(id)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
/** Như PowerPoint ghi: Mờ dần theo từ (trễ 10 %) cho spid 2; sau đó Xuất hiện theo chữ cái (tmAbs 50 ms) cho spid 3; Mờ dần theo chữ chạy ngược (spid 4). */
const TIMING = `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
 <p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
  <p:par><p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="wd"><p:tmPct val="10000"/></p:iterate><p:childTnLst>${vis(2, 6)}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/>${tgt(2)}</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>
 </p:childTnLst></p:cTn></p:par>
 <p:par><p:cTn id="8" fill="hold"><p:stCondLst><p:cond delay="600"/></p:stCondLst><p:childTnLst>
  <p:par><p:cTn id="9" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="afterEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmAbs val="50"/></p:iterate><p:childTnLst>${vis(3, 10)}</p:childTnLst></p:cTn></p:par>
 </p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:par>
<p:par><p:cTn id="11" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
 <p:par><p:cTn id="12" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
  <p:par><p:cTn id="13" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt" backwards="1"><p:tmPct val="20000"/></p:iterate><p:childTnLst>${vis(4, 14)}<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="15" dur="400"/>${tgt(4)}</p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>
 </p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>
</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="2" grpId="0" animBg="1"/><p:bldP spid="3" grpId="0" animBg="1"/><p:bldP spid="4" grpId="0" animBg="1"/></p:bldLst></p:timing>`.replace(/\n\s*/g, "");

async function iterFixture(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(base());
  const p = "ppt/slides/slide1.xml";
  const xml = await zip.file(p)!.async("string");
  zip.file(p, xml.replace("</p:sld>", TIMING + "</p:sld>"));
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
}

describe("chạy chữ — tách phần tử", () => {
  it("theo từ: cụm không phải khoảng trắng", () => {
    const t = "Xin  chào,\tViệt Nam";
    expect(textUnitRanges(t, "wd").map(([a, b]) => t.slice(a, b))).toEqual(["Xin", "chào,", "Việt", "Nam"]);
  });
  it("theo chữ cái: dấu tổ hợp tiếng Việt (NFD) đi cùng chữ gốc; khoảng trắng không tính", () => {
    const nfd = "Việt Nam".normalize("NFD");
    const parts = textUnitRanges(nfd, "lt").map(([a, b]) => nfd.slice(a, b));
    expect(parts).toHaveLength(7);
    expect(parts.map((x) => x.normalize("NFC"))).toEqual(["V", "i", "ệ", "t", "N", "a", "m"]);
    // "ệ" = e + U+0323 + U+0302: một phần tử, không tách dấu.
    expect(parts[2].length).toBe(3);
    const nfc = "Tiếng Việt";
    expect(textUnitRanges(nfc, "lt").map(([a, b]) => nfc.slice(a, b)).join("")).toBe("TiếngViệt");
  });
  it("số phần tử, khoảng trễ và tổng thời gian", () => {
    const shape = { paragraphs: [{ runs: [{ text: "Một hai " }, { text: "ba" }] }, { runs: [{ text: "bốn" }] }] };
    const a = { iterate: { type: "wd" as const, pct: 0.1 }, duration: 500 };
    expect(iterateUnits(a, shape)).toBe(4);
    expect(iterateUnits({ ...a, para: 1 }, shape)).toBe(1);
    expect(iterateUnits({ iterate: { type: "lt" as const }, para: 0 }, shape)).toBe(8); // M ộ t h a i b a
    expect(iterateGap(a)).toBe(50);
    expect(iterateGap({ iterate: { type: "lt", ms: 30, pct: 0.5 }, duration: 500 })).toBe(30);
    expect(effectSpan(a, 4)).toBe(650);
    expect(effectSpan({ duration: 500 }, 4)).toBe(500);
  });
});

describe.runIf(PYPPTX)("chạy chữ — đọc/ghi p:iterate", () => {
  it("đọc: theo từ (tmPct) và theo chữ (tmAbs) sửa được; chạy ngược giữ nguyên XML nhưng vẫn phát theo chữ", async () => {
    const { deck } = await loadPptx(await iterFixture());
    const a = deck.slides[0].anims!;
    expect(a.map((x) => [x.preset, x.iterate])).toEqual([
      ["fade", { type: "wd", pct: 0.1 }],
      ["appear", { type: "lt", ms: 50 }],
      [null, { type: "lt", pct: 0.2, backwards: true }],
    ]);
    expect(a[2].raw).toContain('backwards="1"');
  });

  it("lưu không sửa giữ nguyên byte; sửa → ghi p:iterate đúng chỗ, khứ hồi, python-pptx đọc được", async () => {
    const src = await iterFixture();
    const { deck, handle } = await loadPptx(src);
    expect(await slideXml(await savePptx(deck, handle))).toBe(await slideXml(src));
    const a = deck.slides[0].anims!;
    a[0] = { ...a[0], iterate: { type: "lt", pct: 0.25 }, duration: 800 };
    a[1] = { ...a[1], iterate: undefined };
    delete a[1].iterate;
    const out = await savePptx(deck, handle);
    const xml = await slideXml(out);
    // Thứ tự con của p:cTn: stCondLst → iterate → childTnLst.
    expect(xml).toMatch(/presetID="10"[^>]*><p:stCondLst><p:cond delay="0"\/><\/p:stCondLst><p:iterate type="lt"><p:tmPct val="25000"\/><\/p:iterate><p:childTnLst>/);
    expect(xml.match(/<p:iterate /g)).toHaveLength(2); // hiệu ứng sửa + hiệu ứng chạy ngược giữ nguyên
    const re = (await loadPptx(out)).deck.slides[0].anims!;
    expect(re.map((x) => [x.preset, x.iterate ?? null, x.duration])).toEqual([
      ["fade", { type: "lt", pct: 0.25 }, 800],
      ["appear", null, 0],
      [null, { type: "lt", pct: 0.2, backwards: true }, 400],
    ]);
    // Lưu lần hai không đổi gì → giữ nguyên.
    const again = await loadPptx(out);
    expect(await slideXml(await savePptx(again.deck, again.handle))).toBe(xml);
    const f = path.join(tmp(), "iter.pptx");
    writeFileSync(f, out);
    const py = `
import sys, json
from pptx import Presentation
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
s = Presentation(sys.argv[1]).slides[0]
its = s._element.findall(".//" + P + "iterate")
print(json.dumps([[i.get("type"), i.get("backwards"), [[c.tag.split("}")[1], c.get("val")] for c in i]] for i in its]))
`;
    expect(JSON.parse(execFileSync("python3", ["-I", "-c", py, f]).toString())).toEqual([
      ["lt", null, [["tmPct", "25000"]]],
      ["lt", "1", [["tmPct", "20000"]]],
    ]);
  });

  it("“sau hiệu ứng trước” tính cả trễ giữa các phần tử chữ (phát và khi ghi mốc thời gian)", async () => {
    const { deck, handle } = await loadPptx(await iterFixture());
    const sl = deck.slides[0];
    const shapeOf = (id: string) => sl.shapes.find((s) => s.id === id);
    // "Tiêu đề" = 2 từ? (python-pptx: "Tiêu đề") → 2 từ; mờ dần 500 ms, trễ 10 % → 550 ms.
    const units = (x: SlideAnimation) => iterateUnits(x, shapeOf(x.target));
    expect(units(sl.anims![0])).toBe(2);
    const st = animationSteps(sl.anims!, units).steps[0];
    expect(st.map((e) => e.start)).toEqual([0, 550]);
    // Không có số phần tử → như trước (chỉ thời lượng).
    expect(animationSteps(sl.anims!).steps[0].map((e) => e.start)).toEqual([0, 500]);
    sl.anims![0] = { ...sl.anims![0], duration: 1000 };
    const xml = await slideXml(await savePptx(deck, handle));
    // Bước "sau" bắt đầu ở 1000 + 1 × 100 = 1100 ms.
    expect(xml).toMatch(/<p:cond delay="1100"\/><\/p:stCondLst><p:childTnLst><p:par><p:cTn id="\d+" presetID="1" presetClass="entr"/);
  });
});
