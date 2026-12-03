// Hoạt ảnh nâng cao: đường chuyển động, xoay/phóng/đổi màu, lặp/tự đảo, âm thanh, dựng theo đoạn, chuỗi tương tác. Dữ liệu hư cấu.
import { execFileSync } from "node:child_process";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { heldEffects, hiddenAfter, interactiveSteps, loadPptx, motionPoints, newAnimId, readFx, savePptx, triggerShapes, animationSteps, type SlideAnimation } from "../src/index";
import { parseXml } from "../src/xml";
import { base } from "./anim-fixture";

const PYPPTX = (() => {
  try {
    execFileSync("python3", ["-c", "import pptx"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
})();
const slideXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("ppt/slides/slide1.xml")!.async("string");
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

describe("Thông tin phát từ XML hiệu ứng (readFx)", () => {
  it("đường chuyển động, xoay, phóng, đổi màu, lặp, tự đảo chiều, âm thanh", () => {
    const x = parseXml(`<p:cTn ${P} presetID="8" presetClass="emph" repeatCount="3000"><p:childTnLst>
      <p:animMotion path="M 0 0 C 0.1 0 0.2 0.1 0.3 0.2 E"/><p:animRot by="5400000"><p:cBhvr><p:cTn dur="500" autoRev="1"/></p:cBhvr></p:animRot>
      <p:animScale><p:by x="150000" y="50000"/></p:animScale>
      <p:animClr clrSpc="rgb"><p:cBhvr><p:attrNameLst><p:attrName>style.color</p:attrName></p:attrNameLst></p:cBhvr><p:to><a:srgbClr val="ff0000"/></p:to></p:animClr>
      </p:childTnLst><p:subTnLst><p:audio><p:cMediaNode><p:cTn/><p:tgtEl><p:sndTgt r:embed="rId9" name="chime"/></p:tgtEl></p:cMediaNode></p:audio></p:subTnLst></p:cTn>`).root;
    expect(readFx(x)).toEqual({ motion: "M 0 0 C 0.1 0 0.2 0.1 0.3 0.2 E", rotate: 90, scale: [1.5, 0.5], color: "FF0000", colorProp: "text", repeat: 3, autoRev: true, soundRid: "rId9", soundName: "chime" });
  });
  it("motionPoints: M/L tuyệt đối, đường cong lấy mẫu, kết thúc ở điểm cuối", () => {
    expect(motionPoints("M 0 0 L 0.25 0.1 E")).toEqual([[0, 0], [0.25, 0.1]]);
    const c = motionPoints("M 0 0 C 0 0.5 1 0.5 1 0 E");
    expect(c.at(-1)).toEqual([1, 0]);
    expect(c.length).toBe(13);
    expect(motionPoints("M 0 0 l 0.1 0.1 l 0.1 0").at(-1)).toEqual([0.2, 0.1]);
  });
});

describe("Trạng thái sau hiệu ứng và chuỗi tương tác", () => {
  const A = (p: Partial<SlideAnimation>): SlideAnimation => ({ id: newAnimId(), target: "s1", cls: "emph", preset: null, trigger: "click", duration: 1000, delay: 0, ...p });
  it("đường chuyển động giữ vị trí cuối; tự đảo chiều thì không; phóng to giữ tỉ lệ", () => {
    const list = [A({ fx: { motion: "M 0 0 L 0.25 0.1 E" } }), A({ target: "s2", fx: { motion: "M 0 0 L 0.5 0 E", autoRev: true } }), A({ target: "s3", preset: "grow" })];
    expect(heldEffects(list, 0).size).toBe(0);
    const h = heldEffects(list, 3);
    expect(h.get("s1")).toMatchObject({ dx: 0.25, dy: 0.1 });
    expect(h.has("s2")).toBe(false);
    expect(h.get("s3")).toMatchObject({ sx: 1.5, sy: 1.5 });
  });
  it("theo đoạn: ẩn/hiện từng đoạn; chuỗi tương tác tách khỏi chuỗi chính", () => {
    const list = [
      A({ cls: "entr", preset: "fade", para: 0 }),
      A({ cls: "entr", preset: "fade", para: 1 }),
      A({ target: "s2", cls: "entr", preset: "appear", onShape: "btn" }),
      A({ target: "s2", cls: "exit", preset: "fade", onShape: "btn" }),
    ];
    expect(animationSteps(list).steps).toHaveLength(2);
    expect(triggerShapes(list)).toEqual(["btn"]);
    expect(interactiveSteps(list, "btn")).toHaveLength(2);
    expect([...hiddenAfter(list, 1)].sort()).toEqual(["s1#1", "s2"]);
    expect([...hiddenAfter(list, 2, { btn: 1 })]).toEqual([]);
    expect([...hiddenAfter(list, 2, { btn: 2 })]).toEqual(["s2"]);
  });
});

describe.runIf(PYPPTX)("Ghi/đọc lại: theo đoạn, khi bấm vào hình, xoay/phóng to", () => {
  it("ghi đúng p:txEl/p:pRg + bldP build=\"p\", chuỗi tương tác onClick hình; đọc lại y nguyên; python-pptx mở được", async () => {
    const { deck, handle } = await loadPptx(base());
    const sl = deck.slides[0];
    const [t, a, b] = sl.shapes;
    sl.shapes[0] = { ...t, paragraphs: [{ runs: [{ text: "Một" }] }, { runs: [{ text: "Hai" }] }] };
    sl.anims = [
      { id: newAnimId(), target: t.id, cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, para: 0 },
      { id: newAnimId(), target: t.id, cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, para: 1 },
      { id: newAnimId(), target: a.id, cls: "emph", preset: "spin", trigger: "click", duration: 2000, delay: 0, onShape: b.id },
      { id: newAnimId(), target: a.id, cls: "emph", preset: "grow", trigger: "after", duration: 2000, delay: 0, onShape: b.id },
    ];
    const out = await savePptx(deck, handle);
    const xml = await slideXml(out);
    expect(xml).toContain('<p:txEl><p:pRg st="0" end="0"/></p:txEl>');
    expect(xml).toContain('<p:txEl><p:pRg st="1" end="1"/></p:txEl>');
    expect(xml).toMatch(/<p:bldP spid="2" grpId="0" build="p"\/>/);
    expect((xml.match(/<p:bldP spid="2"/g) ?? []).length).toBe(1);
    expect(xml).toMatch(/nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"\/>/);
    expect(xml).toContain('<p:animRot by="21600000">');
    expect(xml).toContain('<p:by x="150000" y="150000"/>');
    const re = (await loadPptx(out)).deck.slides[0];
    expect(re.anims!.map((x) => [x.preset, x.para, x.trigger, re.shapes.find((s) => s.id === x.onShape)?.name])).toEqual([
      ["fade", 0, "click", undefined],
      ["fade", 1, "click", undefined],
      ["spin", undefined, "click", "Hình B"],
      ["grow", undefined, "after", "Hình B"],
    ]);
    const f = `${(await import("node:os")).tmpdir()}/taki-anim-fx-${Date.now()}.pptx`;
    (await import("node:fs")).writeFileSync(f, out);
    expect(execFileSync("python3", ["-c", "import sys; from pptx import Presentation; print(len(Presentation(sys.argv[1]).slides[0].shapes))", f]).toString().trim()).toBe("3");
  });
});

describe("Rà soát lượt 4 — hoạt ảnh", () => {
  const A = (p: Partial<SlideAnimation>): SlideAnimation => ({ id: newAnimId(), target: "s1", cls: "emph", preset: null, trigger: "click", duration: 1000, delay: 0, ...p });
  it("#11 'sau hiệu ứng trước' chờ hết các lượt lặp (repeatCount)", () => {
    const { steps } = animationSteps([A({ fx: { rotate: 90, repeat: 3 } }), A({ target: "s2", trigger: "after" })]);
    expect(steps[0][1].start).toBe(3000);
  });
  it.runIf(PYPPTX)("#8 lưu: hiệu ứng theo đoạn trỏ ra ngoài số đoạn không ghi p:pRg lỗi", async () => {
    const { deck, handle } = await loadPptx(base());
    const sl = deck.slides[0];
    const t = sl.shapes[0];
    sl.anims = [
      { id: newAnimId(), target: t.id, cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, para: 0 },
      { id: newAnimId(), target: t.id, cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, para: 2 },
    ];
    const xml = await slideXml(await savePptx(deck, handle));
    expect(xml).toContain('<p:pRg st="0" end="0"/>');
    expect(xml).not.toContain('st="2"');
  });
  it.runIf(PYPPTX)("#10 readPart: part vượt giới hạn bị bỏ trước khi đọc", async () => {
    const { readPart } = await import("../src/index");
    const { handle } = await loadPptx(base());
    expect(await readPart(handle, "ppt/slides/slide1.xml", 10)).toBeNull();
    expect((await readPart(handle, "ppt/slides/slide1.xml", 10_000_000))?.byteLength).toBeGreaterThan(10);
  });
});
