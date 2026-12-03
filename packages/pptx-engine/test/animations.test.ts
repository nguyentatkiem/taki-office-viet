// Hoạt ảnh đối tượng (p:timing): đọc, sửa, ghi lại; giữ nguyên hiệu ứng không hỗ trợ và chuỗi tương tác. Dữ liệu hư cấu.
import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { animationSteps, hiddenAfter, loadPptx, newAnimId, savePptx, type SlideAnimation } from "../src/index";
import { newId, type Shape } from "../src/model";

function has(cmd: string, args: string[]) {
  try {
    execFileSync(cmd, args, { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}
const SOFFICE = has("soffice", ["--version"]);
const PYPPTX = has("python3", ["-c", "import pptx"]);
import { base, fixture, tmp } from "./anim-fixture";

const slideXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("ppt/slides/slide1.xml")!.async("string");
const strip = (l: SlideAnimation[]) => l.map(({ id: _id, raw: _raw, ...r }) => r);

describe.runIf(PYPPTX)("Hoạt ảnh — đọc/ghi p:timing", () => {
  it("đọc chuỗi chính: mẫu, kiểu, kích hoạt, thời lượng, độ trễ, hướng; đường chuyển động chỉ xem", async () => {
    const { deck } = await loadPptx(await fixture());
    const sl = deck.slides[0];
    const name = (id: string) => sl.shapes.find((s) => s.id === id)?.name;
    const a = sl.anims!;
    expect(a).toHaveLength(6);
    // Chuỗi tương tác "khi bấm vào Hình B" đọc thành hiệu ứng có onShape (sửa được trong ngăn hoạt ảnh).
    expect([name(a[5].target), a[5].preset, name(a[5].onShape!)]).toEqual(["Tiêu đề", "pulse", "Hình B"]);
    expect(a[4].fx?.motion).toBe("M 0 0 L 0.25 0.1 E");
    expect(a.slice(0, 5).map((x) => [name(x.target), x.cls, x.preset, x.trigger])).toEqual([
      ["Tiêu đề", "entr", "fade", "click"],
      ["Hình A", "entr", "fly", "with"],
      ["Tiêu đề", "emph", "pulse", "after"],
      ["Hình A", "exit", "wipe", "click"],
      ["Hình B", "emph", null, "with"],
    ]);
    expect(a[0].duration).toBe(500);
    expect(a[1]).toMatchObject({ dir: "l", duration: 750, delay: 250 });
    expect(a[3].dir).toBe("t");
    expect(a[4].label).toContain("Đường chuyển động");
    expect(a[4].raw).toContain("p:animMotion");
  });

  it("lưu không sửa: p:timing giữ nguyên từng byte", async () => {
    const src = await fixture();
    const { deck, handle } = await loadPptx(src);
    const out = await savePptx(deck, handle);
    expect(await slideXml(out)).toBe(await slideXml(src));
  });

  it("sửa thời lượng, thêm hiệu ứng cho hình mới, đổi thứ tự: đọc lại đúng; giữ đường chuyển động và chuỗi tương tác; id cTn duy nhất", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const sl = deck.slides[0];
    const box: Shape = { id: newId("sh"), kind: "text", name: "Ghi chú mới", x: 914400, y: 4 * 914400, w: 3 * 914400, h: 914400, rot: 0, editable: true, paragraphs: [{ runs: [{ text: "Mới" }] }] };
    sl.shapes.push(box);
    const a = sl.anims!;
    a[0] = { ...a[0], duration: 1500 };
    a.push({ id: newAnimId(), target: box.id, cls: "entr", preset: "zoom", trigger: "after", duration: 500, delay: 0 });
    // Đưa đường chuyển động lên trước hiệu ứng thoát.
    [a[3], a[4]] = [a[4], a[3]];
    a[3] = { ...a[3], trigger: "click" };
    a[4] = { ...a[4], trigger: "with" };
    const out = await savePptx(deck, handle);
    const xml = await slideXml(out);
    expect(xml).toContain('path="M 0 0 L 0.25 0.1 E"');
    expect(xml).toContain('nodeType="interactiveSeq"');
    const ids = [...xml.matchAll(/<p:cTn id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(xml).not.toContain('id="0"');
    const re = (await loadPptx(out)).deck.slides[0];
    expect(strip(re.anims!).map((x) => [x.cls, x.preset, x.trigger, x.duration])).toEqual([
      ["entr", "fade", "click", 1500],
      ["entr", "fly", "with", 750],
      ["emph", "pulse", "after", 500],
      ["emph", null, "click", 2000],
      ["exit", "wipe", "with", 500],
      ["entr", "zoom", "after", 500],
      ["emph", "pulse", "click", 500],
    ]);
    expect(re.shapes.find((s) => s.id === re.anims![5].target)?.name).toBe("Ghi chú mới");
    expect(re.shapes.find((s) => s.id === re.anims![6].onShape)?.name).toBe("Hình B");
    // Hình mới có chữ → có p:bldP.
    const spid = /<p:cNvPr id="(\d+)" name="Ghi chú mới"/.exec(xml)![1];
    expect(xml).toContain(`<p:bldP spid="${spid}" grpId="0" animBg="1"/>`);
    // python-pptx mở được.
    const f = path.join(tmp(), "o.pptx");
    writeFileSync(f, out);
    expect(execFileSync("python3", ["-c", "import sys; from pptx import Presentation; print(len(Presentation(sys.argv[1]).slides[0].shapes))", f]).toString().trim()).toBe("4");
  });

  it("xóa hết hiệu ứng: bỏ chuỗi chính và chuỗi tương tác (đã đọc thành hiệu ứng); xóa hình thì bỏ hiệu ứng của hình", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    deck.slides[0].anims = deck.slides[0].anims!.filter((a) => a.onShape);
    const xml = await slideXml(await savePptx(deck, handle));
    expect(xml).not.toContain("mainSeq");
    expect(xml).toContain("interactiveSeq");
    deck.slides[0].anims = [];
    expect(await slideXml(await savePptx(deck, handle))).not.toContain("p:timing");
    // Hình B bị xóa (không còn trong model): hiệu ứng của nó bị bỏ khi lưu.
    const r2 = await loadPptx(await fixture());
    const b = r2.deck.slides[0].shapes.find((s) => s.name === "Hình B")!;
    r2.deck.slides[0].shapes = r2.deck.slides[0].shapes.filter((s) => s !== b);
    const x2 = await slideXml(await savePptx(r2.deck, r2.handle));
    expect(x2).not.toContain("p:animMotion");
    expect((await loadPptx(await savePptx(r2.deck, r2.handle))).deck.slides[0].anims).toHaveLength(4);
  });

  it("slide chưa có p:timing: thêm hiệu ứng tạo p:timing đúng chỗ; slide không còn hiệu ứng thì bỏ p:timing", async () => {
    const { deck, handle } = await loadPptx(base());
    const sl = deck.slides[0];
    sl.anims = [
      { id: newAnimId(), target: sl.shapes[0].id, cls: "entr", preset: "appear", trigger: "with", duration: 0, delay: 0 },
      { id: newAnimId(), target: sl.shapes[1].id, cls: "entr", preset: "wipe", dir: "l", trigger: "click", duration: 500, delay: 0 },
      { id: newAnimId(), target: sl.shapes[1].id, cls: "exit", preset: "fly", dir: "r", trigger: "after", duration: 750, delay: 500 },
    ];
    const out = await savePptx(deck, handle);
    const xml = await slideXml(out);
    expect(xml).toMatch(/<\/p:cSld>(<p:clrMapOvr>.*<\/p:clrMapOvr>)?<p:timing>/);
    // Nhóm đầu tự chạy: điều kiện onBegin trỏ tới cTn của chuỗi chính.
    const mainId = /<p:cTn id="(\d+)" dur="indefinite" nodeType="mainSeq"/.exec(xml)![1];
    expect(xml).toContain(`<p:cond evt="onBegin" delay="0"><p:tn val="${mainId}"/></p:cond>`);
    expect(xml).toContain('filter="wipe(right)"');
    const re = (await loadPptx(out)).deck.slides[0].anims!;
    expect(strip(re).map((x) => [x.cls, x.preset, x.dir, x.trigger, x.delay])).toEqual([
      ["entr", "appear", undefined, "with", 0],
      ["entr", "wipe", "l", "click", 0],
      ["exit", "fly", "r", "after", 500],
    ]);
    const d2 = (await loadPptx(out));
    d2.deck.slides[0].anims = [];
    expect(await slideXml(await savePptx(d2.deck, d2.handle))).not.toContain("p:timing");
  });

  it.runIf(SOFFICE)("LibreOffice đọc được hiệu ứng đã ghi (ODP có anim:par với preset tương ứng)", async () => {
    const { deck, handle } = await loadPptx(base());
    const sl = deck.slides[0];
    sl.anims = [
      { id: newAnimId(), target: sl.shapes[0].id, cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0 },
      { id: newAnimId(), target: sl.shapes[1].id, cls: "entr", preset: "fly", dir: "b", trigger: "after", duration: 500, delay: 0 },
      { id: newAnimId(), target: sl.shapes[2].id, cls: "exit", preset: "wipe", dir: "t", trigger: "click", duration: 500, delay: 0 },
    ];
    const dir = tmp();
    writeFileSync(path.join(dir, "a.pptx"), await savePptx(deck, handle));
    execFileSync("soffice", ["--headless", `-env:UserInstallation=file://${dir}/lo`, "--convert-to", "odp", "--outdir", dir, path.join(dir, "a.pptx")], { stdio: "ignore", timeout: 120000 });
    const content = await (await JSZip.loadAsync(readFileSync(path.join(dir, "a.odp")))).file("content.xml")!.async("string");
    expect(content).toContain('presentation:preset-id="ooo-entrance-fade-in"');
    expect(content).toContain('presentation:preset-id="ooo-entrance-fly-in"');
    expect(content).toContain('presentation:preset-id="ooo-exit-wipe" presentation:preset-sub-type="from-top"');
    expect(content).toContain('presentation:node-type="after-previous"');
  }, 180000);
});

describe("Trình tự phát", () => {
  const A = (p: Partial<SlideAnimation>): SlideAnimation => ({ id: newAnimId(), target: "a", cls: "entr", preset: "fade", trigger: "click", duration: 500, delay: 0, ...p });
  it("chia bước bấm; cùng lúc / sau hiệu ứng trước; nhóm đầu tự chạy", () => {
    const list = [A({ trigger: "with", target: "t" }), A({ target: "a" }), A({ target: "b", trigger: "with", delay: 200 }), A({ target: "c", trigger: "after", duration: 300 }), A({ target: "a", cls: "exit", trigger: "click" })];
    const { steps, autoFirst } = animationSteps(list);
    expect(autoFirst).toBe(true);
    expect(steps.map((s) => s.map((e) => [e.anim.target, e.start]))).toEqual([[["t", 0]], [["a", 0], ["b", 200], ["c", 700]], [["a", 0]]]);
    expect([...hiddenAfter(list, 0)].sort()).toEqual(["a", "b", "c", "t"]);
    expect([...hiddenAfter(list, 1)].sort()).toEqual(["a", "b", "c"]);
    expect([...hiddenAfter(list, 2)]).toEqual([]);
    expect([...hiddenAfter(list, 3)]).toEqual(["a"]);
  });
});
