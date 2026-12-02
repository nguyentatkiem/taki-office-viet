// Hồi quy rà soát hoạt ảnh: xóa hình → không còn spid treo (chuỗi tương tác, bldLst); id hình mới không trùng id còn
// được tham chiếu; grpId riêng cho từng hiệu ứng của một hình, bldP khớp. Dữ liệu hư cấu.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { loadPptx, savePptx } from "../src/index";
import { newId, type Shape } from "../src/model";
import { fixture } from "./anim-fixture";

const slideXml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("ppt/slides/slide1.xml")!.async("string");
const dangling = (xml: string) => {
  const ids = new Set([...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => m[1]));
  return [...xml.matchAll(/spid="(\d+)"/g)].map((m) => m[1]).filter((r) => !ids.has(r));
};

describe("Rà soát hoạt ảnh", () => {
  for (const name of ["Hình B", "Tiêu đề"]) {
    it(`xóa “${name}”: không còn spid trỏ tới hình đã xóa`, async () => {
      const { deck, handle } = await loadPptx(await fixture());
      const sl = deck.slides[0];
      const b = sl.shapes.find((s) => s.name === name)!;
      sl.shapes = sl.shapes.filter((s) => s.id !== b.id);
      sl.anims = sl.anims!.filter((a) => a.target !== b.id);
      const out = await savePptx(deck, handle);
      const xml = await slideXml(out);
      expect(dangling(xml)).toEqual([]);
      // Mở lại được, hiệu ứng còn lại vẫn đọc được.
      expect((await loadPptx(out)).deck.slides[0].anims!.every((a) => a.target)).toBe(true);
    });
  }

  it("hình mới sau khi xóa không nhận lại id còn bị tham chiếu", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    const sl = deck.slides[0];
    const hb = sl.shapes.find((s) => s.name === "Hình B")!; // id lớn nhất, có đường chuyển động
    sl.shapes = sl.shapes.filter((s) => s !== hb);
    const box: Shape = { id: newId("sh"), kind: "text", name: "Mới", x: 0, y: 0, w: 914400, h: 914400, rot: 0, editable: true, paragraphs: [{ runs: [{ text: "x" }] }] };
    sl.shapes.push(box);
    const xml = await slideXml(await savePptx(deck, handle));
    const newIdNum = /<p:cNvPr id="(\d+)" name="Mới"/.exec(xml)![1];
    expect(newIdNum).not.toBe(String(hb.spId));
    expect(dangling(xml)).toEqual([]);
  });

  it("dựng lại: mỗi hiệu ứng của cùng hình một grpId; bldP khớp cặp (spid, grpId)", async () => {
    const { deck, handle } = await loadPptx(await fixture());
    deck.slides[0].anims![0] = { ...deck.slides[0].anims![0], duration: 900 };
    const xml = await slideXml(await savePptx(deck, handle));
    const main = /nodeType="mainSeq"[\s\S]*?<\/p:seq>/.exec(xml)![0];
    const effs = [...main.matchAll(/<p:cTn id="\d+" presetID="\d+" presetClass="\w+"[^>]*grpId="(\d+)"[^>]*>[\s\S]*?spid="(\d+)"/g)].map((m) => `${m[2]}:${m[1]}`);
    expect(new Set(effs).size).toBe(effs.length);
    const blds = [...xml.matchAll(/<p:bldP spid="(\d+)" grpId="(\d+)"/g)].map((m) => `${m[1]}:${m[2]}`);
    const all = [...xml.matchAll(/<p:cTn id="\d+" presetID[^>]*grpId="(\d+)"[^>]*>[\s\S]*?spid="(\d+)"/g)].map((m) => `${m[2]}:${m[1]}`);
    for (const b of blds) expect(all).toContain(b);
  });
});
