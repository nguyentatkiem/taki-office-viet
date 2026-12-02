import { Schema } from "@tiptap/pm/model";
import { describe, expect, it } from "vitest";
import { findInDoc } from "../src/extensions";

const schema = new Schema({ nodes: { doc: { content: "paragraph+" }, paragraph: { content: "text*" }, text: {} } });
const docOf = (...paras: string[]) => schema.node("doc", null, paras.map((t) => schema.node("paragraph", null, t ? [schema.text(t)] : [])));
const slice = (d: ReturnType<typeof docOf>, m: { from: number; to: number }) => d.textBetween(m.from, m.to);

describe("findInDoc", () => {
  it("văn bản NFD (Unicode tổ hợp) khớp truy vấn có dấu và không dấu (item 10)", () => {
    const nfd = "Đến Hà Nội rồi".normalize("NFD");
    const d = docOf(nfd);
    const withMarks = findInDoc(d, "Hà Nội");
    expect(withMarks).toHaveLength(1);
    expect(slice(d, withMarks[0]).normalize("NFC")).toBe("Hà Nội");
    const plain = findInDoc(d, "ha noi");
    expect(plain).toHaveLength(1);
    expect(slice(d, plain[0]).normalize("NFC")).toBe("Hà Nội");
  });
  it("văn bản NFC: vị trí đúng, có dấu chỉ khớp đúng dấu", () => {
    const d = docOf("Báo cáo và bảo hiểm", "báo giá");
    expect(findInDoc(d, "báo").map((m) => slice(d, m))).toEqual(["Báo", "báo"]);
    expect(findInDoc(d, "bao").length).toBe(3);
  });
});
