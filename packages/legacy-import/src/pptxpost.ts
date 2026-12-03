/**
 * Hậu xử lý gói PPTX do pptxgenjs ghi: chỗ dành sẵn chân trang (ngày / số trang / chân trang) của PPT.
 *
 * - Hình mang tên đánh dấu `${nonce}dt|sldNum|ftr` → `p:ph type="…"` (PowerPoint nhận là chỗ dành sẵn Đầu trang & Chân
 *   trang; khung và chữ ghi rõ trên slide nên không phụ thuộc bố cục).
 * - Lượt chữ đánh dấu `${nonce}N` / `${nonce}T` → trường `a:fld type="slidenum"` / `type="datetime1"`.
 * - Bố cục (slideLayout) của các slide có chân trang được thêm chỗ dành sẵn cùng kiểu, cùng khung (slide mới tạo từ bố cục
 *   cũng có chân trang).
 *
 * Nonce ngẫu nhiên mỗi lần ghi; chữ trong tệp không đoán được nên không giả được dấu.
 */
import type JSZip from "jszip";

const PH_NAME = { dt: "Date Placeholder", sldNum: "Slide Number Placeholder", ftr: "Footer Placeholder" } as const;
type PhType = keyof typeof PH_NAME;
/** GUID cố định cho a:fld (PowerPoint chỉ cần định dạng GUID). */
const FLD_ID = { N: "{6D2B1C1E-7A51-4C55-9B1D-2F0A6B8C1A01}", T: "{6D2B1C1E-7A51-4C55-9B1D-2F0A6B8C1A02}" } as const;

const pad = (n: number) => String(n).padStart(2, "0");

export async function slideFooters(zip: JSZip, nonce: string): Promise<void> {
  const now = new Date();
  const today = `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()}`;
  /** Bố cục → chỗ dành sẵn (kiểu → khối p:sp) lấy từ slide đầu tiên dùng bố cục đó. */
  const layoutPh = new Map<string, Map<PhType, string>>();
  const slides = Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d{1,5}\.xml$/.test(n));
  for (const name of slides) {
    let xml = await zip.files[name].async("string");
    if (!xml.includes(nonce)) continue;
    const num = name.match(/(\d+)\.xml$/)![1];
    // Trường: <a:r><a:rPr…/>|<a:rPr…>…</a:rPr><a:t>NONCE[NT]</a:t></a:r>
    xml = xml.replace(new RegExp(`<a:r>(<a:rPr\\b[^>]*?(?:/>|>(?:(?!</?a:r[>\\s])[\\s\\S])*?</a:rPr>))?<a:t>${nonce}(N|T\\d{1,2})</a:t></a:r>`, "g"), (_m, rpr: string | undefined, k: string) =>
      k === "N" ? `<a:fld id="${FLD_ID.N}" type="slidenum">${rpr ?? ""}<a:t>${num}</a:t></a:fld>` : `<a:fld id="${FLD_ID.T}" type="datetime${Math.min(13, Number(k.slice(1)) + 1)}">${rpr ?? ""}<a:t>${today}</a:t></a:fld>`,
    );
    // Chỗ dành sẵn: <p:cNvPr id=".." name="NONCEtype" …/> … <p:nvPr/> (trong cùng p:nvSpPr).
    const found = new Map<PhType, string>();
    xml = xml.replace(new RegExp(`<p:sp>(?:(?!</p:sp>)[\\s\\S])*?</p:sp>`, "g"), (sp) => {
      const m = sp.match(new RegExp(`<p:cNvPr id="(\\d+)" name="${nonce}(dt|sldNum|ftr)"`));
      if (!m) return sp;
      const type = m[2] as PhType;
      const out = sp
        .replace(`name="${nonce}${type}"`, `name="${PH_NAME[type]} ${m[1]}"`)
        .replace(/<p:nvPr\s*\/>|<p:nvPr>([\s\S]*?)<\/p:nvPr>/, (_x, inner: string | undefined) => `<p:nvPr><p:ph type="${type}" sz="quarter"/>${(inner ?? "").replace(/<p:ph\b[^>]*\/>/g, "")}</p:nvPr>`);
      if (!found.has(type)) found.set(type, out);
      return out;
    });
    zip.file(name, xml, { createFolders: false });
    if (!found.size) continue;
    const rels = zip.files[`ppt/slides/_rels/slide${num}.xml.rels`];
    const layout = rels ? (await rels.async("string")).match(/Target="\.\.\/slideLayouts\/(slideLayout\d{1,5}\.xml)"/)?.[1] : undefined;
    if (layout && !layoutPh.has(layout)) layoutPh.set(layout, found);
  }
  // Bố cục: chèn bản sao (không chữ cụ thể: trường/chữ giữ nguyên) trước </p:spTree>, id mới không trùng.
  for (const [layout, phs] of layoutPh) {
    const f = zip.files[`ppt/slideLayouts/${layout}`];
    if (!f) continue;
    let xml = await f.async("string");
    let id = Math.max(1, ...[...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1]))) + 1;
    let add = "";
    for (const [type, sp] of phs) {
      if (new RegExp(`<p:ph type="${type}"`).test(xml)) continue;
      add += sp.replace(/<p:cNvPr id="\d+" name="[^"]*"/, `<p:cNvPr id="${id}" name="${PH_NAME[type]} ${id}"`);
      id++;
    }
    if (add && xml.includes("</p:spTree>")) zip.file(`ppt/slideLayouts/${layout}`, xml.replace("</p:spTree>", `${add}</p:spTree>`), { createFolders: false });
  }
}
