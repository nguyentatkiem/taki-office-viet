/**
 * Hậu xử lý gói DOCX do thư viện `docx` sinh ra (thư viện chưa hỗ trợ): quan hệ ảnh trong chú thích/chú thích cuối
 * (thư viện để lại `r:embed="rId{tên}"` không có quan hệ), số hiệu wp:docPr trùng giữa các phần, và chèn hình vẽ
 * DrawingML (hộp chữ, hình khối) vào chỗ đánh dấu.
 */
import type JSZip from "jszip";
import type { FloatAnchor, ShapeRun } from "./model";

const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const RELS_EMPTY = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

const relsNameOf = (part: string) => {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
};
const escAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

/** Các phần nội dung của tài liệu Word có thể chứa ảnh. */
function contentParts(zip: JSZip): string[] {
  return Object.keys(zip.files).filter((n) => /^word\/[^/]+\.xml$/.test(n) && !zip.files[n].dir);
}

/**
 * Mọi `r:embed="rId{tên}"` (ảnh thư viện chưa gắn quan hệ — ở footnotes.xml/endnotes.xml) → quan hệ thật trong tệp .rels
 * của phần đó, đích `media/tên` (phần ảnh đã có trong gói). Ảnh không có phần media → bỏ cả w:drawing.
 * Trả số ảnh đã gắn.
 */
export async function linkPartImages(zip: JSZip): Promise<number> {
  let linked = 0;
  for (const part of contentParts(zip)) {
    let xml = await zip.file(part)!.async("string");
    if (!xml.includes('r:embed="rId{')) continue;
    const relsName = relsNameOf(part);
    let rels = zip.file(relsName) ? await zip.file(relsName)!.async("string") : RELS_EMPTY;
    if (!/<\/Relationships>/.test(rels)) rels = rels.replace(/<Relationships([^>]*)\/>/, "<Relationships$1></Relationships>");
    const used = new Set([...rels.matchAll(/\bId="([^"]*)"/g)].map((m) => m[1]));
    const ids = new Map<string, string | null>();
    let k = 0;
    const idFor = (name: string): string | null => {
      if (ids.has(name)) return ids.get(name)!;
      let id: string | null = null;
      if (/^[\w.-]{1,200}$/.test(name) && zip.file(`word/media/${name}`)) {
        do id = `rIdTakiImg${++k}`;
        while (used.has(id));
        used.add(id);
        rels = rels.replace("</Relationships>", `<Relationship Id="${id}" Type="${REL_IMAGE}" Target="media/${escAttr(name)}"/></Relationships>`);
        linked++;
      }
      ids.set(name, id);
      return id;
    };
    // Ảnh mất phần media: bỏ cả bản vẽ (không để quan hệ treo).
    xml = xml.replace(/<w:drawing>(?:(?!<\/w:drawing>)[\s\S])*?r:embed="rId\{([^}"]*)\}"[\s\S]*?<\/w:drawing>/g, (all, name: string) => (idFor(name) ? all : ""));
    xml = xml.replace(/r:embed="rId\{([^}"]*)\}"/g, (_all, name: string) => `r:embed="${idFor(name)}"`);
    zip.file(part, xml);
    zip.file(relsName, rels);
  }
  return linked;
}

/** wp:docPr id phải duy nhất trong cả tài liệu (thư viện đánh số riêng từng phần; hình chèn thêm cũng cần số). */
export async function renumberDocPr(zip: JSZip): Promise<void> {
  let n = 0;
  for (const part of contentParts(zip)) {
    const xml = await zip.file(part)!.async("string");
    if (!xml.includes("<wp:docPr ")) continue;
    zip.file(part, xml.replace(/<wp:docPr id="\d*"/g, () => `<wp:docPr id="${++n}"`));
  }
}

// ---------------- Hình vẽ nổi (hộp chữ, hình khối) ----------------

const EMU_TW = 635;
const pt = (emu: number) => Math.round((emu / 12700) * 100) / 100;
const HREL = { page: "page", margin: "margin", column: "column", character: "character" } as const;
const VREL = { page: "page", margin: "margin", paragraph: "paragraph", line: "line" } as const;
const VML_REL = { page: "page", margin: "margin", column: "text", paragraph: "text", character: "char", line: "line" } as const;
/** Giới hạn tọa độ (twip) như ảnh nổi: ±44 inch — mọi giá trị EMU nằm trong ST_PositionOffset / ST_PositiveCoordinate. */
const TW_LIM = 63360;
const COLOR = /^[0-9A-F]{6}$/i;
const ALIGN_H = new Set(["left", "center", "right", "inside", "outside"]);
const ALIGN_V = new Set(["top", "center", "bottom", "inside", "outside"]);
const PRST = /^[A-Za-z0-9]{1,40}$/;

function wrapXml(a: FloatAnchor): string {
  if (a.wrap === "none") return "<wp:wrapNone/>";
  if (a.wrap === "topAndBottom") return "<wp:wrapTopAndBottom/>";
  // Bao sát/xuyên cần đa giác bao: xấp xỉ bằng bao khung.
  return `<wp:wrapSquare wrapText="${a.side ?? "bothSides"}"/>`;
}

/** Một hình → w:r chứa mc:AlternateContent (DrawingML wps:wsp + dự phòng VML). `content` = nội dung w:txbxContent. */
export function shapeRunXml(s: ShapeRun["shape"], n: number, content: string | null): string {
  const a = s.anchor;
  const fin = (v: number, d = 0) => (Number.isFinite(v) ? v : d);
  const lim = (v: number, lo: number) => Math.max(lo, Math.min(TW_LIM, v));
  const x = Math.round(lim(fin(a.xTw), -TW_LIM) * EMU_TW);
  const y = Math.round(lim(fin(a.yTw), -TW_LIM) * EMU_TW);
  const cx = Math.max(1, Math.round(lim(fin(a.wTw, 1), 0) * EMU_TW));
  const cy = Math.max(1, Math.round(lim(fin(a.hTw, 1), 0) * EMU_TW));
  const geom = PRST.test(s.geom) ? s.geom : "rect";
  const fill = s.fill && COLOR.test(s.fill) ? s.fill.toUpperCase() : undefined;
  const line = s.line && COLOR.test(s.line) ? s.line.toUpperCase() : undefined;
  const lwPt = s.lineWidth && Number.isFinite(s.lineWidth) && s.lineWidth > 0 && s.lineWidth < 100 ? s.lineWidth : 0.75;
  const rot = s.rotate && Number.isFinite(s.rotate) ? Math.round((((s.rotate % 360) + 360) % 360) * 60000) : 0;
  const z = Math.max(0, Math.min(100_000, Math.floor(fin(a.z ?? 0))));
  const behind = a.behind ? 1 : 0;
  const ins = s.inset ?? [91440, 45720, 91440, 45720];
  const anchorV = s.valign === "middle" ? "ctr" : s.valign === "bottom" ? "b" : "t";
  const box = content !== null;
  const inner = content && content.includes("<w:p") ? content : "<w:p/>";
  const xfrm = `<a:xfrm${rot ? ` rot="${rot}"` : ""}${s.flipH ? ' flipH="1"' : ""}${s.flipV ? ' flipV="1"' : ""}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
  const spPr = `<wps:spPr>${xfrm}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : "<a:noFill/>"}${line ? `<a:ln w="${Math.round(lwPt * 12700)}"><a:solidFill><a:srgbClr val="${line}"/></a:solidFill></a:ln>` : "<a:ln><a:noFill/></a:ln>"}</wps:spPr>`;
  const bodyPr = `<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="${ins[0]}" tIns="${ins[1]}" rIns="${ins[2]}" bIns="${ins[3]}" anchor="${anchorV}" anchorCtr="0"><a:noAutofit/></wps:bodyPr>`;
  const wsp = `<wps:wsp><wps:cNvSpPr${box && geom === "rect" ? ' txBox="1"' : ""}/>${spPr}${box ? `<wps:txbx><w:txbxContent>${inner}</w:txbxContent></wps:txbx>` : ""}${bodyPr}</wps:wsp>`;
  const drawing = `<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${251658240 + z * 2}" behindDoc="${behind}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${HREL[a.relH] ?? "column"}">${a.alignH && ALIGN_H.has(a.alignH) ? `<wp:align>${a.alignH}</wp:align>` : `<wp:posOffset>${x}</wp:posOffset>`}</wp:positionH><wp:positionV relativeFrom="${VREL[a.relV] ?? "paragraph"}">${a.alignV && ALIGN_V.has(a.alignV) ? `<wp:align>${a.alignV}</wp:align>` : `<wp:posOffset>${y}</wp:posOffset>`}</wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrapXml(a)}<wp:docPr id="1" name="${box ? "Text Box" : "Shape"} ${n + 1}"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${wsp}</a:graphicData></a:graphic></wp:anchor></w:drawing>`;
  // Dự phòng VML cho trình đọc không hiểu wps.
  const w = pt(cx);
  const h = pt(cy);
  const style = `position:absolute;margin-left:${pt(x)}pt;margin-top:${pt(y)}pt;width:${w}pt;height:${h}pt;z-index:${behind ? -(z + 1) : z + 1};mso-position-horizontal-relative:${VML_REL[a.relH] ?? "text"};mso-position-vertical-relative:${VML_REL[a.relV] ?? "text"}${rot ? `;rotation:${rot / 60000}` : ""}${s.flipH || s.flipV ? `;flip:${[s.flipH ? "x" : "", s.flipV ? "y" : ""].filter(Boolean).join(" ")}` : ""}`;
  const paint = `filled="${fill ? "t" : "f"}"${fill ? ` fillcolor="#${fill}"` : ""} stroked="${line ? "t" : "f"}"${line ? ` strokecolor="#${line}" strokeweight="${lwPt}pt"` : ""}`;
  const tb = box ? `<v:textbox inset="${pt(ins[0])}pt,${pt(ins[1])}pt,${pt(ins[2])}pt,${pt(ins[3])}pt"><w:txbxContent>${inner}</w:txbxContent></v:textbox>` : "";
  const wrap = `<w10:wrap type="${a.wrap === "none" ? "none" : a.wrap === "topAndBottom" ? "topAndBottom" : "square"}"/>`;
  const tag = geom === "ellipse" ? "v:oval" : geom === "roundRect" ? "v:roundrect" : geom === "line" ? "v:line" : "v:rect";
  const lineAttrs = tag === "v:line" ? ` from="${s.flipH ? w : 0}pt,${s.flipV ? h : 0}pt" to="${s.flipH ? 0 : w}pt,${s.flipV ? 0 : h}pt"` : "";
  const vml = `<${tag} style="${style}"${lineAttrs} ${paint}>${tb}${wrap}</${tag}>`;
  return `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${drawing}</mc:Choice><mc:Fallback><w:pict>${vml}</w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
}

/**
 * Thay chỗ đánh dấu trong document.xml: run `{nonce}D{n}` → hình n; đoạn `{nonce}B{n}` … `{nonce}E{n}` (nội dung hộp chữ,
 * ghi tạm ở cuối thân tài liệu) → chuyển vào w:txbxContent của hình n. Một lượt quét; chỗ đánh dấu hỏng → bỏ hình.
 */
export async function injectDrawings(zip: JSZip, nonce: string, shapes: ShapeRun["shape"][]): Promise<void> {
  const f = zip.file("word/document.xml");
  if (!f || !shapes.length) return;
  const xml = await f.async("string");
  type Cut = { from: number; to: number; kind: "D" | "B" | "E"; n: number };
  const cuts: Cut[] = [];
  const re = new RegExp(`${nonce}([DBE])(\\d{1,6})`, "g");
  for (const m of xml.matchAll(re)) {
    const i = m.index!;
    const kind = m[1] as Cut["kind"];
    const n = Number(m[2]);
    if (kind === "D") {
      const from = xml.lastIndexOf("<w:r>", i);
      const end = xml.indexOf("</w:r>", i);
      if (from < 0 || end < 0) continue;
      cuts.push({ from, to: end + 6, kind, n });
    } else {
      const from = xml.lastIndexOf("<w:p>", i);
      const end = xml.indexOf("</w:p>", i);
      if (from < 0 || end < 0) continue;
      cuts.push({ from, to: end + 6, kind, n });
    }
  }
  // Nội dung hộp chữ: giữa đoạn B và đoạn E kế tiếp cùng số.
  const content = new Map<number, string>();
  const drop: [number, number][] = [];
  for (let k = 0; k < cuts.length; k++) {
    const c = cuts[k];
    if (c.kind !== "B") continue;
    const e = cuts[k + 1];
    if (!e || e.kind !== "E" || e.n !== c.n || e.from < c.to) continue;
    content.set(c.n, xml.slice(c.to, e.from));
    drop.push([c.from, e.to]);
    k++;
  }
  const parts: string[] = [];
  let pos = 0;
  const ranges: { from: number; to: number; text: string }[] = [
    ...cuts.filter((c) => c.kind === "D").map((c) => ({ from: c.from, to: c.to, text: shapes[c.n] ? shapeRunXml(shapes[c.n], c.n, shapes[c.n].text?.length ? (content.get(c.n) ?? null) : null) : "" })),
    ...drop.map(([from, to]) => ({ from, to, text: "" })),
  ].sort((p, q) => p.from - q.from);
  for (const r of ranges) {
    if (r.from < pos) continue; // chồng lấn (không xảy ra với chỗ đánh dấu hợp lệ)
    parts.push(xml.slice(pos, r.from), r.text);
    pos = r.to;
  }
  parts.push(xml.slice(pos));
  zip.file("word/document.xml", parts.join(""));
}
