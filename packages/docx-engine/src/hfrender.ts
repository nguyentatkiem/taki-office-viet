/**
 * HTML in/hiển thị của đầu/chân trang có ảnh (logo), bảng (đầu trang 2 cột), trường… (DOC-05).
 * Chỉ dùng để HIỂN THỊ (PDF, In, khung trang): phần này chỉ đọc trong trình soạn và XML gốc được giữ nguyên khi lưu.
 * Số trang / tổng số trang / số trang của section là chỗ giữ `<span class="pageNumber"></span>` /
 * `<span class="totalPages"></span>` / `<span class="sectionPages"></span>`.
 *
 * Ảnh neo (wp:anchor) không thả nổi được: phần tử `<div class="tk-anc">` (thêm `tk-behind` khi nằm sau chữ) định vị
 * tuyệt đối theo trang bằng biến CSS `--tk-pw/--tk-ph` (khổ), `--tk-ml/--tk-mr/--tk-mt/--tk-mb` (lề),
 * `--tk-hd/--tk-fd` (khoảng đầu/chân trang) và `--tk-ox/--tk-oy` (gốc trang so với khối chứa). Lớp phủ PDF đưa các
 * phần tử này ra khung trang; ảnh nằm sau chữ được vẽ DƯỚI nội dung. Ảnh neo không làm đầu trang cao thêm.
 */
import type JSZip from "jszip";
import { VectorSession, vectorKey, vectorPlaceholderUri, type VectorJob } from "./emf";

/** Một phiên chuyển ảnh vector cho mỗi gói (hạn chót chung, bộ nhớ đệm theo nội dung). */
const vectorSessions = new WeakMap<object, VectorSession>();
const vectorSession = (zip: object) => {
  let s = vectorSessions.get(zip);
  if (!s) vectorSessions.set(zip, (s = new VectorSession()));
  return s;
};
import { formatPageNumber, type PageNumberFormat } from "./pagenum";
import { attr, children, innerOf, kids, unescapeXml } from "./xmlscan";

const EMU_PT = 12700;
const TW_PT = 20;
/** Tổng dung lượng ảnh nhúng của một phần (data URI) — logo đầu trang thường vài chục KB. */
const MAX_IMG_BYTES = 3 * 1024 * 1024;
/** Giới hạn điểm ảnh (chống ảnh "bom giải nén": tệp nhỏ nhưng kích thước khổng lồ). */
const MAX_PIXELS = 40_000_000;
const MAX_SIDE = 20_000;
const MIME: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", webp: "image/webp" };

/** Base64 không dùng Buffer (engine chạy cả trong renderer). */
function toBase64(b: Uint8Array): string {
  let s = "";
  for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000));
  return btoa(s);
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const on = (el: string | undefined) => {
  if (!el) return false;
  const v = attr(el, "w:val");
  return v === undefined || !(v === "0" || v === "false" || v === "none");
};
const color = (v: string | undefined) => (v && /^[0-9A-Fa-f]{6}$/.test(v) ? `#${v}` : undefined);

/** Cấp danh sách (khớp ListLevel của printinfo). */
export interface HfListLevel {
  fmt: string;
  text: string;
  start: number;
}

interface Ctx {
  rels: Map<string, string>;
  zip: JSZip;
  imgBytes: number;
  /** Ảnh không dựng được (EMF/WMF, thiếu tệp, vượt giới hạn). */
  missing: number;
  /** Trường phức đang mở (chồng). */
  fields: { instr: string; inResult: boolean; shown: boolean }[];
  /** Loại phần: đầu trang, chân trang, chú thích (ảnh neo trong chú thích hiển thị nội tuyến). */
  kind: "hdr" | "ftr" | "notes";
  /** Vị trí dọc ước tính (pt) của đoạn đang dựng trong phần (cho ảnh neo theo đoạn). */
  y: number;
  numbering?: Record<string, HfListLevel[]>;
  counters: Map<string, number[]>;
  /**
   * Chuyển EMF/WMF ngoài luồng này: ảnh vector thành ô "đang vẽ" mang `data-tk-vkey` và được ghi vào đây; trình
   * soạn chuyển trong Web Worker rồi thay bằng `applyVectorResults`. Không có → chuyển đồng bộ (CLI, test).
   */
  vectors?: Map<string, VectorJob>;
  /** Chú thích: liên kết ngoài (r:id → URL) — liên kết in thành `<a href>` (giữ được khi sửa lại chú thích). */
  links?: Map<string, string>;
}

/** URL liên kết an toàn để đưa vào HTML (http/https/mailto, không ký tự điều khiển). */
const linkHref = (u: string | undefined): string | null => {
  const v = (u ?? "").trim();
  return /^(https?:\/\/|mailto:)/i.test(v) && !/[\u0000-\u001F\u007F-\u009F"<>\\]/.test(v) ? v : null;
};

/** Tùy chọn dựng HTML hiển thị. */
export interface RenderOptions {
  /** Thu thập ảnh EMF/WMF để chuyển trong worker thay vì chuyển đồng bộ (xem `Ctx.vectors`). */
  vectors?: Map<string, VectorJob>;
}

/** Ô giữ chỗ của ảnh vector đang được chuyển trong worker. */
export const VECTOR_PENDING_NOTE = "Đang vẽ ảnh EMF/WMF…";

export interface RenderedPart {
  html: string;
  /** Chiều cao ước tính (pt). */
  heightPt: number;
  /** Có ảnh không dựng được. */
  incomplete?: boolean;
}

/** Kích thước điểm ảnh từ phần đầu tệp (PNG, JPEG, GIF, BMP, WebP); null nếu không đọc được. */
export function imagePixels(b: Uint8Array): { w: number; h: number } | null {
  const u32 = (o: number) => ((b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]) >>> 0;
  const le16 = (o: number) => b[o] | (b[o + 1] << 8);
  const le32 = (o: number) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
  if (b.length >= 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return { w: u32(16), h: u32(20) };
  if (b.length >= 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { w: le16(6), h: le16(8) };
  if (b.length >= 26 && b[0] === 0x42 && b[1] === 0x4d) return { w: Math.abs(le32(18) | 0), h: Math.abs(le32(22) | 0) };
  if (b.length >= 30 && b[0] === 0x52 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x46 && b[8] === 0x57 && b[9] === 0x45) {
    const fourcc = String.fromCharCode(b[12], b[13], b[14], b[15]);
    if (fourcc === "VP8X") return { w: 1 + (b[24] | (b[25] << 8) | (b[26] << 16)), h: 1 + (b[27] | (b[28] << 8) | (b[29] << 16)) };
    if (fourcc === "VP8 ") return { w: le16(26) & 0x3fff, h: le16(28) & 0x3fff };
    if (fourcc === "VP8L") {
      const v = le32(21);
      return { w: (v & 0x3fff) + 1, h: ((v >> 14) & 0x3fff) + 1 };
    }
    return null;
  }
  if (b.length >= 4 && b[0] === 0xff && b[1] === 0xd8) {
    let o = 2;
    while (o + 9 < b.length) {
      if (b[o] !== 0xff) return null;
      const m = b[o + 1];
      if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) {
        o += 2;
        continue;
      }
      const len = (b[o + 2] << 8) | b[o + 3];
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { w: (b[o + 7] << 8) | b[o + 8], h: (b[o + 5] << 8) | b[o + 6] };
      o += 2 + len;
    }
  }
  return null;
}

/** Thuộc tính `src="…"` (kèm `data-tk-vkey` khi ảnh vector chờ worker) của ảnh theo r:id; null nếu không dựng được. */
async function imageSrc(ctx: Ctx, rid: string | undefined): Promise<string | null> {
  const target = rid ? ctx.rels.get(rid) : undefined;
  if (!target) return null;
  const ext = (/\.([a-z0-9]+)$/i.exec(target)?.[1] ?? "").toLowerCase();
  const mime = MIME[ext];
  const vec = ext === "emf" || ext === "wmf" ? ext : null;
  if (!mime && !vec) return null;
  const f = ctx.zip.file(target);
  if (!f) return null;
  const b = await f.async("uint8array");
  if (vec) {
    // EMF/WMF → SVG (có ngân sách); không vẽ được → ô thay thế có ghi chú.
    if (ctx.imgBytes + b.byteLength > MAX_IMG_BYTES) return null;
    ctx.imgBytes += b.byteLength;
    if (ctx.vectors) {
      const key = vectorKey(b, vec);
      if (!ctx.vectors.has(key)) ctx.vectors.set(key, { key, kind: vec, bytes: b });
      return `src="${vectorPlaceholderUri(VECTOR_PENDING_NOTE)}" data-tk-vkey="${key}"`;
    }
    return `src="${vectorSession(ctx.zip).uri(b, vec) ?? vectorPlaceholderUri()}"`;
  }
  if (ctx.imgBytes + b.byteLength > MAX_IMG_BYTES) return null;
  // Kiểm tra kích thước điểm ảnh trước khi nhúng (ảnh "bom" làm treo bộ dựng).
  const px = imagePixels(b);
  if (!px || !px.w || !px.h || px.w > MAX_SIDE || px.h > MAX_SIDE || px.w * px.h > MAX_PIXELS) return null;
  ctx.imgBytes += b.byteLength;
  return `src="data:${mime};base64,${toBase64(b)}"`;
}

const pt = (n: number) => `${n.toFixed(2)}pt`;

/** Khung tham chiếu ngang/dọc của ảnh neo (biểu thức CSS theo biến trang). */
function hFrame(rel: string): [string, string] {
  if (rel === "page") return ["0pt", "var(--tk-pw,0pt)"];
  if (rel === "leftMargin") return ["0pt", "var(--tk-ml,0pt)"];
  if (rel === "rightMargin") return ["(var(--tk-pw,0pt) - var(--tk-mr,0pt))", "var(--tk-mr,0pt)"];
  return ["var(--tk-ml,0pt)", "(var(--tk-pw,0pt) - var(--tk-ml,0pt) - var(--tk-mr,0pt))"];
}
function vFrame(rel: string, ctx: Ctx): [string, string] {
  if (rel === "page") return ["0pt", "var(--tk-ph,0pt)"];
  if (rel === "margin") return ["var(--tk-mt,0pt)", "(var(--tk-ph,0pt) - var(--tk-mt,0pt) - var(--tk-mb,0pt))"];
  if (rel === "topMargin" || rel === "insideMargin") return ["0pt", "var(--tk-mt,0pt)"];
  if (rel === "bottomMargin" || rel === "outsideMargin") return ["(var(--tk-ph,0pt) - var(--tk-mb,0pt))", "var(--tk-mb,0pt)"];
  // Theo đoạn / dòng: gốc là vị trí ước tính của đoạn trong đầu/chân trang.
  if (ctx.kind === "ftr") return [`(var(--tk-ph,0pt) - var(--tk-fd,0pt) - ${PART_H}pt + ${ctx.y.toFixed(2)}pt)`, "0pt"];
  return [`(var(--tk-hd,0pt) + ${ctx.y.toFixed(2)}pt)`, "0pt"];
}
/** Chỗ giữ chiều cao cả phần (thay ở cuối renderPartXml). */
const PART_H = "__TKPARTH__";

/** Ảnh neo: thả nổi (bao chữ, căn trái/phải theo lề) hoặc định vị tuyệt đối theo trang. */
function anchorHtml(ctx: Ctx, xml: string, uri: string, w: number, h: number): string {
  const behind = /<wp:anchor\b[^>]*\bbehindDoc="(?:1|true)"/.test(xml);
  const wrap = /<wp:wrap(Square|Tight|Through|TopAndBottom|None)\b/.exec(xml)?.[1] ?? "None";
  const part = (tag: string) => {
    const m = new RegExp(`<wp:${tag}\\b([^>]*)>([\\s\\S]*?)</wp:${tag}>`).exec(xml);
    const body = m?.[2] ?? "";
    const off = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(body)?.[1];
    return { rel: attr(`<x${m?.[1] ?? ""}>`, "relativeFrom") ?? "", align: /<wp:align>(\w+)<\/wp:align>/.exec(body)?.[1], off: off !== undefined ? Number(off) / EMU_PT : 0 };
  };
  const H = part("positionH");
  const V = part("positionV");
  const size = `width:${w.toFixed(1)}pt;height:${h.toFixed(1)}pt`;
  if (ctx.kind === "notes") return `<img ${uri} alt="" style="vertical-align:bottom;${size}">`;
  // Bao chữ, căn trái/phải theo lề, dọc theo đoạn: thả nổi như trước (chữ đứng cạnh logo).
  if (!behind && wrap !== "None" && wrap !== "TopAndBottom" && (V.rel === "paragraph" || V.rel === "line") && (H.align === "left" || H.align === "right") && (H.rel === "margin" || H.rel === "column" || H.rel === "character")) {
    return `<img ${uri} alt="" style="float:${H.align};margin-top:${pt(Math.max(0, V.off))};${size}">`;
  }
  const [hx, hw] = hFrame(H.rel || "column");
  const [vy, vh] = vFrame(V.rel || "paragraph", ctx);
  const left =
    H.align === "center" ? `${hx} + (${hw} - ${pt(w)}) / 2` : H.align === "right" || H.align === "outside" ? `${hx} + ${hw} - ${pt(w)}` : H.align ? hx : `${hx} + ${pt(H.off)}`;
  const top =
    V.align === "center" ? `${vy} + (${vh} - ${pt(h)}) / 2` : V.align === "bottom" || V.align === "outside" ? `${vy} + ${vh} - ${pt(h)}` : V.align ? vy : `${vy} + ${pt(V.off)}`;
  const css = `position:absolute;left:calc(var(--tk-ox,0pt) + ${left});top:calc(var(--tk-oy,0pt) + ${top});${size};z-index:${behind ? -1 : 1}`;
  return `<div class="tk-anc${behind ? " tk-behind" : ""}" style="${css}"><img ${uri} alt="" style="display:block;width:100%;height:100%"></div>`;
}

/** Ảnh trong w:drawing (inline/anchor) hoặc VML w:pict. `h` chỉ tính ảnh nội tuyến (ảnh neo không đẩy chiều cao). */
async function imageHtml(ctx: Ctx, xml: string): Promise<{ html: string; h: number }> {
  if (xml.startsWith("<w:drawing")) {
    const ext = /<wp:extent\b[^>]*>/.exec(xml)?.[0] ?? "";
    const w = Number(attr(ext, "cx") ?? 0) / EMU_PT;
    const h = Number(attr(ext, "cy") ?? 0) / EMU_PT;
    const rid = /<a:blip\b[^>]*r:embed="([^"]+)"/.exec(xml)?.[1];
    const uri = await imageSrc(ctx, rid);
    if (!uri || !w || !h) return { html: "", h: 0 };
    if (xml.includes("<wp:anchor")) return { html: anchorHtml(ctx, xml, uri, w, h), h: 0 };
    return { html: `<img ${uri} alt="" style="vertical-align:bottom;width:${w.toFixed(1)}pt;height:${h.toFixed(1)}pt">`, h };
  }
  // VML: <v:shape style="width:..pt;height:..pt"><v:imagedata r:id="…"/>
  const style = /<v:shape\b[^>]*style="([^"]*)"/.exec(xml)?.[1] ?? "";
  const dim = (k: string) => {
    const m = new RegExp(`(?:^|;)\\s*${k}:(-?[\\d.]+)(pt|in|px|cm|mm)?`).exec(style);
    if (!m) return 0;
    const n = Number(m[1]);
    return m[2] === "in" ? n * 72 : m[2] === "px" ? n * 0.75 : m[2] === "cm" ? (n * 72) / 2.54 : m[2] === "mm" ? (n * 72) / 25.4 : n;
  };
  const rid = /<v:imagedata\b[^>]*r:id="([^"]+)"/.exec(xml)?.[1];
  const uri = await imageSrc(ctx, rid);
  const w = dim("width");
  const h = dim("height");
  if (!uri || !w || !h) return { html: "", h: 0 };
  // VML định vị tuyệt đối (hình nền/watermark trong đầu trang): đặt theo trang, không đẩy chiều cao.
  if (/position:\s*absolute/.test(style) && ctx.kind !== "notes") {
    const behind = /z-index:\s*-/.test(style);
    const relH = /mso-position-horizontal-relative:\s*page/.test(style) ? "page" : "margin";
    const relV = /mso-position-vertical-relative:\s*page/.test(style) ? "page" : /mso-position-vertical-relative:\s*margin/.test(style) ? "margin" : "paragraph";
    const alH = /mso-position-horizontal:\s*(center|right|left)/.exec(style)?.[1];
    const alV = /mso-position-vertical:\s*(center|bottom|top)/.exec(style)?.[1];
    const [hx, hw] = hFrame(relH);
    const [vy, vh] = vFrame(relV, ctx);
    const left = alH === "center" ? `${hx} + (${hw} - ${pt(w)}) / 2` : alH === "right" ? `${hx} + ${hw} - ${pt(w)}` : `${hx} + ${pt(dim("margin-left") || dim("left"))}`;
    const top = alV === "center" ? `${vy} + (${vh} - ${pt(h)}) / 2` : alV === "bottom" ? `${vy} + ${vh} - ${pt(h)}` : `${vy} + ${pt(dim("margin-top") || dim("top"))}`;
    return { html: `<div class="tk-anc${behind ? " tk-behind" : ""}" style="position:absolute;left:calc(var(--tk-ox,0pt) + ${left});top:calc(var(--tk-oy,0pt) + ${top});width:${pt(w)};height:${pt(h)};z-index:${behind ? -1 : 1}"><img ${uri} alt="" style="display:block;width:100%;height:100%"></div>`, h: 0 };
  }
  return { html: `<img ${uri} alt="" style="vertical-align:bottom;width:${w.toFixed(1)}pt;height:${h.toFixed(1)}pt">`, h };
}

function runStyle(rPr: string): { css: string; sz?: number } {
  if (!rPr) return { css: "" };
  const k = kids(rPr);
  const g = (n: string) => k.find((x) => x.name === n)?.xml;
  const css: string[] = [];
  if (on(g("w:b"))) css.push("font-weight:700");
  if (on(g("w:i"))) css.push("font-style:italic");
  const u = g("w:u");
  if (u && attr(u, "w:val") !== "none") css.push("text-decoration:underline");
  if (on(g("w:caps"))) css.push("text-transform:uppercase");
  const c = color(attr(g("w:color") ?? "<x/>", "w:val"));
  if (c) css.push(`color:${c}`);
  const szv = Number(attr(g("w:sz") ?? "<x/>", "w:val") ?? 0);
  const sz = szv > 0 ? szv / 2 : undefined;
  if (sz) css.push(`font-size:${sz}pt`);
  const va = attr(g("w:vertAlign") ?? "<x/>", "w:val");
  if (va === "superscript") css.push("vertical-align:super;font-size:70%");
  if (va === "subscript") css.push("vertical-align:sub;font-size:70%");
  return { css: css.join(";"), sz };
}

const FIELD_SPAN: Record<string, string> = { PAGE: '<span class="pageNumber"></span>', NUMPAGES: '<span class="totalPages"></span>', SECTIONPAGES: '<span class="sectionPages"></span>' };
/** Ranh giới tab định vị (w:ptab) trong HTML một dòng: \u0001<căn lề>\u0002. */
const PTAB = (align: string) => `\u0001${align}\u0002`;
const fieldCode = (instr: string) => instr.trim().split(/\s+/)[0]?.toUpperCase() ?? "";

interface Line {
  html: string;
  maxSz: number;
  imgH: number;
}

async function inlineHtml(ctx: Ctx, xml: string, line: Line): Promise<void> {
  for (const k of children(xml)) {
    if (k.name === "w:pPr" || k.name === "w:del" || k.name === "w:moveFrom" || k.name === "w:proofErr" || k.name === "w:bookmarkStart" || k.name === "w:bookmarkEnd") continue;
    if (k.name === "w:fldSimple") {
      const instr = unescapeXml(attr(k.xml, "w:instr") ?? "");
      const code = fieldCode(instr);
      const href = ctx.links && code === "HYPERLINK" && !/\\l\b/.test(instr) ? linkHref(/HYPERLINK\s+"([^"]*)"/i.exec(instr)?.[1]) : null;
      if (FIELD_SPAN[code]) line.html += FIELD_SPAN[code];
      else if (href) {
        line.html += `<a href="${esc(href)}">`;
        await inlineHtml(ctx, innerOf(k.xml), line);
        line.html += "</a>";
      } else await inlineHtml(ctx, innerOf(k.xml), line);
      continue;
    }
    if (k.name === "w:hyperlink" && ctx.links) {
      const rid = attr(k.xml, "r:id");
      const href = rid ? linkHref(ctx.links.get(rid)) : null;
      if (href) line.html += `<a href="${esc(href)}">`;
      await inlineHtml(ctx, innerOf(k.xml), line);
      if (href) line.html += "</a>";
      continue;
    }
    if (k.name === "w:hyperlink" || k.name === "w:smartTag" || k.name === "w:ins" || k.name === "w:moveTo" || k.name === "w:customXml" || k.name === "w:dir" || k.name === "w:bdo") {
      await inlineHtml(ctx, innerOf(k.xml), line);
      continue;
    }
    if (k.name === "w:sdt") {
      const c = kids(k.xml).find((x) => x.name === "w:sdtContent");
      if (c) await inlineHtml(ctx, innerOf(c.xml), line);
      continue;
    }
    if (k.name !== "w:r") continue;
    const rk = kids(k.xml);
    const st = runStyle(rk.find((x) => x.name === "w:rPr")?.xml ?? "");
    if (st.sz) line.maxSz = Math.max(line.maxSz, st.sz);
    let inner = "";
    for (const x of rk) {
      if (x.name === "w:fldChar") {
        const t = attr(x.xml, "w:fldCharType");
        if (t === "begin") ctx.fields.push({ instr: "", inResult: false, shown: false });
        else if (t === "separate") {
          const f = ctx.fields[ctx.fields.length - 1];
          if (f) {
            f.inResult = true;
            const span = FIELD_SPAN[fieldCode(f.instr)];
            if (span) {
              inner += span;
              f.shown = true;
            }
          }
        } else if (t === "end") {
          const f = ctx.fields.pop();
          if (f && !f.inResult && FIELD_SPAN[fieldCode(f.instr)]) inner += FIELD_SPAN[fieldCode(f.instr)];
        }
        continue;
      }
      const cur = ctx.fields[ctx.fields.length - 1];
      if (x.name === "w:instrText") {
        if (cur) cur.instr += unescapeXml(innerOf(x.xml));
        continue;
      }
      // Trong trường: mã trường không in; kết quả in trừ khi đã thay bằng số trang.
      if (cur && (!cur.inResult || cur.shown)) continue;
      if (x.name === "w:t") inner += esc(unescapeXml(innerOf(x.xml)));
      else if (x.name === "w:ptab") {
        // Tab định vị (căn giữa/phải theo lề): chia dòng thành vùng trái/giữa/phải.
        if (inner) line.html += st.css ? `<span style="${st.css}">${inner}</span>` : inner;
        inner = "";
        const al = attr(x.xml, "w:alignment");
        line.html += PTAB(al === "center" || al === "right" ? al : "left");
      } else if (x.name === "w:footnoteRef" || x.name === "w:endnoteRef") inner += '<sup class="tk-fnlabel"></sup>';
      else if (x.name === "w:tab") inner += '<span style="display:inline-block;width:36pt"></span>';
      else if (x.name === "w:br" || x.name === "w:cr") inner += "<br>";
      else if (x.name === "w:noBreakHyphen") inner += "‑";
      else if (x.name === "w:drawing" || x.name === "w:pict") {
        const im = await imageHtml(ctx, x.xml);
        if (!im.html) ctx.missing++;
        inner += im.html;
        line.imgH = Math.max(line.imgH, im.h);
      }
    }
    if (inner) line.html += st.css ? `<span style="${st.css}">${inner}</span>` : inner;
  }
}

const JC: Record<string, string> = { center: "center", right: "right", end: "right", both: "justify", distribute: "justify" };

/** Dấu đánh số của đoạn (numPr trực tiếp) theo numbering.xml; "" nếu không có / dấu đầu dòng. */
function listMarker(ctx: Ctx, pPr: string): string {
  const numPr = /<w:numPr\b[^>]*>([\s\S]*?)<\/w:numPr>/.exec(pPr)?.[1];
  if (!numPr || !ctx.numbering) return "";
  const numId = /<w:numId w:val="([^"]+)"/.exec(numPr)?.[1];
  const ilvl = Math.min(8, Number(/<w:ilvl w:val="(\d+)"/.exec(numPr)?.[1] ?? 0));
  const levels = numId ? ctx.numbering[numId] : undefined;
  if (!numId || numId === "0" || !levels?.[ilvl]) return "";
  const lvl = levels[ilvl];
  if (lvl.fmt === "bullet") return "•";
  const c = ctx.counters.get(numId) ?? [];
  for (let k = ilvl + 1; k < 9; k++) c[k] = undefined as unknown as number;
  c[ilvl] = (c[ilvl] ?? lvl.start - 1) + 1;
  ctx.counters.set(numId, c);
  const fmt = (n: number, f: string) => (f === "none" ? "" : f === "decimalZero" ? (n < 10 ? `0${n}` : String(n)) : formatPageNumber(n, (["lowerRoman", "upperRoman", "lowerLetter", "upperLetter"].includes(f) ? f : "decimal") as PageNumberFormat));
  return lvl.text.replace(/%([1-9])/g, (_m, d: string) => {
    const k = Number(d) - 1;
    return fmt(c[k] ?? levels[k]?.start ?? 1, levels[k]?.fmt ?? "decimal");
  });
}

async function paragraphHtml(ctx: Ctx, pXml: string): Promise<RenderedPart> {
  const pk = kids(pXml);
  const pPr = pk.find((k) => k.name === "w:pPr")?.xml ?? "";
  const ppk = pPr ? kids(pPr) : [];
  const jc = JC[attr(ppk.find((k) => k.name === "w:jc")?.xml ?? "<x/>", "w:val") ?? ""];
  const sp = ppk.find((k) => k.name === "w:spacing")?.xml ?? "";
  const tw = (n: string) => Math.max(0, Math.min(1440, Number(attr(sp, n) ?? 0))) / TW_PT;
  const pSz = runStyle(ppk.find((k) => k.name === "w:rPr")?.xml ?? "").sz;
  const line: Line = { html: "", maxSz: pSz ?? 0, imgH: 0 };
  const marker = listMarker(ctx, pPr);
  await inlineHtml(ctx, innerOf(pXml), line);
  const sz = line.maxSz || 10;
  const lines = 1 + (line.html.match(/<br>/g) ?? []).length;
  const h = Math.max(lines * sz * 1.2, line.imgH) + tw("w:before") + tw("w:after");
  const css = [jc ? `text-align:${jc}` : "", `margin:${tw("w:before")}pt 0 ${tw("w:after")}pt`, "white-space:pre-wrap", "overflow-wrap:anywhere"].filter(Boolean).join(";");
  let content = (marker ? `<span>${esc(marker)}\t</span>` : "") + line.html;
  if (content.includes("\u0001")) {
    // Tab định vị: mỗi đoạn chữ sau tab vào vùng trái / giữa / phải của dòng.
    const slots: Record<string, string> = { left: "", center: "", right: "" };
    let cur = "left";
    for (const piece of content.split(/\u0001(left|center|right)\u0002/)) {
      if (piece === "left" || piece === "center" || piece === "right") cur = piece;
      else slots[cur] += piece;
    }
    content = `<span style="display:flex;align-items:baseline;white-space:pre-wrap"><span style="flex:1 1 0;text-align:left">${slots.left}</span><span style="flex:0 1 auto;text-align:center">${slots.center}</span><span style="flex:1 1 0;text-align:right">${slots.right}</span></span>`;
  }
  ctx.y += h;
  return { html: `<div style="${css}">${content || "&#8203;"}</div>`, heightPt: h };
}

async function tableHtml(ctx: Ctx, tXml: string): Promise<RenderedPart> {
  const tk = kids(tXml);
  const tblPr = tk.find((k) => k.name === "w:tblPr")?.xml ?? "";
  const grid = (tk.find((k) => k.name === "w:tblGrid")?.xml ?? "").match(/<w:gridCol\b[^>]*>/g)?.map((g) => Number(attr(g, "w:w") ?? 0) / TW_PT) ?? [];
  const bordered = /<w:tblBorders\b[\s\S]*?w:val="(?!nil|none)[a-z]/i.test(tblPr);
  const rows = tk.filter((k) => k.name === "w:tr");
  // vMerge: đếm số hàng gộp cho ô "restart" theo cột lưới.
  const layout = rows.map((r) => {
    let col = 0;
    return kids(r.xml)
      .filter((c) => c.name === "w:tc")
      .map((c) => {
        const pr = kids(c.xml).find((x) => x.name === "w:tcPr")?.xml ?? "";
        const span = Math.max(1, Number(attr(/<w:gridSpan\b[^>]*>/.exec(pr)?.[0] ?? "<x/>", "w:val") ?? 1) || 1);
        const vm = /<w:vMerge\b[^>]*>/.exec(pr)?.[0];
        const v = vm ? (attr(vm, "w:val") === "restart" ? "restart" : "continue") : "";
        const cell = { xml: c.xml, pr, col, span, v };
        col += span;
        return cell;
      });
  });
  let html = `<table style="border-collapse:collapse;width:${grid.length ? grid.reduce((a, b) => a + b, 0).toFixed(1) + "pt" : "100%"};table-layout:fixed">`;
  if (grid.length) html += `<colgroup>${grid.map((w) => `<col style="width:${w.toFixed(1)}pt">`).join("")}</colgroup>`;
  let height = 0;
  const y0 = ctx.y;
  for (let ri = 0; ri < layout.length; ri++) {
    let rowH = 0;
    html += "<tr>";
    for (const c of layout[ri]) {
      if (c.v === "continue") continue;
      let rowspan = 1;
      if (c.v === "restart") for (let k = ri + 1; k < layout.length && layout[k].some((x) => x.col === c.col && x.v === "continue"); k++) rowspan++;
      const fill = color(attr(/<w:shd\b[^>]*>/.exec(c.pr)?.[0] ?? "<x/>", "w:fill"));
      const va = attr(/<w:vAlign\b[^>]*>/.exec(c.pr)?.[0] ?? "<x/>", "w:val");
      const yc = ctx.y;
      const inner = await blocksHtml(ctx, innerOf(c.xml));
      ctx.y = yc;
      if (rowspan === 1) rowH = Math.max(rowH, inner.heightPt + 2);
      const css = [bordered ? "border:0.5pt solid #000" : "", fill ? `background:${fill}` : "", `vertical-align:${va === "center" ? "middle" : va === "bottom" ? "bottom" : "top"}`, "padding:0 2pt"].filter(Boolean).join(";");
      html += `<td${c.span > 1 ? ` colspan="${c.span}"` : ""}${rowspan > 1 ? ` rowspan="${rowspan}"` : ""} style="${css}">${inner.html}</td>`;
    }
    html += "</tr>";
    height += rowH;
    ctx.y = y0 + height;
  }
  return { html: html + "</table>", heightPt: height };
}

async function blocksHtml(ctx: Ctx, xml: string): Promise<RenderedPart> {
  let html = "";
  let h = 0;
  for (const el of children(xml)) {
    let r: RenderedPart | null = null;
    if (el.name === "w:p") r = await paragraphHtml(ctx, el.xml);
    else if (el.name === "w:tbl") r = await tableHtml(ctx, el.xml);
    else if (el.name === "w:sdt" || el.name === "w:customXml") {
      const c = el.name === "w:sdt" ? kids(el.xml).find((x) => x.name === "w:sdtContent") : el;
      if (c) r = await blocksHtml(ctx, innerOf(c.xml));
    }
    if (r) {
      html += r.html;
      h += r.heightPt;
    }
  }
  return { html, heightPt: h };
}

/** Quan hệ của một phần (header1.xml → word/_rels/header1.xml.rels). */
export async function partRels(zip: JSZip, partPath: string): Promise<Map<string, string>> {
  const dir = partPath.slice(0, partPath.lastIndexOf("/") + 1);
  const relsPath = `${dir}_rels/${partPath.slice(dir.length)}.rels`;
  const xml = (await zip.file(relsPath)?.async("string")) ?? "";
  const out = new Map<string, string>();
  for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], "Id");
    const t = attr(m[0], "Target");
    if (!id || !t || attr(m[0], "TargetMode") === "External") continue;
    const parts = (t.startsWith("/") ? t.slice(1) : dir + t).split("/");
    const norm: string[] = [];
    for (const p of parts) {
      if (p === "..") norm.pop();
      else if (p && p !== ".") norm.push(p);
    }
    out.set(id, norm.join("/"));
  }
  return out;
}

/** Quan hệ ngoài (TargetMode="External") của một phần: r:id → URL. */
async function externalRels(zip: JSZip, partPath: string): Promise<Map<string, string>> {
  const dir = partPath.slice(0, partPath.lastIndexOf("/") + 1);
  const xml = (await zip.file(`${dir}_rels/${partPath.slice(dir.length)}.rels`)?.async("string")) ?? "";
  const out = new Map<string, string>();
  for (const m of xml.matchAll(/<Relationship\b[^>]*>/g)) {
    const id = attr(m[0], "Id");
    const t = attr(m[0], "Target");
    if (id && t && attr(m[0], "TargetMode") === "External") out.set(id, unescapeXml(t));
  }
  return out;
}

/** XML của w:hdr/w:ftr → HTML hiển thị (ảnh dạng data URI, bảng, trường số trang thành chỗ giữ). */
export async function renderPartXml(xml: string, zip: JSZip, partPath: string, numbering?: Record<string, HfListLevel[]>, opts: RenderOptions = {}): Promise<RenderedPart> {
  const root = children(xml).find((k) => k.name === "w:hdr" || k.name === "w:ftr");
  if (!root) return { html: "", heightPt: 0 };
  const ctx: Ctx = { rels: await partRels(zip, partPath), zip, imgBytes: 0, missing: 0, fields: [], kind: root.name === "w:ftr" ? "ftr" : "hdr", y: 0, numbering, counters: new Map(), vectors: opts.vectors };
  const r = await blocksHtml(ctx, innerOf(root.xml));
  return { html: r.html.split(PART_H).join(r.heightPt.toFixed(2)), heightPt: r.heightPt, incomplete: ctx.missing > 0 };
}

/**
 * footnotes.xml / endnotes.xml → HTML từng chú thích (định dạng chữ, xuống dòng, bảng, ảnh, đánh số danh sách).
 * Dấu tham chiếu trong chú thích (w:footnoteRef) là `<sup class="tk-fnlabel"></sup>` để điền nhãn khi in.
 */
export async function renderNotesXml(xml: string, zip: JSZip, partPath: string, tag: "footnote" | "endnote", numbering?: Record<string, HfListLevel[]>, opts: RenderOptions = {}): Promise<Record<string, string>> {
  const out: Record<string, string> = {};
  const root = children(xml).find((k) => k.name === `w:${tag}s`);
  if (!root) return out;
  const ctx: Ctx = { rels: await partRels(zip, partPath), zip, imgBytes: 0, missing: 0, fields: [], kind: "notes", y: 0, numbering, counters: new Map(), vectors: opts.vectors, links: await externalRels(zip, partPath) };
  for (const n of kids(root.xml)) {
    if (n.name !== `w:${tag}`) continue;
    const type = attr(n.xml, "w:type");
    const id = attr(n.xml, "w:id");
    if (!id || (type && type !== "normal")) continue;
    ctx.fields = [];
    out[id] = (await blocksHtml(ctx, innerOf(n.xml))).html;
  }
  return out;
}
