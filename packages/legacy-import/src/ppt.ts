/**
 * PowerPoint 97–2003 (.ppt/.pot): trích CHỮ theo từng slide, đúng thứ tự slide ([MS-PPT]:
 * CurrentUser → UserEditAtom → PersistDirectory → DocumentContainer → SlideListWithText), cùng hình vẽ trên slide
 * (vị trí, chữ có định dạng, tô màu, ảnh, màu nền — xem pptdraw.ts). Hiệu ứng, chuyển cảnh, biểu đồ, hình của slide
 * master không được chuyển.
 */
import { Cfb } from "./cfb";
import { pptIsEncrypted } from "./decrypt";
import { pictureStore, readDrawing, readMasterStyles, readScheme, type DrawCtx, type MasterStyles, type PptShape, type TextSrc } from "./pptdraw";
import { children, header, PptError, type Rec } from "./pptrec";
import { INFLATE_BUDGET } from "./docfmt";
import { GUIDE_STEP_BUDGET } from "./pptgeom";

export { PptError };

export interface PptSlideText {
  title: string[];
  body: { text: string; level: number }[];
  notes: string[];
  /** Hình vẽ đọc được từ PPDrawing (rỗng → dựng bố cục từ chữ). */
  shapes?: PptShape[];
  background?: string;
  /** Chỉ số slide cái (trong PptResult.masters) khi slide hiện hình của slide cái. */
  master?: number;
  /** Ngày / số trang / chân trang hiện trên slide (khung + định dạng theo chỗ dành sẵn của slide cái, chữ theo HeadersFooters). */
  footers?: PptShape[];
}

export interface PptResult {
  slides: PptSlideText[];
  encrypted: boolean;
  macros: boolean;
  pictures: boolean;
  /** Đã dừng vì vượt giới hạn số ký tự. */
  truncated?: boolean;
  /** Kích thước slide theo inch (từ DocumentAtom). */
  widthIn: number;
  heightIn: number;
  fonts: string[];
  /** Số ảnh không chuyển được (PICT/TIFF, hỏng hoặc vượt ngân sách). */
  skippedImages?: number;
  /** Slide cái: hình trang trí (không gồm chỗ dành sẵn) và nền. */
  masters?: { shapes: PptShape[]; background?: string }[];
}

/** HeadersFootersAtom ([MS-PPT] 2.4.15.2): cờ. */
const HF = { date: 0x1, today: 0x2, userDate: 0x4, slideNumber: 0x8, footer: 0x20 };
type HeadFoot = { flags: number; format: number; footer?: string; userDate?: string };
const MAX_HF_CHARS = 255;
// Dấu nội bộ (chữ đọc từ tệp đã bỏ ký tự điều khiển nên không giả được) → lượt chữ dạng trường.
const FIELD_SLIDENUM = "\u0000slidenum";
const FIELD_DATETIME = "\u0000datetime";

/** HeadersFootersContainer (0x0FD9): cờ + chuỗi ngày người dùng (inst 0) / chân trang (inst 2). */
function readHeadFoot(dv: DataView, rec: Rec): HeadFoot {
  const hf: HeadFoot = { flags: 0, format: 0 };
  for (const c of children(dv, rec)) {
    if (c.type === 0x0fda && c.len >= 4) {
      hf.format = dv.getInt16(c.start, true);
      hf.flags = dv.getUint16(c.start + 2, true);
    }
    else if (c.type === 0x0fba && (c.inst === 0 || c.inst === 2)) {
      let t = "";
      for (let i = 0; i + 1 < Math.min(c.len, MAX_HF_CHARS * 2); i += 2) t += String.fromCharCode(dv.getUint16(c.start + i, true));
      t = t.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/[\r\n\u000b]+/g, " ");
      if (c.inst === 0) hf.userDate = t;
      else hf.footer = t;
    }
  }
  return hf;
}

const RT = {
  Document: 0x03e8,
  DocumentAtom: 0x03e9,
  Slide: 0x03ee,
  Notes: 0x03f0,
  SlidePersistAtom: 0x03f3,
  SlideListWithText: 0x0ff0,
  TextHeaderAtom: 0x0f9f,
  TextCharsAtom: 0x0fa0,
  TextBytesAtom: 0x0fa8,
  UserEditAtom: 0x0ff5,
  PersistDirectoryAtom: 0x1772,
  CryptSession10Container: 0x2f14,
  FontEntityAtom: 0x0fb7,
  Environment: 0x03f2,
  FontCollection: 0x07d5,
};

function textOf(bytes: Uint8Array, dv: DataView, r: Rec): string {
  if (r.type === RT.TextCharsAtom) {
    let s = "";
    for (let i = 0; i + 1 < r.len; i += 2) s += String.fromCharCode(dv.getUint16(r.start + i, true));
    return s;
  }
  let s = "";
  for (let i = 0; i < r.len; i++) s += String.fromCharCode(bytes[r.start + i]);
  return s;
}

/** Thu chữ trong một container (đệ quy), nhóm theo TextHeaderAtom (0 tiêu đề, 6 tiêu đề giữa, khác: nội dung). */
function collectText(bytes: Uint8Array, dv: DataView, root: Rec, out: PptSlideText, depth = 0) {
  if (depth > 32) return;
  let kind = 1;
  for (const r of children(dv, root)) {
    if (r.ver === 0x0f) collectText(bytes, dv, r, out, depth + 1);
    else if (r.type === RT.TextHeaderAtom && r.len >= 4) kind = dv.getUint32(r.start, true);
    else if (r.type === RT.TextCharsAtom || r.type === RT.TextBytesAtom) {
      const t = textOf(bytes, dv, r).replace(/\u000b/g, "\n");
      const lines = t.split("\r").map((x) => x.replace(/[\u0000-\u0008\u000e-\u001f]/g, ""));
      if (kind === 0 || kind === 6) out.title.push(lines.join(" ").trim());
      else if (kind === 2) out.notes.push(...lines);
      else for (const line of lines) out.body.push({ text: line, level: 0 });
    }
  }
}

/** Ngân sách ảnh: tổng byte ảnh giải ra và tổng byte các lần đặt ảnh (ảnh lặp trên nhiều slide được nhúng lại mỗi lần). */
const IMAGE_BUDGET = 100 * 1024 * 1024;
const PLACED_BUDGET = 200 * 1024 * 1024;
/**
 * Ngân sách hình học cho cả tệp, tính MỖI LẦN dùng bản vẽ (nhiều slide có thể trỏ cùng một bản vẽ):
 * 1 đơn vị mỗi hình + mỗi điểm đường dẫn + mỗi ô bảng. Hết ngân sách: bỏ đường dẫn/bảng, rồi dừng (cắt bớt).
 */
const GEOM_BUDGET = 2_000_000;
const geomCost = (shapes: PptShape[]) => shapes.reduce((n, sh) => n + 1 + (sh.path?.length ?? 0) + (sh.table ? sh.table.rows.reduce((k, r) => k + r.length, 0) : 0), 0);
const MAX_IMAGE = 20 * 1024 * 1024;

/** `opts.pictures = false`: bỏ luồng Pictures (tệp mã hóa — luồng ảnh không được giải mã). */
export function readPpt(bytes: Uint8Array, cfb = new Cfb(bytes), opts: { pictures?: boolean } = {}): PptResult {
  const stream = cfb.read("PowerPoint Document");
  if (!stream) throw new PptError("noStream");
  const doc = stream.slice();
  const dv = new DataView(doc.buffer, doc.byteOffset, doc.byteLength);
  const macros = cfb.has("VBA") || cfb.has("_VBA_PROJECT");
  const pictures = cfb.has("Pictures") && (cfb.find("Pictures")?.size ?? 0) > 64;
  const base = { encrypted: false, macros, pictures, widthIn: 10, heightIn: 7.5, fonts: [] as string[] };
  // Tệp mã hóa phải được giải mã trước (decryptPpt); đến đây vẫn mã hóa → báo, không dựng bản trình chiếu rỗng.
  if (pptIsEncrypted(cfb)) return { ...base, encrypted: true, slides: [] };

  // CurrentUser → offsetToCurrentEdit.
  const cu = cfb.read("Current User");
  if (!cu || cu.length < 20) throw new PptError("noCurrentUser");
  const cudv = new DataView(cu.buffer, cu.byteOffset, cu.byteLength);
  let editOff = cudv.getUint32(8 + 8, true);

  // Gộp PersistDirectory theo chuỗi UserEditAtom (bản mới nhất thắng).
  const persist = new Map<number, number>();
  let docRef = 0;
  const seen = new Set<number>();
  while (editOff > 0 && editOff < doc.length && !seen.has(editOff) && seen.size < 1000) {
    seen.add(editOff);
    const ue = header(dv, editOff);
    if (ue.type !== RT.UserEditAtom) throw new PptError("badUserEdit");
    if (!docRef) docRef = dv.getUint32(ue.start + 16, true);
    const lastEdit = dv.getUint32(ue.start + 8, true);
    const dirOff = dv.getUint32(ue.start + 12, true);
    const pd = header(dv, dirOff);
    if (pd.type !== RT.PersistDirectoryAtom) throw new PptError("badPersistDir");
    let p = pd.start;
    while (p + 4 <= pd.start + pd.len) {
      const w = dv.getUint32(p, true);
      const id = w & 0xfffff;
      const n = w >>> 20;
      p += 4;
      for (let i = 0; i < n && p + 4 <= pd.start + pd.len; i++, p += 4) if (!persist.has(id + i)) persist.set(id + i, dv.getUint32(p, true));
    }
    editOff = lastEdit;
  }
  const docOff = persist.get(docRef);
  if (docOff === undefined) throw new PptError("noDocument");
  const docRec = header(dv, docOff);
  if (docRec.type !== RT.Document) throw new PptError("noDocument");
  for (const r of children(dv, docRec)) {
    if (r.type === RT.CryptSession10Container) return { ...base, encrypted: true, slides: [] };
  }

  const slides: PptSlideText[] = [];
  /** Nhiều tham chiếu trỏ cùng một container: chỉ phân tích một lần; tổng số ký tự có giới hạn (chống khuếch đại). */
  const memo = new Map<number, PptSlideText>();
  let chars = 0;
  const MAX_CHARS = 4_000_000;
  let truncated = false;
  const textAt = (off: number, type: number): PptSlideText | null => {
    const cached = memo.get(off);
    if (cached) return cached;
    const s = header(dv, off);
    if (s.type !== type) return null;
    const t: PptSlideText = { title: [], body: [], notes: [] };
    collectText(doc, dv, s, t);
    memo.set(off, t);
    return t;
  };
  const size = (t: PptSlideText) => t.title.reduce((n, x) => n + x.length, 0) + t.body.reduce((n, x) => n + x.text.length, 0) + t.notes.reduce((n, x) => n + x.length, 0);
  /** slideId (SlidePersistAtom) → chỉ số slide; ghi chú nối vào slide qua NotesAtom.slideIdRef. */
  const slideIndex = new Map<number, number>();
  const notesRefs: number[] = [];
  /** Theo từng slide: vị trí container Slide và chữ trong SLWT (đánh số cho OutlineTextRefAtom). */
  const slideOff: (number | undefined)[] = [];
  const slideSrc: TextSrc[][] = [];
  const masterRefs = new Map<number, number>();
  const rawFonts: string[] = [];
  let masterStyles: MasterStyles = new Map();
  let docHF: HeadFoot | undefined;
  for (const r of children(dv, docRec)) {
    if (r.type === 0x0fd9 && r.inst === 3) {
      try {
        docHF = readHeadFoot(dv, r);
      } catch {
        docHF = undefined;
      }
    }
    if (r.type === RT.DocumentAtom && r.len >= 8) {
      // Kích thước slide: master units (576/inch).
      base.widthIn = Math.round((dv.getInt32(r.start, true) / 576) * 100) / 100 || 10;
      base.heightIn = Math.round((dv.getInt32(r.start + 4, true) / 576) * 100) / 100 || 7.5;
    }
    if (r.type === RT.Environment) {
      for (const e of children(dv, r)) {
        if (e.type !== RT.FontCollection) continue;
        for (const f of children(dv, e)) {
          if (f.type !== RT.FontEntityAtom) continue;
          let name = "";
          for (let i = 0; i + 1 < Math.min(64, f.len); i += 2) {
            const c = dv.getUint16(f.start + i, true);
            if (!c) break;
            name += String.fromCharCode(c);
          }
          rawFonts.push(name);
          if (name) base.fonts.push(name);
        }
      }
      try {
        masterStyles = readMasterStyles(dv, r);
      } catch {
        /* kiểu master hỏng: dùng mặc định */
      }
    }
    if (r.type === RT.SlideListWithText && r.inst === 1) {
      for (const c of children(dv, r)) if (c.type === RT.SlidePersistAtom && c.len >= 16) masterRefs.set(dv.getUint32(c.start + 12, true), dv.getUint32(c.start, true));
      continue;
    }
    if (r.type === RT.SlideListWithText && r.inst === 2) {
      for (const c of children(dv, r)) if (c.type === RT.SlidePersistAtom && c.len >= 4) notesRefs.push(dv.getUint32(c.start, true));
      continue;
    }
    if (r.type !== RT.SlideListWithText || r.inst !== 0) continue;
    // Mỗi SlidePersistAtom mở một slide; chữ có thể nằm ngay sau nó (trong SLWT) hoặc trong container Slide.
    let current: PptSlideText | null = null;
    let kind = 1;
    for (const c of children(dv, r)) {
      if (c.type === RT.SlidePersistAtom) {
        if (slides.length >= 2000) break;
        if (truncated) break;
        current = { title: [], body: [], notes: [] };
        slides.push(current);
        slideSrc.push([]);
        if (c.len >= 16) slideIndex.set(dv.getUint32(c.start + 12, true), slides.length - 1);
        const ref = dv.getUint32(c.start, true);
        const off = persist.get(ref);
        slideOff.push(off);
        if (off !== undefined && off + 8 <= doc.length) {
          try {
            const t = textAt(off, RT.Slide);
            if (t) {
              chars += size(t);
              if (chars > MAX_CHARS) {
                truncated = true;
                slides.pop();
                slideSrc.pop();
                slideOff.pop();
                break;
              }
              current.title.push(...t.title);
              current.body.push(...t.body.map((b) => ({ ...b })));
              current.notes.push(...t.notes);
            }
          } catch {
            /* slide hỏng: giữ phần đã có */
          }
        }
        kind = 1;
      } else if (current && c.type === RT.TextHeaderAtom && c.len >= 4) kind = dv.getUint32(c.start, true);
      else if (current && c.type === 0x0fa1) {
        const list = slideSrc[slides.length - 1];
        const last = list[list.length - 1];
        if (last && !last.style) last.style = c;
      }
      else if (current && (c.type === RT.TextCharsAtom || c.type === RT.TextBytesAtom)) {
        // Chữ trong SLWT trùng với chữ trong slide ở tệp PowerPoint gốc → chỉ dùng khi slide chưa có chữ.
        const tmp: PptSlideText = { title: [], body: [], notes: [] };
        const raw = textOf(doc, dv, c);
        slideSrc[slides.length - 1].push({ kind, text: raw });
        chars += raw.length;
        if (chars > MAX_CHARS) {
          truncated = true;
          break;
        }
        const lines = raw.replace(/\u000b/g, "\n").split("\r");
        if (kind === 0 || kind === 6) tmp.title.push(lines.join(" ").trim());
        else tmp.body.push(...lines.map((t) => ({ text: t, level: 0 })));
        (current as PptSlideText & { slwt?: PptSlideText[] }).slwt ??= [];
        (current as PptSlideText & { slwt?: PptSlideText[] }).slwt!.push(tmp);
      }
    }
  }
  // Ghi chú người thuyết trình: container Notes → NotesAtom (slideIdRef) + chữ loại "notes".
  for (const ref of notesRefs.slice(0, 4000)) {
    const off = persist.get(ref);
    if (off === undefined || off + 8 > doc.length) continue;
    try {
      const n = header(dv, off);
      if (n.type !== RT.Notes) continue;
      let slideId = -1;
      for (const c of children(dv, n)) if (c.type === 0x03f1 && c.len >= 4) slideId = dv.getUint32(c.start, true);
      const idx = slideIndex.get(slideId);
      if (idx === undefined || idx >= slides.length) continue;
      const tmp = textAt(off, RT.Notes);
      if (!tmp) continue;
      const add = tmp.notes.reduce((k, x) => k + x.length, 0);
      if (chars + add > MAX_CHARS) {
        truncated = true;
        break;
      }
      chars += add;
      slides[idx].notes.push(...tmp.notes);
    } catch {
      /* ghi chú hỏng: bỏ qua */
    }
  }
  // Hình vẽ từng slide (vị trí, định dạng, ảnh, nền). Slide trỏ cùng container → đọc một lần; ký tự tính mỗi lần dùng.
  const budget = { left: IMAGE_BUDGET };
  let placed = 0;
  let geomLeft = GEOM_BUDGET;
  let skippedImages = 0;
  const pics = opts.pictures === false ? null : cfb.read("Pictures");
  const lookup = pictureStore(dv, docRec, pics, budget, MAX_IMAGE, { left: INFLATE_BUDGET });
  const drawMemo = new Map<number, ReturnType<typeof readDrawing> | null>();
  const guideSteps = { left: GUIDE_STEP_BUDGET };
  const masterBg = new Map<number, string | undefined>();
  /** Slide cái → chỉ số trong `masters` (null = không đọc được); kiểu chữ riêng của slide cái ghép lên kiểu tài liệu. */
  const masterIdx = new Map<number, number | null>();
  const masters: { shapes: PptShape[]; background?: string }[] = [];
  /** Chỗ dành sẵn ngày/số trang/chân trang của từng slide cái (theo vị trí container). */
  const masterFooters = new Map<number, PptShape[]>();
  const stylesMemo = new Map<number, MasterStyles>();
  const stylesOf = (off: number | undefined): MasterStyles => {
    if (off === undefined) return masterStyles;
    let st = stylesMemo.get(off);
    if (!st) {
      try {
        const own = readMasterStyles(dv, header(dv, off));
        st = own.size ? new Map([...masterStyles, ...own]) : masterStyles;
      } catch {
        st = masterStyles;
      }
      stylesMemo.set(off, st);
    }
    return st;
  };
  const schemeOf = (off: number | undefined) => {
    if (off === undefined) return undefined;
    try {
      return readScheme(dv, header(dv, off));
    } catch {
      return undefined;
    }
  };
  for (let i = 0; i < slides.length && !truncated; i++) {
    const off = slideOff[i];
    if (off === undefined) continue;
    try {
      const rec = header(dv, off);
      if (rec.type !== RT.Slide) continue;
      // SlideAtom: masterIdRef (byte 12), slideFlags (byte 20): 0x2 theo bảng màu master, 0x4 theo nền master.
      let masterOff: number | undefined;
      let flags = 0;
      let hf = docHF;
      for (const c of children(dv, rec)) {
        if (c.type === 0x03ef && c.len >= 22 && masterOff === undefined) {
          const mref = masterRefs.get(dv.getUint32(c.start + 12, true));
          masterOff = mref !== undefined ? persist.get(mref) : undefined;
          flags = dv.getUint16(c.start + 20, true);
        } else if (c.type === 0x0fd9) hf = readHeadFoot(dv, c);
      }
      const scheme = (flags & 0x2 ? schemeOf(masterOff) : schemeOf(off)) ?? schemeOf(off) ?? schemeOf(masterOff) ?? [];
      const ctx: DrawCtx = { dv, fonts: rawFonts, master: stylesOf(masterOff), scheme, pictures: lookup, guideSteps };
      // Hình trang trí của slide cái (cờ fMasterObjects) và chỗ dành sẵn chân trang — đọc một lần cho mỗi slide cái.
      if (masterOff !== undefined) {
        if (!masterIdx.has(masterOff)) {
          let idx: number | null = null;
          try {
            if (masters.length < 64) {
              const mrec = header(dv, masterOff);
              const md = readDrawing({ ...ctx, scheme: schemeOf(masterOff) ?? scheme }, mrec, [], MAX_CHARS - chars, { skipPlaceholders: true, footers: true });
              chars += md.chars;
              if (md.footers?.length) masterFooters.set(masterOff, md.footers);
              skippedImages += md.skippedImages;
              let ms = md.shapes;
              const mImg = ms.reduce((n, sh) => n + (sh.image?.data.length ?? 0), 0);
              if (placed + mImg > PLACED_BUDGET) {
                ms = ms.filter((sh) => !sh.image);
                skippedImages += md.shapes.length - ms.length;
              } else placed += mImg;
              if (geomCost(ms) > geomLeft) {
                ms = ms.filter((sh) => !sh.path && !sh.table);
                truncated = true;
              }
              geomLeft -= Math.min(geomLeft, geomCost(ms));
              masters.push({ shapes: ms, ...(md.background ? { background: md.background } : {}) });
              idx = masters.length - 1;
            }
          } catch {
            idx = null;
          }
          masterIdx.set(masterOff, idx);
        }
        const mi = masterIdx.get(masterOff);
        if (flags & 0x1 && mi !== null && mi !== undefined && masters[mi].shapes.length) slides[i].master = mi;
        const ph = masterFooters.get(masterOff);
        if (ph && hf) {
          const out: PptShape[] = [];
          for (const f of ph) {
            const text =
              f.footer === "ftr"
                ? hf.flags & HF.footer && hf.footer?.trim()
                  ? hf.footer
                  : undefined
                : f.footer === "sldNum"
                  ? hf.flags & HF.slideNumber
                    ? FIELD_SLIDENUM
                    : undefined
                  : hf.flags & HF.date
                    ? hf.flags & HF.userDate && hf.userDate?.trim()
                      ? hf.userDate
                      : hf.flags & HF.today || !(hf.flags & HF.userDate)
                        ? FIELD_DATETIME
                        : undefined
                    : undefined;
            if (!text) continue;
            const p0 = f.paragraphs?.[0];
            const r0 = p0?.runs.find((r) => r.text.trim()) ?? p0?.runs[0];
            const align = p0?.align ?? (f.footer === "dt" ? "left" : f.footer === "ftr" ? "center" : "right");
            const { text: _t, ...style } = r0 ?? { text: "", sizePt: 12 };
            const field = text === FIELD_SLIDENUM ? "slidenum" : text === FIELD_DATETIME ? "datetime" : undefined;
            out.push({ ...f, kind: "text", paragraphs: [{ level: 0, bullet: false, align, runs: [{ ...style, text: field ? (field === "slidenum" ? String(i + 1) : "") : text, ...(field ? { field } : {}), ...(field === "datetime" ? { dateFormat: Math.max(0, Math.min(12, hf.format)) } : {}) }] }] });
          }
          if (out.length) slides[i].footers = out;
        }
      }
      let d = drawMemo.get(off);
      if (d === undefined) {
        try {
          d = readDrawing(ctx, rec, slideSrc[i], MAX_CHARS - chars);
        } catch {
          d = null;
        }
        drawMemo.set(off, d);
        skippedImages += d?.skippedImages ?? 0;
      }
      if (!d) continue;
      if (chars + d.chars > MAX_CHARS) {
        truncated = true;
        break;
      }
      chars += d.chars;
      if (d.truncated) truncated = true;
      let shapes = d.shapes;
      const imgBytes = shapes.reduce((n, sh) => n + (sh.image?.data.length ?? 0), 0);
      if (placed + imgBytes > PLACED_BUDGET) {
        shapes = shapes.filter((sh) => !sh.image);
        skippedImages += d.shapes.length - shapes.length;
      } else placed += imgBytes;
      if (geomCost(shapes) > geomLeft) {
        shapes = shapes.filter((sh) => !sh.path && !sh.table);
        truncated = true;
        if (geomCost(shapes) > geomLeft) break;
      }
      geomLeft -= geomCost(shapes);
      // Chỉ thay bố cục khi đọc được chữ trên hình (nếu không, dựng từ chữ như trước và giữ ảnh/hình).
      slides[i].shapes = shapes;
      // Slide tự mang chỗ dành sẵn ngày/số trang/chân trang → không thêm bản của slide cái (tránh trùng).
      const own = d.ownFooters;
      if (own && slides[i].footers) {
        slides[i].footers = slides[i].footers!.filter((f) => !own.has(f.footer === "dt" ? 7 : f.footer === "sldNum" ? 8 : 9));
        if (!slides[i].footers!.length) delete slides[i].footers;
      }
      let bg = d.background;
      if (flags & 0x4 && masterOff !== undefined) {
        if (!masterBg.has(masterOff)) {
          let mbg: string | undefined;
          try {
            const mrec = header(dv, masterOff);
            mbg = readDrawing({ ...ctx, scheme: schemeOf(masterOff) ?? scheme, pictures: () => null }, mrec, []).background;
          } catch {
            mbg = undefined;
          }
          masterBg.set(masterOff, mbg);
        }
        bg = masterBg.get(masterOff);
      }
      if (bg) slides[i].background = bg;
    } catch {
      /* slide hỏng: giữ chữ */
    }
  }
  for (const s of slides) {
    const extra = (s as PptSlideText & { slwt?: PptSlideText[] }).slwt;
    if (extra && !s.title.length && !s.body.length) for (const e of extra) (s.title.push(...e.title), s.body.push(...e.body));
    delete (s as PptSlideText & { slwt?: PptSlideText[] }).slwt;
    s.body = s.body.filter((b, i, arr) => b.text.trim() || (i > 0 && arr[i - 1].text.trim()));
  }
  base.fonts = [...new Set(base.fonts)].filter((f) => !f.startsWith("+"));
  return { ...base, slides, truncated, ...(skippedImages ? { skippedImages } : {}), ...(masters.some((m) => m.shapes.length) ? { masters } : {}) };
}
