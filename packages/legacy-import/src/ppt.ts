/**
 * PowerPoint 97–2003 (.ppt/.pot): trích CHỮ theo từng slide, đúng thứ tự slide ([MS-PPT]:
 * CurrentUser → UserEditAtom → PersistDirectory → DocumentContainer → SlideListWithText).
 * Ảnh, hình vẽ, bố cục, hiệu ứng không được chuyển.
 */
import { Cfb } from "./cfb";

export class PptError extends Error {}

export interface PptSlideText {
  title: string[];
  body: { text: string; level: number }[];
  notes: string[];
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

interface Rec {
  ver: number;
  inst: number;
  type: number;
  start: number;
  len: number;
}

function header(dv: DataView, off: number): Rec {
  if (off + 8 > dv.byteLength) throw new PptError("truncated");
  const vi = dv.getUint16(off, true);
  const len = dv.getUint32(off + 4, true);
  if (off + 8 + len > dv.byteLength) throw new PptError("truncated");
  return { ver: vi & 0x0f, inst: vi >> 4, type: dv.getUint16(off + 2, true), start: off + 8, len };
}

function* children(dv: DataView, parent: Rec): Generator<Rec> {
  let p = parent.start;
  const end = parent.start + parent.len;
  let guard = 0;
  while (p + 8 <= end && guard++ < 1_000_000) {
    const r = header(dv, p);
    yield r;
    p = r.start + r.len;
  }
}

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

export function readPpt(bytes: Uint8Array, cfb = new Cfb(bytes)): PptResult {
  const stream = cfb.read("PowerPoint Document");
  if (!stream) throw new PptError("noStream");
  const doc = stream.slice();
  const dv = new DataView(doc.buffer, doc.byteOffset, doc.byteLength);
  const macros = cfb.has("VBA") || cfb.has("_VBA_PROJECT");
  const pictures = cfb.has("Pictures") && (cfb.find("Pictures")?.size ?? 0) > 64;
  const base = { encrypted: false, macros, pictures, widthIn: 10, heightIn: 7.5, fonts: [] as string[] };
  if (cfb.has("EncryptedSummary")) return { ...base, encrypted: true, slides: [] };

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
    if (ue.len >= 32 && ue.inst === 0 && dv.getUint32(ue.start + 28, true) !== 0) {
      /* encryptSessionPersistIdRef ở byte 28 khi có */
    }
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
  for (const r of children(dv, docRec)) {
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
          if (name) base.fonts.push(name);
        }
      }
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
        if (c.len >= 16) slideIndex.set(dv.getUint32(c.start + 12, true), slides.length - 1);
        const ref = dv.getUint32(c.start, true);
        const off = persist.get(ref);
        if (off !== undefined && off + 8 <= doc.length) {
          try {
            const t = textAt(off, RT.Slide);
            if (t) {
              chars += size(t);
              if (chars > MAX_CHARS) {
                truncated = true;
                slides.pop();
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
      else if (current && (c.type === RT.TextCharsAtom || c.type === RT.TextBytesAtom)) {
        // Chữ trong SLWT trùng với chữ trong slide ở tệp PowerPoint gốc → chỉ dùng khi slide chưa có chữ.
        const tmp: PptSlideText = { title: [], body: [], notes: [] };
        const raw = textOf(doc, dv, c);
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
  for (const s of slides) {
    const extra = (s as PptSlideText & { slwt?: PptSlideText[] }).slwt;
    if (extra && !s.title.length && !s.body.length) for (const e of extra) (s.title.push(...e.title), s.body.push(...e.body));
    delete (s as PptSlideText & { slwt?: PptSlideText[] }).slwt;
    s.body = s.body.filter((b, i, arr) => b.text.trim() || (i > 0 && arr[i - 1].text.trim()));
  }
  base.fonts = [...new Set(base.fonts)].filter((f) => !f.startsWith("+"));
  return { ...base, slides, truncated };
}
