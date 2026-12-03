/**
 * Word 97–2003: hình vẽ Office Art của phần chính ([MS-DOC] OfficeArtContent, [MS-ODRAW]) — đọc bản vẽ dgglbl 0
 * (DgContainer → SpgrContainer → SpContainer): loại hình, cờ lật, thuộc tính FOPT (ảnh pib, tô/viền, độ dày, lề chữ,
 * căn dọc, xoay, lTxid), nhóm (khung con 0xF009/0xF00F); hộp chữ (PlcftxbxTxt: FTXBXS.lid = spid → khoảng CP của mạch hộp chữ).
 * Mọi phép đọc có kiểm biên; giới hạn số bản ghi, số hình và độ sâu nhóm.
 */

export type ArtRect = { l: number; t: number; r: number; b: number };
export interface ArtShape {
  spid: number;
  /** Loại hình MSOSPT. */
  type: number;
  flipH: boolean;
  flipV: boolean;
  pib?: number;
  /** Màu tô / viền OfficeArtCOLORREF thô. */
  fillColor?: number;
  filled?: boolean;
  fillType?: number;
  lineColor?: number;
  lined?: boolean;
  /** EMU. */
  lineWidth?: number;
  /** EMU: trái, trên, phải, dưới. */
  inset: [number?, number?, number?, number?];
  anchorText?: number;
  /** Độ. */
  rotation?: number;
  lTxid?: number;
  /** Vị trí (FOPT bậc ba 0x38F–0x392): căn ngang/dọc (0 = tuyệt đối) và mốc (0 lề, 1 trang, 2 cột/đoạn, 3 ký tự/dòng). */
  posH?: number;
  posRelH?: number;
  posV?: number;
  posRelV?: number;
  /** Nhóm: khung tọa độ con và các hình con (khung theo hệ tọa độ nhóm). */
  group?: { coord: ArtRect; children: { shape: ArtShape; anchor: ArtRect }[] };
}

/** Giới hạn: bản ghi duyệt, hình đọc, độ sâu nhóm. */
export const ART_LIMITS = { records: 100_000, shapes: 10_000, depth: 16 };

const u16 = (b: Uint8Array, q: number) => b[q] | (b[q + 1] << 8);
const u32 = (b: Uint8Array, q: number) => (b[q] | (b[q + 1] << 8) | (b[q + 2] << 16) | (b[q + 3] << 24)) >>> 0;
const i32 = (b: Uint8Array, q: number) => b[q] | (b[q + 1] << 8) | (b[q + 2] << 16) | (b[q + 3] << 24);

function readFopt(t: Uint8Array, p: number, len: number, inst: number, s: ArtShape) {
  const n = Math.min(inst, Math.floor(len / 6));
  for (let i = 0; i < n; i++) {
    const q = p + i * 6;
    const raw = u16(t, q);
    if (raw & 0x8000) continue; // dữ liệu phức (đỉnh hình tự do…): không dùng
    const id = raw & 0x3fff;
    const v = u32(t, q + 2);
    switch (id) {
      case 0x0004:
        s.rotation = (v | 0) / 65536;
        break;
      case 0x0080:
        s.lTxid = v;
        break;
      case 0x0081:
      case 0x0082:
      case 0x0083:
      case 0x0084:
        s.inset[id - 0x81] = v;
        break;
      case 0x0087:
        s.anchorText = v;
        break;
      case 0x0104:
        s.pib = v;
        break;
      case 0x0180:
        s.fillType = v;
        break;
      case 0x0181:
        s.fillColor = v;
        break;
      case 0x01bf:
        if (v & 0x100000) s.filled = !!(v & 0x10);
        break;
      case 0x01c0:
        s.lineColor = v;
        break;
      case 0x01cb:
        s.lineWidth = v;
        break;
      case 0x01ff:
        if (v & 0x80000) s.lined = !!(v & 0x8);
        break;
      case 0x038f:
        s.posH = v;
        break;
      case 0x0390:
        s.posRelH = v;
        break;
      case 0x0391:
        s.posV = v;
        break;
      case 0x0392:
        s.posRelV = v;
        break;
    }
  }
}

/**
 * Bản vẽ phần chính (dgglbl 0) trong OfficeArtContent (fcDggInfo của luồng bảng) → spid → hình (hình đầu nhóm mang cả nhóm).
 * Trả map rỗng nếu không có/hỏng.
 */
export function readArtShapes(table: Uint8Array, dgg: { fc: number; lcb: number }): Map<number, ArtShape> {
  const out = new Map<number, ArtShape>();
  try {
    const end = Math.min(table.length, dgg.fc + dgg.lcb);
    if (dgg.lcb < 8 || dgg.fc + 8 > end || u16(table, dgg.fc + 2) !== 0xf000) return out;
    let w = Math.min(end, dgg.fc + 8 + u32(table, dgg.fc + 4));
    let budget = ART_LIMITS.records;
    /** SpContainer → hình (null nếu đã xóa/hỏng). */
    const spOf = (p: number, e: number): { shape: ArtShape; anchor: ArtRect | null; coord: ArtRect | null; group: boolean } | null => {
      const s: ArtShape = { spid: -1, type: 0, flipH: false, flipV: false, inset: [] };
      let anchor: ArtRect | null = null;
      let coord: ArtRect | null = null;
      let group = false;
      let deleted = false;
      while (p + 8 <= e && budget-- > 0) {
        const vi = u16(table, p);
        const t = u16(table, p + 2);
        const l = u32(table, p + 4);
        const b = p + 8;
        if (b + l > e) break;
        if (t === 0xf00a && l >= 8) {
          s.type = vi >> 4;
          s.spid = u32(table, b);
          const f = u32(table, b + 4);
          group = !!(f & 0x1);
          deleted = !!(f & 0x8);
          s.flipH = !!(f & 0x40);
          s.flipV = !!(f & 0x80);
        } else if (t === 0xf00b || t === 0xf122) readFopt(table, b, l, vi >> 4, s);
        else if (t === 0xf009 && l >= 16) coord = { l: i32(table, b), t: i32(table, b + 4), r: i32(table, b + 8), b: i32(table, b + 12) };
        else if (t === 0xf00f && l >= 16) anchor = { l: i32(table, b), t: i32(table, b + 4), r: i32(table, b + 8), b: i32(table, b + 12) };
        p = b + l;
      }
      if (deleted || s.spid < 0) return null;
      return { shape: s, anchor, coord, group };
    };
    /** SpgrContainer → hình đầu (nhóm) với các con. */
    const groupOf = (p: number, e: number, depth: number): { shape: ArtShape; anchor: ArtRect | null } | null => {
      let head: { shape: ArtShape; anchor: ArtRect | null } | null = null;
      while (p + 8 <= e && budget-- > 0 && out.size < ART_LIMITS.shapes) {
        const t = u16(table, p + 2);
        const l = u32(table, p + 4);
        const b = p + 8;
        if (b + l > e) break;
        let item: { shape: ArtShape; anchor: ArtRect | null } | null = null;
        if (t === 0xf004) {
          const sp = spOf(b, b + l);
          if (sp && !head) {
            // Hình đầu tiên mô tả chính nhóm (ở tầng cao nhất: hình nền/nhóm gốc của trang).
            if (sp.group && sp.coord) sp.shape.group = { coord: sp.coord, children: [] };
            head = { shape: sp.shape, anchor: sp.anchor };
            if (sp.shape.spid >= 0) out.set(sp.shape.spid, sp.shape);
            p = b + l;
            continue;
          }
          if (sp) item = { shape: sp.shape, anchor: sp.anchor };
        } else if (t === 0xf003 && depth < ART_LIMITS.depth) item = groupOf(b, b + l, depth + 1);
        if (item) {
          if (item.shape.spid >= 0 && !out.has(item.shape.spid)) out.set(item.shape.spid, item.shape);
          if (head?.shape.group && item.anchor && head.shape.group.children.length < ART_LIMITS.shapes) head.shape.group.children.push({ shape: item.shape, anchor: item.anchor });
        }
        p = b + l;
      }
      return head;
    };
    for (let g = 0; w + 9 <= end && g < 2; g++) {
      const lbl = table[w];
      if (u16(table, w + 3) !== 0xf002) break;
      const l = u32(table, w + 5);
      const dEnd = Math.min(end, w + 9 + l);
      if (lbl === 0) {
        // DgContainer: FDG, SpgrContainer gốc (các hình của phần chính), SpContainer nền.
        let p = w + 9;
        while (p + 8 <= dEnd && budget-- > 0) {
          const t = u16(table, p + 2);
          const ll = u32(table, p + 4);
          if (p + 8 + ll > dEnd) break;
          if (t === 0xf003) groupOf(p + 8, p + 8 + ll, 0);
          p += 8 + ll;
        }
      }
      w += 9 + l;
    }
  } catch {
    out.clear();
  }
  return out;
}

/** PlcftxbxTxt: (n+1) CP + n FTXBXS 22 byte (lid = spid của hình chứa hộp chữ; mục cuối là mục giả). spid → [a, b) tương đối. */
export function readTextboxes(table: Uint8Array, plc: { fc: number; lcb: number }, storyLen: number): { bySpid: Map<number, [number, number]>; byIndex: [number, number][] } {
  const bySpid = new Map<number, [number, number]>();
  const byIndex: [number, number][] = [];
  try {
    const n = (plc.lcb - 4) / 26;
    if (!Number.isInteger(n) || n < 1 || plc.fc + plc.lcb > table.length) return { bySpid, byIndex };
    for (let i = 0; i < n && i < ART_LIMITS.shapes; i++) {
      const a = i32(table, plc.fc + i * 4);
      const b = i32(table, plc.fc + (i + 1) * 4);
      const ok = a >= 0 && b > a && b <= storyLen;
      byIndex.push(ok ? [a, b] : [0, 0]);
      const q = plc.fc + (n + 1) * 4 + i * 22;
      const reusable = u16(table, q + 8);
      const lid = u32(table, q + 14);
      if (ok && !reusable && !bySpid.has(lid)) bySpid.set(lid, [a, b]);
    }
  } catch {
    bySpid.clear();
    byIndex.length = 0;
  }
  return { bySpid, byIndex };
}

/**
 * Trải phẳng hình (nhóm lồng → các hình lá) với khung theo hệ tọa độ của hình đầu. `pos` = hình mang thuộc tính vị trí:
 * hình đơn dùng của chính nó; hình con trong nhóm dùng MỐC của nhóm nhưng bỏ căn (trái/giữa/phải…) — khung nhóm trong FSPA
 * là vị trí thật, mỗi hình con có độ lệch riêng; áp căn của nhóm cho từng hình con sẽ chồng chúng vào một chỗ.
 * `visits.left` = ngân sách lượt duyệt dùng chung cả tệp (nhiều ký tự trỏ cùng một nhóm lồng rỗng không nhân công việc).
 */
export function groupLeaves(top: ArtShape, rect: ArtRect, maxLeaves: number, visits: { left: number }, maxDepth = ART_LIMITS.depth): { shape: ArtShape; rect: ArtRect; pos: ArtShape }[] {
  const out: { shape: ArtShape; rect: ArtRect; pos: ArtShape }[] = [];
  const pos: ArtShape | null = top.group ? { ...top, posH: 0, posV: 0 } : null;
  const walk = (sh: ArtShape, r: ArtRect, depth: number) => {
    if (out.length >= maxLeaves || --visits.left < 0) return;
    if (sh.group) {
      if (depth >= maxDepth) return;
      const c = sh.group.coord;
      const sx = (r.r - r.l) / (c.r - c.l || 1);
      const sy = (r.b - r.t) / (c.b - c.t || 1);
      for (const ch of sh.group.children) {
        if (out.length >= maxLeaves || visits.left < 0) break;
        walk(ch.shape, { l: r.l + (ch.anchor.l - c.l) * sx, r: r.l + (ch.anchor.r - c.l) * sx, t: r.t + (ch.anchor.t - c.t) * sy, b: r.t + (ch.anchor.b - c.t) * sy }, depth + 1);
      }
      return;
    }
    out.push({ shape: sh, rect: r, pos: pos ?? sh });
  };
  walk(top, rect, 0);
  return out;
}
