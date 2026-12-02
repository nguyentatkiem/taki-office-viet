/** Bản ghi nhị phân PowerPoint 97–2003 / OfficeArt ([MS-PPT] 2.3.1, [MS-ODRAW] 2.1.1): đọc có kiểm biên. */
export class PptError extends Error {}

export interface Rec {
  ver: number;
  inst: number;
  type: number;
  start: number;
  len: number;
}

export function header(dv: DataView, off: number): Rec {
  if (off < 0 || off + 8 > dv.byteLength) throw new PptError("truncated");
  const vi = dv.getUint16(off, true);
  const len = dv.getUint32(off + 4, true);
  if (off + 8 + len > dv.byteLength) throw new PptError("truncated");
  return { ver: vi & 0x0f, inst: vi >> 4, type: dv.getUint16(off + 2, true), start: off + 8, len };
}

export function* children(dv: DataView, parent: Rec): Generator<Rec> {
  let p = parent.start;
  const end = parent.start + parent.len;
  let guard = 0;
  while (p + 8 <= end && guard++ < 1_000_000) {
    const r = header(dv, p);
    if (r.start + r.len > end) return; // con vượt cha: dừng (không đọc lấn sang bản ghi khác)
    yield r;
    p = r.start + r.len;
  }
}

export const firstChild = (dv: DataView, parent: Rec, type: number): Rec | undefined => {
  for (const r of children(dv, parent)) if (r.type === type) return r;
  return undefined;
};
