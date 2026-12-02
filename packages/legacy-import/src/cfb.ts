/**
 * Bộ đọc Compound File Binary (OLE2) tối giản, chỉ đọc, kiểm biên chặt — dùng cho DOC/XLS/PPT 97–2003.
 * Đầu vào không tin cậy: mọi chỉ số sector/chuỗi FAT đều được kiểm phạm vi và chống vòng lặp.
 * Tham chiếu: [MS-CFB].
 */

export class CfbError extends Error {}

const MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;
const NOSTREAM = 0xffffffff;
/** Giới hạn tổng byte đọc ra từ một luồng (chống tệp khai báo kích thước vô lý). */
const MAX_STREAM = 512 * 1024 * 1024;

export interface CfbEntry {
  name: string;
  type: "storage" | "stream" | "root";
  /** Đường dẫn đầy đủ, ví dụ "Root Entry/Macros/VBA". */
  path: string;
  size: number;
  start: number;
}

export function isCfb(bytes: Uint8Array): boolean {
  return bytes.length >= 512 && MAGIC.every((b, i) => bytes[i] === b);
}

export class Cfb {
  readonly entries: CfbEntry[] = [];
  private readonly dv: DataView;
  private readonly sectorSize: number;
  private readonly miniSectorSize: number;
  private readonly miniCutoff: number;
  private readonly fat: Uint32Array;
  private miniFat: Uint32Array = new Uint32Array(0);
  private miniStream: Uint8Array = new Uint8Array(0);

  constructor(private readonly bytes: Uint8Array) {
    if (!isCfb(bytes)) throw new CfbError("notCfb");
    this.dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const major = this.dv.getUint16(0x1a, true);
    const shift = this.dv.getUint16(0x1e, true);
    if (!((major === 3 && shift === 9) || (major === 4 && shift === 12))) throw new CfbError("badHeader");
    this.sectorSize = 1 << shift;
    this.miniSectorSize = 1 << this.dv.getUint16(0x20, true);
    if (this.miniSectorSize !== 64) throw new CfbError("badHeader");
    const numFat = this.dv.getUint32(0x2c, true);
    const dirStart = this.dv.getUint32(0x30, true);
    this.miniCutoff = this.dv.getUint32(0x38, true);
    const miniFatStart = this.dv.getUint32(0x3c, true);
    const numMiniFat = this.dv.getUint32(0x40, true);
    let difatStart = this.dv.getUint32(0x44, true);
    const numDifat = this.dv.getUint32(0x48, true);
    const maxSectors = Math.ceil(bytes.length / this.sectorSize) + 1;
    if (numFat > maxSectors || numDifat > maxSectors || numMiniFat > maxSectors) throw new CfbError("badHeader");

    // DIFAT: 109 mục trong header + chuỗi sector DIFAT.
    const fatSectors: number[] = [];
    for (let i = 0; i < 109 && fatSectors.length < numFat; i++) fatSectors.push(this.dv.getUint32(0x4c + i * 4, true));
    const seenDifat = new Set<number>();
    for (let n = 0; n < numDifat && fatSectors.length < numFat; n++) {
      if (difatStart === ENDOFCHAIN || difatStart === FREESECT) break;
      if (seenDifat.has(difatStart)) throw new CfbError("loop");
      seenDifat.add(difatStart);
      const off = this.sectorOffset(difatStart);
      const per = this.sectorSize / 4 - 1;
      for (let i = 0; i < per && fatSectors.length < numFat; i++) fatSectors.push(this.dv.getUint32(off + i * 4, true));
      difatStart = this.dv.getUint32(off + per * 4, true);
    }
    const perSector = this.sectorSize / 4;
    this.fat = new Uint32Array(fatSectors.length * perSector);
    fatSectors.forEach((s, k) => {
      const off = this.sectorOffset(s);
      for (let i = 0; i < perSector; i++) this.fat[k * perSector + i] = this.dv.getUint32(off + i * 4, true);
    });

    // Thư mục.
    const dir = this.readChain(dirStart, Number.MAX_SAFE_INTEGER, this.fat, this.sectorSize, (s) => this.sectorOffset(s), bytes);
    const raw: { name: string; type: number; left: number; right: number; child: number; start: number; size: number }[] = [];
    for (let off = 0; off + 128 <= dir.length; off += 128) {
      const ddv = new DataView(dir.buffer, dir.byteOffset + off, 128);
      const nameLen = Math.min(ddv.getUint16(64, true), 64);
      let name = "";
      for (let i = 0; i + 2 <= nameLen - 2; i += 2) name += String.fromCharCode(ddv.getUint16(i, true));
      const size = major === 3 ? ddv.getUint32(120, true) : ddv.getUint32(120, true) + ddv.getUint32(124, true) * 2 ** 32;
      raw.push({ name, type: ddv.getUint8(66), left: ddv.getUint32(68, true), right: ddv.getUint32(72, true), child: ddv.getUint32(76, true), start: ddv.getUint32(116, true), size });
    }
    if (!raw.length || raw[0].type !== 5) throw new CfbError("noRoot");
    // Duyệt cây đỏ-đen để lấy đường dẫn; chống vòng lặp.
    const visited = new Set<number>();
    const walk = (idx: number, parent: string) => {
      const stack = [idx];
      while (stack.length) {
        const i = stack.pop()!;
        if (i === NOSTREAM || i >= raw.length || visited.has(i)) continue;
        visited.add(i);
        const e = raw[i];
        const p = parent ? `${parent}/${e.name}` : e.name;
        if (e.type === 1 || e.type === 2) {
          this.entries.push({ name: e.name, type: e.type === 1 ? "storage" : "stream", path: p, size: e.size, start: e.start });
          if (e.type === 1) walk(e.child, p);
        }
        stack.push(e.left, e.right);
      }
    };
    visited.add(0);
    this.entries.push({ name: raw[0].name, type: "root", path: raw[0].name, size: raw[0].size, start: raw[0].start });
    walk(raw[0].child, raw[0].name);

    // Mini stream (nằm trong luồng của Root Entry).
    if (raw[0].size > 0 && raw[0].start !== ENDOFCHAIN) {
      this.miniStream = this.readChain(raw[0].start, raw[0].size, this.fat, this.sectorSize, (s) => this.sectorOffset(s), bytes);
    }
    if (numMiniFat > 0 && miniFatStart !== ENDOFCHAIN) {
      const mf = this.readChain(miniFatStart, numMiniFat * this.sectorSize, this.fat, this.sectorSize, (s) => this.sectorOffset(s), bytes);
      this.miniFat = new Uint32Array(mf.byteLength / 4);
      const mdv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength);
      for (let i = 0; i < this.miniFat.length; i++) this.miniFat[i] = mdv.getUint32(i * 4, true);
    }
  }

  private sectorOffset(s: number): number {
    const off = (s + 1) * this.sectorSize;
    // Sector cuối có thể bị cắt ngắn (một số trình ghi không đệm đủ) — chỉ cần bắt đầu trong tệp.
    if (s >= 0xfffffffa || off >= this.bytes.length) throw new CfbError("sectorOutOfRange");
    return off;
  }

  private readChain(start: number, size: number, fat: Uint32Array, secSize: number, offsetOf: (s: number) => number, src: Uint8Array): Uint8Array {
    if (size > MAX_STREAM && size !== Number.MAX_SAFE_INTEGER) throw new CfbError("streamTooLarge");
    const parts: Uint8Array[] = [];
    let total = 0;
    let s = start;
    const seen = new Set<number>();
    while (s !== ENDOFCHAIN && total < size) {
      if (s === FREESECT || s >= fat.length || seen.has(s)) {
        if (size === Number.MAX_SAFE_INTEGER && (s === ENDOFCHAIN || s === FREESECT)) break;
        throw new CfbError("badChain");
      }
      seen.add(s);
      const off = offsetOf(s);
      const chunk = src.subarray(off, Math.min(off + secSize, src.length));
      parts.push(chunk);
      total += chunk.length;
      if (total > MAX_STREAM) throw new CfbError("streamTooLarge");
      s = fat[s];
    }
    const out = new Uint8Array(Math.min(total, size));
    let pos = 0;
    for (const p of parts) {
      const n = Math.min(p.length, out.length - pos);
      out.set(p.subarray(0, n), pos);
      pos += n;
      if (pos >= out.length) break;
    }
    return out;
  }

  find(name: string): CfbEntry | undefined {
    const lower = name.toLowerCase();
    return this.entries.find((e) => e.type === "stream" && (e.path.toLowerCase().endsWith("/" + lower) || e.name.toLowerCase() === lower) && e.path.split("/").length === 2) ?? undefined;
  }

  has(nameOrPath: string): boolean {
    const lower = nameOrPath.toLowerCase();
    return this.entries.some((e) => e.name.toLowerCase() === lower || e.path.toLowerCase() === lower);
  }

  /** Đọc luồng ở cấp gốc theo tên (không phân biệt hoa thường). */
  read(name: string): Uint8Array | null {
    const e = this.find(name);
    return e ? this.readEntry(e) : null;
  }

  readEntry(e: CfbEntry): Uint8Array {
    if (e.size === 0) return new Uint8Array(0);
    if (e.size < this.miniCutoff) {
      return this.readChain(e.start, e.size, this.miniFat, this.miniSectorSize, (s) => {
        const off = s * this.miniSectorSize;
        if (off + this.miniSectorSize > this.miniStream.length) throw new CfbError("sectorOutOfRange");
        return off;
      }, this.miniStream);
    }
    return this.readChain(e.start, e.size, this.fat, this.sectorSize, (s) => this.sectorOffset(s), this.bytes);
  }
}
