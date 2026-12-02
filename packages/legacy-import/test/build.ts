/**
 * Dựng tệp thử nhỏ (CFB, DOC, XLS, PPT, ODF) cho test hồi quy — dữ liệu hư cấu, sinh lúc chạy.
 * Chuyển từ các script tái hiện của đợt rà soát nhập định dạng cũ.
 */
import { readFileSync } from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import { Cfb } from "../src/cfb";

/** CFB v3 tối giản: luồng ở cấp gốc, mọi luồng trong sector thường (miniCutoff = 0). */
export function writeCfb(streams: { name: string; data: Uint8Array; type?: number; child?: number }[]): Uint8Array {
  const SS = 512;
  const secs = (n: number) => Math.ceil(n / SS);
  const dirSecs = secs((1 + streams.length) * 128);
  const dataSecs = streams.map((s) => (s.type === 1 ? 0 : Math.max(1, secs(s.data.length))));
  const nonFat = dirSecs + dataSecs.reduce((a, b) => a + b, 0);
  let fatSecs = 1;
  while (fatSecs * 128 < nonFat + fatSecs) fatSecs++;
  if (fatSecs > 109) throw new Error("quá lớn cho bộ ghi không DIFAT");
  const total = fatSecs + nonFat;
  const fat = new Uint32Array(fatSecs * 128).fill(0xffffffff);
  for (let i = 0; i < fatSecs; i++) fat[i] = 0xfffffffd;
  let s = fatSecs;
  const chainAt = (start: number, n: number) => {
    for (let i = 0; i < n; i++) fat[start + i] = i === n - 1 ? 0xfffffffe : start + i + 1;
  };
  const dirStart = s;
  chainAt(s, dirSecs);
  s += dirSecs;
  const starts = streams.map((_, i) => {
    const a = s;
    chainAt(s, dataSecs[i]);
    s += dataSecs[i];
    return a;
  });
  const buf = new Uint8Array(SS * (1 + total));
  const dv = new DataView(buf.buffer);
  [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].forEach((b, i) => (buf[i] = b));
  dv.setUint16(0x18, 0x3e, true);
  dv.setUint16(0x1a, 3, true);
  dv.setUint16(0x1c, 0xfffe, true);
  dv.setUint16(0x1e, 9, true);
  dv.setUint16(0x20, 6, true);
  dv.setUint32(0x2c, fatSecs, true);
  dv.setUint32(0x30, dirStart, true);
  dv.setUint32(0x38, 0, true);
  dv.setUint32(0x3c, 0xfffffffe, true);
  dv.setUint32(0x44, 0xfffffffe, true);
  for (let i = 0; i < 109; i++) dv.setUint32(0x4c + i * 4, i < fatSecs ? i : 0xffffffff, true);
  const off = (sec: number) => (sec + 1) * SS;
  for (let i = 0; i < fat.length; i++) dv.setUint32(off(Math.floor(i / 128)) + (i % 128) * 4, fat[i], true);
  const dirOff = off(dirStart);
  const N = 0xffffffff;
  const ent = (idx: number, name: string, type: number, right: number, child: number, start: number, size: number) => {
    const o = dirOff + idx * 128;
    for (let i = 0; i < name.length; i++) dv.setUint16(o + i * 2, name.charCodeAt(i), true);
    dv.setUint16(o + 64, (name.length + 1) * 2, true);
    buf[o + 66] = type;
    buf[o + 67] = 1;
    dv.setUint32(o + 68, N, true);
    dv.setUint32(o + 72, right, true);
    dv.setUint32(o + 76, child, true);
    dv.setUint32(o + 116, start, true);
    dv.setUint32(o + 120, size, true);
  };
  ent(0, "Root Entry", 5, N, streams.length ? 1 : N, 0xfffffffe, 0);
  streams.forEach((st, i) => ent(i + 1, st.name, st.type ?? 2, i + 1 < streams.length ? i + 2 : N, st.child ?? N, starts[i], st.data.length));
  streams.forEach((st, i) => buf.set(st.data, off(starts[i])));
  return buf;
}

const FX = path.join(__dirname, "fixtures");
const le16 = (...v: number[]) => {
  const b = Buffer.alloc(v.length * 2);
  v.forEach((x, i) => b.writeUInt16LE(x & 0xffff, i * 2));
  return b;
};
const le32 = (...v: number[]) => {
  const b = Buffer.alloc(v.length * 4);
  v.forEach((x, i) => b.writeUInt32LE(x >>> 0, i * 4));
  return b;
};

/** DOC dựa trên fixture: thay chữ bằng `text` (UTF-16), tùy chọn bảng PAPX giả với n mục trỏ cùng một trang FKP. */
export function mkDoc(opts: { text: string; papx?: { n: number; crun: number } }): Uint8Array {
  const c = new Cfb(new Uint8Array(readFileSync(path.join(FX, "bao-gia.doc"))));
  const wd = c.read("WordDocument")!.slice();
  const flags = new DataView(wd.buffer).getUint16(0x0a, true);
  const tname = flags & 0x200 ? "1Table" : "0Table";
  const table = c.read(tname)!.slice();
  const dv0 = new DataView(wd.buffer);
  let off = 32;
  const csw = dv0.getUint16(off, true);
  off += 2 + csw * 2;
  const cslw = dv0.getUint16(off, true);
  const lwOff = off + 2;
  off = lwOff + cslw * 4;
  const fcLcb = off + 2;
  const textBytes = new Uint8Array(Buffer.from(opts.text, "utf16le"));
  const X = wd.length + (wd.length % 2);
  const pageStart = Math.ceil((X + textBytes.length) / 512) * 512;
  const total = opts.papx ? pageStart + 512 : X + textBytes.length;
  const nw = new Uint8Array(total);
  nw.set(wd);
  nw.set(textBytes, X);
  const ccp = textBytes.length / 2;
  const dv = new DataView(nw.buffer);
  dv.setInt32(lwOff + 12, ccp, true);
  dv.setInt32(lwOff + 16, 0, true);
  dv.setInt32(lwOff + 20, 0, true);
  if (opts.papx) {
    // Ghi tối đa phần vừa trang 512 byte; byte crun có thể khai báo lớn hơn (bộ đọc phải tự kẹp).
    for (let k = 0; k <= Math.min(opts.papx.crun, 100); k++) dv.setUint32(pageStart + k * 4, 0x7fff0000 + k, true);
    nw[pageStart + 511] = opts.papx.crun;
  }
  const clx = new Uint8Array(21);
  const cdv = new DataView(clx.buffer);
  clx[0] = 2;
  cdv.setUint32(1, 16, true);
  cdv.setInt32(5, 0, true);
  cdv.setInt32(9, ccp, true);
  cdv.setUint32(15, X, true);
  const Y = table.length;
  const extra: Uint8Array[] = [clx];
  let plcLen = 0;
  if (opts.papx) {
    const n = opts.papx.n;
    const plc = new Uint8Array((n + 1) * 4 + n * 4);
    const pdv = new DataView(plc.buffer);
    for (let i = 0; i <= n; i++) pdv.setUint32(i * 4, i, true);
    for (let i = 0; i < n; i++) pdv.setUint32((n + 1) * 4 + i * 4, pageStart / 512, true);
    extra.push(plc);
    plcLen = plc.length;
  }
  const nt = new Uint8Array(Y + extra.reduce((a, b) => a + b.length, 0));
  nt.set(table);
  let p = Y;
  for (const e of extra) {
    nt.set(e, p);
    p += e.length;
  }
  dv.setUint32(fcLcb + 33 * 8, Y, true);
  dv.setUint32(fcLcb + 33 * 8 + 4, clx.length, true);
  dv.setUint32(fcLcb + 13 * 8, opts.papx ? Y + clx.length : 0, true);
  dv.setUint32(fcLcb + 13 * 8 + 4, plcLen, true);
  return writeCfb([
    { name: "WordDocument", data: nw },
    { name: tname, data: nt },
  ]);
}

// ---- XLS (BIFF8) ----
export const rec = (type: number, data: Uint8Array | Buffer) => {
  const b = Buffer.alloc(4 + data.length);
  b.writeUInt16LE(type, 0);
  b.writeUInt16LE(data.length, 2);
  Buffer.from(data).copy(b, 4);
  return b;
};
export const bof = (dt: number) => rec(0x0809, Buffer.concat([le16(0x0600, dt, 0, 0), Buffer.alloc(8)]));
export const eof = () => rec(0x000a, Buffer.alloc(0));
export const number = (r: number, c: number, v: number, xf = 0) => {
  const d = Buffer.alloc(14);
  d.writeUInt16LE(r, 0);
  d.writeUInt16LE(c, 2);
  d.writeUInt16LE(xf, 4);
  d.writeDoubleLE(v, 6);
  return rec(0x0203, d);
};
export const label = (r: number, c: number, s: string) => rec(0x0204, Buffer.concat([le16(r, c, 0, s.length), Buffer.from([1]), Buffer.from(s, "utf16le")]));
export const merge = (list: [number, number, number, number][]) => rec(0x00e5, Buffer.concat([le16(list.length), ...list.map(([r1, r2, c1, c2]) => le16(r1, r2, c1, c2))]));

export function mkXls(sheets: { name: string; recs: Buffer[]; hidden?: number; type?: number }[], globals: Buffer[] = []): Uint8Array {
  const g = [bof(0x5), ...globals];
  const bsLen = sheets.map((s) => 4 + 8 + s.name.length);
  let pos = g.reduce((a, b) => a + b.length, 0) + bsLen.reduce((a, b) => a + b, 0) + 4;
  const bodies = sheets.map((s) => Buffer.concat([bof(0x10), ...s.recs, eof()]));
  const bs = sheets.map((s, i) => {
    const d = Buffer.alloc(8 + s.name.length);
    d.writeUInt32LE(pos, 0);
    d[4] = s.hidden ?? 0;
    d[5] = s.type ?? 0;
    d[6] = s.name.length;
    Buffer.from(s.name, "latin1").copy(d, 8);
    pos += bodies[i].length;
    return rec(0x0085, d);
  });
  return writeCfb([{ name: "Workbook", data: new Uint8Array(Buffer.concat([...g, ...bs, eof(), ...bodies])) }]);
}

// ---- PPT ----
const rh = (ver: number, inst: number, type: number, body: Buffer) => {
  const h = Buffer.alloc(8);
  h.writeUInt16LE((inst << 4) | ver, 0);
  h.writeUInt16LE(type, 2);
  h.writeUInt32LE(body.length, 4);
  return Buffer.concat([h, body]);
};
/** nSlides tham chiếu cùng MỘT container slide chứa textChars ký tự (khuếch đại). */
export function mkPptAmp(nSlides: number, textChars: number): Uint8Array {
  const text = Buffer.from("Dòng chữ lặp lại\r".repeat(Math.ceil(textChars / 17)).slice(0, textChars), "utf16le");
  const slide = rh(0xf, 0, 0x3ee, Buffer.concat([rh(0, 0, 0xf9f, le32(1)), rh(0, 0, 0xfa0, text)]));
  const slwt = rh(0xf, 0, 0xff0, Buffer.concat(Array.from({ length: nSlides }, (_, i) => rh(0, 0, 0x3f3, le32(1, 0, 0, 256 + i, 0)))));
  const docC = rh(0xf, 0, 0x3e8, Buffer.concat([rh(1, 0, 0x3e9, Buffer.alloc(40)), slwt]));
  const docOff = slide.length;
  const pdOff = docOff + docC.length;
  const pd = rh(0, 0, 0x1772, le32((2 << 20) | 1, 0, docOff));
  const ueOff = pdOff + pd.length;
  const ue = rh(0, 0, 0xff5, le32(0, 0, 0, pdOff, 2, 3, 0));
  const cu = rh(0, 0, 0xff6, Buffer.concat([le32(20, 0xe391c05f, ueOff), Buffer.alloc(8)]));
  return writeCfb([
    { name: "PowerPoint Document", data: new Uint8Array(Buffer.concat([slide, docC, pd, ue])) },
    { name: "Current User", data: new Uint8Array(cu) },
  ]);
}

// ---- ODF ----
const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.2"';
export async function mkOdf(kind: "odt" | "ods", body: string, extra: Record<string, Uint8Array> = {}, manifestExtra = ""): Promise<Uint8Array> {
  const mt = kind === "odt" ? "application/vnd.oasis.opendocument.text" : "application/vnd.oasis.opendocument.spreadsheet";
  const z = new JSZip();
  z.file("mimetype", mt, { compression: "STORE" });
  z.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:body>${body}</office:body></office:document-content>`);
  z.file("META-INF/manifest.xml", `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="${mt}"/>${manifestExtra}</manifest:manifest>`);
  for (const [n, d] of Object.entries(extra)) z.file(n, d);
  return new Uint8Array(await z.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
}
