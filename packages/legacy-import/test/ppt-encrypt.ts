/**
 * Chỉ dùng cho kiểm thử: mã hóa một tệp PPT (một lần lưu, một PersistDirectory) theo [MS-PPT] 2.3.7 với RC4 CryptoAPI,
 * giống bố cục PowerPoint ghi khi lưu đầy đủ: CryptSession10Container là đối tượng persist cuối cùng.
 * Đã đối chiếu bằng msoffcrypto-tool (bộ giải mã độc lập) khi viết.
 */
import { createHash } from "node:crypto";
import { Cfb } from "../src/cfb";
import { keyFunction, Rc4, utf16, type RcInfo } from "../src/crypto";
import { writeCfb } from "./build";

const u32 = (n: number) => {
  const b = Buffer.alloc(4);
  b.writeUInt32LE(n >>> 0);
  return b;
};
const u16 = (n: number) => {
  const b = Buffer.alloc(2);
  b.writeUInt16LE(n);
  return b;
};
const recHdr = (verInst: number, type: number, len: number) => Buffer.concat([u16(verInst), u16(type), u32(len)]);

export function encryptPptCryptoApi(plain: Uint8Array, password: string, salt = Buffer.alloc(16, 7), padSmallStreams = false): Uint8Array {
  const cfb = new Cfb(plain);
  const doc = Buffer.from(cfb.read("PowerPoint Document")!);
  const cu = Buffer.from(cfb.read("Current User")!);
  const editOff = cu.readUInt32LE(16);
  if (doc.readUInt16LE(editOff + 2) !== 0x0ff5 || doc.readUInt32LE(editOff + 8 + 8) !== 0) throw new Error("chỉ hỗ trợ tệp một lần lưu");
  const ue = doc.subarray(editOff + 8, editOff + 8 + 28);
  const pdOff = ue.readUInt32LE(12);
  const pdLen = doc.readUInt32LE(pdOff + 4);
  const persist = new Map<number, number>();
  const entries: { id: number; offs: number[] }[] = [];
  for (let p = pdOff + 8; p < pdOff + 8 + pdLen; ) {
    const w = doc.readUInt32LE(p);
    const id = w & 0xfffff;
    const n = w >>> 20;
    const offs: number[] = [];
    for (let i = 0; i < n; i++) {
      offs.push(doc.readUInt32LE(p + 4 + 4 * i));
      persist.set(id + i, offs[i]);
    }
    entries.push({ id, offs });
    p += 4 + 4 * n;
  }
  // Tiêu đề mã hóa CryptoAPI 128 bit + verifier.
  const info: RcInfo = { kind: "cryptoapi", keyBits: 128, salt: new Uint8Array(salt), verifier: new Uint8Array(16), verifierHash: new Uint8Array(20) };
  const key = keyFunction(info, password);
  const verifier = Buffer.alloc(16, 0x5a);
  const vh = createHash("sha1").update(verifier).digest();
  const ev = Buffer.concat([verifier, vh]);
  new Rc4(key(0)).xor(ev, 0, ev.length);
  const csp = Buffer.from(utf16("Microsoft Base Cryptographic Provider v1.0\0"));
  const encHeader = Buffer.concat([u32(0x04), u32(0), u32(0x6801), u32(0x8004), u32(128), u32(1), u32(0), u32(0), csp]);
  const sessionData = Buffer.concat([u16(4), u16(2), u32(0x04), u32(encHeader.length), encHeader, u32(16), salt, ev.subarray(0, 16), u32(20), ev.subarray(16)]);
  // Mã hóa từng đối tượng persist (một dòng RC4 từ đầu đối tượng, khóa theo số hiệu persist).
  const body = Buffer.from(doc.subarray(0, pdOff));
  for (const [id, off] of persist) {
    const len = 8 + body.readUInt32LE(off + 4);
    new Rc4(key(id)).xor(body, off, len);
  }
  const sessionId = Math.max(...persist.keys()) + 1;
  const sessionOff = body.length;
  const session = Buffer.concat([recHdr(0x000f, 0x2f14, sessionData.length), sessionData]);
  // PersistDirectory mới: thêm phiên mã hóa vào cuối mục cuối (số hiệu liên tiếp).
  const last = entries[entries.length - 1];
  if (last.id + last.offs.length !== sessionId) throw new Error("số hiệu persist không liên tiếp");
  last.offs.push(sessionOff);
  const pdData = Buffer.concat(entries.flatMap((e) => [u32((e.offs.length << 20) | e.id), ...e.offs.map(u32)]));
  const newPdOff = sessionOff + session.length;
  const pd = Buffer.concat([recHdr(0x0000, 0x1772, pdData.length), pdData]);
  const newEditOff = newPdOff + pd.length;
  const ueNew = Buffer.from(ue);
  ueNew.writeUInt32LE(0, 8); // offsetLastEdit
  ueNew.writeUInt32LE(newPdOff, 12);
  ueNew.writeUInt32LE(Math.max(ueNew.readUInt32LE(20), sessionId), 20); // persistIdSeed
  const ueRec = Buffer.concat([recHdr(0x0000, 0x0ff5, 32), ueNew, u32(sessionId)]);
  const newDoc = Buffer.concat([body, session, pd, ueRec]);
  const newCu = Buffer.from(cu);
  newCu.writeUInt32LE(0xf3d1c4df, 12); // headerToken: tệp mã hóa
  newCu.writeUInt32LE(newEditOff, 16);
  const streams = (cfb as unknown as { entries: { type: string; name: string; path: string }[] }).entries
    .filter((e) => e.type === "stream" && e.path.split("/").length === 2)
    .map((e) => {
      const lower = e.name.toLowerCase();
      if (lower === "powerpoint document") return { name: e.name, data: new Uint8Array(newDoc) };
      if (lower === "current user") return { name: e.name, data: new Uint8Array(newCu) };
      if (lower === "pictures") return null; // ảnh của tệp mã hóa: bộ chuyển bỏ qua
      return { name: e.name, data: cfb.read(e.name)! };
    })
    .filter((x): x is { name: string; data: Uint8Array } => !!x);
  streams.push({ name: "EncryptedSummary", data: new Uint8Array(64) });
  // Chỉ cho bộ đối chiếu olefile/msoffcrypto (bỏ qua miniCutoff = 0 của writeCfb): đệm luồng nhỏ lên ≥ 4096 byte.
  if (padSmallStreams) for (const s of streams) if (s.data.length < 4096) s.data = Uint8Array.from([...s.data, ...new Uint8Array(4096 - s.data.length)]);
  return writeCfb(streams);
}
