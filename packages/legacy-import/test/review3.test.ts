/**
 * Hồi quy đợt rà soát 3 (tiến trình riêng / RC4 / DOC-PPT): đầu vào nhỏ sinh lúc chạy từ mẫu hư cấu.
 */
import { readFileSync } from "node:fs";
import path from "node:path";
import { gunzipSync } from "node:zlib";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { Cfb } from "../src/cfb";
import { keyFunction, Rc4, type RcInfo } from "../src/crypto";
import { blipImage } from "../src/docfmt";
import { convertLegacy, inspectLegacy } from "../src/index";
import { writeCfb } from "./build";
import { encryptPptCryptoApi } from "./ppt-encrypt";

const plain = () => new Uint8Array(gunzipSync(readFileSync(path.join(__dirname, "fixtures/ke-hoach.ppt.gz"))));
const PW = "Bí mật 2026";
const u16 = (n: number) => {
  const b = Buffer.alloc(2);
  b.writeUInt16LE(n);
  return b;
};
const u32 = (...v: number[]) => {
  const b = Buffer.alloc(v.length * 4);
  v.forEach((x, i) => b.writeUInt32LE(x >>> 0, i * 4));
  return b;
};
const i16 = (...v: number[]) => {
  const b = Buffer.alloc(v.length * 2);
  v.forEach((x, i) => b.writeInt16LE(x, i * 2));
  return b;
};
const rh = (vi: number, type: number, body: Buffer) => Buffer.concat([u16(vi), u16(type), u32(body.length), body]);
const roots = (c: Cfb) =>
  (c as unknown as { entries: { type: string; name: string; path: string }[] }).entries
    .filter((e) => e.type === "stream" && e.path.split("/").length === 2)
    .map((e) => ({ name: e.name, data: c.read(e.name)! }));
const slideText = async (bytes: Uint8Array) => {
  const z = await JSZip.loadAsync(bytes);
  const n = Object.keys(z.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort();
  return (await Promise.all(n.map((f) => z.file(f)!.async("string")))).join("\n");
};
const KEY = keyFunction({ kind: "cryptoapi", keyBits: 128, salt: new Uint8Array(Buffer.alloc(16, 7)), verifier: new Uint8Array(16), verifierHash: new Uint8Array(20) } as RcInfo, PW);

/** Lưu nhanh (incremental) sau tệp mã hóa: thêm bản mới của DocumentContainer + PersistDirectory + UserEditAtom. */
function incrementalSave(enc: Uint8Array, opts: { aliasId?: boolean } = {}): Uint8Array {
  const c = new Cfb(enc);
  const doc = Buffer.from(c.read("PowerPoint Document")!);
  const cu = Buffer.from(c.read("Current User")!);
  const ueOff = cu.readUInt32LE(16);
  const ue = doc.subarray(ueOff + 8, ueOff + 8 + 32);
  const docRef = ue.readUInt32LE(16);
  const sessionId = ue.readUInt32LE(28);
  const pdOff = ue.readUInt32LE(12);
  const pdLen = doc.readUInt32LE(pdOff + 4);
  const persist = new Map<number, number>();
  for (let p = pdOff + 8; p < pdOff + 8 + pdLen; ) {
    const w = doc.readUInt32LE(p);
    const id = w & 0xfffff;
    const n = w >>> 20;
    p += 4;
    for (let i = 0; i < n; i++, p += 4) persist.set(id + i, doc.readUInt32LE(p));
  }
  const dOff = persist.get(docRef)!;
  const hdr = Buffer.from(doc.subarray(dOff, dOff + 8));
  new Rc4(KEY(docRef)).xor(hdr, 0, 8);
  const len = 8 + hdr.readUInt32LE(4);
  let pd: Buffer;
  let body: Buffer;
  if (opts.aliasId) {
    // Số hiệu persist mới trỏ cùng vị trí với DocumentContainer cũ (không thêm dữ liệu).
    const alias = ue.readUInt32LE(20) + 1;
    body = Buffer.alloc(0);
    pd = rh(0, 0x1772, u32((1 << 20) | alias, dOff));
  } else {
    const obj = Buffer.from(doc.subarray(dOff, dOff + len));
    new Rc4(KEY(docRef)).xor(obj, 0, len); // giải mã
    new Rc4(KEY(docRef)).xor(obj, 0, len); // mã hóa lại (bản mới, cùng số hiệu)
    body = obj;
    pd = rh(0, 0x1772, u32((1 << 20) | docRef, doc.length));
  }
  const newPdOff = doc.length + body.length;
  const ue2 = Buffer.from(ue);
  ue2.writeUInt32LE(ueOff, 8);
  ue2.writeUInt32LE(newPdOff, 12);
  ue2.writeUInt32LE(sessionId, 28);
  if (opts.aliasId) ue2.writeUInt32LE(ue.readUInt32LE(20) + 1, 20);
  const newUeOff = newPdOff + pd.length;
  const stream = Buffer.concat([doc, body, pd, rh(0, 0x0ff5, ue2)]);
  const cu2 = Buffer.from(cu);
  cu2.writeUInt32LE(newUeOff, 16);
  return writeCfb(roots(c).map((s) => (s.name === "PowerPoint Document" ? { name: s.name, data: new Uint8Array(stream) } : s.name === "Current User" ? { name: s.name, data: new Uint8Array(cu2) } : s)));
}

describe("PPT có mật khẩu: cấu trúc ngoài lưu một lần", () => {
  it("#1 lưu nhanh sau mã hóa: độ dài đối tượng đọc bằng khóa của chính đối tượng", async () => {
    const r = await convertLegacy(incrementalSave(encryptPptCryptoApi(plain(), PW)), "a.ppt", { password: PW });
    expect(await slideText(r.bytes)).toContain("Kế hoạch quý I — Công ty Ví Dụ");
  });
  it("hai số hiệu persist cùng vị trí: chỉ giải mã một lần", async () => {
    const r = await convertLegacy(incrementalSave(encryptPptCryptoApi(plain(), PW), { aliasId: true }), "a.ppt", { password: PW });
    expect(await slideText(r.bytes)).toContain("Rủi ro và đề xuất");
  });
  it("#2 tệp mã hóa thiếu luồng EncryptedSummary vẫn nhận ra (headerToken / encryptSessionPersistIdRef)", async () => {
    const c = new Cfb(encryptPptCryptoApi(plain(), PW));
    const out = writeCfb(roots(c).filter((s) => s.name !== "EncryptedSummary"));
    expect((await inspectLegacy(out, "a.ppt")).encrypted).toBe(true);
    await expect(convertLegacy(out, "a.ppt")).rejects.toMatchObject({ code: "PASSWORD_REQUIRED", detail: "legacy.passwordNeeded" });
    const r = await convertLegacy(out, "a.ppt", { password: PW });
    expect(r.decrypted).toBe(true);
    expect(await slideText(r.bytes)).toContain("Kế hoạch quý I");
  });
  it("#3 tệp KHÔNG mã hóa có luồng EncryptedSummary: chuyển bình thường, không báo đã giải mã", async () => {
    const c = new Cfb(plain());
    const out = writeCfb([...roots(c), { name: "EncryptedSummary", data: new Uint8Array(64) }]);
    expect((await inspectLegacy(out, "a.ppt")).encrypted).toBe(false);
    const r = await convertLegacy(out, "a.ppt");
    expect(r.decrypted).toBeUndefined();
    expect(r.notes.join(" ")).not.toMatch(/mật khẩu|chống sửa/);
    expect(await slideText(r.bytes)).toContain("Rủi ro và đề xuất");
  });
  it("mật khẩu người dùng → passwordUsed (không đề nghị LibreOffice); chống sửa thì không", async () => {
    const r = await convertLegacy(encryptPptCryptoApi(plain(), PW), "a.ppt", { password: PW });
    expect(r.passwordUsed).toBe(true);
    const v = await convertLegacy(new Uint8Array(readFileSync(path.join(__dirname, "fixtures/encrypted/xls-velvet.xls"))), "v.xls");
    expect(v.decrypted).toBe(true);
    expect(v.passwordUsed).toBeUndefined();
  });
});

/** PPT nhỏ: N hình cùng trỏ (OutlineTextRefAtom) một đoạn chữ dài trong SLWT. */
function mkDrawAmp(nShapes: number, textChars: number): Uint8Array {
  const text = Buffer.from("Tiếng Việt có dấu đầy đủ. ".repeat(Math.ceil(textChars / 26)).slice(0, textChars), "utf16le");
  const shape = rh(0xf, 0xf004, Buffer.concat([rh((1 << 4) | 2, 0xf00a, u32(1024, 0x0a00)), rh(0, 0xf010, i16(100, 100, 1000, 1000)), rh(0xf, 0xf00d, rh(0, 0x0f9e, u32(0)))]));
  const grp = rh(0xf, 0xf004, rh(2, 0xf00a, u32(1023, 0x0005)));
  const spgr = rh(0xf, 0xf003, Buffer.concat([grp, ...Array.from({ length: nShapes }, () => shape)]));
  const dg = rh(0xf, 0xf002, Buffer.concat([rh(1 << 4, 0xf008, u32(nShapes + 1, 1024 + nShapes)), spgr]));
  const slide = rh(0xf, 0x3ee, Buffer.concat([rh(2, 0x3ef, Buffer.alloc(24)), rh(0xf, 0x040c, dg)]));
  const slwt = rh(0xf, 0xff0, Buffer.concat([rh(0, 0x3f3, u32(2, 0, 0, 256, 0)), rh(0, 0xf9f, u32(1)), rh(0, 0xfa0, text)]));
  const docC = rh(0xf, 0x3e8, Buffer.concat([rh(1, 0x3e9, Buffer.concat([u32(5760, 4320), Buffer.alloc(32)])), slwt]));
  const pdOff = docC.length + slide.length;
  const pd = rh(0, 0x1772, u32((2 << 20) | 1, 0, docC.length));
  const ueOff = pdOff + pd.length;
  const stream = Buffer.concat([docC, slide, pd, rh(0, 0xff5, u32(0, 0, 0, pdOff, 1, 3, 0))]);
  const cu = rh(0, 0xff6, Buffer.concat([u32(20, 0xe391c05f, ueOff), Buffer.alloc(8)]));
  return writeCfb([
    { name: "PowerPoint Document", data: new Uint8Array(stream) },
    { name: "Current User", data: new Uint8Array(cu) },
  ]);
}

describe("#4 PPT: khuếch đại chữ qua OutlineTextRefAtom", () => {
  it("400 hình × 20.000 ký tự cùng nguồn: dừng ở ngân sách ký tự, nhanh, có ghi chú", async () => {
    const t0 = Date.now();
    const r = await convertLegacy(mkDrawAmp(400, 20_000), "a.ppt");
    expect(Date.now() - t0).toBeLessThan(15_000);
    expect(r.notes.join(" ")).toMatch(/quá nhiều chữ/);
    const z = await JSZip.loadAsync(r.bytes);
    const xml = await z.file("ppt/slides/slide1.xml")!.async("string");
    expect(xml.length).toBeLessThan(12 * 1024 * 1024);
  }, 30_000);
  it("vài hình cùng nguồn: đủ cả, định dạng một lần", async () => {
    const r = await convertLegacy(mkDrawAmp(3, 30), "a.ppt");
    const xml = await slideText(r.bytes);
    expect((xml.match(/Tiếng Việt có dấu/g) ?? []).length).toBe(3);
  });
});

describe("ảnh DIB → BMP: vị trí dữ liệu điểm ảnh", () => {
  const blip = (dib: Buffer) => {
    const body = Buffer.concat([Buffer.alloc(16), Buffer.from([0xff]), dib]);
    return new Uint8Array(Buffer.concat([u16(0x7a8 << 4), u16(0xf01f), u32(body.length), body]));
  };
  const bfOff = (b: Uint8Array) => Buffer.from(b).readUInt32LE(10);
  it("BI_BITFIELDS 16 bit (tiêu đề 40 byte): cộng 12 byte mặt nạ", () => {
    const h = Buffer.alloc(40);
    h.writeUInt32LE(40, 0);
    h.writeInt32LE(2, 4);
    h.writeInt32LE(2, 8);
    h.writeUInt16LE(1, 12);
    h.writeUInt16LE(16, 14);
    h.writeUInt32LE(3, 16);
    const img = blipImage(blip(Buffer.concat([h, u32(0xf800, 0x07e0, 0x001f), Buffer.alloc(8)])), 0, 1e9, 1e9)!;
    expect(img.ext).toBe("bmp");
    expect(bfOff(img.data)).toBe(14 + 40 + 12);
  });
  it("24 bit có clrUsed: cộng bảng màu", () => {
    const h = Buffer.alloc(40);
    h.writeUInt32LE(40, 0);
    h.writeInt32LE(1, 4);
    h.writeInt32LE(1, 8);
    h.writeUInt16LE(1, 12);
    h.writeUInt16LE(24, 14);
    h.writeUInt32LE(2, 32);
    const img = blipImage(blip(Buffer.concat([h, Buffer.alloc(8), Buffer.alloc(4)])), 0, 1e9, 1e9)!;
    expect(bfOff(img.data)).toBe(14 + 40 + 8);
  });
  it("tiêu đề lạ → null", () => {
    const h = Buffer.alloc(48);
    h.writeUInt32LE(7, 0);
    expect(blipImage(blip(h), 0, 1e9, 1e9)).toBeNull();
  });
});
