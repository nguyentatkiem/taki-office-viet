import { readFileSync } from "node:fs";
import path from "node:path";
import { gunzipSync } from "node:zlib";
import { describe, expect, it } from "vitest";
import { convertLegacy } from "../src/index";
import { deriveKey, keyFunction, parseRc4Header, type RcInfo } from "../src/crypto";
import { Cfb } from "../src/cfb";
import { decryptXls } from "../src/decrypt";
import { readXls } from "../src/xls";
import { encryptPptCryptoApi } from "./ppt-encrypt";

const dir = path.join(__dirname, "fixtures/encrypted");
const load = (f: string) => new Uint8Array(readFileSync(path.join(dir, f)));
/** PPT không mã hóa (mẫu hư cấu) → mã hóa RC4 CryptoAPI theo [MS-PPT] trong test (đã đối chiếu msoffcrypto-tool). */
const plainPpt = () => new Uint8Array(gunzipSync(readFileSync(path.join(__dirname, "fixtures/ke-hoach.ppt.gz"))));
const hex = (s: string) => new Uint8Array(Buffer.from(s, "hex"));
const toHex = (b: Uint8Array) => Buffer.from(b).toString("hex");

// Tệp mẫu tạo bằng LibreOffice (RC4 Office 97/2000) từ mẫu hư cấu trong taki/templates.
describe("giải mã tệp Office 97–2003 có mật khẩu", () => {
  it("XLS có mật khẩu: cần mật khẩu → sai → đúng", async () => {
    const b = load("xls-pw.xls");
    await expect(convertLegacy(b, "a.xls")).rejects.toMatchObject({ code: "PASSWORD_REQUIRED", detail: "legacy.passwordNeeded" });
    await expect(convertLegacy(b, "a.xls", { password: "sai" })).rejects.toMatchObject({ code: "PASSWORD_REQUIRED", detail: "legacy.passwordWrong" });
    const r = await convertLegacy(b, "a.xls", { password: "mật khẩu 1" });
    expect(r.format).toBe("xlsx");
    expect(r.notes.join(" ")).toContain("KHÔNG có mật khẩu");
    const wb = readXls(b, decryptXls(new Cfb(b), "mật khẩu 1").cfb).workbook;
    expect([...wb.sheets[0].cells.values()].map((c) => c.v)).toContain("THU CHI");
  });
  it("XLS chỉ chống sửa (VelvetSweatshop): mở tự động, không hỏi mật khẩu", async () => {
    const r = await convertLegacy(load("xls-velvet.xls"), "b.xls");
    expect(r.format).toBe("xlsx");
    expect(r.notes.join(" ")).toContain("chống sửa");
  });
  it("DOC có mật khẩu", async () => {
    const b = load("doc-pw.doc");
    await expect(convertLegacy(b, "c.doc")).rejects.toMatchObject({ code: "PASSWORD_REQUIRED", detail: "legacy.passwordNeeded" });
    const r = await convertLegacy(b, "c.doc", { password: "abc123" });
    expect(r.format).toBe("docx");
    const xml = await (await import("jszip")).default.loadAsync(r.bytes).then((z) => z.file("word/document.xml")!.async("string"));
    expect(xml).toContain("Mã số thuế");
  });
  it("PPT có mật khẩu (RC4 CryptoAPI): cần → sai → đúng; chữ giống bản không mã hóa", async () => {
    const plain = plainPpt();
    const enc = encryptPptCryptoApi(plain, "Bí mật 2026");
    await expect(convertLegacy(enc, "d.ppt")).rejects.toMatchObject({ code: "PASSWORD_REQUIRED", detail: "legacy.passwordNeeded" });
    await expect(convertLegacy(enc, "d.ppt", { password: "nhầm" })).rejects.toMatchObject({ code: "PASSWORD_REQUIRED", detail: "legacy.passwordWrong" });
    const r = await convertLegacy(enc, "d.ppt", { password: "Bí mật 2026" });
    const ref = await convertLegacy(plain, "d.ppt");
    const JSZip = (await import("jszip")).default;
    const slideText = async (b: Uint8Array) => {
      const z = await JSZip.loadAsync(b);
      const names = Object.keys(z.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n)).sort();
      return (await Promise.all(names.map((n) => z.file(n)!.async("string")))).map((x) => [...x.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join("|"));
    };
    expect(await slideText(r.bytes)).toEqual(await slideText(ref.bytes));
    expect(r.notes.join(" ")).toContain("KHÔNG có mật khẩu");
  });
});

// Vector khóa sinh bằng msoffcrypto-tool (bộ đối chiếu độc lập): RC4 chuẩn và CryptoAPI 40/56/128 bit.
describe("sinh khóa RC4 khớp msoffcrypto-tool", () => {
  const vectors = JSON.parse(readFileSync(path.join(dir, "rc4-vectors.json"), "utf8")) as {
    kind: "std" | "cryptoapi";
    pw: string;
    bits?: number;
    salt: string;
    keys: string[];
    ev?: string;
    evh?: string;
  }[];
  for (const v of vectors) {
    it(`${v.kind} ${v.bits ?? 128} bit, mật khẩu "${v.pw}"`, () => {
      const info: RcInfo =
        v.kind === "std"
          ? { kind: "std", salt: hex(v.salt), verifier: new Uint8Array(16), verifierHash: new Uint8Array(16) }
          : { kind: "cryptoapi", keyBits: v.bits!, salt: hex(v.salt), verifier: hex(v.ev!), verifierHash: hex(v.evh!) };
      const k = keyFunction(info, v.pw);
      v.keys.forEach((exp, block) => expect(toHex(k(block))).toBe(exp));
      if (v.kind === "cryptoapi") {
        expect(deriveKey(info, v.pw)).not.toBeNull();
        expect(deriveKey(info, v.pw + "x")).toBeNull();
      }
    });
  }
});

describe("tiêu đề mã hóa hỏng không làm sập", () => {
  it("ngắn / phiên bản lạ / AES", () => {
    expect(() => parseRc4Header(new Uint8Array(3), 0)).toThrow();
    expect(() => parseRc4Header(new Uint8Array([9, 0, 9, 0, ...new Array(60).fill(0)]), 0)).toThrow();
    // CryptoAPI nhưng AlgID = AES-128 (0x660E)
    const b = new Uint8Array(200);
    const dv = new DataView(b.buffer);
    dv.setUint16(0, 3, true);
    dv.setUint16(2, 2, true);
    dv.setUint32(8, 32, true);
    dv.setUint32(12 + 8, 0x660e, true);
    expect(() => parseRc4Header(b, 0)).toThrow();
  });
});

describe("tệp có mật khẩu bị hỏng cấu trúc (fuzz, hạt 20261202)", () => {
  it("FAT hỏng khi đọc luồng để giải mã → TakiError legacy.corrupt, không lọt lỗi thô", async () => {
    const b = load("doc-pw.doc");
    for (const [i, v] of [[10032, 0xff], [10033, 0xff], [12776, 0x6d], [12777, 0], [12778, 0], [12779, 0], [16484, 0], [16485, 2], [16486, 0], [16487, 0], [17911, 0x55]]) b[i] = v;
    const e = await convertLegacy(b, "x.doc", { password: "abc123" }).catch((x) => x);
    expect(e?.constructor?.name).toBe("TakiError");
  });
});
