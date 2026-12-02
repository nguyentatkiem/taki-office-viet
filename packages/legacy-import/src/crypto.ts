/**
 * Giải mã tệp Office 97–2003 có mật khẩu ([MS-OFFCRYPTO] 2.3.5–2.3.7, [MS-XLS] 2.2.10, [MS-DOC] 2.2.6, [MS-PPT] 2.3.7):
 * - RC4 chuẩn (Office 97/2000, phiên bản 1.1): khóa từ MD5.
 * - RC4 CryptoAPI (phiên bản 2/3/4 . 2): khóa từ SHA-1, độ dài khóa 40–128 bit.
 * Mật khẩu chỉ dùng trong lần giải mã này, không bao giờ lưu. "VelvetSweatshop" là mật khẩu mặc định Excel dùng cho tệp
 * chỉ "bảo vệ chống sửa" — được thử tự động.
 */
import { createHash } from "node:crypto";

export class CryptoError extends Error {}

export const VELVET = "VelvetSweatshop";

// ---------------- RC4 ----------------

export class Rc4 {
  private s = new Uint8Array(256);
  private i = 0;
  private j = 0;
  constructor(key: Uint8Array) {
    const s = this.s;
    for (let k = 0; k < 256; k++) s[k] = k;
    for (let k = 0, j = 0; k < 256; k++) {
      j = (j + s[k] + key[k % key.length]) & 0xff;
      const t = s[k];
      s[k] = s[j];
      s[j] = t;
    }
  }
  /** XOR tại chỗ `n` byte của `buf` từ `off` (n byte dòng khóa bị tiêu thụ dù buf null). */
  xor(buf: Uint8Array | null, off: number, n: number): void {
    const s = this.s;
    let i = this.i;
    let j = this.j;
    for (let k = 0; k < n; k++) {
      i = (i + 1) & 0xff;
      j = (j + s[i]) & 0xff;
      const t = s[i];
      s[i] = s[j];
      s[j] = t;
      if (buf) buf[off + k] ^= s[(s[i] + s[j]) & 0xff];
    }
    this.i = i;
    this.j = j;
  }
}

const md5 = (...parts: Uint8Array[]) => {
  const h = createHash("md5");
  for (const p of parts) h.update(p);
  return new Uint8Array(h.digest());
};
const sha1 = (...parts: Uint8Array[]) => {
  const h = createHash("sha1");
  for (const p of parts) h.update(p);
  return new Uint8Array(h.digest());
};
const le32 = (n: number) => new Uint8Array([n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff]);
/** Mật khẩu → UTF-16LE (tối đa 255 ký tự như Office). */
export function utf16(pw: string): Uint8Array {
  const s = pw.slice(0, 255);
  const out = new Uint8Array(s.length * 2);
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    out[i * 2] = c & 0xff;
    out[i * 2 + 1] = c >> 8;
  }
  return out;
}
const eq = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((v, i) => v === b[i]);

// ---------------- Tiêu đề mã hóa ----------------

export type RcInfo =
  | { kind: "std"; salt: Uint8Array; verifier: Uint8Array; verifierHash: Uint8Array }
  | { kind: "cryptoapi"; keyBits: number; salt: Uint8Array; verifier: Uint8Array; verifierHash: Uint8Array };

/**
 * Đọc EncryptionVersionInfo + tiêu đề RC4 (chuẩn hoặc CryptoAPI) tại `off`. Trả `end` = vị trí sau tiêu đề.
 * Ném CryptoError nếu không phải RC4 (ví dụ AES dành cho OOXML).
 */
export function parseRc4Header(b: Uint8Array, off: number): { info: RcInfo; end: number } {
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  const need = (n: number) => {
    if (off + n > b.length || n < 0) throw new CryptoError("short");
  };
  need(4);
  const major = dv.getUint16(off, true);
  const minor = dv.getUint16(off + 2, true);
  let p = off + 4;
  if (major === 1 && minor === 1) {
    need(4 + 48);
    return { info: { kind: "std", salt: b.slice(p, p + 16), verifier: b.slice(p + 16, p + 32), verifierHash: b.slice(p + 32, p + 48) }, end: p + 48 };
  }
  if ((major === 2 || major === 3 || major === 4) && minor === 2) {
    need(4 + 8);
    p += 4; // Flags
    const headerSize = dv.getUint32(p, true);
    p += 4;
    if (headerSize < 32 || headerSize > 4096) throw new CryptoError("header");
    need(4 + 8 + headerSize);
    const algId = dv.getUint32(p + 8, true);
    const algHash = dv.getUint32(p + 12, true);
    let keyBits = dv.getUint32(p + 16, true);
    // RC4 = 0x6801; SHA-1 = 0x8004 (0 = mặc định theo cờ).
    if ((algId !== 0x6801 && algId !== 0) || (algHash !== 0x8004 && algHash !== 0)) throw new CryptoError("notRc4");
    if (keyBits === 0) keyBits = 40;
    if (keyBits < 40 || keyBits > 128 || keyBits % 8) throw new CryptoError("keySize");
    p += headerSize;
    const vEnd = p + 4 + 16 + 16 + 4 + 20;
    if (vEnd > b.length) throw new CryptoError("short");
    const saltSize = dv.getUint32(p, true);
    if (saltSize !== 16) throw new CryptoError("salt");
    const salt = b.slice(p + 4, p + 20);
    const verifier = b.slice(p + 20, p + 36);
    const vhSize = dv.getUint32(p + 36, true);
    if (vhSize !== 20) throw new CryptoError("verifierHash");
    return { info: { kind: "cryptoapi", keyBits, salt, verifier, verifierHash: b.slice(p + 40, p + 60) }, end: p + 60 };
  }
  throw new CryptoError("unsupportedVersion");
}

// ---------------- Khóa theo khối ----------------

/** Hàm sinh khóa RC4 cho khối `block` (đã xác minh mật khẩu). */
export type BlockKey = (block: number) => Uint8Array;

/** Hàm sinh khóa RC4 theo khối từ mật khẩu (chưa xác minh). */
export function keyFunction(info: RcInfo, password: string): BlockKey {
  const pw = utf16(password);
  let keyOf: BlockKey;
  if (info.kind === "std") {
    const h0 = md5(pw).subarray(0, 5);
    const ib = new Uint8Array(21 * 16);
    for (let i = 0; i < 16; i++) {
      ib.set(h0, i * 21);
      ib.set(info.salt, i * 21 + 5);
    }
    const h1 = md5(ib).subarray(0, 5);
    keyOf = (block) => md5(h1, le32(block));
  } else {
    const h0 = sha1(info.salt, pw);
    const n = info.keyBits / 8;
    keyOf = (block) => {
      const h = sha1(h0, le32(block)).subarray(0, n);
      if (n !== 5) return h;
      // 40 bit: khóa RC4 dài 128 bit, phần sau là 0.
      const k = new Uint8Array(16);
      k.set(h);
      return k;
    };
  }
  return keyOf;
}

/** Xác minh mật khẩu; trả hàm sinh khóa theo khối, hoặc null nếu sai mật khẩu. */
export function deriveKey(info: RcInfo, password: string): BlockKey | null {
  const keyOf = keyFunction(info, password);
  const v = info.verifier.slice();
  const vh = info.verifierHash.slice();
  const rc = new Rc4(keyOf(0));
  rc.xor(v, 0, v.length);
  rc.xor(vh, 0, vh.length);
  const ok = info.kind === "std" ? eq(md5(v), vh) : eq(sha1(v), vh.subarray(0, 20));
  return ok ? keyOf : null;
}

/**
 * Giải mã dòng theo khối: vị trí dòng khóa = vị trí tuyệt đối trong luồng, đổi khóa mỗi `blockSize` byte.
 * `skip(pos, n)` tiêu thụ dòng khóa mà không giải mã (tiêu đề bản ghi XLS, vùng không mã hóa).
 */
export class BlockCipher {
  private rc: Rc4 | null = null;
  private block = -1;
  private pos = 0;
  constructor(
    private keyOf: BlockKey,
    private blockSize: number,
  ) {}
  private seek(pos: number) {
    const b = Math.floor(pos / this.blockSize);
    if (b !== this.block || pos < this.pos) {
      this.block = b;
      this.rc = new Rc4(this.keyOf(b));
      this.pos = b * this.blockSize;
    }
    if (pos > this.pos) {
      this.rc!.xor(null, 0, pos - this.pos);
      this.pos = pos;
    }
  }
  /** Áp dòng khóa cho buf[off..off+n) tại vị trí luồng `pos` (decrypt=false: chỉ tiêu thụ). */
  apply(buf: Uint8Array, off: number, n: number, pos: number, decrypt = true): void {
    let done = 0;
    while (done < n) {
      this.seek(pos + done);
      const room = (this.block + 1) * this.blockSize - (pos + done);
      const k = Math.min(room, n - done);
      this.rc!.xor(decrypt ? buf : null, off + done, k);
      this.pos += k;
      done += k;
    }
  }
}

/** Danh sách mật khẩu thử (mặc định chống sửa trước, sau đó mật khẩu người dùng). */
export function candidates(password?: string): string[] {
  return password !== undefined && password !== VELVET ? [VELVET, password] : [VELVET];
}
