/**
 * Giải mã XLS/DOC (và PPT khi được) có mật khẩu trước khi chuyển đổi: trả một Cfb “phủ” với các luồng đã giải mã.
 * Không bao giờ ghi hay lưu mật khẩu. Thứ tự thử: mật khẩu mặc định chống sửa "VelvetSweatshop", rồi mật khẩu người dùng.
 */
import { TakiError } from "@taki/core";
import type { Cfb } from "./cfb";
import { BlockCipher, CryptoError, deriveKey, parseRc4Header, VELVET, type BlockKey, type RcInfo } from "./crypto";

/** Cfb với một số luồng thay bằng bản đã giải mã. */
export function overlayCfb(cfb: Cfb, replaced: Map<string, Uint8Array>): Cfb {
  const ov = Object.create(cfb) as Cfb;
  const base = cfb.read.bind(cfb);
  ov.read = (name: string) => replaced.get(name.toLowerCase()) ?? base(name);
  return ov;
}

/** Thử VelvetSweatshop rồi mật khẩu người dùng; ném PASSWORD_REQUIRED (cần/sai mật khẩu) nếu không khớp. */
function unlock(info: RcInfo, password: string | undefined): { key: BlockKey; usedDefault: boolean } {
  const velvet = deriveKey(info, VELVET);
  if (velvet) return { key: velvet, usedDefault: true };
  if (password === undefined || password === "") throw new TakiError("PASSWORD_REQUIRED", "legacy.passwordNeeded");
  const k = deriveKey(info, password);
  if (!k) throw new TakiError("PASSWORD_REQUIRED", "legacy.passwordWrong");
  return { key: k, usedDefault: false };
}

const unsupported = (e: unknown) => (e instanceof CryptoError ? new TakiError("FORMAT_UNSUPPORTED", "legacy.encryptedUnsupported") : e);

// ---------------- XLS ([MS-XLS] 2.2.10) ----------------

/** Bản ghi có dữ liệu KHÔNG bị mã hóa. */
const XLS_PLAIN = new Set([0x0809, 0x002f, 0x0194, 0x0195, 0x00e1, 0x0196, 0x0138]);
const XLS_BOUNDSHEET = 0x0085;
/** Loại bản ghi không dùng — thay cho FILEPASS sau khi giải mã để bộ đọc không coi là tệp mã hóa. */
const XLS_NOOP = 0x0fff;

export function decryptXls(cfb: Cfb, password?: string): { cfb: Cfb; usedDefault: boolean } {
  const src = cfb.read("Workbook");
  if (!src) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  const ws = src.slice();
  const dv = new DataView(ws.buffer, ws.byteOffset, ws.byteLength);
  // Tìm FILEPASS ở đầu luồng toàn cục.
  let fp = -1;
  for (let p = 0, i = 0; p + 4 <= ws.length && i < 64; i++) {
    const t = dv.getUint16(p, true);
    const len = dv.getUint16(p + 2, true);
    if (t === 0x002f) {
      fp = p;
      break;
    }
    if (t === XLS_BOUNDSHEET || t === 0x000a) break;
    p += 4 + len;
  }
  if (fp < 0) return { cfb, usedDefault: false };
  const fpLen = dv.getUint16(fp + 2, true);
  if (fp + 4 + fpLen > ws.length || fpLen < 2) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  const type = dv.getUint16(fp + 4, true);
  // 0 = XOR obfuscation (Excel 95 trở về trước) — chưa hỗ trợ trong bộ chuyển có sẵn.
  if (type !== 1) throw new TakiError("FORMAT_UNSUPPORTED", "legacy.encryptedUnsupported");
  let info: RcInfo;
  try {
    info = parseRc4Header(ws.subarray(0, fp + 4 + fpLen), fp + 6).info;
  } catch (e) {
    throw unsupported(e);
  }
  const { key, usedDefault } = unlock(info, password);
  const bc = new BlockCipher(key, 1024);
  for (let p = 0; p + 4 <= ws.length; ) {
    const t = dv.getUint16(p, true);
    const len = dv.getUint16(p + 2, true);
    const end = Math.min(ws.length, p + 4 + len);
    // Tiêu đề bản ghi không mã hóa nhưng vẫn tiêu thụ dòng khóa.
    bc.apply(ws, p, 4, p, false);
    const n = end - (p + 4);
    if (XLS_PLAIN.has(t)) bc.apply(ws, p + 4, n, p + 4, false);
    else if (t === XLS_BOUNDSHEET) {
      const k = Math.min(4, n);
      bc.apply(ws, p + 4, k, p + 4, false);
      bc.apply(ws, p + 8, n - k, p + 8);
    } else bc.apply(ws, p + 4, n, p + 4);
    if (p === fp) dv.setUint16(p, XLS_NOOP, true);
    p = end;
  }
  return { cfb: overlayCfb(cfb, new Map([["workbook", ws]])), usedDefault };
}

// ---------------- DOC ([MS-DOC] 2.2.6.2) ----------------

const FIB_PLAIN = 68;

export function decryptDoc(cfb: Cfb, password?: string): { cfb: Cfb; usedDefault: boolean } {
  const wdSrc = cfb.read("WordDocument");
  if (!wdSrc || wdSrc.length < FIB_PLAIN) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  const wd = wdSrc.slice();
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  const flags = dv.getUint16(0x0a, true);
  if (!(flags & 0x0100)) return { cfb, usedDefault: false };
  // fObfuscated = XOR (Word 95 kiểu cũ) — chưa hỗ trợ.
  if (flags & 0x8000) throw new TakiError("FORMAT_UNSUPPORTED", "legacy.encryptedUnsupported");
  const lKey = dv.getUint32(0x0e, true);
  const tableName = flags & 0x0200 ? "1Table" : "0Table";
  const tSrc = cfb.read(tableName);
  if (!tSrc || lKey < 8 || lKey > tSrc.length) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  let info: RcInfo;
  try {
    info = parseRc4Header(tSrc.subarray(0, lKey), 0).info;
  } catch (e) {
    throw unsupported(e);
  }
  const { key, usedDefault } = unlock(info, password);
  const dec = (buf: Uint8Array, plain: number) => {
    const out = buf.slice();
    const bc = new BlockCipher(key, 512);
    bc.apply(out, 0, Math.min(plain, out.length), 0, false);
    if (out.length > plain) bc.apply(out, plain, out.length - plain, plain);
    return out;
  };
  const wdOut = dec(wd, FIB_PLAIN);
  // Bỏ cờ fEncrypted để bộ đọc xử lý như tệp thường.
  new DataView(wdOut.buffer, wdOut.byteOffset, wdOut.byteLength).setUint16(0x0a, flags & ~0x0100, true);
  const replaced = new Map<string, Uint8Array>([
    ["worddocument", wdOut],
    [tableName.toLowerCase(), dec(tSrc, lKey)],
  ]);
  const data = cfb.read("Data");
  if (data) replaced.set("data", dec(data, 0));
  return { cfb: overlayCfb(cfb, replaced), usedDefault };
}

// ---------------- PPT ([MS-PPT] 2.3.7) ----------------

const RT_USER_EDIT = 0x0ff5;
const RT_PERSIST_DIR = 0x1772;
const RT_CRYPT_SESSION = 0x2f14;

/**
 * Giải mã luồng "PowerPoint Document": mỗi đối tượng persist được mã hóa riêng (một dòng RC4 từ đầu đối tượng,
 * khóa theo số hiệu persist). UserEditAtom, PersistDirectoryAtom và CryptSession10Container không mã hóa.
 * Luồng Pictures (ảnh) KHÔNG được giải mã — ảnh trong bản trình chiếu có mật khẩu bị bỏ qua.
 */
/** CurrentUserAtom.headerToken của tệp PPT mã hóa / thường ([MS-PPT] 2.3.2). */
const PPT_TOKEN_ENCRYPTED = 0xf3d1c4df;
const PPT_TOKEN_PLAIN = 0xe391c05f;

/**
 * PPT có mã hóa không: theo CurrentUserAtom.headerToken hoặc UserEditAtom hiện hành có encryptSessionPersistIdRef ≠ 0.
 * Không dựa vào luồng "EncryptedSummary" (có thể thiếu ở tệp mã hóa, hoặc có ở tệp thường).
 */
export function pptIsEncrypted(cfb: Cfb): boolean {
  const cu = cfb.read("Current User");
  const doc = cfb.read("PowerPoint Document");
  if (!cu || cu.length < 20) return false;
  const cdv = new DataView(cu.buffer, cu.byteOffset, cu.byteLength);
  if (cdv.getUint32(12, true) === PPT_TOKEN_ENCRYPTED) return true;
  if (!doc) return false;
  const off = cdv.getUint32(16, true);
  if (off + 8 + 32 > doc.length) return false;
  const dv = new DataView(doc.buffer, doc.byteOffset, doc.byteLength);
  return dv.getUint16(off + 2, true) === RT_USER_EDIT && dv.getUint32(off + 4, true) >= 32 && dv.getUint32(off + 8 + 28, true) !== 0;
}

export function decryptPpt(cfb: Cfb, password?: string): { cfb: Cfb; usedDefault: boolean; picturesSkipped: boolean } {
  const src = cfb.read("PowerPoint Document");
  const cu = cfb.read("Current User");
  if (!src || !cu || cu.length < 20) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  const doc = src.slice();
  const dv = new DataView(doc.buffer, doc.byteOffset, doc.byteLength);
  const hdr = (off: number) => {
    if (off < 0 || off + 8 > doc.length) throw new TakiError("INVALID_FILE", "legacy.corrupt");
    const w = dv.getUint16(off, true);
    return { inst: w >> 4, type: dv.getUint16(off + 2, true), len: dv.getUint32(off + 4, true) };
  };
  let editOff = new DataView(cu.buffer, cu.byteOffset, cu.byteLength).getUint32(16, true);
  const persist = new Map<number, number>();
  let sessionRef = 0;
  const seen = new Set<number>();
  while (editOff > 0 && editOff < doc.length && !seen.has(editOff) && seen.size < 1000) {
    seen.add(editOff);
    const ue = hdr(editOff);
    if (ue.type !== RT_USER_EDIT || ue.len < 28 || editOff + 8 + ue.len > doc.length) throw new TakiError("INVALID_FILE", "legacy.corrupt");
    if (!sessionRef && ue.len >= 32) sessionRef = dv.getUint32(editOff + 8 + 28, true);
    const dirOff = dv.getUint32(editOff + 8 + 12, true);
    const pd = hdr(dirOff);
    if (pd.type !== RT_PERSIST_DIR || dirOff + 8 + pd.len > doc.length) throw new TakiError("INVALID_FILE", "legacy.corrupt");
    for (let p = dirOff + 8; p + 4 <= dirOff + 8 + pd.len; ) {
      const w = dv.getUint32(p, true);
      const id = w & 0xfffff;
      const n = w >>> 20;
      p += 4;
      for (let i = 0; i < n && p + 4 <= dirOff + 8 + pd.len; i++, p += 4) if (!persist.has(id + i)) persist.set(id + i, dv.getUint32(p, true));
    }
    editOff = dv.getUint32(editOff + 8 + 8, true);
  }
  // Được gọi khi pptIsEncrypted: đánh dấu mã hóa mà không có phiên mã hóa → tệp hỏng.
  if (!sessionRef) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  const sOff = persist.get(sessionRef);
  if (sOff === undefined) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  const sh = hdr(sOff);
  if (sh.type !== RT_CRYPT_SESSION || sOff + 8 + sh.len > doc.length) throw new TakiError("INVALID_FILE", "legacy.corrupt");
  let info: RcInfo;
  try {
    info = parseRc4Header(doc.subarray(sOff + 8, sOff + 8 + sh.len), 0).info;
  } catch (e) {
    throw unsupported(e);
  }
  const { key, usedDefault } = unlock(info, password);
  // Độ dài đối tượng: đọc từ đầu bản ghi đã giải mã; nếu vô lý thì giới hạn bởi đối tượng kế tiếp/cuối luồng.
  const offsets = [...new Set(persist.values())].sort((a, b) => a - b);
  const nextAfter = (off: number) => {
    let lo = 0;
    let hi = offsets.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (offsets[mid] <= off) lo = mid + 1;
      else hi = mid;
    }
    return lo < offsets.length ? offsets[lo] : doc.length;
  };
  // Mỗi vị trí chỉ giải mã một lần (nhiều số hiệu persist trỏ cùng vị trí → giải mã lần hai sẽ làm hỏng dữ liệu).
  // Mỗi vị trí chỉ giải mã MỘT lần (giải mã lần hai làm hỏng dữ liệu). Nhiều số hiệu persist trỏ cùng vị trí (tệp lạ/hỏng)
  // → chọn số hiệu cho tiêu đề giải mã hợp lý; khóa của đối tượng là khóa theo số hiệu persist của nó.
  const byOff = new Map<number, number[]>();
  for (const [id, off] of persist) {
    if (id === sessionRef || off === sOff || off < 0 || off + 8 > doc.length) continue;
    const ids = byOff.get(off);
    if (ids) ids.push(id);
    else byOff.set(off, [id]);
  }
  const headWith = (off: number, id: number) => {
    const head = doc.slice(off, off + 8);
    new BlockCipher(() => key(id), 0x7fffffff).apply(head, 0, 8, 0);
    const hv = new DataView(head.buffer);
    const ver = hv.getUint16(0, true) & 0x0f;
    const len = hv.getUint32(4, true);
    return { ver, len, ok: (ver === 0x0f || ver === 0) && off + 8 + len <= doc.length };
  };
  for (const [off, ids] of byOff) {
    ids.sort((a, b) => a - b);
    let id = ids[0];
    let h = headWith(off, id);
    for (let i = 1; i < ids.length && i < 16 && !h.ok; i++) {
      const h2 = headWith(off, ids[i]);
      if (h2.ok) {
        id = ids[i];
        h = h2;
      }
    }
    // UserEditAtom/PersistDirectoryAtom không mã hóa: bỏ qua khi bản THÔ đúng loại đó và bản giải mã không phải container.
    const raw = hdr(off);
    if ((raw.type === RT_USER_EDIT || raw.type === RT_PERSIST_DIR) && h.ver !== 0x0f) continue;
    const end = h.ok ? off + 8 + h.len : nextAfter(off);
    new BlockCipher(() => key(id), 0x7fffffff).apply(doc, off, Math.min(end, doc.length) - off, 0);
  }
  // Bản giải mã: xóa tham chiếu phiên mã hóa ở UserEditAtom hiện hành để bộ đọc coi như tệp thường.
  const cur = new DataView(cu.buffer, cu.byteOffset, cu.byteLength).getUint32(16, true);
  if (hdr(cur).len >= 32) dv.setUint32(cur + 8 + 28, 0, true);
  const cuPlain = cu.slice();
  new DataView(cuPlain.buffer).setUint32(12, PPT_TOKEN_PLAIN, true);
  const ov = overlayCfb(cfb, new Map([
    ["powerpoint document", doc],
    ["current user", cuPlain],
  ]));
  const baseHas = cfb.has.bind(cfb);
  ov.has = (n: string) => (n.toLowerCase().endsWith("encryptedsummary") ? false : baseHas(n));
  const picturesSkipped = cfb.has("Pictures") && (cfb.find("Pictures")?.size ?? 0) > 64;
  if (picturesSkipped) ov.read = ((r) => (n: string) => (n.toLowerCase() === "pictures" ? null : r(n)))(ov.read);
  return { cfb: ov, usedDefault, picturesSkipped };
}
