#!/usr/bin/env node
/**
 * Công cụ phát hành kho mẫu trực tuyến (TPL-01) — xem docs/P2_DAC_TA.md §2.
 *
 *   node scripts/catalog.mjs keygen <tệp-khóa> [--force]
 *       Sinh cặp khóa Ed25519. Ghi khóa bí mật (PKCS#8 PEM, quyền 0600) và in khóa công khai base64.
 *       KHÔNG đặt tệp khóa bí mật trong repo hay thư mục được xuất bản.
 *   node scripts/catalog.mjs build <thư-mục>
 *       Điền sha256 + size cho từng mẫu trong <thư-mục>/catalog.json theo tệp thật.
 *       Chưa có catalog.json → tạo khung từ các tệp .docx/.xlsx/.pptx trong <thư-mục>/files.
 *   node scripts/catalog.mjs sign <catalog.json> <tệp-khóa>
 *       Ghi publicKey vào danh mục rồi ký đúng byte → <catalog.json>.sig
 *   node scripts/catalog.mjs verify <catalog.json> <khóa-công-khai-base64>
 */
import { createHash, createPrivateKey, createPublicKey, generateKeyPairSync, sign, verify } from "node:crypto";
import { existsSync, promises as fsp, realpathSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const KINDS = new Set(["docx", "xlsx", "pptx"]);
const SPKI_PREFIX = Buffer.from("302a300506032b6570032100", "hex");

function die(msg) {
  console.error(`Lỗi: ${msg}`);
  process.exit(1);
}

const rawPublic = (keyObj) => Buffer.from((keyObj.type === "public" ? keyObj : createPublicKey(keyObj)).export({ format: "der", type: "spki" }).subarray(-32)).toString("base64");

function insideGitRepo(p) {
  let d = path.resolve(path.dirname(p));
  for (;;) {
    if (existsSync(path.join(d, ".git"))) return d;
    const up = path.dirname(d);
    if (up === d) return null;
    d = up;
  }
}

async function keygen(out, force) {
  if (!out) die("thiếu đường dẫn tệp khóa");
  if (existsSync(out)) die(`${out} đã tồn tại — không ghi đè khóa`);
  const repo = insideGitRepo(out);
  if (repo && !force) die(`${out} nằm trong kho git ${repo}. Khóa bí mật không được nằm trong repo (dùng --force nếu chắc chắn đã gitignore).`);
  const { privateKey, publicKey } = generateKeyPairSync("ed25519");
  await fsp.writeFile(out, privateKey.export({ format: "pem", type: "pkcs8" }), { mode: 0o600, flag: "wx" });
  const pub = rawPublic(publicKey);
  console.log(JSON.stringify({ privateKeyFile: path.resolve(out), publicKey: pub }, null, 2));
  console.error("Gửi khóa công khai cho IT (policy.json → templates.trustedKeys) hoặc công bố dấu vân tay cho người dùng.");
}

const sha = (b) => createHash("sha256").update(b).digest("hex");

/** Mã mẫu hợp lệ của ứng dụng: a-z, 0-9, "-", ≤64 ký tự. */
export function slugId(name) {
  return (
    name
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/đ/g, "d")
      .replace(/[^a-z0-9]+/g, "-")
      .replace(/^-|-$/g, "")
      .slice(0, 60) || "mau"
  );
}

/** Thêm -2, -3… khi mã đã dùng (ví dụ "Báo giá.docx" và "bao-gia.xlsx"). */
export function uniqueId(base, used) {
  let id = base;
  for (let i = 2; used.has(id); i++) id = `${base}-${i}`;
  used.add(id);
  return id;
}

async function build(dir) {
  if (!dir) die("thiếu thư mục");
  const file = path.join(dir, "catalog.json");
  let cat;
  if (existsSync(file)) cat = JSON.parse((await fsp.readFile(file, "utf8")).replace(/^﻿/, ""));
  else {
    const filesDir = path.join(dir, "files");
    const names = existsSync(filesDir) ? (await fsp.readdir(filesDir)).filter((n) => KINDS.has(path.extname(n).slice(1).toLowerCase())).sort() : [];
    const used = new Set();
    cat = {
      schemaVersion: 1,
      name: "Danh mục mẫu",
      publisher: "",
      updated: new Date().toISOString().slice(0, 10),
      templates: names.map((n) => ({
        id: uniqueId(slugId(path.basename(n, path.extname(n))), used),
        version: "1.0.0",
        name: path.basename(n, path.extname(n)),
        category: "Khác",
        kind: path.extname(n).slice(1).toLowerCase(),
        description: "",
        // Mã hóa từng đoạn đường dẫn: "#", "?", "%", khoảng trắng… trong tên tệp không bị hiểu thành fragment/query.
        file: `files/${encodeURIComponent(n)}`,
      })),
    };
  }
  if (cat.schemaVersion !== 1 || !Array.isArray(cat.templates)) die("catalog.json phải có schemaVersion 1 và mảng templates");
  const seenIds = new Set();
  for (const t of cat.templates) {
    if (seenIds.has(t.id)) die(`mã mẫu trùng: ${t.id} — ứng dụng sẽ từ chối cả danh mục`);
    seenIds.add(t.id);
    if (!t.file || /^[a-z]+:/i.test(t.file)) {
      console.error(`Bỏ qua ${t.id}: file là URL tuyệt đối — tự điền sha256/size.`);
      continue;
    }
    let rel;
    try {
      rel = t.file.split("/").map((seg) => decodeURIComponent(seg)).join("/");
    } catch {
      die(`${t.id}: đường dẫn file mã hóa sai`);
    }
    const p = path.resolve(dir, rel);
    if (!p.startsWith(path.resolve(dir) + path.sep)) die(`${t.id}: tệp nằm ngoài thư mục danh mục`);
    const b = await fsp.readFile(p);
    if (b.byteLength > 20 * 1024 * 1024) die(`${t.id}: tệp quá 20 MB`);
    t.sha256 = sha(b);
    t.size = b.byteLength;
  }
  cat.updated = new Date().toISOString().slice(0, 10);
  await fsp.writeFile(file, JSON.stringify(cat, null, 2) + "\n");
  console.log(`Đã cập nhật ${file}: ${cat.templates.length} mẫu. Bước tiếp: sign.`);
}

async function signCmd(catFile, keyFile) {
  if (!catFile || !keyFile) die("cần <catalog.json> <tệp-khóa>");
  const key = createPrivateKey(await fsp.readFile(keyFile));
  if (key.asymmetricKeyType !== "ed25519") die("khóa phải là Ed25519");
  const cat = JSON.parse((await fsp.readFile(catFile, "utf8")).replace(/^﻿/, ""));
  cat.publicKey = rawPublic(key);
  const bytes = Buffer.from(JSON.stringify(cat, null, 2) + "\n", "utf8");
  if (bytes.byteLength > 1024 * 1024) die("danh mục vượt 1 MB");
  await fsp.writeFile(catFile, bytes);
  await fsp.writeFile(catFile + ".sig", sign(null, bytes, key).toString("base64") + "\n");
  console.log(JSON.stringify({ catalog: catFile, signature: catFile + ".sig", publicKey: cat.publicKey }, null, 2));
}

async function verifyCmd(catFile, pub) {
  const bytes = await fsp.readFile(catFile);
  const sig = Buffer.from((await fsp.readFile(catFile + ".sig", "utf8")).replace(/\s+/g, ""), "base64");
  const key = createPublicKey({ key: Buffer.concat([SPKI_PREFIX, Buffer.from(pub ?? "", "base64")]), format: "der", type: "spki" });
  const ok = verify(null, bytes, key, sig);
  console.log(ok ? "Chữ ký hợp lệ" : "CHỮ KÝ KHÔNG HỢP LỆ");
  process.exit(ok ? 0 : 2);
}

/** Đường dẫn thật (giải symlink); không giải được thì dùng đường dẫn tuyệt đối. */
function realPath(p) {
  try {
    return realpathSync.native(p);
  } catch {
    return path.resolve(p);
  }
}

// So đường dẫn thật cả hai phía: chạy qua symlink, ổ đĩa Windows, thư mục có dấu cách/tiếng Việt đều khớp.
const selfPath = realPath(fileURLToPath(import.meta.url));
const entryPath = process.argv[1] ? realPath(process.argv[1]) : "";
const samePath = (x, y) => (process.platform === "win32" || process.platform === "darwin" ? x.toLowerCase() === y.toLowerCase() : x === y);
const isMain = Boolean(entryPath) && samePath(entryPath, selfPath);
// Được chạy như script nhưng không nhận ra chính mình → báo lỗi thay vì im lặng thoát 0.
if (!isMain && entryPath && samePath(path.basename(entryPath), path.basename(selfPath))) {
  die(`không xác định được script đang chạy (${entryPath} ≠ ${selfPath}) — không thực hiện lệnh nào`);
}
if (isMain) {
  const args = process.argv.slice(2);
  const flags = args.filter((x) => x.startsWith("--"));
  const unknown = flags.filter((x) => x !== "--force");
  if (unknown.length) die(`tùy chọn không hỗ trợ: ${unknown.join(", ")}`);
  // Tham số vị trí không bao giờ là cờ: "keygen --force mau.key" ghi vào mau.key, không phải tệp tên "--force".
  const [cmd, a, b] = args.filter((x) => !x.startsWith("--"));
  const force = flags.includes("--force");
  if (cmd === "keygen") await keygen(a, force);
  else if (cmd === "build") await build(a);
  else if (cmd === "sign") await signCmd(a, b);
  else if (cmd === "verify") await verifyCmd(a, b);
  else {
    console.log("Cách dùng: node scripts/catalog.mjs keygen <tệp-khóa> | build <thư-mục> | sign <catalog.json> <tệp-khóa> | verify <catalog.json> <khóa-công-khai>");
    process.exit(cmd ? 1 : 0);
  }
}
