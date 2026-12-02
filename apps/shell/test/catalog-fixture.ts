import { createHash, generateKeyPairSync, sign } from "node:crypto";
import http from "node:http";
import type { AddressInfo } from "node:net";
import JSZip from "jszip";

/** Khóa Ed25519 sinh lúc chạy test — không có khóa bí mật nào nằm trong repo. */
export function makeKey() {
  const { publicKey, privateKey } = generateKeyPairSync("ed25519");
  const raw = publicKey.export({ format: "der", type: "spki" }).subarray(-32);
  return { pub: Buffer.from(raw).toString("base64"), sign: (b: Uint8Array) => sign(null, b, privateKey).toString("base64") };
}

const MAIN: Record<string, [string, string, string]> = {
  docx: ["word/document.xml", "/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"],
  xlsx: ["xl/workbook.xml", "/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"],
  pptx: ["ppt/presentation.xml", "/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"],
};

/** OOXML tối thiểu, dữ liệu hư cấu. `contentType` cho phép giả kiểu macroEnabled. */
export async function makeOoxml(kind: "docx" | "xlsx" | "pptx", opts: { contentType?: string; extra?: Record<string, Uint8Array | string> } = {}) {
  const [part, name, type] = MAIN[kind];
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="${name}" ContentType="${opts.contentType ?? type}"/></Types>`);
  zip.file(part, kind === "docx" ? `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Công ty Hư Cấu {{company.name}}</w:t></w:r></w:p></w:body></w:document>` : "<x/>");
  for (const [k, v] of Object.entries(opts.extra ?? {})) zip.file(k, v);
  return new Uint8Array(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
}

export const PNG = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==", "base64"));

export const sha = (b: Uint8Array) => createHash("sha256").update(b).digest("hex");

export interface Route {
  status?: number;
  body?: Uint8Array | string;
  headers?: Record<string, string>;
}

/** Máy chủ HTTP loopback cho test; `routes` sửa được giữa chừng. */
export async function serve(routes: Map<string, Route>) {
  const hits: string[] = [];
  const server = http.createServer((req, res) => {
    hits.push(req.url ?? "");
    const r = routes.get(req.url ?? "");
    if (!r) {
      res.writeHead(404).end();
      return;
    }
    res.writeHead(r.status ?? 200, r.headers ?? {});
    res.end(r.body === undefined ? undefined : Buffer.from(r.body));
  });
  await new Promise<void>((ok) => server.listen(0, "127.0.0.1", ok));
  const base = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
  return { base, hits, close: () => new Promise<void>((ok) => server.close(() => ok())) };
}

/** Danh mục mẫu hư cấu đã ký. */
export async function signedCatalog(key: ReturnType<typeof makeKey>, opts: { version?: string; publicKey?: boolean; tweak?: (c: Record<string, unknown>) => void } = {}) {
  const docx = await makeOoxml("docx");
  const xlsx = await makeOoxml("xlsx");
  const cat: Record<string, unknown> = {
    schemaVersion: 1,
    name: "Mẫu Công ty Hư Cấu",
    publisher: "Phòng Hành chính Hư Cấu",
    updated: "2026-12-02",
    ...(opts.publicKey === false ? {} : { publicKey: key.pub }),
    templates: [
      { id: "cong-van", version: opts.version ?? "1.0.0", name: "Công văn", category: "Hành chính", kind: "docx", description: "Công văn mẫu", file: "files/cong-van.docx", sha256: sha(docx), size: docx.byteLength, preview: "previews/cong-van.png", fields: [{ key: "company.name", label: "Tên doanh nghiệp", type: "text", required: true, source: "profile" }] },
      { id: "bang-luong", version: "2.1", name: "Bảng lương", category: "Kế toán", kind: "xlsx", description: "", file: "files/bang-luong.xlsx", sha256: sha(xlsx), size: xlsx.byteLength },
    ],
  };
  opts.tweak?.(cat);
  const json = new TextEncoder().encode(JSON.stringify(cat));
  return { json, sig: key.sign(json), docx, xlsx };
}

export async function catalogRoutes(key: ReturnType<typeof makeKey>, opts: Parameters<typeof signedCatalog>[1] = {}) {
  const c = await signedCatalog(key, opts);
  return {
    c,
    routes: new Map<string, Route>([
      ["/cat/catalog.json", { body: c.json }],
      ["/cat/catalog.json.sig", { body: c.sig }],
      ["/cat/files/cong-van.docx", { body: c.docx }],
      ["/cat/files/bang-luong.xlsx", { body: c.xlsx }],
      ["/cat/previews/cong-van.png", { body: PNG }],
    ]),
  };
}
