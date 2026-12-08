/**
 * Phông tiếng Việt đóng gói (danh sách: `@taki/ui` › BUNDLED_FONTS).
 * - Hiển thị: chèn @font-face (bộ latin + vietnamese, đậm 400/700, thường/nghiêng) với `unicode-range` — trình duyệt
 *   chỉ tải tệp phông khi có chữ dùng tới. Chỉ hai bộ này được đóng gói (không kéo bộ Cyrillic/Hy Lạp…).
 * - Xuất PDF / in: cửa sổ in cô lập chỉ cho `font-src data:`, nên phông được dùng trong HTML in được nhúng dạng data URI.
 */
import { BUNDLED_FONTS, bundledFontsIn, type BundledFont, type ExportPayload } from "@taki/ui";
import { faceBlocks, type FaceBlock } from "./fontFaces";

// Vite cần mẫu glob là chuỗi hằng: một lệnh cho kiểu thường, một cho kiểu nghiêng.
// eager: giá trị là chuỗi (khai báo kiểu glob trong env.d.ts chỉ mô tả dạng nạp trễ).
const CSS_RAW = {
  ...import.meta.glob<string>("../../../../node_modules/@fontsource/*/{400,700}.css", { query: "?raw", import: "default", eager: true }),
  ...import.meta.glob<string>("../../../../node_modules/@fontsource/*/{400,700}-italic.css", { query: "?raw", import: "default", eager: true }),
} as unknown as Record<string, string>;
const WOFF2 = import.meta.glob<string>("../../../../node_modules/@fontsource/*/files/*-{latin,vietnamese}-{400,700}-{normal,italic}.woff2", {
  query: "?url",
  import: "default",
  eager: true,
}) as unknown as Record<string, string>;

const pkgOf = (p: string) => /@fontsource\/([^/]+)\//.exec(p)?.[1] ?? "";
const fileUrl = new Map(Object.entries(WOFF2).map(([p, url]) => [p.split("/").pop()!, url]));

/** Các mặt phông (latin/vietnamese) của một phông đóng gói, kèm URL tệp trong gói ứng dụng. */
function facesOf(font: BundledFont): (FaceBlock & { url: string })[] {
  const out: (FaceBlock & { url: string })[] = [];
  for (const [p, css] of Object.entries(CSS_RAW)) {
    if (pkgOf(p) !== font.pkg) continue;
    for (const b of faceBlocks(css)) {
      const url = fileUrl.get(b.file);
      if (url) out.push({ ...b, url });
    }
  }
  return out;
}

const faceCss = (b: FaceBlock, src: string) =>
  `@font-face{font-family:'${b.family}';font-style:${b.style};font-display:swap;font-weight:${b.weight};src:url(${src}) format("woff2");unicode-range:${b.range}}`;

/** Chèn @font-face hiển thị cho mọi phông đóng gói (gọi một lần khi khởi động giao diện). */
export function installBundledFonts(doc: Document = document): void {
  if (doc.getElementById("taki-bundled-fonts")) return;
  const el = doc.createElement("style");
  el.id = "taki-bundled-fonts";
  el.textContent = BUNDLED_FONTS.flatMap((f) => facesOf(f).map((b) => faceCss(b, b.url))).join("\n");
  doc.head.appendChild(el);
}

async function toDataUri(url: string): Promise<string> {
  if (url.startsWith("data:")) return url;
  const buf = new Uint8Array(await (await fetch(url)).arrayBuffer());
  let bin = "";
  for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode(...buf.subarray(i, i + 0x8000));
  return `data:font/woff2;base64,${btoa(bin)}`;
}

const embedCache = new Map<string, Promise<string>>();

/** @font-face nhúng (data URI) của một phông đóng gói, dùng cho HTML in. */
export function embeddedFaceCss(font: BundledFont): Promise<string> {
  let p = embedCache.get(font.pkg);
  if (!p) {
    p = Promise.all(facesOf(font).map(async (b) => faceCss(b, await toDataUri(b.url)))).then((l) => l.join("\n"));
    p.catch(() => embedCache.delete(font.pkg));
    embedCache.set(font.pkg, p);
  }
  return p;
}

/** Chèn <style> phông vào HTML in (sau <head> nếu có, không thì đầu văn bản). */
export async function embedFontsInHtml(html: string): Promise<string> {
  const used = bundledFontsIn(html);
  if (!used.length) return html;
  const css = (await Promise.all(used.map(embeddedFaceCss))).filter(Boolean).join("\n");
  if (!css) return html;
  const tag = `<style data-taki-fonts>${css}</style>`;
  const m = /<head[^>]*>/i.exec(html);
  return m ? html.slice(0, m.index + m[0].length) + tag + html.slice(m.index + m[0].length) : tag + html;
}

/** Nhúng phông vào mọi HTML in của bản xuất PDF / in (printHtml và từng section Word). Lỗi nhúng → giữ nguyên. */
export async function withEmbeddedFonts<T extends Pick<ExportPayload, "printHtml" | "pdfOptions">>(payload: T): Promise<T> {
  try {
    const printHtml = payload.printHtml ? await embedFontsInHtml(payload.printHtml) : payload.printHtml;
    const secs = payload.pdfOptions?.sections;
    const sections = secs?.length ? await Promise.all(secs.map(async (s) => ({ ...s, html: await embedFontsInHtml(s.html) }))) : secs;
    return { ...payload, printHtml, ...(payload.pdfOptions ? { pdfOptions: { ...payload.pdfOptions, sections } } : {}) };
  } catch (e) {
    console.warn("Không nhúng được phông vào bản in", e);
    return payload;
  }
}
