/**
 * Ảnh EMF/WMF trong trình soạn Word: chuyển sang SVG trong Web Worker (không chặn gõ phím), hủy cứng khi quá hạn.
 *
 * - Tài liệu giữ DỮ LIỆU GỐC của siêu tệp (`data:image/x-emf;base64,…`) trong nút ảnh — lưu lại vẫn là EMF/WMF.
 * - Chỉ phần HIỂN THỊ đổi: khung nhìn của nút ảnh lấy bản SVG từ bộ nhớ đệm (theo băm nội dung); khi worker xong,
 *   các khung nhìn tự vẽ lại. Không có giao dịch ProseMirror nào → không vào lịch sử hoàn tác, không đánh dấu "đã sửa".
 * - Đầu/chân trang, chú thích: HTML hiển thị mang `data-tk-vkey`; `resolveVectorHtml` thay bằng kết quả.
 * - PDF/In: `whenVectorsIdle()` rồi `resolveVectorHtml` (bản in có SVG thay cho siêu tệp Chromium không vẽ được).
 */
import { useEffect, useState } from "react";
import { DOMSerializer } from "@tiptap/pm/model";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { applyVectorResults, convertVectorJobs, vectorPlaceholderUri, VECTOR_PENDING_NOTE, type HeaderFooterModel, type PrintInfo, type VectorJob, type VectorWorkerLike } from "@taki/docx-engine";
import { DocImage } from "./extensions";

/**
 * Kết quả theo khóa nội dung: data URI SVG, hoặc null (không vẽ được → ô thay thế). Thứ tự chèn của Map = thứ tự
 * dùng gần nhất (LRU): đọc/ghi thì đưa khóa về cuối.
 */
const results = new Map<string, string | null>();
let resultChars = 0;
/** Trần bộ nhớ đệm (ký tự, tính cả khóa lẫn giá trị) — vượt thì bỏ kết quả cũ nhất KHÔNG còn ai dùng. */
let cacheChars = 96 * 1024 * 1024;
/** Số người đang dùng mỗi khóa (khung nhìn ảnh đang mở, tài liệu đang mở giữ ảnh đầu/chân trang). Không bị loại. */
const refs = new Map<string, number>();
const pending = new Set<string>();
/** Khóa của lô đang chạy — không bị loại khi lô còn đang ghi kết quả. */
const inFlight = new Set<string>();
const queue: VectorJob[] = [];
const listeners = new Set<() => void>();
let flushTimer: ReturnType<typeof setTimeout> | null = null;
let running: Promise<void> = Promise.resolve();
let idle: Promise<void> = Promise.resolve();
let notifyHandle: number | null = null;

export const VECTOR_PENDING_URI = vectorPlaceholderUri(VECTOR_PENDING_NOTE);
export const VECTOR_FAILED_URI = vectorPlaceholderUri();

/** Worker thật (Vite đóng gói `vector.worker.ts` thành tệp riêng, CSP `worker-src 'self'`). */
function defaultWorker(): VectorWorkerLike {
  return new Worker(new URL("./vector.worker.ts", import.meta.url), { type: "module", name: "taki-emf" }) as unknown as VectorWorkerLike;
}
let spawn: () => VectorWorkerLike = defaultWorker;
let limits: { totalMs?: number; perImageMs?: number; graceMs?: number } = {};

/** Chỉ cho test: thay nhà máy worker / ngân sách. */
export function setVectorWorkerFactory(f: (() => VectorWorkerLike) | null, l: typeof limits = {}): void {
  spawn = f ?? defaultWorker;
  limits = l;
}
/** Chỉ cho test: xóa bộ nhớ đệm (và đặt trần ký tự khác). */
export function resetVectorCache(capChars = 96 * 1024 * 1024): void {
  results.clear();
  refs.clear();
  pending.clear();
  inFlight.clear();
  queue.length = 0;
  resultChars = 0;
  cacheChars = capChars;
}

export function vectorResult(key: string): string | null | undefined {
  return results.get(key);
}

/** Dung lượng bộ nhớ đệm hiện tại (ký tự) — cho test. */
export function vectorCacheChars(): number {
  return resultChars;
}

export function subscribeVectors(fn: () => void): () => void {
  listeners.add(fn);
  return () => void listeners.delete(fn);
}

/**
 * Phiên bản kết quả (đổi khi có ảnh mới) — để React vẽ lại phần đầu/chân trang. `enabled = false` (không có ảnh
 * vector nào) → không đăng ký, không vẽ lại vô ích.
 */
export function useVectorVersion(enabled = true): number {
  const [v, setV] = useState(0);
  useEffect(() => (enabled ? subscribeVectors(() => setV((x) => x + 1)) : undefined), [enabled]);
  return v;
}

/** Báo người nghe NGAY (bỏ lượt khung hình đang chờ). Lỗi của một người nghe không chặn người khác. */
function flushNotify() {
  if (notifyHandle !== null) {
    if (typeof cancelAnimationFrame === "function") cancelAnimationFrame(notifyHandle);
    else clearTimeout(notifyHandle);
    notifyHandle = null;
  }
  for (const f of [...listeners]) {
    try {
      f();
    } catch (e) {
      console.error(e);
    }
  }
}

/** Gom thông báo theo khung hình: một lô nhiều ảnh → một lần vẽ lại mỗi khung hình. */
function scheduleNotify() {
  if (notifyHandle !== null) return;
  const run = () => {
    notifyHandle = null;
    flushNotify();
  };
  notifyHandle = typeof requestAnimationFrame === "function" ? requestAnimationFrame(run) : (setTimeout(run, 16) as unknown as number);
}

const entryChars = (key: string, uri: string | null) => key.length + (uri?.length ?? 0);

function dropEntry(key: string) {
  const v = results.get(key);
  if (v === undefined) return;
  resultChars -= entryChars(key, v);
  results.delete(key);
}

/** Loại kết quả cũ nhất cho tới khi dưới trần — bỏ qua khóa đang được dùng hoặc thuộc lô đang chạy. */
function evict() {
  if (resultChars <= cacheChars) return;
  for (const key of [...results.keys()]) {
    if (resultChars <= cacheChars) break;
    if ((refs.get(key) ?? 0) > 0 || inFlight.has(key)) continue;
    dropEntry(key);
  }
}

function store(key: string, uri: string | null) {
  dropEntry(key);
  results.set(key, uri);
  resultChars += entryChars(key, uri);
  pending.delete(key);
  evict();
  scheduleNotify();
}

/** Giữ các khóa (ảnh đầu/chân trang, chú thích của tài liệu đang mở) khỏi bị loại. Trả hàm thả. */
export function retainVectors(keys: Iterable<string>): () => void {
  const mine = [...new Set(keys)];
  for (const k of mine) refs.set(k, (refs.get(k) ?? 0) + 1);
  let done = false;
  return () => {
    if (done) return;
    done = true;
    for (const k of mine) {
      const n = (refs.get(k) ?? 0) - 1;
      if (n > 0) refs.set(k, n);
      else refs.delete(k);
    }
  };
}

/** Đóng tài liệu: bỏ mọi kết quả không còn ai dùng (giải phóng bộ nhớ, kể cả khóa là data URI dài). */
export function dropUnusedVectors(): void {
  for (const key of [...results.keys()]) if ((refs.get(key) ?? 0) <= 0 && !inFlight.has(key) && !pending.has(key)) dropEntry(key);
}

/**
 * Xếp ảnh vào hàng chờ. Mọi yêu cầu trong cùng một lượt (mở tài liệu: thân + đầu/chân trang + chú thích) thành
 * MỘT lô: một worker, một hạn chót chung (4 s) — hết hạn thì `terminate()`. Ảnh lô chưa kịp thử (hết hạn chót) không
 * bị coi là hỏng: chuyển sang lô sau.
 */
export function requestVectors(jobs: VectorJob[]): void {
  let added = false;
  for (const j of jobs) {
    if (results.has(j.key) || pending.has(j.key)) continue;
    pending.add(j.key);
    queue.push(j);
    added = true;
  }
  if (!added || flushTimer) return;
  let release!: () => void;
  const mine = new Promise<void>((r) => (release = r));
  idle = Promise.all([idle, mine]).then(() => undefined);
  flushTimer = setTimeout(() => {
    flushTimer = null;
    const batch = queue.splice(0);
    running = running.then(async () => {
      const retry = new Set<VectorJob>();
      try {
        for (const j of batch) inFlight.add(j.key);
        const byKey = new Map(batch.map((j) => [j.key, j]));
        await convertVectorJobs(batch, spawn, {
          ...limits,
          onResult: store,
          onSkip: (key) => {
            const j = byKey.get(key);
            if (j) retry.add(j);
          },
        });
      } catch (e) {
        console.error(e);
      } finally {
        try {
          for (const j of batch) {
            inFlight.delete(j.key);
            if (retry.has(j)) pending.delete(j.key);
            else if (!results.has(j.key)) store(j.key, null);
          }
          evict();
          // Ảnh chưa thử → lô sau (lô sau luôn thử được ít nhất một ảnh nên không lặp vô hạn).
          if (retry.size) requestVectors([...retry]);
          flushNotify();
        } finally {
          release();
        }
      }
    });
  }, 0);
}

/**
 * Chờ mọi ảnh đang chuyển xong (kể cả lô sau của ảnh bị hoãn) — bị chặn trên bởi `timeoutMs`: xuất PDF/In không
 * bao giờ treo, quá hạn thì in với ô "đang vẽ".
 */
export async function whenVectorsIdle(timeoutMs = 20_000): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    const cur = idle;
    const left = deadline - Date.now();
    if (left <= 0) return;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const timedOut = await Promise.race([cur.then(() => false), new Promise<boolean>((r) => (timer = setTimeout(() => r(true), left)))]);
    clearTimeout(timer);
    if (timedOut || cur === idle) return;
  }
}

const VEC_SRC = /^data:image\/(x-emf|emf|x-wmf|wmf|x-msmetafile);base64,/i;

/**
 * Nguồn ảnh là siêu tệp EMF/WMF → việc cần chuyển. Khóa là CHÍNH chuỗi nguồn (cùng nội dung ⇔ cùng chuỗi): luồng
 * chính không giải mã base64 hay băm — việc đó làm trong worker.
 */
export function vectorJobForSrc(src: string): VectorJob | null {
  const m = VEC_SRC.exec(src.slice(0, 40));
  if (!m) return null;
  return { key: src, kind: /wmf|msmetafile/i.test(m[1]) ? "wmf" : "emf", b64: src.slice(m[0].length) };
}

/** URI hiển thị cho một siêu tệp: SVG khi xong, ô "đang vẽ" khi chờ, ô thay thế khi lỗi. */
export function displaySrc(job: VectorJob | null): { src: string; state: "1" | "0" | "pending" } {
  if (!job) return { src: VECTOR_FAILED_URI, state: "0" };
  const r = results.get(job.key);
  if (r === undefined) {
    // Bị loại khỏi bộ nhớ đệm (hoặc chưa yêu cầu) → yêu cầu lại; không bao giờ kẹt ở "đang vẽ".
    if (!pending.has(job.key)) requestVectors([job]);
    return { src: VECTOR_PENDING_URI, state: "pending" };
  }
  return r ? { src: r, state: "1" } : { src: VECTOR_FAILED_URI, state: "0" };
}

/** HTML in/hiển thị: ảnh siêu tệp trong thân và ô chờ (data-tk-vkey) → SVG / ô thay thế theo kết quả hiện có. */
export function resolveVectorHtml(html: string): string {
  let out = applyVectorResults(html, (k) => results.get(k));
  if (/src="data:image\/(?:x-emf|emf|x-wmf|wmf|x-msmetafile);/i.test(out))
    out = out.replace(/src="(data:image\/(?:x-emf|emf|x-wmf|wmf|x-msmetafile);base64,[^"]*)"/gi, (_m, src: string) => `src="${displaySrc(vectorJobForSrc(src)).src}"`);
  return out;
}

/** Mô hình đầu/chân trang với ảnh đã chuyển (cho khung trang, PDF, In). */
export function resolveVectorModel<T extends HeaderFooterModel | undefined>(m: T): T {
  if (!m) return m;
  return { ...m, sections: m.sections.map((s) => ({ ...s, parts: s.parts.map((p) => (p.printHtml?.includes("data-tk-vkey") ? { ...p, printHtml: resolveVectorHtml(p.printHtml) } : p)) })) } as T;
}

/** Thông tin in (chú thích) với ảnh đã chuyển. */
export function resolveVectorPrint(p: PrintInfo | undefined): PrintInfo | undefined {
  if (!p?.footnotesHtml || !Object.values(p.footnotesHtml).some((h) => h.includes("data-tk-vkey"))) return p;
  return { ...p, footnotesHtml: Object.fromEntries(Object.entries(p.footnotesHtml).map(([k, h]) => [k, resolveVectorHtml(h)])) };
}

/**
 * Ảnh của trình soạn Word: như DocImage, thêm khung nhìn cho ảnh EMF/WMF — DOM hiển thị SVG từ worker, còn nút ảnh
 * (và HTML lưu) giữ nguyên siêu tệp gốc. Ảnh dán vào/hoàn tác lại cũng được chuyển (yêu cầu khi khung nhìn tạo).
 */
export const WordImage = DocImage.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      // Dán lại từ khay nhớ của chính TAKI: ảnh mang SVG để ứng dụng khác hiển thị được, siêu tệp gốc ở data-tk-emf.
      src: {
        default: null,
        parseHTML: (el) => {
          const e = el as HTMLElement;
          const orig = e.getAttribute("data-tk-emf");
          return orig && vectorJobForSrc(orig) ? orig : e.getAttribute("src");
        },
      },
    };
  },
  addProseMirrorPlugins() {
    const schema = this.editor.schema;
    const base = DOMSerializer.fromSchema(schema);
    // Sao chép: HTML trong khay nhớ dùng ảnh SVG (Word/trình duyệt khác không vẽ được EMF/WMF), giữ siêu tệp gốc
    // trong data-tk-emf để dán lại vào TAKI vẫn là EMF/WMF.
    const clip = Object.create(base) as DOMSerializer;
    clip.serializeFragment = ((frag: Parameters<DOMSerializer["serializeFragment"]>[0], opts?: Parameters<DOMSerializer["serializeFragment"]>[1], target?: Parameters<DOMSerializer["serializeFragment"]>[2]) => {
      const dom = base.serializeFragment(frag, opts, target);
      const imgs = (dom as unknown as ParentNode).querySelectorAll?.("img") ?? [];
      for (const img of Array.from(imgs)) {
        const src = img.getAttribute("src") ?? "";
        const job = vectorJobForSrc(src);
        if (!job) continue;
        const r = results.get(job.key);
        if (!r) continue;
        img.setAttribute("data-tk-emf", src);
        img.setAttribute("src", r);
      }
      return dom;
    }) as DOMSerializer["serializeFragment"];
    return [...(this.parent?.() ?? []), new Plugin({ key: new PluginKey("dxVectorClipboard"), props: { clipboardSerializer: clip } })];
  },
  addNodeView() {
    return ({ node, HTMLAttributes }) => {
      const img = document.createElement("img");
      for (const [k, v] of Object.entries(HTMLAttributes)) if (v !== null && v !== undefined && v !== false) img.setAttribute(k, String(v));
      const job = vectorJobForSrc(String(node.attrs.src ?? ""));
      let off: () => void = () => undefined;
      if (job) {
        const show = () => {
          const d = displaySrc(job);
          if (img.getAttribute("src") !== d.src) img.setAttribute("src", d.src);
          img.setAttribute("data-tk-vector", d.state);
        };
        const unref = retainVectors([job.key]);
        const unsub = subscribeVectors(show);
        off = () => {
          unsub();
          unref();
        };
        show();
      }
      return {
        dom: img,
        // Thuộc tính đổi (rộng, alt…) → dựng lại khung nhìn.
        update: (n) => n.type === node.type && n.attrs === node.attrs,
        destroy: () => off(),
      };
    };
  },
});
