/**
 * Nhận xét và theo dõi thay đổi (DOC-07).
 *
 * Nhập: mammoth bỏ qua comment và tự "chấp nhận" w:ins/w:del. Ta tiền xử lý document.xml: thay
 * commentRangeStart/End và w:ins/w:del bằng run chứa ký hiệu đánh dấu (ký tự vùng riêng U+E000/U+E001),
 * để mammoth giữ nguyên vị trí, rồi hậu xử lý HTML: bọc từng đoạn chữ nằm giữa các ký hiệu bằng
 * <span data-comment-ids>, <ins data-author …>, <del …>. Mỗi đoạn chữ được bọc riêng nên phạm vi vắt
 * qua nhiều đoạn văn vẫn đúng (ProseMirror gộp các mark giống nhau liền kề).
 */

export interface CommentInfo {
  id: string;
  author: string;
  initials: string;
  /** ISO 8601. */
  date: string;
  text: string;
  /** Nhận xét cha (trả lời). */
  parentId?: string;
  /** Đã giải quyết. */
  done?: boolean;
}

export interface RevisionMeta {
  kind: "ins" | "del";
  author: string;
  date: string;
}

const MS = "\uE000";
const ME = "\uE001";
const MARK_RE = /\uE000([A-Z]{2})(\d+)\uE001/g;

function attrOf(attrs: string, name: string): string | undefined {
  const m = new RegExp(`\\b${name}="([^"]*)"`).exec(attrs);
  return m ? unescapeXml(m[1]) : undefined;
}

export function unescapeXml(s: string): string {
  return s.replace(/&(lt|gt|quot|apos|amp|#(\d+)|#x([0-9a-f]+));/gi, (_, e: string, d?: string, h?: string) => {
    if (d) return String.fromCodePoint(Number(d));
    if (h) return String.fromCodePoint(parseInt(h, 16));
    return ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" } as Record<string, string>)[e.toLowerCase()] ?? _;
  });
}

export function escapeXml(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

function escapeAttr(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

const markerRun = (code: string, n: number) => `<w:r><w:t xml:space="preserve">${MS}${code}${n}${ME}</w:t></w:r>`;

/**
 * Thay các phần tử review trong document.xml bằng run ký hiệu. Trả về XML mới và bảng metadata.
 * Comment id giữ nguyên số của Word; revision dùng chỉ số tăng dần.
 */
export function preprocessReviewXml(docXml: string): { xml: string; revisions: RevisionMeta[] } {
  const revisions: RevisionMeta[] = [];
  let xml = docXml;
  // Run chứa commentReference (dấu tham chiếu) — bỏ để không sinh ký tự lạ.
  xml = xml.replace(/<w:r\b(?:(?!<w:r\b)[\s\S])*?<w:commentReference\b[^>]*\/>[\s\S]*?<\/w:r>/g, "");
  xml = xml.replace(/<w:commentRangeStart\b([^>]*)\/>/g, (_, a: string) => markerRun("CS", Number(attrOf(a, "w:id") ?? 0)));
  xml = xml.replace(/<w:commentRangeEnd\b([^>]*)\/>/g, (_, a: string) => markerRun("CE", Number(attrOf(a, "w:id") ?? 0)));
  // w:ins / w:moveTo bao run (không phải dạng tự đóng trong rPr/pPr).
  xml = xml.replace(/<w:(ins|moveTo)\b([^>]*[^/>])?>([\s\S]*?)<\/w:\1>/g, (_, _t: string, a = "", inner: string) => {
    const k = revisions.push({ kind: "ins", author: attrOf(a, "w:author") ?? "", date: attrOf(a, "w:date") ?? "" }) - 1;
    return `${markerRun("IS", k)}${inner}${markerRun("IE", k)}`;
  });
  xml = xml.replace(/<w:(del|moveFrom)\b([^>]*[^/>])?>([\s\S]*?)<\/w:\1>/g, (_, _t: string, a = "", inner: string) => {
    const k = revisions.push({ kind: "del", author: attrOf(a, "w:author") ?? "", date: attrOf(a, "w:date") ?? "" }) - 1;
    const body = inner.replace(/<w:delText\b/g, "<w:t").replace(/<\/w:delText>/g, "</w:t>").replace(/<w:delInstrText\b[\s\S]*?<\/w:delInstrText>/g, "");
    return `${markerRun("DS", k)}${body}${markerRun("DE", k)}`;
  });
  return { xml, revisions };
}

/** Đọc word/comments.xml (+ commentsExtended.xml) thành danh sách nhận xét. */
export function parseComments(commentsXml: string, extendedXml?: string): CommentInfo[] {
  const out: CommentInfo[] = [];
  const paraOwner = new Map<string, string>();
  for (const m of commentsXml.matchAll(/<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/g)) {
    const a = m[1];
    const id = attrOf(a, "w:id") ?? String(out.length);
    const paras = [...m[2].matchAll(/<w:p\b([^>]*)>([\s\S]*?)<\/w:p>/g)];
    const text = paras
      .map((p) =>
        [...p[2].matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:(br|tab)\b[^>]*\/>/g)]
          .map((t) => (t[2] === "br" ? "\n" : t[2] === "tab" ? "\t" : unescapeXml(t[1] ?? "")))
          .join(""),
      )
      .join("\n")
      .trim();
    const last = paras[paras.length - 1];
    const paraId = last ? attrOf(last[1], "w14:paraId") : undefined;
    if (paraId) paraOwner.set(paraId, id);
    const author = attrOf(a, "w:author") ?? "";
    out.push({ id, author, initials: attrOf(a, "w:initials") ?? initialsOf(author), date: attrOf(a, "w:date") ?? "", text });
  }
  if (extendedXml) {
    for (const m of extendedXml.matchAll(/<w15:commentEx\b([^>]*)\/?>/g)) {
      const pid = attrOf(m[1], "w15:paraId");
      const owner = pid ? paraOwner.get(pid) : undefined;
      if (!owner) continue;
      const c = out.find((x) => x.id === owner)!;
      const parent = attrOf(m[1], "w15:paraIdParent");
      if (parent && paraOwner.get(parent)) c.parentId = paraOwner.get(parent);
      if (attrOf(m[1], "w15:done") === "1") c.done = true;
    }
  }
  return out;
}

export function initialsOf(name: string): string {
  const parts = name.trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return "?";
  const pick = parts.length === 1 ? [parts[0]] : [parts[0], parts[parts.length - 1]];
  return pick.map((p) => [...p][0]?.toLocaleUpperCase("vi") ?? "").join("");
}

/** Hậu xử lý HTML của mammoth: thay ký hiệu bằng mark bọc từng đoạn chữ. */
export function applyReviewMarkers(html: string, revisions: RevisionMeta[]): string {
  const openComments: number[] = [];
  let ins: number | null = null;
  let del: number | null = null;
  const wrap = (text: string) => {
    if (!text) return "";
    let s = text;
    if (del !== null) {
      const r = revisions[del];
      s = `<del data-rev="${del}" data-author="${escapeAttr(r?.author ?? "")}" data-date="${escapeAttr(r?.date ?? "")}">${s}</del>`;
    } else if (ins !== null) {
      const r = revisions[ins];
      s = `<ins data-rev="${ins}" data-author="${escapeAttr(r?.author ?? "")}" data-date="${escapeAttr(r?.date ?? "")}">${s}</ins>`;
    }
    if (openComments.length) s = `<span data-comment-ids="${openComments.join(",")}">${s}</span>`;
    return s;
  };
  let out = "";
  for (const tok of html.split(/(<[^>]+>)/)) {
    if (!tok) continue;
    if (tok.startsWith("<")) {
      // Ảnh nằm trong w:del/w:ins → giữ là ảnh có thay đổi theo dõi (không lặng lẽ chấp nhận).
      const r = del !== null ? revisions[del] : ins !== null ? revisions[ins] : undefined;
      if (r && /^<img\b/i.test(tok)) {
        const kind = del !== null ? "del" : "ins";
        out += tok.replace(/^<img\b/i, `<img data-tracked-${kind}="${escapeAttr(r.author || "Không rõ")}" data-tracked-date="${escapeAttr(r.date)}"`);
      } else out += tok;
      continue;
    }
    let last = 0;
    for (const m of tok.matchAll(MARK_RE)) {
      out += wrap(tok.slice(last, m.index));
      last = (m.index ?? 0) + m[0].length;
      const n = Number(m[2]);
      switch (m[1]) {
        case "CS":
          if (!openComments.includes(n)) openComments.push(n);
          break;
        case "CE": {
          const i = openComments.indexOf(n);
          if (i >= 0) openComments.splice(i, 1);
          break;
        }
        case "IS":
          ins = n;
          break;
        case "IE":
          ins = null;
          break;
        case "DS":
          del = n;
          break;
        case "DE":
          del = null;
          break;
      }
    }
    out += wrap(tok.slice(last));
  }
  // Đoạn văn chỉ còn ký hiệu (đã bị thay bằng rỗng) → giữ <p></p> hợp lệ.
  return out;
}

/** Bỏ mọi ký hiệu còn sót (ví dụ trong văn bản thô). */
export function stripMarkers(s: string): string {
  return s.replace(MARK_RE, "");
}

/* ------------------------------------------------------------------ */
/*                    Chấp nhận / từ chối trên HTML                    */
/* ------------------------------------------------------------------ */

/**
 * Chấp nhận hoặc từ chối thay đổi trên HTML (dùng cho xuất "bản sạch" và kiểm thử).
 * `which` = "all" hoặc một data-rev cụ thể.
 */
export function resolveRevisions(html: string, action: "accept" | "reject", which: "all" | string = "all"): string {
  const sel = (attrs: string) => which === "all" || attrOf(attrs, "data-rev") === which;
  // ins/del không lồng nhau; xử lý theo cặp thẻ.
  return html
    .replace(/<ins\b([^>]*)>([\s\S]*?)<\/ins>/g, (m, a: string, inner: string) => (sel(a) ? (action === "accept" ? inner : "") : m))
    .replace(/<del\b([^>]*)>([\s\S]*?)<\/del>/g, (m, a: string, inner: string) => (sel(a) ? (action === "accept" ? "" : inner) : m));
}
