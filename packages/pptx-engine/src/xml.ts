/**
 * Parser/serializer XML tối giản, không phụ thuộc DOM, giữ nguyên dạng thô của text và attribute
 * để vòng lưu không làm đổi các phần không bị sửa.
 */
export interface XEl {
  type: "el";
  name: string;
  /** Thứ tự attribute được giữ; giá trị ở dạng đã escape như trong tệp. */
  attrs: [string, string][];
  children: XNode[];
  selfClosing?: boolean;
}
export interface XText {
  type: "text";
  /** Dạng thô (đã escape). */
  raw: string;
}
export interface XRaw {
  type: "raw";
  raw: string;
}
export type XNode = XEl | XText | XRaw;

export interface XDoc {
  prolog: string;
  root: XEl;
  epilog: string;
}

/** Ký tự không hợp lệ trong XML 1.0 (trừ tab, LF, CR) — bị loại khi ghi để tệp luôn mở được. */
export const INVALID_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;

export function escapeXml(s: string): string {
  return s.replace(INVALID_XML_CHARS, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

export function unescapeXml(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e: string) => {
    if (e[0] === "#") return String.fromCodePoint(e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return ({ amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" } as Record<string, string>)[e];
  });
}

export function parseXml(src: string): XDoc {
  let i = 0;
  const n = src.length;
  let prolog = "";
  // BOM
  if (src.charCodeAt(0) === 0xfeff) {
    prolog += "﻿";
    i = 1;
  }
  // prolog: declarations, comments, whitespace
  while (i < n) {
    if (src.startsWith("<?", i)) {
      const e = src.indexOf("?>", i);
      prolog += src.slice(i, e + 2);
      i = e + 2;
    } else if (src.startsWith("<!--", i)) {
      const e = src.indexOf("-->", i);
      prolog += src.slice(i, e + 3);
      i = e + 3;
    } else if (src.startsWith("<!", i)) {
      const e = src.indexOf(">", i);
      prolog += src.slice(i, e + 1);
      i = e + 1;
    } else if (/\s/.test(src[i])) {
      prolog += src[i++];
    } else break;
  }
  const stack: XEl[] = [];
  let root: XEl | null = null;
  while (i < n) {
    if (src[i] === "<") {
      if (src.startsWith("<!--", i)) {
        const e = src.indexOf("-->", i);
        push({ type: "raw", raw: src.slice(i, e + 3) });
        i = e + 3;
      } else if (src.startsWith("<![CDATA[", i)) {
        const e = src.indexOf("]]>", i);
        push({ type: "raw", raw: src.slice(i, e + 3) });
        i = e + 3;
      } else if (src.startsWith("<?", i)) {
        const e = src.indexOf("?>", i);
        push({ type: "raw", raw: src.slice(i, e + 2) });
        i = e + 2;
      } else if (src[i + 1] === "/") {
        const e = src.indexOf(">", i);
        stack.pop();
        i = e + 1;
        if (!stack.length) break;
      } else {
        // start tag
        let j = i + 1;
        while (j < n && !/[\s/>]/.test(src[j])) j++;
        const name = src.slice(i + 1, j);
        const attrs: [string, string][] = [];
        let selfClosing = false;
        while (j < n) {
          while (/\s/.test(src[j])) j++;
          if (src[j] === "/") {
            selfClosing = true;
            j = src.indexOf(">", j) + 1;
            break;
          }
          if (src[j] === ">") {
            j++;
            break;
          }
          let k = j;
          while (k < n && src[k] !== "=" && !/[\s/>]/.test(src[k])) k++;
          const an = src.slice(j, k);
          while (/\s/.test(src[k])) k++;
          if (src[k] === "=") {
            k++;
            while (/\s/.test(src[k])) k++;
            const q = src[k];
            const end = src.indexOf(q, k + 1);
            attrs.push([an, src.slice(k + 1, end)]);
            j = end + 1;
          } else {
            attrs.push([an, ""]);
            j = k;
          }
        }
        const el: XEl = { type: "el", name, attrs, children: [] };
        if (selfClosing) el.selfClosing = true;
        if (stack.length) stack[stack.length - 1].children.push(el);
        else root = el;
        if (!selfClosing) stack.push(el);
        else if (!stack.length) {
          i = j;
          break;
        }
        i = j;
      }
    } else {
      const e = src.indexOf("<", i);
      const end = e < 0 ? n : e;
      push({ type: "text", raw: src.slice(i, end) });
      i = end;
    }
  }
  if (!root) throw new Error("XML không có phần tử gốc");
  return { prolog, root, epilog: src.slice(i) };

  function push(node: XNode) {
    if (stack.length) stack[stack.length - 1].children.push(node);
  }
}

export function serializeNode(node: XNode): string {
  if (node.type === "text" || node.type === "raw") return node.raw;
  const a = node.attrs.map(([k, v]) => ` ${k}="${v}"`).join("");
  if (!node.children.length && node.selfClosing !== false) return `<${node.name}${a}/>`;
  return `<${node.name}${a}>${node.children.map(serializeNode).join("")}</${node.name}>`;
}

export function serializeXml(doc: XDoc): string {
  return doc.prolog + serializeNode(doc.root) + doc.epilog;
}

// ---------- helpers ----------
export function els(node: XEl | undefined | null): XEl[] {
  return node ? (node.children.filter((c) => c.type === "el") as XEl[]) : [];
}
export function child(node: XEl | undefined | null, name: string): XEl | undefined {
  return node ? (node.children.find((c) => c.type === "el" && c.name === name) as XEl | undefined) : undefined;
}
export function childrenNamed(node: XEl | undefined | null, name: string): XEl[] {
  return els(node).filter((c) => c.name === name);
}
export function path(node: XEl | undefined | null, ...names: string[]): XEl | undefined {
  let cur = node ?? undefined;
  for (const nm of names) {
    cur = child(cur, nm);
    if (!cur) return undefined;
  }
  return cur;
}
/** Giá trị attribute đã unescape. */
export function attr(node: XEl | undefined | null, name: string): string | undefined {
  const a = node?.attrs.find(([k]) => k === name);
  return a ? unescapeXml(a[1]) : undefined;
}
export function setAttr(node: XEl, name: string, value: string | number | undefined | null) {
  const idx = node.attrs.findIndex(([k]) => k === name);
  if (value === undefined || value === null) {
    if (idx >= 0) node.attrs.splice(idx, 1);
    return;
  }
  const v = escapeXml(String(value));
  if (idx >= 0) node.attrs[idx][1] = v;
  else node.attrs.push([name, v]);
}
export function el(name: string, attrs: Record<string, string | number | undefined> = {}, children: XNode[] = []): XEl {
  const a: [string, string][] = [];
  for (const [k, v] of Object.entries(attrs)) if (v !== undefined) a.push([k, escapeXml(String(v))]);
  return { type: "el", name, attrs: a, children };
}
export function text(s: string): XText {
  return { type: "text", raw: escapeXml(s) };
}
export function textOf(node: XEl | undefined): string {
  if (!node) return "";
  return node.children.map((c) => (c.type === "text" ? unescapeXml(c.raw) : c.type === "el" ? textOf(c) : "")).join("");
}
/** Tìm sâu phần tử đầu tiên theo tên. */
export function find(node: XEl | undefined, name: string): XEl | undefined {
  if (!node) return undefined;
  for (const c of els(node)) {
    if (c.name === name) return c;
    const f = find(c, name);
    if (f) return f;
  }
  return undefined;
}
export function findAll(node: XEl | undefined, name: string, out: XEl[] = []): XEl[] {
  if (!node) return out;
  for (const c of els(node)) {
    if (c.name === name) out.push(c);
    findAll(c, name, out);
  }
  return out;
}
export function clone<T extends XNode>(n: T): T {
  return JSON.parse(JSON.stringify(n));
}
export function insertAt(parent: XEl, index: number, node: XNode) {
  parent.children.splice(index, 0, node);
}
export function removeChild(parent: XEl, node: XNode) {
  const i = parent.children.indexOf(node);
  if (i >= 0) parent.children.splice(i, 1);
}
