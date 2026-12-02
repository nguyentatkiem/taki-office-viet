import { PLACEHOLDER_RE } from "./fields";
import { escapeXml, unescapeXml, type XEl, type XNode } from "./xml";

/** Văn bản (đã unescape) của một phần tử w:t / a:t / t. */
export function textNodeValue(t: XEl): string {
  return t.children.map((c) => (c.type === "text" ? unescapeXml(c.raw) : c.type === "raw" && c.raw.startsWith("<![CDATA[") ? c.raw.slice(9, -3) : "")).join("");
}

export function setTextNodeValue(t: XEl, value: string, preserveAttr = "xml:space") {
  t.children = value ? [{ type: "text", raw: escapeXml(value) }] : [];
  t.selfClosing = value ? undefined : false;
  if (preserveAttr && (/^\s|\s$/.test(value) || value.includes("  "))) {
    const i = t.attrs.findIndex(([k]) => k === preserveAttr);
    if (i < 0) t.attrs.push([preserveAttr, "preserve"]);
  }
}

/**
 * Thay placeholder trong một dãy text node của cùng đoạn (Word có thể tách "{{company.name}}" thành nhiều run).
 * Giá trị đặt vào text node chứa ký tự đầu của placeholder (giữ định dạng run đầu); phần còn lại của
 * placeholder ở các node sau bị cắt bỏ. Không gộp run khi không cần.
 * Trả về số placeholder đã thay.
 */
export function replaceInTextNodes(nodes: XEl[], resolve: (key: string) => string | undefined, onValue?: (node: XEl, text: string) => void): number {
  if (!nodes.length) return 0;
  const texts = nodes.map(textNodeValue);
  const full = texts.join("");
  if (!full.includes("{{")) return 0;
  const matches = [...full.matchAll(PLACEHOLDER_RE)];
  let count = 0;
  for (let mi = matches.length - 1; mi >= 0; mi--) {
    const m = matches[mi];
    const value = resolve(m[1]);
    if (value === undefined) continue;
    const start = m.index!;
    const end = start + m[0].length;
    // Vị trí bắt đầu của từng node theo texts hiện tại (đã cập nhật cho các match bên phải — không ảnh hưởng bên trái).
    let acc = 0;
    let si = -1,
      sOff = 0,
      ei = -1,
      eOff = 0;
    for (let i = 0; i < texts.length; i++) {
      const len = texts[i].length;
      if (si < 0 && start < acc + len) {
        si = i;
        sOff = start - acc;
      }
      if (end <= acc + len) {
        ei = i;
        eOff = end - acc;
        break;
      }
      acc += len;
    }
    if (si < 0 || ei < 0) continue;
    if (si === ei) {
      texts[si] = texts[si].slice(0, sOff) + value + texts[si].slice(eOff);
    } else {
      texts[si] = texts[si].slice(0, sOff) + value;
      for (let k = si + 1; k < ei; k++) texts[k] = "";
      texts[ei] = texts[ei].slice(eOff);
    }
    count++;
  }
  if (!count) return 0;
  nodes.forEach((n, i) => {
    if (onValue) onValue(n, texts[i]);
    else setTextNodeValue(n, texts[i]);
  });
  return count;
}

/** Thu thập phần tử `name` thuộc đoạn này, không đi vào đoạn lồng (ví dụ textbox trong đoạn). */
export function collectOwn(node: XEl, name: string, paraName: string, out: XEl[] = []): XEl[] {
  for (const c of node.children) {
    if (c.type !== "el") continue;
    if (c.name === name) out.push(c);
    else if (c.name === paraName) continue; // đoạn lồng được xử lý riêng
    else collectOwn(c, name, paraName, out);
  }
  return out;
}

/** Duyệt cây có kèm cha. */
export function walk(node: XEl, fn: (n: XEl, parent: XEl | null) => void | false, parent: XEl | null = null) {
  if (fn(node, parent) === false) return;
  for (const c of node.children as XNode[]) if (c.type === "el") walk(c, fn, node);
}
