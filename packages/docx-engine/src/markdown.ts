import { parse, NodeType, type HTMLElement, type Node } from "node-html-parser";

function isEl(n: Node): n is HTMLElement {
  return n.nodeType === NodeType.ELEMENT_NODE;
}
function tag(n: Node): string {
  return isEl(n) ? (n.rawTagName || "").toLowerCase() : "";
}
function text(n: Node): string {
  return (n as unknown as { text: string }).text ?? n.rawText;
}

function escapeMd(s: string): string {
  return s.replace(/([\\`*_[\]<>|])/g, "\\$1").replace(/^(#{1,6} |\d+\. |[-+] )/, "\\$1");
}

function inline(nodes: Node[]): string {
  let out = "";
  for (const n of nodes) {
    if (n.nodeType === NodeType.TEXT_NODE) {
      out += escapeMd(text(n).replace(/\s+/g, " "));
      continue;
    }
    if (!isEl(n)) continue;
    const t = tag(n);
    const inner = () => inline(n.childNodes);
    const wrap = (m: string) => {
      const s = inner();
      if (!s.trim()) return s;
      const lead = s.match(/^\s*/)![0];
      const trail = s.match(/\s*$/)![0];
      return `${lead}${m}${s.trim()}${m}${trail}`;
    };
    switch (t) {
      case "strong":
      case "b":
        out += wrap("**");
        break;
      case "em":
      case "i":
        out += wrap("*");
        break;
      case "s":
      case "strike":
      case "del":
        out += wrap("~~");
        break;
      case "code":
        out += "`" + text(n).replace(/`/g, "\\`") + "`";
        break;
      case "br":
        out += "  \n";
        break;
      case "a": {
        const href = n.getAttribute("href") ?? "";
        out += href ? `[${inner()}](${href.replace(/\)/g, "%29")})` : inner();
        break;
      }
      case "img": {
        const src = n.getAttribute("src") ?? "";
        out += `![${(n.getAttribute("alt") ?? "").replace(/[[\]]/g, "")}](${src})`;
        break;
      }
      default:
        out += inner();
    }
  }
  return out;
}

function cellText(td: HTMLElement): string {
  return inline(td.childNodes.flatMap((c) => (isEl(c) && tag(c) === "p" ? [...c.childNodes] : [c])))
    .replace(/\|/g, "\\|")
    .replace(/\n+/g, " ")
    .trim();
}

function table(el: HTMLElement): string {
  const rows = el.querySelectorAll("tr");
  if (!rows.length) return "";
  const grid = rows.map((r) => r.childNodes.filter((c): c is HTMLElement => isEl(c) && (tag(c) === "td" || tag(c) === "th")).map(cellText));
  const cols = Math.max(...grid.map((r) => r.length));
  const pad = (r: string[]) => [...r, ...Array(cols - r.length).fill("")];
  const lines = [`| ${pad(grid[0]).join(" | ")} |`, `| ${Array(cols).fill("---").join(" | ")} |`];
  for (const r of grid.slice(1)) lines.push(`| ${pad(r).join(" | ")} |`);
  return lines.join("\n");
}

function list(el: HTMLElement, depth: number): string {
  const ordered = tag(el) === "ol";
  let i = Number(el.getAttribute("start") ?? 1) || 1;
  const lines: string[] = [];
  for (const li of el.childNodes) {
    if (!isEl(li) || tag(li) !== "li") continue;
    const marker = ordered ? `${i++}. ` : "- ";
    const checked = li.getAttribute("data-checked");
    const task = checked === "true" ? "[x] " : checked === "false" ? "[ ] " : "";
    const indent = "  ".repeat(depth);
    const parts: string[] = [];
    const nested: string[] = [];
    const visit = (nodes: Node[]) => {
      for (const c of nodes) {
        const t = tag(c);
        if (t === "ul" || t === "ol") nested.push(list(c as HTMLElement, depth + 1));
        else if (t === "label") continue;
        else if (t === "p" || t === "div") visit((c as HTMLElement).childNodes);
        else parts.push(inline([c]));
      }
    };
    visit(li.childNodes);
    lines.push(`${indent}${marker}${task}${parts.join("").trim()}`);
    lines.push(...nested);
  }
  return lines.join("\n");
}

function blocks(nodes: Node[]): string[] {
  const out: string[] = [];
  let buf: Node[] = [];
  const flush = () => {
    const s = inline(buf).trim();
    if (s) out.push(s);
    buf = [];
  };
  for (const n of nodes) {
    const t = tag(n);
    if (!t || ["strong", "b", "em", "i", "a", "span", "code", "img", "br", "u", "s", "mark", "sub", "sup"].includes(t)) {
      buf.push(n);
      continue;
    }
    flush();
    const el = n as HTMLElement;
    const h = /^h([1-6])$/.exec(t);
    if (h) out.push(`${"#".repeat(Number(h[1]))} ${inline(el.childNodes).trim()}`);
    else if (t === "p") {
      const cls = el.getAttribute("class") ?? "";
      const s = inline(el.childNodes).trim();
      if (s) out.push(cls.includes("title") || el.getAttribute("data-style") === "Title" ? `# ${s}` : s);
    } else if (t === "ul" || t === "ol") out.push(list(el, 0));
    else if (t === "table") out.push(table(el));
    else if (t === "pre") out.push("```\n" + text(el).replace(/\n$/, "") + "\n```");
    else if (t === "blockquote") out.push(blocks(el.childNodes).join("\n\n").split("\n").map((l) => `> ${l}`.trimEnd()).join("\n"));
    else if (t === "hr") out.push("---");
    else if (t === "script" || t === "style" || t === "head") continue;
    else out.push(...blocks(el.childNodes));
  }
  flush();
  return out;
}

/** HTML → Markdown (GFM) đơn giản: đề mục, danh sách, nhấn mạnh, bảng, liên kết, ảnh, code. */
export function htmlToMarkdown(html: string): string {
  const root = parse(html, { comment: false, blockTextElements: { script: false, style: false } });
  const body = root.querySelector("body") ?? root;
  return blocks(body.childNodes).filter((b) => b.trim()).join("\n\n") + "\n";
}
