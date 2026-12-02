/** Pretty-printer HTML đơn giản: mỗi thẻ khối một dòng, thụt lề 2 dấu cách. Giữ nguyên pre/script/style/textarea. */
const BLOCK = new Set("html head body div section article header footer nav main aside p h1 h2 h3 h4 h5 h6 ul ol li table thead tbody tfoot tr td th form fieldset figure figcaption blockquote title meta link style script pre br hr dl dt dd select option textarea".split(" "));
const VOID = new Set("area base br col embed hr img input link meta source track wbr".split(" "));
const RAW = new Set(["pre", "script", "style", "textarea"]);

export function formatHtml(src: string): string {
  const tokens = src.match(/<!--[\s\S]*?-->|<!doctype[^>]*>|<\/?[a-zA-Z][^>]*>|[^<]+/gi) ?? [];
  const out: string[] = [];
  let depth = 0;
  let inline = "";
  const flush = () => {
    const t = inline.replace(/\s+/g, " ").trim();
    if (t) out.push("  ".repeat(depth) + t);
    inline = "";
  };
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    const m = /^<(\/)?([a-zA-Z][\w-]*)/.exec(tok);
    if (!m) {
      if (/^<!/.test(tok)) {
        flush();
        out.push("  ".repeat(depth) + tok.trim());
      } else inline += tok;
      continue;
    }
    const closing = !!m[1];
    const name = m[2].toLowerCase();
    if (!BLOCK.has(name)) {
      inline += tok;
      continue;
    }
    if (RAW.has(name) && !closing) {
      flush();
      let raw = tok;
      while (i + 1 < tokens.length && !new RegExp(`^</${name}`, "i").test(tokens[i + 1])) raw += tokens[++i];
      if (i + 1 < tokens.length) raw += tokens[++i];
      out.push("  ".repeat(depth) + raw.trim());
      continue;
    }
    flush();
    if (closing) {
      depth = Math.max(0, depth - 1);
      out.push("  ".repeat(depth) + tok);
    } else {
      out.push("  ".repeat(depth) + tok);
      if (!VOID.has(name) && !tok.endsWith("/>")) depth++;
    }
  }
  flush();
  // Gộp <p>text</p> ngắn trên một dòng.
  const joined: string[] = [];
  for (let i = 0; i < out.length; i++) {
    const a = out[i], b = out[i + 1], c = out[i + 2];
    const open = /^\s*<([a-z0-9]+)[^>]*>$/i.exec(a ?? "");
    if (open && b && c && !/^\s*</.test(b) && new RegExp(`^\\s*</${open[1]}>$`, "i").test(c) && (a.trim().length + b.trim().length + c.trim().length) < 110) {
      joined.push(a + b.trim() + c.trim());
      i += 2;
    } else joined.push(a);
  }
  return joined.join("\n") + "\n";
}
