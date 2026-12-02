/** Pretty-printer HTML đơn giản: mỗi thẻ khối một dòng, thụt lề 2 dấu cách. Giữ nguyên pre/script/style/textarea. */
const BLOCK = new Set("html head body div section article header footer nav main aside p h1 h2 h3 h4 h5 h6 ul ol li table thead tbody tfoot tr td th form fieldset figure figcaption blockquote title meta link style script pre br hr dl dt dd select option textarea".split(" "));
const VOID = new Set("area base br col embed hr img input link meta source track wbr".split(" "));
const RAW = new Set(["pre", "script", "style", "textarea"]);

/**
 * Tách token không làm mất ký tự: ghép lại các token luôn bằng đúng chuỗi nguồn.
 * Dấu `<` không mở thẻ (ví dụ `a < b`) là văn bản; `>` trong giá trị thuộc tính có ngoặc được tôn trọng;
 * nội dung script/style/textarea/pre lấy nguyên đến thẻ đóng tương ứng.
 */
export function tokenizeHtml(src: string): string[] {
  const out: string[] = [];
  let i = 0;
  let text = "";
  const pushText = () => {
    if (text) out.push(text);
    text = "";
  };
  while (i < src.length) {
    if (src[i] !== "<") {
      text += src[i++];
      continue;
    }
    if (src.startsWith("<!--", i)) {
      const end = src.indexOf("-->", i + 4);
      const j = end < 0 ? src.length : end + 3;
      pushText();
      out.push(src.slice(i, j));
      i = j;
      continue;
    }
    if (/^<![a-z]/i.test(src.slice(i, i + 3))) {
      const end = src.indexOf(">", i);
      const j = end < 0 ? src.length : end + 1;
      pushText();
      out.push(src.slice(i, j));
      i = j;
      continue;
    }
    const m = /^<(\/)?([a-zA-Z][\w:-]*)/.exec(src.slice(i, i + 64));
    if (!m) {
      text += src[i++]; // `<` đơn lẻ là văn bản
      continue;
    }
    // quét tới `>` ngoài dấu ngoặc
    let j = i + m[0].length;
    let quote = "";
    while (j < src.length) {
      const ch = src[j];
      if (quote) {
        if (ch === quote) quote = "";
      } else if (ch === '"' || ch === "'") quote = ch;
      else if (ch === ">") break;
      j++;
    }
    if (j >= src.length) {
      text += src.slice(i); // thẻ không đóng: giữ nguyên như văn bản
      i = src.length;
      break;
    }
    pushText();
    out.push(src.slice(i, j + 1));
    i = j + 1;
    const name = m[2].toLowerCase();
    if (!m[1] && RAW.has(name) && !src.slice(i - 2, i).startsWith("/")) {
      const re = new RegExp(`</${name}\\s*>`, "i");
      const rest = src.slice(i);
      const k = rest.search(re);
      const body = k < 0 ? rest : rest.slice(0, k);
      if (body) out.push(body);
      i += body.length;
    }
  }
  pushText();
  return out;
}

export function formatHtml(src: string): string {
  const tokens = tokenizeHtml(src);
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
      while (i + 1 < tokens.length && !new RegExp(`^</${name}\\s*>$`, "i").test(tokens[i + 1])) raw += tokens[++i];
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
