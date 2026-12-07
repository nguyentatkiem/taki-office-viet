import katex from "katex";
import type MarkdownIt from "markdown-it";

/**
 * Công thức toán (MD-04): $…$ nội dòng, $$…$$ khối, khối ```math. Render bằng KaTeX ra HTML (không MathML vì bộ lọc
 * HTML bỏ MathML để chống tấn công phân tích lệch). Lỗi từng khối hiển thị tại chỗ, không làm hỏng cả tài liệu.
 * Cần CSS KaTeX (kèm phông) để hiển thị đúng — renderer cung cấp; CLI xuất HTML không kèm phông (giới hạn).
 */
const OPTS = { output: "html" as const, throwOnError: true, strict: "ignore" as const, trust: false, maxExpand: 500, maxSize: 50 };

function esc(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

export function renderMath(tex: string, display: boolean): string {
  try {
    const html = katex.renderToString(tex, { ...OPTS, displayMode: display });
    const label = esc(tex.trim());
    return display ? `<div class="math math-display" role="img" aria-label="${label}">${html}</div>` : `<span class="math math-inline" role="img" aria-label="${label}">${html}</span>`;
  } catch (e) {
    const msg = esc(String((e as Error)?.message ?? e).replace(/^KaTeX parse error:\s*/, ""));
    const tag = display ? "div" : "span";
    return `<${tag} class="math-error" title="Lỗi công thức: ${msg}">${display ? "Lỗi công thức: " + msg + "<br>" : ""}<code>${esc(tex)}</code></${tag}>`;
  }
}

/** Plugin markdown-it: $…$, $$…$$, ```math. Không xem "$5 và $10" là công thức (đòi không có khoảng trắng sát dấu $). */
export function mathPlugin(md: MarkdownIt) {
  md.inline.ruler.after("escape", "math_inline", (state, silent) => {
    const src = state.src;
    const start = state.pos;
    if (src[start] !== "$" || src[start + 1] === "$") return false;
    const next = src[start + 1];
    if (!next || /\s/.test(next)) return false;
    let end = start + 1;
    while ((end = src.indexOf("$", end)) !== -1) {
      if (src[end - 1] === "\\") {
        end++;
        continue;
      }
      break;
    }
    if (end === -1 || end === start + 1) return false;
    if (/\s/.test(src[end - 1]) || /\d/.test(src[end + 1] ?? "")) return false;
    if (!silent) {
      const t = state.push("math_inline", "math", 0);
      t.content = src.slice(start + 1, end);
      t.markup = "$";
    }
    state.pos = end + 1;
    return true;
  });
  md.block.ruler.after("blockquote", "math_block", (state, startLine, endLine, silent) => {
    const pos = state.bMarks[startLine] + state.tShift[startLine];
    const max = state.eMarks[startLine];
    if (state.src.slice(pos, pos + 2) !== "$$") return false;
    const firstLine = state.src.slice(pos + 2, max);
    let content = "";
    let line = startLine;
    if (firstLine.trim().endsWith("$$") && firstLine.trim().length > 2) {
      content = firstLine.trim().slice(0, -2);
    } else {
      const parts = [firstLine];
      let found = false;
      for (line = startLine + 1; line < endLine; line++) {
        const s = state.src.slice(state.bMarks[line] + state.tShift[line], state.eMarks[line]);
        if (s.trim().endsWith("$$")) {
          parts.push(s.trim().slice(0, -2));
          found = true;
          break;
        }
        parts.push(s);
      }
      if (!found) return false;
      content = parts.join("\n");
    }
    if (silent) return true;
    const t = state.push("math_block", "math", 0);
    t.block = true;
    t.content = content;
    t.map = [startLine, line + 1];
    t.markup = "$$";
    state.line = line + 1;
    return true;
  }, { alt: ["paragraph", "reference", "blockquote", "list"] });
  // env.plainMath: xuất mã TeX dạng <code> (Word không hiển thị HTML của KaTeX).
  // env.docxMath: ô công thức chèn mới (`new:eq:`) — bộ ghi DOCX dựng OMML (phương trình Word thật) từ LaTeX,
  // không dựng được thì ghi mã TeX (data-label) như plainMath.
  const eq = (tex: string) => `<span data-tk-opaque="new:eq:md" data-tk-src="${esc(tex.trim())}" data-label="${esc(tex.trim())}"></span>`;
  md.renderer.rules.math_inline = (toks, i, _o, env) =>
    env?.docxMath ? eq(toks[i].content) : env?.plainMath ? `<code>${esc(toks[i].content)}</code>` : renderMath(toks[i].content, false);
  md.renderer.rules.math_block = (toks, i, _o, env) =>
    env?.docxMath ? `<p>${eq(toks[i].content)}</p>\n` : env?.plainMath ? `<p><code>${esc(toks[i].content)}</code></p>\n` : renderMath(toks[i].content, true) + "\n";
  const fence = md.renderer.rules.fence!.bind(md.renderer.rules);
  md.renderer.rules.fence = (toks, i, opts, env, self) => {
    const t = toks[i];
    const lang = t.info.trim().split(/\s+/)[0].toLowerCase();
    if (lang === "math" || lang === "latex" || lang === "katex")
      return env?.docxMath ? `<p>${eq(t.content)}</p>\n` : env?.plainMath ? `<pre><code>${esc(t.content)}</code></pre>\n` : renderMath(t.content, true) + "\n";
    if (lang === "mermaid") {
      if (env?.plainMath) return `<pre><code>${esc(t.content)}</code></pre>\n`;
      // Chỗ giữ: renderer chính dựng SVG bằng Mermaid rồi thay vào (preview sandbox không chạy script).
      const line = t.map ? ` data-line="${t.map[0]}"` : "";
      return `<div class="mermaid-block"${line} data-mermaid="${encodeURIComponent(t.content)}"><pre class="mermaid-src"><code>${esc(t.content)}</code></pre></div>\n`;
    }
    return fence(toks, i, opts, env, self);
  };
}

/** Lấy mã các khối Mermaid trong HTML đã render (theo thứ tự). */
export function mermaidBlocks(html: string): string[] {
  return [...html.matchAll(/<div class="mermaid-block"[^>]*data-mermaid="([^"]*)"/g)].map((m) => decodeURIComponent(m[1]));
}

/**
 * Gỡ cấu hình nhúng của Mermaid có thể chèn CSS tùy ý vào tệp xuất: chỉ thị `%%{…}%%` chứa themeCSS/fontFamily/
 * themeVariables (hoặc escape \\u/\\x để giấu khóa) và các khóa đó trong frontmatter `config:`. Chỉ thị khác (theme, wrap…) được giữ.
 */
export function stripMermaidConfig(code: string): string {
  let out = code.replace(/%%\{[\s\S]*?\}%%/g, (m) => (/themecss|fontfamily|themevariables|\\u|\\x/i.test(m) ? "" : m));
  const fm = /^(\s*---\r?\n)([\s\S]*?)(\r?\n---\s*(?:\r?\n|$))/.exec(out);
  if (fm) {
    // Bỏ khóa nguy hiểm cùng các dòng con thụt sâu hơn (giá trị nhiều dòng của YAML).
    const lines = fm[2].split(/\r?\n/);
    const kept: string[] = [];
    let dropIndent = -1;
    for (const line of lines) {
      const ind = /^\s*/.exec(line)![0].length;
      if (dropIndent >= 0 && (line.trim() === "" || ind > dropIndent)) continue;
      dropIndent = -1;
      if (/^\s*['"]?(themeCSS|fontFamily|themeVariables)['"]?\s*:/i.test(line)) {
        dropIndent = ind;
        continue;
      }
      kept.push(line);
    }
    out = fm[1] + kept.join("\n") + fm[3] + out.slice(fm[0].length);
  }
  // Chỉ thị bị cắt lệch (chuỗi chứa "}%%"): còn sót khóa nguy hiểm → bỏ mọi dòng có "%%".
  if (/themecss|fontfamily|themevariables/i.test(out)) out = out.split(/\r?\n/).filter((l) => !l.includes("%%")).join("\n");
  return out;
}

/** Thay khối Mermaid thứ i bằng SVG (đã làm sạch) hoặc thông báo lỗi riêng cho khối đó. */
export function replaceMermaidBlocks(html: string, results: ({ svg: string } | { error: string })[]): string {
  let i = 0;
  return html.replace(/<div class="mermaid-block"([^>]*)data-mermaid="[^"]*"><pre class="mermaid-src"><code>([\s\S]*?)<\/code><\/pre><\/div>/g, (m, attrs: string, code: string) => {
    const r = results[i++];
    if (!r) return m;
    if ("svg" in r) return `<div class="mermaid-block"${attrs}role="img" aria-label="Sơ đồ Mermaid">${r.svg}</div>`;
    return `<div class="mermaid-block mermaid-error"${attrs}><p>Lỗi sơ đồ Mermaid: ${esc(r.error)}</p><pre><code>${code}</code></pre></div>`;
  });
}

export function hasMath(md: string): boolean {
  return /\$\$|```(math|latex|katex)\b|(^|[^\\$\w])\$[^\s$][^$\n]*[^\s\\]\$(?!\d)/m.test(md);
}

