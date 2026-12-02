import type { Para, Run, Shape } from "@taki/pptx-engine";
import { escapeHtml } from "@taki/ui";

/** Chuyển đoạn → HTML cho vùng contentEditable; mỗi run mang data-run (JSON thuộc tính). */
export function paragraphsToHtml(shape: Shape): string {
  const paras = shape.paragraphs?.length ? shape.paragraphs : [{ runs: [] } as Para];
  return paras
    .map((p) => {
      const { runs, ...pp } = p;
      const inner = !runs.some((r) => r.text) ? "" : runs
        .map((r) => {
          if (r.text === "\n") {
            const { text: _n, ...bp } = r;
            return `<br data-run="${escapeHtml(JSON.stringify(bp))}">`;
          }
          const { text, ...props } = r;
          const css = runCss(r, shape);
          return `<span data-run="${escapeHtml(JSON.stringify(props))}" data-css="${escapeHtml(css)}" style="${css}">${escapeHtml(text)}</span>`;
        })
        .join("");
      // Đoạn trống: giữ nguyên runs gốc (thuộc tính cỡ/màu của ô trống) để mở/đóng không làm đổi dữ liệu.
      const emptyRuns = inner ? "" : ` data-runs="${escapeHtml(JSON.stringify(runs))}"`;
      return `<div data-para="${escapeHtml(JSON.stringify(pp))}"${emptyRuns} style="text-align:${alignCss(p.align)};${runCss(runs[0] ?? shape.paragraphs?.[0]?.runs[0] ?? { text: "" }, shape)}">${inner || "<br>"}</div>`;
    })
    .join("");
}

function alignCss(a: Para["align"]) {
  return a === "ctr" ? "center" : a === "r" ? "right" : a === "just" ? "justify" : "left";
}

function runCss(r: Run, s: Shape): string {
  const css: string[] = [`font-size:${((r.sz ?? s.defaultSz ?? 18) * 96) / 72}px`];
  if (r.b) css.push("font-weight:700");
  if (r.i) css.push("font-style:italic");
  const deco = [r.u ? "underline" : "", r.strike ? "line-through" : ""].filter(Boolean).join(" ");
  if (deco) css.push(`text-decoration:${deco}`);
  css.push(`color:#${r.color ?? s.defaultColor ?? "000000"}`);
  if (r.font) css.push(`font-family:'${r.font.replace(/['"]/g, "")}'`);
  if (r.highlight) css.push(`background-color:#${r.highlight}`);
  return css.join(";");
}

function rgbToHex(c: string): string | undefined {
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(c);
  if (m) return [m[1], m[2], m[3]].map((x) => Number(x).toString(16).padStart(2, "0")).join("").toUpperCase();
  if (/^#[0-9a-f]{6}$/i.test(c)) return c.slice(1).toUpperCase();
  return undefined;
}

/** Đọc lại DOM sau khi người dùng gõ → đoạn/run. Giữ thuộc tính run gốc qua data-run. */
export function domToParagraphs(root: HTMLElement, fallbackRun: Omit<Run, "text">): Para[] {
  const paras: Para[] = [];
  const blocks: { el: Node; para: Omit<Para, "runs"> }[] = [];
  let firstPara: Omit<Para, "runs"> = {};
  const firstEl = root.querySelector<HTMLElement>("[data-para]");
  try {
    if (firstEl?.dataset.para) firstPara = JSON.parse(firstEl.dataset.para);
  } catch {
    /* bỏ qua */
  }
  let loose: Node[] = [];
  const flushLoose = () => {
    if (!loose.length) return;
    const wrap = document.createElement("div");
    loose.forEach((n) => wrap.appendChild(n.cloneNode(true)));
    blocks.push({ el: wrap, para: firstPara });
    loose = [];
  };
  root.childNodes.forEach((n) => {
    if (n.nodeType === 1 && /^(DIV|P)$/.test((n as HTMLElement).tagName)) {
      flushLoose();
      const el = n as HTMLElement;
      let para: Omit<Para, "runs"> = firstPara;
      try {
        if (el.dataset.para) para = JSON.parse(el.dataset.para);
      } catch {
        /* bỏ qua */
      }
      const ta = el.style.textAlign;
      if (ta && ta !== alignCss(para.align)) para = { ...para, align: ta === "center" ? "ctr" : ta === "right" ? "r" : ta === "justify" ? "just" : "l" };
      blocks.push({ el, para });
    } else loose.push(n);
  });
  flushLoose();

  for (const b of blocks) {
    const runs: Run[] = [];
    const walk = (node: Node, props: Omit<Run, "text">) => {
      if (node.nodeType === 3) {
        const t = (node.textContent ?? "").replace(/​/g, "");
        if (t) runs.push({ ...props, text: t.replace(/ /g, " ") });
        return;
      }
      if (node.nodeType !== 1) return;
      const el = node as HTMLElement;
      if (el.tagName === "BR") {
        const isLast = !el.nextSibling && el.parentElement === b.el;
        let bp: Omit<Run, "text"> = props;
        try {
          if (el.dataset?.run) bp = JSON.parse(el.dataset.run);
        } catch {
          /* */
        }
        if (!isLast) runs.push({ text: "\n", ...bp });
        return;
      }
      // data-run là thuộc tính đầy đủ của run gốc — không trộn với run bao ngoài.
      let p: Omit<Run, "text"> = { ...props };
      let styleTouched = true;
      if (el.dataset?.run) {
        try {
          p = JSON.parse(el.dataset.run);
        } catch {
          p = { ...props };
        }
        // Style vẫn đúng như lúc phát ra → người dùng chưa đổi định dạng của span này.
        styleTouched = el.dataset.css !== undefined && normCss(el.getAttribute("style") ?? "") !== normCss(el.dataset.css);
      }
      const tag = el.tagName;
      if (tag === "B" || tag === "STRONG") p.b = true;
      if (tag === "I" || tag === "EM") p.i = true;
      if (tag === "U") p.u = true;
      if (tag === "S" || tag === "STRIKE" || tag === "DEL") p.strike = true;
      if (tag === "FONT") {
        const c = el.getAttribute("color");
        if (c) p.color = rgbToHex(c) ?? c.replace("#", "").toUpperCase();
      }
      const st = el.style;
      if (st && styleTouched) {
        const was = el.dataset?.css ? parseCssDecl(el.dataset.css) : {};
        if (st.fontWeight && st.fontWeight !== (was["font-weight"] ?? "")) p.b = st.fontWeight === "bold" || Number(st.fontWeight) >= 600;
        if (st.fontStyle && st.fontStyle !== (was["font-style"] ?? "")) p.i = st.fontStyle === "italic";
        const d = st.textDecorationLine || st.textDecoration;
        if (d && d !== (was["text-decoration"] ?? "")) {
          p.u = d.includes("underline");
          p.strike = d.includes("line-through");
        }
        if (st.color) {
          const hex = rgbToHex(st.color);
          const prev = was.color ? rgbToHex(was.color) : undefined;
          if (hex && hex !== prev) p.color = hex;
        }
      }
      el.childNodes.forEach((c) => walk(c, p));
    };
    b.el.childNodes.forEach((c) => walk(c, fallbackRun));
    // gộp run liền kề cùng thuộc tính
    const merged: Run[] = [];
    for (const r of runs) {
      const last = merged[merged.length - 1];
      if (last && r.text !== "\n" && last.text !== "\n" && sameProps(last, r)) last.text += r.text;
      else merged.push({ ...r });
    }
    if (!merged.length) {
      const orig = (b.el as HTMLElement).dataset?.runs;
      let kept: Run[] | null = null;
      try {
        if (orig) kept = JSON.parse(orig);
      } catch {
        kept = null;
      }
      paras.push({ ...b.para, runs: kept ?? [{ ...fallbackRun, text: "" }] });
      continue;
    }
    paras.push({ ...b.para, runs: merged });
  }
  return paras.length ? paras : [{ runs: [{ ...fallbackRun, text: "" }] }];
}

function sameProps(a: Run, b: Run) {
  const { text: _a, ...pa } = a;
  const { text: _b, ...pb } = b;
  const keys = new Set([...Object.keys(pa), ...Object.keys(pb)]) as Set<keyof typeof pa>;
  for (const k of keys) if ((pa[k] ?? undefined) !== (pb[k] ?? undefined) && !(pa[k] === false && pb[k] === undefined) && !(pa[k] === undefined && pb[k] === false)) return false;
  return true;
}

function normCss(css: string): string {
  return css.replace(/\s+/g, "").replace(/;$/, "").toLowerCase();
}

function parseCssDecl(css: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const part of css.split(";")) {
    const i = part.indexOf(":");
    if (i > 0) out[part.slice(0, i).trim().toLowerCase()] = part.slice(i + 1).trim();
  }
  return out;
}

/** So sánh đoạn không phụ thuộc thứ tự khóa và bỏ qua thuộc tính undefined. */
export function sameParagraphs(a: Para[] | undefined, b: Para[] | undefined): boolean {
  return canon(a ?? []) === canon(b ?? []);
}

function canon(v: unknown): string {
  if (Array.isArray(v)) return `[${v.map(canon).join(",")}]`;
  if (v && typeof v === "object") {
    const o = v as Record<string, unknown>;
    return `{${Object.keys(o)
      .filter((k) => o[k] !== undefined)
      .sort()
      .map((k) => `${JSON.stringify(k)}:${canon(o[k])}`)
      .join(",")}}`;
  }
  return JSON.stringify(v);
}
