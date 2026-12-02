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
          if (r.text === "\n") return "<br>";
          const { text, ...props } = r;
          return `<span data-run="${escapeHtml(JSON.stringify(props))}" style="${runCss(r, shape)}">${escapeHtml(text)}</span>`;
        })
        .join("");
      return `<div data-para="${escapeHtml(JSON.stringify(pp))}" style="text-align:${alignCss(p.align)};${runCss(runs[0] ?? shape.paragraphs?.[0]?.runs[0] ?? { text: "" }, shape)}">${inner || "<br>"}</div>`;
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
      if (ta) para = { ...para, align: ta === "center" ? "ctr" : ta === "right" ? "r" : ta === "justify" ? "just" : "l" };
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
        if (!isLast) runs.push({ ...props, text: "\n" });
        return;
      }
      let p: Omit<Run, "text"> = { ...props };
      if (el.dataset?.run) {
        try {
          p = { ...p, ...JSON.parse(el.dataset.run) };
        } catch {
          /* */
        }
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
      if (st) {
        if (st.fontWeight) p.b = st.fontWeight === "bold" || Number(st.fontWeight) >= 600;
        if (st.fontStyle) p.i = st.fontStyle === "italic";
        if (st.textDecorationLine || st.textDecoration) {
          const d = st.textDecorationLine || st.textDecoration;
          p.u = d.includes("underline");
          p.strike = d.includes("line-through");
        }
        if (st.color && !el.dataset?.run) p.color = rgbToHex(st.color) ?? p.color;
        else if (st.color && el.dataset?.run) {
          const hex = rgbToHex(st.color);
          if (hex) p.color = hex;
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
    if (!merged.length) merged.push({ ...fallbackRun, text: "" });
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
