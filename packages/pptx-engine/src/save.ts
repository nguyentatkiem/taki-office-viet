import JSZip from "jszip";
import { indexNodes, snapshotOf, type PptxHandle } from "./load";
import type { Deck, Para, Run, Shape, Slide } from "./model";
import { CT_SLIDE, fromBase64, IMAGE_MIME, readRels, readXml, REL_IMAGE, REL_LAYOUT, REL_NOTES, REL_SLIDE, relativePath, relsPathOf, resolvePath, type Rel } from "./opc";
import { attr, child, childrenNamed, clone, el, els, parseXml, path, removeChild, serializeXml, setAttr, text, type XDoc, type XEl, type XNode } from "./xml";

const NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
export const SHAPE_NODES = new Set(["p:sp", "p:pic", "p:cxnSp", "p:grpSp", "p:graphicFrame", "mc:AlternateContent", "p:contentPart"]);
const FILL_NAMES = new Set(["a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill"]);

const BLANK_SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

const enc = (s: string) => new TextEncoder().encode(s);

interface RelsDoc {
  path: string;
  doc: XDoc;
  dirty: boolean;
}

async function loadRelsDoc(zip: JSZip, part: string): Promise<RelsDoc> {
  const p = relsPathOf(part);
  const d = await readXml(zip, p);
  return { path: p, doc: d ?? parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_REL}"></Relationships>`), dirty: !d };
}

function nextRid(rels: XDoc): string {
  let max = 0;
  for (const r of childrenNamed(rels.root, "Relationship")) {
    const m = /^rId(\d+)$/.exec(attr(r, "Id") ?? "");
    if (m) max = Math.max(max, Number(m[1]));
  }
  return `rId${max + 1}`;
}

function addRel(rels: RelsDoc, type: string, target: string): string {
  const id = nextRid(rels.doc);
  rels.doc.root.children.push(el("Relationship", { Id: id, Type: type, Target: target }));
  rels.dirty = true;
  return id;
}

class ContentTypes {
  dirty = false;
  constructor(public doc: XDoc) {}
  addOverride(partName: string, type: string) {
    const pn = "/" + partName;
    if (childrenNamed(this.doc.root, "Override").some((o) => attr(o, "PartName") === pn)) return;
    this.doc.root.children.push(el("Override", { PartName: pn, ContentType: type }));
    this.dirty = true;
  }
  removeOverride(partName: string) {
    const pn = "/" + partName;
    for (const o of childrenNamed(this.doc.root, "Override")) {
      if (attr(o, "PartName") === pn) {
        removeChild(this.doc.root, o);
        this.dirty = true;
      }
    }
  }
  ensureDefault(ext: string, type: string) {
    if (childrenNamed(this.doc.root, "Default").some((d) => attr(d, "Extension")?.toLowerCase() === ext)) return;
    this.doc.root.children.unshift(el("Default", { Extension: ext, ContentType: type }));
    this.dirty = true;
  }
  typeOf(partName: string): string | undefined {
    const pn = "/" + partName;
    const o = childrenNamed(this.doc.root, "Override").find((x) => attr(x, "PartName") === pn);
    return o ? attr(o, "ContentType") : undefined;
  }
}

/** Tên part chưa dùng theo mẫu `dir/prefixN.ext`. */
function freePartName(zip: JSZip, dir: string, prefix: string, ext: string): string {
  let n = 1;
  for (const f of Object.keys(zip.files)) {
    const m = new RegExp(`^${dir}/${prefix}(\\d+)\\.${ext}$`).exec(f);
    if (m) n = Math.max(n, Number(m[1]) + 1);
  }
  return `${dir}/${prefix}${n}.${ext}`;
}

/**
 * Sao chép một part (và rels của nó) sang tên mới khi nhân bản slide, để slide mới không dùng chung
 * ghi chú/biểu đồ với slide nguồn. `backRef` đổi quan hệ trỏ về slide nguồn sang slide mới.
 */
async function clonePart(zip: JSZip, ct: ContentTypes, src: string, backRef?: { from: string; to: string }): Promise<string | null> {
  const file = zip.file(src);
  if (!file) return null;
  const m = /^(.*)\/([A-Za-z]+?)(\d*)\.(\w+)$/.exec(src);
  if (!m) return null;
  const dst = freePartName(zip, m[1], m[2], m[4]);
  zip.file(dst, await file.async("uint8array"));
  const type = ct.typeOf(src);
  if (type) ct.addOverride(dst, type);
  const relsSrc = zip.file(relsPathOf(src));
  if (relsSrc) {
    const doc = parseXml(await relsSrc.async("string"));
    for (const r of childrenNamed(doc.root, "Relationship")) {
      if (attr(r, "TargetMode") === "External") continue;
      const target = resolvePath(src, attr(r, "Target") ?? "");
      if (backRef && target === backRef.from) setAttr(r, "Target", relativePath(dst, backRef.to));
      else setAttr(r, "Target", relativePath(dst, target));
    }
    zip.file(relsPathOf(dst), new TextEncoder().encode(serializeXml(doc)));
  }
  return dst;
}

/** Cập nhật danh sách section (p14:sectionLst): bỏ id đã xóa, đặt id mới cạnh slide đứng trước nó. */
function syncSections(pres: XDoc, finalIds: string[]): boolean {
  const lists: XEl[] = [];
  const walk = (n: XEl) => {
    for (const c of els(n)) {
      if (/(^|:)sectionLst$/.test(c.name)) lists.push(c);
      else walk(c);
    }
  };
  walk(pres.root);
  if (!lists.length) return false;
  let changed = false;
  const keep = new Set(finalIds);
  for (const lst of lists) {
    const sections = els(lst).filter((c) => /(^|:)section$/.test(c.name));
    const idLists = sections.map((sec) => els(sec).find((c) => /(^|:)sldIdLst$/.test(c.name))).filter((x): x is XEl => !!x);
    if (!idLists.length) continue;
    const placed = new Map<string, XEl>();
    for (const il of idLists) {
      for (const sid of els(il)) {
        const id = attr(sid, "id") ?? "";
        if (!keep.has(id) || placed.has(id)) {
          removeChild(il, sid);
          changed = true;
        } else placed.set(id, il);
      }
    }
    const tag = (idLists[0].name.includes(":") ? idLists[0].name.split(":")[0] + ":" : "") + "sldId";
    finalIds.forEach((id, i) => {
      if (placed.has(id)) return;
      const prev = finalIds.slice(0, i).reverse().find((x) => placed.has(x));
      const il = prev ? placed.get(prev)! : idLists[0];
      const node = el(tag, { id });
      if (prev) {
        const idx = il.children.findIndex((c) => c.type === "el" && attr(c, "id") === prev);
        il.children.splice(idx + 1, 0, node);
      } else il.children.unshift(node);
      placed.set(id, il);
      changed = true;
    });
  }
  return changed;
}

// ---------- XML builders ----------
const emu = (n: number) => String(Math.round(n));

function setXfrm(xfrm: XEl, s: Shape) {
  let off = child(xfrm, "a:off");
  let ext = child(xfrm, "a:ext");
  if (!off) {
    off = el("a:off");
    xfrm.children.unshift(off);
  }
  if (!ext) {
    ext = el("a:ext");
    xfrm.children.splice(xfrm.children.indexOf(off) + 1, 0, ext);
  }
  setAttr(off, "x", emu(s.x));
  setAttr(off, "y", emu(s.y));
  setAttr(ext, "cx", emu(Math.max(0, s.w)));
  setAttr(ext, "cy", emu(Math.max(0, s.h)));
  const rot = Math.round((((s.rot % 360) + 360) % 360) * 60000);
  setAttr(xfrm, "rot", rot ? String(rot) : undefined);
}

function solidFill(hex: string): XEl {
  return el("a:solidFill", {}, [el("a:srgbClr", { val: hex.replace("#", "").toUpperCase() })]);
}

function fillNode(fill: string | null | undefined): XEl | null {
  if (fill === undefined) return null;
  return fill === null ? el("a:noFill") : solidFill(fill);
}

function lineNode(line: Shape["line"]): XEl | null {
  if (line === undefined) return null;
  if (line === null) return el("a:ln", {}, [el("a:noFill")]);
  return el("a:ln", { w: emu(line.width) }, [solidFill(line.color)]);
}

function geometryIndex(spPr: XEl): number {
  const i = spPr.children.findIndex((c) => c.type === "el" && (c.name === "a:prstGeom" || c.name === "a:custGeom"));
  if (i >= 0) return i + 1;
  const x = spPr.children.findIndex((c) => c.type === "el" && c.name === "a:xfrm");
  return x + 1;
}

function patchFill(spPr: XEl, fill: string | null | undefined) {
  for (const c of els(spPr)) if (FILL_NAMES.has(c.name)) removeChild(spPr, c);
  const n = fillNode(fill);
  if (n) spPr.children.splice(geometryIndex(spPr), 0, n);
}

function patchLine(spPr: XEl, line: Shape["line"]) {
  const old = child(spPr, "a:ln");
  const n = lineNode(line);
  if (old) {
    if (n) spPr.children.splice(spPr.children.indexOf(old), 1, n);
    else removeChild(spPr, old);
    return;
  }
  if (!n) return;
  let idx = geometryIndex(spPr);
  const f = els(spPr).find((c) => FILL_NAMES.has(c.name));
  if (f) idx = spPr.children.indexOf(f) + 1;
  spPr.children.splice(idx, 0, n);
}

const RPR_AFTER_LATIN = ["a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst"];

function buildRPr(run: Run, base: XEl | undefined, tag = "a:rPr"): XEl {
  const r = base ? clone(base) : el(tag, { lang: "vi-VN" });
  r.name = tag;
  if (!base) setAttr(r, "dirty", "0");
  setAttr(r, "b", run.b ? "1" : run.b === false ? "0" : undefined);
  setAttr(r, "i", run.i ? "1" : run.i === false ? "0" : undefined);
  setAttr(r, "u", run.u ? "sng" : run.u === false ? "none" : undefined);
  setAttr(r, "strike", run.strike ? "sngStrike" : run.strike === false ? "noStrike" : undefined);
  setAttr(r, "sz", run.sz ? String(Math.round(run.sz * 100)) : undefined);
  // màu
  for (const c of els(r)) if (FILL_NAMES.has(c.name)) removeChild(r, c);
  if (run.color) {
    const lnIdx = r.children.findIndex((c) => c.type === "el" && c.name === "a:ln");
    r.children.splice(lnIdx + 1, 0, solidFill(run.color));
  }
  // highlight
  const hl = child(r, "a:highlight");
  if (hl) removeChild(r, hl);
  if (run.highlight) {
    const after = r.children.findIndex((c) => c.type === "el" && /^(a:uLnTx|a:uLn|a:uFillTx|a:uFill|a:latin|a:ea|a:cs|a:sym|a:hlinkClick|a:hlinkMouseOver|a:rtl|a:extLst)$/.test(c.name));
    const node = el("a:highlight", {}, [el("a:srgbClr", { val: run.highlight.toUpperCase() })]);
    if (after >= 0) r.children.splice(after, 0, node);
    else r.children.push(node);
  }
  // font
  const latin = child(r, "a:latin");
  if (run.font) {
    const node = el("a:latin", { typeface: run.font });
    if (latin) r.children.splice(r.children.indexOf(latin), 1, node);
    else {
      const after = r.children.findIndex((c) => c.type === "el" && RPR_AFTER_LATIN.includes(c.name));
      if (after >= 0) r.children.splice(after, 0, node);
      else r.children.push(node);
    }
  }
  return r;
}

function buildPPr(para: Para, base: XEl | undefined, origBullet: Para["bullet"]): XEl | undefined {
  const needs = para.align || para.bullet !== origBullet || para.lineSpacing || para.spaceBefore !== undefined || para.spaceAfter !== undefined || para.level;
  if (!base && !needs) return undefined;
  const p = base ? clone(base) : el("a:pPr");
  setAttr(p, "algn", para.align && para.align !== "l" ? para.align : para.align === "l" && attr(p, "algn") ? "l" : undefined);
  setAttr(p, "lvl", para.level ? String(para.level) : undefined);
  // thứ tự con của pPr: lnSpc, spcBef, spcAft, buClrTx.., buSzTx.., buFont.., buNone/buAutoNum/buChar/buBlip, tabLst, defRPr, extLst
  const setSpacing = (name: string, node: XEl | null, order: number) => {
    const old = child(p, name);
    if (old) removeChild(p, old);
    if (!node) return;
    const later = ["a:lnSpc", "a:spcBef", "a:spcAft"].slice(order + 1);
    const idx = p.children.findIndex((c) => c.type === "el" && !later.includes(c.name) && !["a:lnSpc", "a:spcBef", "a:spcAft"].slice(0, order).includes(c.name));
    if (idx >= 0) p.children.splice(idx, 0, node);
    else p.children.push(node);
  };
  setSpacing("a:lnSpc", para.lineSpacing && para.lineSpacing !== 1 ? el("a:lnSpc", {}, [el("a:spcPct", { val: String(Math.round(para.lineSpacing * 100000)) })]) : para.lineSpacing === 1 && child(p, "a:lnSpc") ? el("a:lnSpc", {}, [el("a:spcPct", { val: "100000" })]) : null, 0);
  setSpacing("a:spcBef", para.spaceBefore !== undefined ? el("a:spcBef", {}, [el("a:spcPts", { val: String(Math.round(para.spaceBefore * 100)) })]) : null, 1);
  setSpacing("a:spcAft", para.spaceAfter !== undefined ? el("a:spcAft", {}, [el("a:spcPts", { val: String(Math.round(para.spaceAfter * 100)) })]) : null, 2);
  if (para.bullet !== origBullet) {
    for (const c of els(p)) if (["a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip"].includes(c.name)) removeChild(p, c);
    const node = para.bullet === "num" ? el("a:buAutoNum", { type: "arabicPeriod" }) : para.bullet ? el("a:buChar", { char: "•" }) : el("a:buNone");
    const after = p.children.findIndex((c) => c.type === "el" && ["a:tabLst", "a:defRPr", "a:extLst"].includes(c.name));
    if (after >= 0) p.children.splice(after, 0, node);
    else p.children.push(node);
    if (para.bullet && !attr(p, "marL")) {
      setAttr(p, "marL", "342900");
      setAttr(p, "indent", "-342900");
    }
    if (!para.bullet) {
      setAttr(p, "marL", undefined);
      setAttr(p, "indent", undefined);
    }
  }
  return p;
}

function buildParagraphs(paras: Para[], origPs: XEl[], origParas: Para[] | null): XEl[] {
  return paras.map((para, i) => {
    const op = origPs[i] ?? origPs[origPs.length - 1];
    const origRunNodes = op ? els(op).filter((c) => c.name === "a:r" || c.name === "a:br" || c.name === "a:fld") : [];
    const origBullet = origParas?.[i]?.bullet ?? origParas?.[origParas.length - 1]?.bullet;
    const pNode = el("a:p");
    const pPr = buildPPr(para, child(op, "a:pPr"), origParas ? origBullet : undefined);
    if (pPr) pNode.children.push(pPr);
    // \v (Shift+Enter của Word) và \f thành ngắt dòng thật thay vì ký tự XML không hợp lệ.
    const runs: { run: Run; ri: number }[] = [];
    para.runs.forEach((run, ri) => {
      if (run.text === "\n" || !/[\u000B\u000C]/.test(run.text)) return void runs.push({ run, ri });
      run.text.split(/[\u000B\u000C]/).forEach((part, k) => {
        if (k > 0) runs.push({ run: { ...run, text: "\n" }, ri });
        if (part) runs.push({ run: { ...run, text: part }, ri });
      });
    });
    runs.forEach(({ run, ri }) => {
      const baseRPr = child(origRunNodes[ri] ?? origRunNodes[origRunNodes.length - 1], "a:rPr");
      if (run.text === "\n") {
        pNode.children.push(el("a:br", {}, [buildRPr(run, baseRPr)]));
        return;
      }
      if (!run.text) return;
      pNode.children.push(el("a:r", {}, [buildRPr(run, baseRPr), el("a:t", {}, [text(run.text)])]));
    });
    const end = child(op, "a:endParaRPr");
    const lastRun = para.runs[para.runs.length - 1];
    pNode.children.push(lastRun ? buildRPr(lastRun, end, "a:endParaRPr") : end ? clone(end) : el("a:endParaRPr", { lang: "vi-VN", dirty: "0" }));
    return pNode;
  });
}

function patchTxBody(node: XEl, s: Shape, origParas: Para[] | null, anchorChanged: boolean) {
  let tx = child(node, "p:txBody");
  if (!tx) {
    tx = el("p:txBody", {}, [el("a:bodyPr", { wrap: "square", rtlCol: "0" }), el("a:lstStyle")]);
    const spPr = child(node, "p:spPr");
    const style = child(node, "p:style");
    const after = style ?? spPr;
    node.children.splice(after ? node.children.indexOf(after) + 1 : node.children.length, 0, tx);
  }
  if (anchorChanged) {
    const bodyPr = child(tx, "a:bodyPr");
    if (bodyPr) setAttr(bodyPr, "anchor", s.anchor);
  }
  if (!origParas || JSON.stringify(origParas) !== JSON.stringify(s.paragraphs ?? [])) {
    const origPs = childrenNamed(tx, "a:p");
    const keep = tx.children.filter((c) => !(c.type === "el" && c.name === "a:p") && c.type === "el");
    const paras = s.paragraphs?.length ? s.paragraphs : [{ runs: [] }];
    tx.children = [...keep, ...buildParagraphs(paras, origPs, origParas)];
  }
}

/** Áp thay đổi của một shape vào node gốc. Trả về true nếu có thay đổi. */
function patchShape(node: XEl, s: Shape, origJson: string | undefined): boolean {
  if (!s.editable) return false;
  const cur = snapshotOf(s);
  if (cur === origJson) return false;
  const orig = origJson ? JSON.parse(origJson) : {};
  const target = node.name === "mc:AlternateContent" ? null : node;
  if (!target) return false;
  const spPr = child(target, "p:spPr");
  if (!spPr) return false;
  if ((orig.name ?? "") !== (s.name ?? "")) {
    const nv = target.children.find((c): c is XEl => c.type === "el" && /^p:nv\w+Pr$/.test(c.name));
    const cNvPr = child(nv, "p:cNvPr");
    if (cNvPr) setAttr(cNvPr, "name", s.name ?? "");
  }
  if (orig.x !== s.x || orig.y !== s.y || orig.w !== s.w || orig.h !== s.h || orig.rot !== s.rot) {
    let xfrm = child(spPr, "a:xfrm");
    if (!xfrm) {
      xfrm = el("a:xfrm");
      spPr.children.unshift(xfrm);
    }
    setXfrm(xfrm, s);
  }
  if (JSON.stringify(orig.fill ?? null) !== JSON.stringify(s.fill ?? null) && s.fill !== undefined) patchFill(spPr, s.fill);
  if (JSON.stringify(orig.line ?? null) !== JSON.stringify(s.line ?? null) && s.line !== undefined) patchLine(spPr, s.line);
  if (target.name === "p:sp" && (s.paragraphs || child(target, "p:txBody"))) {
    const anchorChanged = (orig.anchor ?? null) !== (s.anchor ?? null);
    const parasChanged = JSON.stringify(orig.paragraphs ?? null) !== JSON.stringify(s.paragraphs ?? null);
    if (anchorChanged || parasChanged) patchTxBody(target, s, orig.paragraphs ?? null, anchorChanged);
  }
  return true;
}

interface SlideCtx {
  zip: JSZip;
  slidePath: string;
  rels: RelsDoc;
  ct: ContentTypes;
  media: { n: number };
}

function dataUriParts(uri: string): { ext: string; bytes: Uint8Array; mime: string } | null {
  const m = /^data:([^;,]+);base64,(.*)$/s.exec(uri);
  if (!m) return null;
  const mime = m[1];
  const ext = Object.entries(IMAGE_MIME).find(([, v]) => v === mime)?.[0] ?? "png";
  return { ext: ext === "jpeg" ? "jpg" : ext, bytes: fromBase64(m[2]), mime };
}

function buildShape(s: Shape, id: number, ctx: SlideCtx): XEl | null {
  const xfrm = el("a:xfrm");
  setXfrm(xfrm, s);
  if (s.kind === "image") {
    if (!s.image?.dataUri) return null;
    let rid: string | undefined;
    // ảnh đã có part trong slide (nhân bản)
    if (s.image.target && ctx.zip.file(s.image.target)) {
      const existing = childrenNamed(ctx.rels.doc.root, "Relationship").find((r) => attr(r, "Type") === REL_IMAGE && attr(r, "Target") === relativePath(ctx.slidePath, s.image!.target!));
      rid = existing ? attr(existing, "Id") : addRel(ctx.rels, REL_IMAGE, relativePath(ctx.slidePath, s.image.target));
    } else {
      const parts = dataUriParts(s.image.dataUri);
      if (!parts) return null;
      let name: string;
      do name = `ppt/media/taki-image${ctx.media.n++}.${parts.ext}`;
      while (ctx.zip.file(name));
      ctx.zip.file(name, parts.bytes);
      ctx.ct.ensureDefault(parts.ext, parts.mime);
      rid = addRel(ctx.rels, REL_IMAGE, relativePath(ctx.slidePath, name));
    }
    return el("p:pic", {}, [
      el("p:nvPicPr", {}, [el("p:cNvPr", { id, name: s.name || `Hình ảnh ${id}` }), el("p:cNvPicPr", {}, [el("a:picLocks", { noChangeAspect: "1" })]), el("p:nvPr")]),
      el("p:blipFill", {}, [el("a:blip", { "r:embed": rid }), el("a:stretch", {}, [el("a:fillRect")])]),
      el("p:spPr", {}, [xfrm, el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])]),
    ]);
  }
  if (!s.editable || !["text", "rect", "ellipse", "line"].includes(s.kind)) return null;
  const prst = s.kind === "ellipse" ? "ellipse" : s.kind === "line" ? "line" : "rect";
  const spPrKids: XNode[] = [xfrm, el("a:prstGeom", { prst }, [el("a:avLst")])];
  const f = fillNode(s.fill === undefined ? (s.kind === "text" || s.kind === "line" ? null : "4472C4") : s.fill);
  if (f && s.kind !== "line") spPrKids.push(f);
  const ln = lineNode(s.line === undefined ? (s.kind === "line" ? { color: "000000", width: 19050 } : s.kind === "text" ? undefined : null) : s.line);
  if (ln) spPrKids.push(ln);
  const nvKids: XNode[] = [el("p:cNvPr", { id, name: s.name || `${s.kind === "text" ? "TextBox" : "Shape"} ${id}` }), s.kind === "text" ? el("p:cNvSpPr", { txBox: "1" }) : el("p:cNvSpPr"), el("p:nvPr")];
  const sp = el("p:sp", {}, [el("p:nvSpPr", {}, nvKids), el("p:spPr", {}, spPrKids)]);
  if (s.kind !== "line") {
    const bodyAttrs: Record<string, string | undefined> = { wrap: "square", rtlCol: "0", anchor: s.anchor ?? (s.kind === "text" ? "t" : "ctr") };
    const tx = el("p:txBody", {}, [el("a:bodyPr", bodyAttrs), el("a:lstStyle")]);
    const paras = s.paragraphs?.length ? s.paragraphs : [{ runs: [], align: s.kind === "text" ? undefined : ("ctr" as const) }];
    tx.children.push(...buildParagraphs(paras, [], null));
    sp.children.push(tx);
  }
  return sp;
}

function maxSpId(tree: XEl): number {
  let max = 1;
  const walk = (n: XEl) => {
    if (n.name === "p:cNvPr") max = Math.max(max, Number(attr(n, "id") ?? 0));
    for (const c of els(n)) walk(c);
  };
  walk(tree);
  return max;
}

/** Áp model slide lên XML. Trả về true nếu cần ghi. */
function patchSlide(doc: XDoc, slide: Slide, original: Map<string, string>, ctx: SlideCtx, forceWrite: boolean): boolean {
  let changed = forceWrite;
  const hiddenNow = attr(doc.root, "show") === "0";
  if (hiddenNow !== slide.hidden) {
    setAttr(doc.root, "show", slide.hidden ? "0" : undefined);
    changed = true;
  }
  const tree = path(doc.root, "p:cSld", "p:spTree");
  if (!tree) return changed;
  const nodes = indexNodes(tree);
  const ids = new Set(slide.shapes.map((s) => s.id));
  for (const [id, node] of nodes) {
    if (!ids.has(id)) {
      removeChild(tree, node);
      changed = true;
    }
  }
  let nextId = maxSpId(tree) + 1;
  const ordered: XEl[] = [];
  for (const s of slide.shapes) {
    let node = nodes.get(s.id);
    if (node) {
      if (patchShape(node, s, original.get(s.id))) changed = true;
    } else {
      const built = buildShape(s, nextId++, ctx);
      if (!built) continue;
      node = built;
      changed = true;
    }
    ordered.push(node);
  }
  // Chỉ sắp lại các node đã được đánh chỉ mục; node không có trong model (p:contentPart…) giữ nguyên chỗ.
  const indexed = new Set<XEl>([...nodes.values(), ...ordered]);
  const current = els(tree).filter((c) => indexed.has(c));
  const sameOrder = current.length === ordered.length && current.every((n, i) => n === ordered[i]);
  if (!sameOrder) {
    const firstIdx = tree.children.findIndex((c) => c.type === "el" && indexed.has(c));
    const grp = tree.children.findIndex((c) => c.type === "el" && c.name === "p:grpSpPr");
    const rest = tree.children.filter((c) => !(c.type === "el" && indexed.has(c)));
    // vị trí chèn trong mảng đã lọc: số phần tử không-chỉ-mục đứng trước node chỉ mục đầu tiên
    const at = firstIdx >= 0 ? tree.children.slice(0, firstIdx).filter((c) => !(c.type === "el" && indexed.has(c))).length : rest.indexOf(tree.children[grp]) + 1;
    tree.children = [...rest.slice(0, at), ...ordered, ...rest.slice(at)];
    changed = true;
  }
  return changed;
}

function slideNumbers(zip: JSZip): number {
  let max = 0;
  for (const n of Object.keys(zip.files)) {
    const m = /^ppt\/slides\/slide(\d+)\.xml$/.exec(n);
    if (m) max = Math.max(max, Number(m[1]));
  }
  return max;
}

async function pickLayout(zip: JSZip, preferred: string | undefined): Promise<string | null> {
  if (preferred && zip.file(preferred)) return preferred;
  const layouts = Object.keys(zip.files).filter((n) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(n)).sort((a, b) => Number(/(\d+)\.xml$/.exec(a)![1]) - Number(/(\d+)\.xml$/.exec(b)![1]));
  for (const l of layouts) {
    const d = await readXml(zip, l);
    if (d && attr(d.root, "type") === "blank") return l;
  }
  return layouts[0] ?? null;
}

/**
 * Lưu deck: dựng lại từ bytes gốc + model. Slide không đổi giữ nguyên byte; ID slide được giữ.
 */
export async function savePptx(deck: Deck, handle: PptxHandle): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(handle.bytes);
  const pres = (await readXml(zip, "ppt/presentation.xml"))!;
  const presRels = await loadRelsDoc(zip, "ppt/presentation.xml");
  const ct = new ContentTypes((await readXml(zip, "[Content_Types].xml"))!);
  const sldIdLst = child(pres.root, "p:sldIdLst") ?? (() => {
    const n = el("p:sldIdLst");
    const after = child(pres.root, "p:notesMasterIdLst") ?? child(pres.root, "p:sldMasterIdLst");
    pres.root.children.splice(after ? pres.root.children.indexOf(after) + 1 : 0, 0, n);
    return n;
  })();
  const relById = new Map<string, Rel>(handle.presRels.map((r) => [r.id, r]));
  const sldIdByPath = new Map<string, XEl>();
  for (const s of childrenNamed(sldIdLst, "p:sldId")) {
    const r = relById.get(attr(s, "r:id") ?? "");
    if (r) sldIdByPath.set(r.resolved, s);
  }
  let maxSldId = 255;
  for (const s of sldIdByPath.values()) maxSldId = Math.max(maxSldId, Number(attr(s, "id") ?? 0));
  let slideNo = slideNumbers(zip);
  const used = new Set<string>();
  const newList: XEl[] = [];
  const media = { n: 1 };
  let presDirty = false;

  for (const slide of deck.slides) {
    const loaded = slide.path ? handle.slides.get(slide.path) : undefined;
    if (loaded && !used.has(slide.path!)) {
      used.add(slide.path!);
      const doc = (await readXml(zip, slide.path!))!;
      const rels = await loadRelsDoc(zip, slide.path!);
      const sctx: SlideCtx = { zip, slidePath: slide.path!, rels, ct, media };
      if (patchSlide(doc, slide, loaded.original, sctx, false)) zip.file(slide.path!, enc(serializeXml(doc)));
      if (rels.dirty) zip.file(rels.path, enc(serializeXml(rels.doc)));
      newList.push(sldIdByPath.get(slide.path!)!);
      continue;
    }
    // slide mới hoặc nhân bản
    const newPath = `ppt/slides/slide${++slideNo}.xml`;
    const srcPath = slide.source && handle.slides.has(slide.source) ? slide.source : slide.path && handle.slides.has(slide.path) ? slide.path : undefined;
    let doc: XDoc;
    let original = new Map<string, string>();
    let rels: RelsDoc;
    if (srcPath) {
      doc = parseXml(await zip.file(srcPath)!.async("string"));
      const srcRels = await readRels(zip, srcPath);
      rels = await loadRelsDoc(zip, newPath);
      rels.doc = srcRels.doc ? { ...srcRels.doc, root: clone(srcRels.doc.root) } : rels.doc;
      // Ghi chú và biểu đồ: sao chép part riêng cho slide mới (không dùng chung với slide nguồn).
      for (const r of childrenNamed(rels.doc.root, "Relationship")) {
        const type = attr(r, "Type") ?? "";
        if (attr(r, "TargetMode") === "External") continue;
        const target = resolvePath(srcPath, attr(r, "Target") ?? "");
        if (type === REL_NOTES) {
          const copy = await clonePart(zip, ct, target, { from: srcPath, to: newPath });
          if (copy) setAttr(r, "Target", relativePath(newPath, copy));
          else removeChild(rels.doc.root, r);
        } else if (/\/chart$/.test(type)) {
          const copy = await clonePart(zip, ct, target);
          if (copy) setAttr(r, "Target", relativePath(newPath, copy));
        }
      }
      // các quan hệ khác: đường dẫn tương đối giữ nguyên vì cùng thư mục ppt/slides
      rels.dirty = true;
      original = handle.slides.get(srcPath)!.original;
    } else {
      doc = parseXml(BLANK_SLIDE);
      rels = await loadRelsDoc(zip, newPath);
      const layout = await pickLayout(zip, slide.layoutPath);
      if (layout) addRel(rels, REL_LAYOUT, relativePath(newPath, layout));
      rels.dirty = true;
    }
    const sctx: SlideCtx = { zip, slidePath: newPath, rels, ct, media };
    patchSlide(doc, slide, original, sctx, true);
    zip.file(newPath, enc(serializeXml(doc)));
    zip.file(rels.path, enc(serializeXml(rels.doc)));
    ct.addOverride(newPath, CT_SLIDE);
    const rid = addRel(presRels, REL_SLIDE, relativePath("ppt/presentation.xml", newPath));
    newList.push(el("p:sldId", { id: ++maxSldId, "r:id": rid }));
    presDirty = true;
  }

  // xóa slide bị bỏ
  for (const [p] of handle.slides) {
    if (used.has(p)) continue;
    presDirty = true;
    const { rels } = await readRels(zip, p);
    const notes = rels.find((r) => r.type === REL_NOTES);
    if (notes) {
      zip.remove(notes.resolved);
      zip.remove(relsPathOf(notes.resolved));
      ct.removeOverride(notes.resolved);
    }
    zip.remove(p);
    zip.remove(relsPathOf(p));
    ct.removeOverride(p);
    const sid = sldIdByPath.get(p);
    const rid = sid ? attr(sid, "r:id") : undefined;
    for (const r of childrenNamed(presRels.doc.root, "Relationship")) if (attr(r, "Id") === rid) removeChild(presRels.doc.root, r);
    presRels.dirty = true;
  }

  const oldList = childrenNamed(sldIdLst, "p:sldId");
  if (presDirty || oldList.length !== newList.length || oldList.some((n, i) => n !== newList[i])) {
    sldIdLst.children = newList;
    syncSections(pres, newList.map((n) => attr(n, "id") ?? ""));
    zip.file("ppt/presentation.xml", enc(serializeXml(pres)));
  }
  if (presRels.dirty) zip.file(presRels.path, enc(serializeXml(presRels.doc)));
  // Override trỏ tới part không tồn tại (pptxgenjs sinh slideMaster2..n) khiến PowerPoint đòi sửa tệp.
  for (const o of childrenNamed(ct.doc.root, "Override")) {
    const pn = (attr(o, "PartName") ?? "").replace(/^\//, "");
    if (pn && !zip.file(pn)) ct.removeOverride(pn);
  }
  if (ct.dirty) zip.file("[Content_Types].xml", enc(serializeXml(ct.doc)));
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 }, mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
}
