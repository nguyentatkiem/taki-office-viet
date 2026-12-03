import JSZip from "jszip";
import { buildChartWorkbook, buildChartXml, CHART_URI, CT_CHART, CT_XLSX, REL_CHART, REL_PACKAGE } from "./charts";
import { indexNodes, slideSnapshot, snapshotOf, type PptxHandle } from "./load";
import type { CellBorder, ChartModel, Deck, Para, Run, Shape, Slide, TableCell, TableModel } from "./model";
import { coverage } from "./table";
import { CT_SLIDE, fromBase64, IMAGE_MIME, readRels, readXml, REL_IMAGE, REL_LAYOUT, REL_NOTES, REL_SLIDE, REL_THEME, relativePath, relsPathOf, resolvePath, type Rel } from "./opc";
import { patchThemeXml } from "./theme";
import { writeTransition } from "./transitions";
import { iterateUnits, pruneTimingTargets, writeSlideAnimations } from "./animations";
import { attr, child, childrenNamed, clone, el, els, findAll, parseXml, path, removeChild, serializeXml, setAttr, text, type XDoc, type XEl, type XNode } from "./xml";

const REL_NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster";
const CT_NOTES = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
const CT_NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
const CT_THEME = "application/vnd.openxmlformats-officedocument.theme+xml";
const NS_P = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;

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
async function clonePart(zip: JSZip, ct: ContentTypes, src: string, backRef?: { from: string; to: string }, from: JSZip = zip): Promise<string | null> {
  // Đọc từ gói gốc (from): part nguồn có thể đã bị sửa/ghi chờ (biểu đồ, ghi chú) trong lần lưu này.
  const file = from.file(src);
  if (!file) return null;
  const m = /^(.*)\/([A-Za-z]+?)(\d*)\.(\w+)$/.exec(src);
  if (!m) return null;
  const dst = freePartName(zip, m[1], m[2], m[4]);
  zip.file(dst, await file.async("uint8array"));
  const type = ct.typeOf(src);
  if (type) ct.addOverride(dst, type);
  const relsSrc = from.file(relsPathOf(src));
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
  if (run.color || run.colorRef) {
    const lnIdx = r.children.findIndex((c) => c.type === "el" && c.name === "a:ln");
    // Màu theme giữ dạng schemeClr để đổi theme vẫn áp dụng.
    const node = run.colorRef ? el("a:solidFill", {}, [el("a:schemeClr", { val: run.colorRef })]) : solidFill(run.color!);
    r.children.splice(lnIdx + 1, 0, node);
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
  if (run.font || run.fontRef) {
    const node = el("a:latin", { typeface: run.fontRef ? `${run.fontRef}-lt` : run.font });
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

// ---------- Bảng (a:tbl) ----------
export const TABLE_URI = "http://schemas.openxmlformats.org/drawingml/2006/table";
const TCPR_ORDER = ["a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:lnTlToBr", "a:lnBlToTr", "a:cell3D", "FILL", "a:headers", "a:extLst"];
const tcPrRank = (n: string) => TCPR_ORDER.indexOf(FILL_NAMES.has(n) ? "FILL" : n);

function insertTcPr(tcPr: XEl, node: XEl) {
  const rank = tcPrRank(node.name);
  const idx = tcPr.children.findIndex((c) => c.type === "el" && tcPrRank(c.name) > rank);
  if (idx >= 0) tcPr.children.splice(idx, 0, node);
  else tcPr.children.push(node);
}

function patchBorder(tcPr: XEl, name: string, b: CellBorder | null) {
  const old = child(tcPr, name);
  const fillNodeB = b ? solidFill(b.color) : el("a:noFill");
  if (old) {
    if (b) setAttr(old, "w", String(Math.round(b.width)));
    for (const c of els(old)) if (FILL_NAMES.has(c.name)) removeChild(old, c);
    old.children.unshift(fillNodeB);
    return;
  }
  insertTcPr(tcPr, el(name, b ? { w: String(Math.round(b.width)) } : {}, [fillNodeB]));
}

/** Ghi thuộc tính ô (neo dọc, nền, viền) chỉ cho phần khác với bản gốc. */
function patchTcPr(tc: XEl, cell: TableCell, orig: TableCell | null) {
  const needs =
    (orig?.anchor ?? null) !== (cell.anchor ?? null) ||
    JSON.stringify(orig?.fill) !== JSON.stringify(cell.fill) ||
    JSON.stringify(orig?.borders ?? null) !== JSON.stringify(cell.borders ?? null);
  if (!needs) return;
  let tcPr = child(tc, "a:tcPr");
  if (!tcPr) {
    tcPr = el("a:tcPr");
    const ext = child(tc, "a:extLst");
    if (ext) tc.children.splice(tc.children.indexOf(ext), 0, tcPr);
    else tc.children.push(tcPr);
  }
  if ((orig?.anchor ?? null) !== (cell.anchor ?? null)) setAttr(tcPr, "anchor", cell.anchor);
  if (JSON.stringify(orig?.fill) !== JSON.stringify(cell.fill)) {
    for (const c of els(tcPr)) if (FILL_NAMES.has(c.name)) removeChild(tcPr, c);
    if (cell.fill === null) insertTcPr(tcPr, el("a:noFill"));
    else if (cell.fill) insertTcPr(tcPr, solidFill(cell.fill));
  }
  for (const [k, n] of [["l", "a:lnL"], ["r", "a:lnR"], ["t", "a:lnT"], ["b", "a:lnB"]] as const) {
    const a = orig?.borders?.[k];
    const b = cell.borders?.[k];
    if (JSON.stringify(a) === JSON.stringify(b)) continue;
    if (b === undefined) {
      const old = child(tcPr, n);
      if (old) removeChild(tcPr, old);
    } else patchBorder(tcPr, n, b);
  }
}

function patchCellText(tc: XEl, cell: TableCell, orig: TableCell | null) {
  let tx = child(tc, "a:txBody");
  if (!tx) {
    tx = el("a:txBody", {}, [el("a:bodyPr"), el("a:lstStyle")]);
    tc.children.unshift(tx);
  }
  if (orig && JSON.stringify(orig.paras) === JSON.stringify(cell.paras)) return;
  const origPs = childrenNamed(tx, "a:p");
  const keep = tx.children.filter((c) => c.type === "el" && c.name !== "a:p");
  const paras = cell.paras.length ? cell.paras : [{ runs: [] }];
  tx.children = [...keep, ...buildParagraphs(paras, origPs, orig?.paras ?? null)];
}

/** Dữ liệu ô sẽ ghi (bỏ màu/chữ hiển thị do kiểu bảng và khóa) — để so sánh "ô có đổi không". */
function cellData(c: TableCell | null | undefined): string {
  if (!c) return "null";
  const { styleFill: _f, styleColor: _c, styleBold: _b, key: _k, ...rest } = c;
  return JSON.stringify(rest);
}

/** Thuộc tính gộp của ô tại (r,c) theo vùng che hiện tại. */
function mergeAttrs(t: TableModel, grid: { r: number; c: number }[][], r: number, c: number): Record<string, string | undefined> {
  const a = grid[r][c];
  if (a.r === r && a.c === c) {
    const cell = t.rows[r].cells[c];
    return { rowSpan: (cell.rowSpan ?? 1) > 1 ? String(cell.rowSpan) : undefined, gridSpan: (cell.span ?? 1) > 1 ? String(cell.span) : undefined, hMerge: undefined, vMerge: undefined };
  }
  return { rowSpan: undefined, gridSpan: undefined, hMerge: c > a.c ? "1" : undefined, vMerge: r > a.r ? "1" : undefined };
}

/** Thuộc tính gộp đang có trên node (chuẩn hóa: span "1" và cờ "0"/"false" coi như không có). */
function mergeAttrsOf(node: XEl): Record<string, string | undefined> {
  const span = (a: string) => {
    const v = attr(node, a);
    return v && Number(v) > 1 ? String(Number(v)) : undefined;
  };
  const flag = (a: string) => (attr(node, a) === "1" || attr(node, a) === "true" ? "1" : undefined);
  return { rowSpan: span("rowSpan"), gridSpan: span("gridSpan"), hMerge: flag("hMerge"), vMerge: flag("vMerge") };
}

function sameMergeAttrs(node: XEl, want: Record<string, string | undefined>): boolean {
  const have = mergeAttrsOf(node);
  return ["rowSpan", "gridSpan", "hMerge", "vMerge"].every((k) => have[k] === want[k]);
}

/**
 * Áp mô hình bảng lên a:tbl. Ô/hàng/cột gốc (có key) dùng lại node XML gốc; ô không đổi giữ nguyên từng byte
 * (cả thuộc tính lạ, extLst). Chỉ ô đã sửa/thêm mới được ghi lại. tblPr (kiểu bảng) không bị đụng tới.
 */
export function patchTable(tbl: XEl, table: TableModel, orig: TableModel | null): void {
  if (orig && tableData(orig) === tableData(table)) return;
  const origTrs = childrenNamed(tbl, "a:tr");
  const origCols = childrenNamed(child(tbl, "a:tblGrid"), "a:gridCol");
  const origCells = new Map<string, TableCell>();
  const origRowH = new Map<string, number>();
  orig?.rows.forEach((row) => {
    if (row.key) origRowH.set(row.key, row.h);
    for (const c of row.cells) if (c.key) origCells.set(c.key, c);
  });
  const nodeOfCell = (key: string | undefined): XEl | undefined => {
    const m = key ? /^r(\d+)c(\d+)$/.exec(key) : null;
    return m ? childrenNamed(origTrs[Number(m[1])], "a:tc")[Number(m[2])] : undefined;
  };
  const nodeOfRow = (key: string | undefined): XEl | undefined => {
    const m = key ? /^r(\d+)$/.exec(key) : null;
    return m ? origTrs[Number(m[1])] : undefined;
  };
  // lưới cột
  let grid = child(tbl, "a:tblGrid");
  if (!grid) {
    grid = el("a:tblGrid");
    const pr = child(tbl, "a:tblPr");
    tbl.children.splice(pr ? tbl.children.indexOf(pr) + 1 : 0, 0, grid);
  }
  const cols = table.cols.map((w, i) => {
    const k = table.colKeys?.[i];
    const m = k ? /^c(\d+)$/.exec(k) : null;
    const node = m ? origCols[Number(m[1])] : undefined;
    if (node) {
      if (attr(node, "w") !== String(Math.round(w))) setAttr(node, "w", String(Math.round(w)));
      return node;
    }
    return el("a:gridCol", { w: String(Math.round(w)) });
  });
  grid.children = [...grid.children.filter((c) => !(c.type === "el" && c.name === "a:gridCol")), ...cols];
  // hàng/ô
  const cov = coverage(table);
  const rows = table.rows.map((row, r) => {
    const trOrig = nodeOfRow(row.key);
    const tr = trOrig ?? el("a:tr", { h: String(Math.round(row.h)) });
    if (!trOrig || origRowH.get(row.key!) !== row.h) setAttr(tr, "h", String(Math.round(row.h)));
    const tail = trOrig ? tr.children.filter((c) => c.type === "el" && c.name !== "a:tc") : [];
    const tcs = row.cells.map((cell, c) => {
      const attrs = mergeAttrs(table, cov, r, c);
      const node = nodeOfCell(cell.key);
      const o = cell.key ? origCells.get(cell.key) ?? null : null;
      const sameMerge = !!node && sameMergeAttrs(node, attrs);
      if (node && o && sameMerge && cellData(o) === cellData(cell)) return node;
      const tc = node ?? el("a:tc");
      if (!sameMergeAttrs(tc, attrs)) for (const a of ["rowSpan", "gridSpan", "hMerge", "vMerge"]) setAttr(tc, a, attrs[a]);
      patchCellText(tc, cell, node ? o : null);
      patchTcPr(tc, cell, node ? o : null);
      return tc;
    });
    tr.children = [...tcs, ...tail];
    return tr;
  });
  tbl.children = [...tbl.children.filter((c) => !(c.type === "el" && c.name === "a:tr")), ...rows];
}

export function tableData(t: TableModel): string {
  return JSON.stringify({ cols: t.cols, colKeys: t.colKeys ?? null, rows: t.rows.map((r) => ({ h: r.h, key: r.key ?? null, cells: r.cells.map((c) => cellData(c)) })) });
}

const TBL_FLAGS = ["firstRow", "firstCol", "lastRow", "lastCol", "bandRow", "bandCol"] as const;

/** Khóa so sánh kiểu bảng (GUID + cờ) để biết có phải ghi lại a:tblPr. */
export function tableStyleKey(t: TableModel | undefined): string {
  const st = t?.styleInfo;
  return st ? JSON.stringify([st.styleId ?? null, ...TBL_FLAGS.map((f) => !!st[f])]) : "";
}

/** Ghi cờ kiểu và tableStyleId vào a:tblPr (giữ nền/hiệu ứng/extLst sẵn có). */
function patchTblPr(tblPr: XEl, st: NonNullable<TableModel["styleInfo"]>) {
  for (const f of TBL_FLAGS) setAttr(tblPr, f, st[f] ? "1" : undefined);
  tblPr.children = tblPr.children.filter((c) => !(c.type === "el" && (c.name === "a:tableStyleId" || c.name === "a:tableStyle")));
  if (st.styleId) {
    const ext = tblPr.children.findIndex((c) => c.type === "el" && c.name === "a:extLst");
    const node = el("a:tableStyleId", {}, [text(st.styleId)]);
    if (ext >= 0) tblPr.children.splice(ext, 0, node);
    else tblPr.children.push(node);
  }
}

function buildTableFrame(s: Shape, id: number): XEl {
  const pxf = el("p:xfrm");
  setXfrm(pxf, { ...s, rot: 0 });
  // Bảng dán/nhân bản từ bảng có kiểu: giữ kiểu bảng gốc (cùng tệp nên tableStyleId có trong tableStyles.xml
  // hoặc là kiểu dựng sẵn của PowerPoint) để màu tiêu đề/xen kẽ không mất sau khi lưu.
  const st = s.table!.styleInfo;
  const tblPr = el("a:tblPr", { firstRow: "1", bandRow: "1" });
  if (st) patchTblPr(tblPr, st);
  const tbl = el("a:tbl", {}, [tblPr, el("a:tblGrid")]);
  patchTable(tbl, s.table!, null);
  return el("p:graphicFrame", {}, [
    el("p:nvGraphicFramePr", {}, [el("p:cNvPr", { id, name: s.name || `Bảng ${id}` }), el("p:cNvGraphicFramePr", {}, [el("a:graphicFrameLocks", { noGrp: "1" })]), el("p:nvPr")]),
    pxf,
    el("a:graphic", {}, [el("a:graphicData", { uri: TABLE_URI }, [tbl])]),
  ]);
}

/** Áp thay đổi của một shape vào node gốc. Trả về true nếu có thay đổi. */
/** xfrm cấp ngoài cùng của một đối tượng trên slide (nhóm, hình, ảnh, khung đồ họa, mc:AlternateContent). */
function outerXfrms(node: XEl): XEl[] {
  if (node.name === "mc:AlternateContent") return els(node).flatMap((alt) => els(alt).flatMap(outerXfrms));
  if (node.name === "p:grpSp") return [path(node, "p:grpSpPr", "a:xfrm")].filter((x): x is XEl => !!x);
  if (node.name === "p:graphicFrame") return [child(node, "p:xfrm")].filter((x): x is XEl => !!x);
  if (node.name === "p:contentPart") return els(node).filter((c) => /:xfrm$/.test(c.name));
  return [path(node, "p:spPr", "a:xfrm")].filter((x): x is XEl => !!x);
}

function patchShape(node: XEl, s: Shape, origJson: string | undefined): boolean {
  if (!s.editable) {
    // Đối tượng không sửa được (nhóm, ink…): chỉ ghi vị trí/kích thước khi đổi (vd. thu phóng khi đổi kích thước slide).
    // Nhóm giữ chOff/chExt nên các hình con co giãn theo.
    const orig = origJson ? JSON.parse(origJson) : null;
    if (!orig || (orig.x === s.x && orig.y === s.y && orig.w === s.w && orig.h === s.h)) return false;
    const xs = outerXfrms(node);
    for (const x of xs) {
      const off = child(x, "a:off");
      const ext = child(x, "a:ext");
      if (off) {
        setAttr(off, "x", emu(s.x));
        setAttr(off, "y", emu(s.y));
      }
      if (ext) {
        setAttr(ext, "cx", emu(Math.max(0, s.w)));
        setAttr(ext, "cy", emu(Math.max(0, s.h)));
      }
    }
    return xs.length > 0;
  }
  const cur = snapshotOf(s);
  if (cur === origJson) return false;
  const orig = origJson ? JSON.parse(origJson) : {};
  const target = node.name === "mc:AlternateContent" ? null : node;
  if (!target) return false;
  if (target.name === "p:graphicFrame") {
    // Bảng/biểu đồ: chỉ vị trí, kích thước, tên (dữ liệu biểu đồ ghi ở chart part).
    if (orig.x !== s.x || orig.y !== s.y || orig.w !== s.w || orig.h !== s.h) {
      let xfrm = child(target, "p:xfrm");
      if (!xfrm) {
        xfrm = el("p:xfrm");
        const nvIdx = target.children.findIndex((c) => c.type === "el" && c.name === "p:nvGraphicFramePr");
        target.children.splice(nvIdx + 1, 0, xfrm);
      }
      setXfrm(xfrm, { ...s, rot: 0 });
    }
    if ((orig.name ?? "") !== (s.name ?? "")) {
      const cNvPr = path(target, "p:nvGraphicFramePr", "p:cNvPr");
      if (cNvPr) setAttr(cNvPr, "name", s.name ?? "");
    }
    if (s.kind === "table" && s.table && (!orig.table || tableData(orig.table) !== tableData(s.table))) {
      const tbl = findAll(target, "a:tbl")[0];
      if (tbl) patchTable(tbl, s.table, orig.table ?? null);
    }
    if (s.kind === "table" && s.table?.styleInfo && tableStyleKey(orig.table) !== tableStyleKey(s.table)) {
      const tbl = findAll(target, "a:tbl")[0];
      let tblPr = child(tbl, "a:tblPr");
      if (tbl && !tblPr) {
        tblPr = el("a:tblPr");
        tbl.children.unshift(tblPr);
      }
      if (tblPr) patchTblPr(tblPr, s.table.styleInfo);
    }
    return true;
  }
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
  /** Ghi bất đồng bộ (workbook nhúng của biểu đồ) phải xong trước khi đóng gói. */
  pending: Promise<unknown>[];
}

/** Ghi chart part (+ workbook nhúng). Dùng lại part cũ nếu có, không thì tạo mới. Trả về đường dẫn part. */
function writeChartPart(ctx: SlideCtx, m: ChartModel, existing?: string): string {
  const path_ = existing && ctx.zip.file(existing) ? existing : freePartName(ctx.zip, "ppt/charts", "chart", "xml");
  // workbook nhúng: dùng lại nếu chart cũ đã có, không thì tạo mới
  const relsP = relsPathOf(path_);
  let embedPath: string | undefined;
  const oldRels = ctx.zip.file(relsP);
  const relsDocP = oldRels
    ? oldRels.async("string").then((x) => parseXml(x))
    : Promise.resolve(parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_REL}"></Relationships>`));
  ctx.zip.file(path_, " "); // giữ chỗ để freePartName không trùng
  ctx.ct.addOverride(path_, CT_CHART);
  ctx.ct.ensureDefault("xlsx", CT_XLSX);
  // Đặt trước tên workbook nhúng (đồng bộ) để nhiều biểu đồ trong một lần lưu không trùng tên.
  let reserved: string;
  let k = 1;
  do reserved = `ppt/embeddings/Microsoft_Excel_Worksheet${k++}.xlsx`;
  while (ctx.zip.file(reserved));
  ctx.zip.file(reserved, " ");
  ctx.pending.push(
    (async () => {
      const relsDoc = await relsDocP;
      let pkg = childrenNamed(relsDoc.root, "Relationship").find((r) => attr(r, "Type") === REL_PACKAGE);
      if (pkg && attr(pkg, "TargetMode") !== "External") {
        embedPath = resolvePath(path_, attr(pkg, "Target") ?? "");
        ctx.zip.remove(reserved);
      } else {
        embedPath = reserved;
        if (pkg) removeChild(relsDoc.root, pkg);
        pkg = el("Relationship", { Id: nextRid(relsDoc), Type: REL_PACKAGE, Target: relativePath(path_, embedPath) });
        relsDoc.root.children.push(pkg);
      }
      const rid = attr(pkg, "Id") ?? "rId1";
      ctx.zip.file(path_, enc(buildChartXml(m, { embedRid: rid })));
      ctx.zip.file(relsP, enc(serializeXml(relsDoc)));
      ctx.zip.file(embedPath!, await buildChartWorkbook(m));
    })(),
  );
  return path_;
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
  if (s.kind === "chart" && s.chart) {
    const chartPath = writeChartPart(ctx, s.chart);
    const rid = addRel(ctx.rels, REL_CHART, relativePath(ctx.slidePath, chartPath));
    const pxf = el("p:xfrm");
    setXfrm(pxf, { ...s, rot: 0 });
    return el("p:graphicFrame", {}, [
      el("p:nvGraphicFramePr", {}, [el("p:cNvPr", { id, name: s.name || `Biểu đồ ${id}` }), el("p:cNvGraphicFramePr"), el("p:nvPr")]),
      pxf,
      el("a:graphic", {}, [el("a:graphicData", { uri: CHART_URI }, [el("c:chart", { "xmlns:c": CHART_URI, "r:id": rid })])]),
    ]);
  }
  if (s.kind === "table" && s.table) return buildTableFrame(s, id);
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
function patchSlide(doc: XDoc, slide: Slide, original: Map<string, string>, ctx: SlideCtx, forceWrite: boolean, slideOrig?: string): boolean {
  let changed = forceWrite;
  const o = slideOrig ? JSON.parse(slideOrig) : { t: null, bg: null, bgRef: null, bgImg: null, notes: "" };
  const n = JSON.parse(slideSnapshot(slide));
  if (JSON.stringify(o.t) !== JSON.stringify(n.t)) {
    writeTransition(doc.root, slide.transition);
    changed = true;
  }
  if (o.bg !== n.bg || o.bgRef !== n.bgRef || o.bgImg !== n.bgImg) {
    writeBackground(doc, slide, ctx);
    changed = true;
  }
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
  // Id mới không trùng id còn được tham chiếu trong p:timing (hình đã xóa nhưng hoạt ảnh cũ còn trỏ tới).
  const timingSpids = findAll(child(doc.root, "p:timing"), "p:spTgt").map((t) => Number(attr(t, "spid"))).filter(Number.isFinite);
  let nextId = Math.max(maxSpId(tree), ...timingSpids) + 1;
  const ordered: XEl[] = [];
  const spids = new Map<string, number>();
  const textSpids = new Set<number>();
  for (const s of slide.shapes) {
    let node = nodes.get(s.id);
    if (node) {
      const orig = original.get(s.id);
      if (patchShape(node, s, orig)) changed = true;
      if (s.kind === "chart" && s.chart && !s.chart.readOnlyReason && orig) {
        const o = JSON.parse(orig).chart;
        const cur = JSON.parse(snapshotOf(s)).chart;
        if (JSON.stringify(o) !== JSON.stringify(cur)) {
          // Sửa dữ liệu biểu đồ: dựng lại chart part. Slide nhân bản đã có bản chart riêng (clonePart).
          const rid = attr(findAll(node, "c:chart")[0], "r:id");
          const rel = childrenNamed(ctx.rels.doc.root, "Relationship").find((r) => attr(r, "Id") === rid);
          const target = rel ? resolvePath(ctx.slidePath, attr(rel, "Target") ?? "") : s.chart.target;
          writeChartPart(ctx, s.chart, target);
        }
      }
    } else {
      const built = buildShape(s, nextId++, ctx);
      if (!built) continue;
      node = built;
      changed = true;
    }
    ordered.push(node);
    const cnv = findAll(node, "p:cNvPr")[0];
    const sid = Number(attr(cnv, "id"));
    if (Number.isFinite(sid)) {
      spids.set(s.id, sid);
      if (node.name === "p:sp" && child(node, "p:txBody")) textSpids.add(sid);
    }
    const walkKids = (list: Shape[] | undefined) => list?.forEach((c) => {
      if (c.spId !== undefined && !spids.has(c.id)) spids.set(c.id, c.spId);
      walkKids(c.children);
    });
    walkKids(s.children);
  }
  if ((o.an ?? "[]") !== n.an || (slide.anims ?? []).some((a) => a.target !== "" && !spids.has(a.target))) {
    // Hiệu ứng theo đoạn trỏ ra ngoài số đoạn hiện có (chữ đã sửa) → bỏ, không ghi p:pRg lỗi.
    const paraCount = new Map<string, number>();
    const walkP = (list: Shape[]) => list.forEach((x) => {
      paraCount.set(x.id, x.paragraphs?.length ?? 0);
      if (x.children) walkP(x.children);
    });
    walkP(slide.shapes);
    const animsOk = (slide.anims ?? []).filter((a) => a.para === undefined || a.raw || a.para < (paraCount.get(a.target) ?? 0));
    const shapeById = new Map<string, Shape>();
    const walkS = (list: Shape[]) => list.forEach((x) => {
      shapeById.set(x.id, x);
      if (x.children) walkS(x.children);
    });
    walkS(slide.shapes);
    // Chạy theo từ/chữ cái: thời điểm "sau hiệu ứng trước" tính cả trễ giữa các phần tử chữ.
    writeSlideAnimations(doc.root, animsOk, (id) => spids.get(id), textSpids, new Set(spids.values()), (a) => iterateUnits(a, shapeById.get(a.target)));
    changed = true;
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
  // Mọi tham chiếu spid trong p:timing phải trỏ tới hình còn trên slide (chuỗi tương tác, bldLst, hiệu ứng giữ nguyên).
  if (pruneTimingTargets(doc.root, new Set(findAll(tree, "p:cNvPr").map((c) => attr(c, "id") ?? "")))) changed = true;
  return changed;
}

/** Nền riêng của slide (p:bg đầu p:cSld): ảnh ưu tiên hơn màu. */
function writeBackground(doc: XDoc, slide: Slide, ctx: SlideCtx) {
  const cSld = child(doc.root, "p:cSld");
  if (!cSld) return;
  const old = child(cSld, "p:bg");
  if (old) removeChild(cSld, old);
  let fill: XEl | null = null;
  if (slide.backgroundImage?.dataUri) {
    let rid: string | undefined;
    const t = slide.backgroundImage.target;
    if (t && ctx.zip.file(t)) {
      const ex = childrenNamed(ctx.rels.doc.root, "Relationship").find((r) => attr(r, "Type") === REL_IMAGE && attr(r, "Target") === relativePath(ctx.slidePath, t));
      rid = ex ? attr(ex, "Id") : addRel(ctx.rels, REL_IMAGE, relativePath(ctx.slidePath, t));
    } else {
      const parts = dataUriParts(slide.backgroundImage.dataUri);
      if (parts) {
        let name: string;
        do name = `ppt/media/taki-bg${ctx.media.n++}.${parts.ext}`;
        while (ctx.zip.file(name));
        ctx.zip.file(name, parts.bytes);
        ctx.ct.ensureDefault(parts.ext, parts.mime);
        rid = addRel(ctx.rels, REL_IMAGE, relativePath(ctx.slidePath, name));
      }
    }
    if (rid) fill = el("a:blipFill", { dpi: "0", rotWithShape: "1" }, [el("a:blip", { "r:embed": rid }), el("a:srcRect"), el("a:stretch", {}, [el("a:fillRect")])]);
  } else if (slide.backgroundRef) {
    fill = el("a:solidFill", {}, [el("a:schemeClr", { val: slide.backgroundRef })]);
  } else if (slide.background) {
    fill = solidFill(slide.background);
  }
  if (!fill) return;
  cSld.children.unshift(el("p:bg", {}, [el("p:bgPr", {}, [fill, el("a:effectLst")])]));
}

function notesParas(textValue: string): XEl[] {
  const lines = textValue.split(/\r?\n/);
  return lines.map((l) => el("a:p", {}, l ? [el("a:r", {}, [el("a:rPr", { lang: "vi-VN", dirty: "0" }), el("a:t", {}, [text(l)])])] : [el("a:endParaRPr", { lang: "vi-VN", dirty: "0" })]));
}

const NOTES_MASTER_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster ${NS_P}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="vi-VN"/><a:t>Ghi chú</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>`;

function notesSlideXml(textValue: string): string {
  const body = notesParas(textValue).map((p) => serializeXml({ prolog: "", root: p, epilog: "" })).join("");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes ${NS_P}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`;
}

interface PresCtx {
  zip: JSZip;
  ct: ContentTypes;
  pres: XDoc;
  presRels: RelsDoc;
  themePath?: string;
  notesMaster?: string | null;
  createdNotesMaster?: boolean;
}

/** notesMaster của bản trình chiếu; tạo mới (kèm theme riêng) nếu tệp chưa có. */
async function ensureNotesMaster(pc: PresCtx): Promise<string> {
  if (pc.notesMaster) return pc.notesMaster;
  const existing = childrenNamed(pc.presRels.doc.root, "Relationship").find((r) => attr(r, "Type") === REL_NOTES_MASTER);
  if (existing) return (pc.notesMaster = resolvePath("ppt/presentation.xml", attr(existing, "Target") ?? ""));
  const nm = freePartName(pc.zip, "ppt/notesMasters", "notesMaster", "xml");
  pc.zip.file(nm, enc(NOTES_MASTER_XML));
  pc.ct.addOverride(nm, CT_NOTES_MASTER);
  // theme riêng cho notesMaster (chép theme của slide master)
  const srcTheme = pc.themePath && pc.zip.file(pc.themePath) ? pc.themePath : Object.keys(pc.zip.files).find((f) => /^ppt\/theme\/theme\d+\.xml$/.test(f));
  const rels: string[] = [];
  if (srcTheme) {
    const th = freePartName(pc.zip, "ppt/theme", "theme", "xml");
    pc.zip.file(th, await pc.zip.file(srcTheme)!.async("uint8array"));
    pc.ct.addOverride(th, CT_THEME);
    rels.push(`<Relationship Id="rId1" Type="${REL_THEME}" Target="${relativePath(nm, th)}"/>`);
  }
  pc.zip.file(relsPathOf(nm), enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_REL}">${rels.join("")}</Relationships>`));
  const rid = addRel(pc.presRels, REL_NOTES_MASTER, relativePath("ppt/presentation.xml", nm));
  let lst = child(pc.pres.root, "p:notesMasterIdLst");
  if (!lst) {
    lst = el("p:notesMasterIdLst");
    const after = child(pc.pres.root, "p:sldMasterIdLst");
    pc.pres.root.children.splice(after ? pc.pres.root.children.indexOf(after) + 1 : 0, 0, lst);
  }
  lst.children = [el("p:notesMasterId", { "r:id": rid })];
  pc.createdNotesMaster = true;
  return (pc.notesMaster = nm);
}

/** Ghi ghi chú người thuyết trình: sửa part hiện có hoặc tạo notesSlide mới. */
async function writeNotes(pc: PresCtx, sctx: SlideCtx, notesPath: string | undefined, value: string) {
  if (notesPath && sctx.zip.file(notesPath)) {
    const doc = parseXml(await sctx.zip.file(notesPath)!.async("string"));
    const body = findAll(doc.root, "p:sp").find((sp) => attr(path(sp, "p:nvSpPr", "p:nvPr", "p:ph"), "type") === "body");
    if (body) {
      let tx = child(body, "p:txBody");
      if (!tx) {
        tx = el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle")]);
        body.children.push(tx);
      }
      tx.children = [...tx.children.filter((c) => !(c.type === "el" && c.name === "a:p")), ...notesParas(value)];
    } else {
      const tree = path(doc.root, "p:cSld", "p:spTree");
      const fresh = parseXml(notesSlideXml(value));
      const sp = findAll(fresh.root, "p:sp")[1];
      if (tree && sp) tree.children.push(sp);
    }
    sctx.zip.file(notesPath, enc(serializeXml(doc)));
    return;
  }
  if (!value) return;
  const nm = await ensureNotesMaster(pc);
  const np = freePartName(sctx.zip, "ppt/notesSlides", "notesSlide", "xml");
  sctx.zip.file(np, enc(notesSlideXml(value)));
  sctx.ct.addOverride(np, CT_NOTES);
  sctx.zip.file(
    relsPathOf(np),
    enc(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${REL_NOTES_MASTER}" Target="${relativePath(np, nm)}"/><Relationship Id="rId2" Type="${REL_SLIDE}" Target="${relativePath(np, sctx.slidePath)}"/></Relationships>`),
  );
  addRel(sctx.rels, REL_NOTES, relativePath(sctx.slidePath, np));
}

/** Co giãn mọi xfrm trong layout/master khi đổi kích thước slide ở chế độ "Thu phóng". */
function scaleXfrms(doc: XDoc, fx: number, fy: number) {
  for (const x of [...findAll(doc.root, "a:xfrm"), ...findAll(doc.root, "p:xfrm")]) {
    const off = child(x, "a:off");
    const ext = child(x, "a:ext");
    if (off) {
      setAttr(off, "x", Math.round(Number(attr(off, "x") ?? 0) * fx));
      setAttr(off, "y", Math.round(Number(attr(off, "y") ?? 0) * fy));
    }
    if (ext) {
      setAttr(ext, "cx", Math.round(Number(attr(ext, "cx") ?? 0) * fx));
      setAttr(ext, "cy", Math.round(Number(attr(ext, "cy") ?? 0) * fy));
    }
    const chOff = child(x, "a:chOff");
    const chExt = child(x, "a:chExt");
    if (chOff) {
      setAttr(chOff, "x", Math.round(Number(attr(chOff, "x") ?? 0) * fx));
      setAttr(chOff, "y", Math.round(Number(attr(chOff, "y") ?? 0) * fy));
    }
    if (chExt) {
      setAttr(chExt, "cx", Math.round(Number(attr(chExt, "cx") ?? 0) * fx));
      setAttr(chExt, "cy", Math.round(Number(attr(chExt, "cy") ?? 0) * fy));
    }
  }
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
 * Biểu đồ của slide đã xóa: bỏ chart part, rels, workbook nhúng và phần phụ (style/colors/userShapes)
 * khi không còn part nào khác (slide, layout, master, chart khác) tham chiếu tới.
 */
async function removeOrphanCharts(zip: JSZip, ct: ContentTypes, candidates: Set<string>) {
  const refCount = async (skip: Set<string>) => {
    const refs = new Map<string, number>();
    for (const f of Object.keys(zip.files)) {
      if (!/_rels\/[^/]+\.rels$/.test(f) || zip.files[f].dir) continue;
      const owner = f.replace(/_rels\/([^/]+)\.rels$/, "$1");
      if (skip.has(owner)) continue;
      const { rels } = await readRels(zip, owner);
      for (const r of rels) if (!r.external) refs.set(r.resolved, (refs.get(r.resolved) ?? 0) + 1);
    }
    return refs;
  };
  const removed = new Set<string>();
  let queue = [...candidates];
  // Lặp: xóa chart → phần phụ của nó có thể thành mồ côi.
  while (queue.length) {
    const refs = await refCount(removed);
    const next: string[] = [];
    for (const part of queue) {
      if (removed.has(part) || !zip.file(part) || refs.has(part)) continue;
      const { rels } = await readRels(zip, part);
      zip.remove(part);
      zip.remove(relsPathOf(part));
      ct.removeOverride(part);
      removed.add(part);
      for (const r of rels) if (!r.external && !removed.has(r.resolved)) next.push(r.resolved);
    }
    queue = next;
  }
}

/**
 * Lưu deck: dựng lại từ bytes gốc + model. Slide không đổi giữ nguyên byte; ID slide được giữ.
 */
export async function savePptx(deck: Deck, handle: PptxHandle): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(handle.bytes);
  /** Gói gốc chỉ đọc: nguồn cho slide nhân bản (slide nguồn có thể đã được vá trong lần lưu này). */
  const orig = await JSZip.loadAsync(handle.bytes);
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
  const pending: Promise<unknown>[] = [];
  let presDirty = false;
  const pc: PresCtx = { zip, ct, pres, presRels, themePath: handle.themePath };

  // ---- theme ----
  if (deck.theme && handle.themePath && JSON.stringify({ c: deck.theme.colors, M: deck.theme.major, m: deck.theme.minor }) !== JSON.stringify({ c: handle.theme.colors, M: handle.theme.major, m: handle.theme.minor })) {
    for (const tp of handle.themePaths?.length ? handle.themePaths : [handle.themePath]) {
      const tdoc = await readXml(zip, tp);
      if (tdoc && patchThemeXml(tdoc, deck.theme)) zip.file(tp, enc(serializeXml(tdoc)));
    }
  }
  // ---- kích thước slide ----
  if (deck.size.cx !== handle.size.cx || deck.size.cy !== handle.size.cy) {
    const sz = child(pres.root, "p:sldSz");
    if (sz) {
      setAttr(sz, "cx", deck.size.cx);
      setAttr(sz, "cy", deck.size.cy);
      const r = deck.size.cx / deck.size.cy;
      setAttr(sz, "type", Math.abs(r - 4 / 3) < 0.01 ? "screen4x3" : undefined);
    }
    presDirty = true;
    if (deck.sizeMode === "scale") {
      const fx = deck.size.cx / handle.size.cx;
      const fy = deck.size.cy / handle.size.cy;
      for (const f of Object.keys(zip.files).filter((x) => /^ppt\/(slideLayouts|slideMasters)\/[^/]+\.xml$/.test(x))) {
        const d = await readXml(zip, f);
        if (!d) continue;
        scaleXfrms(d, fx, fy);
        zip.file(f, enc(serializeXml(d)));
      }
    }
  }

  for (const slide of deck.slides) {
    const loaded = slide.path ? handle.slides.get(slide.path) : undefined;
    if (loaded && !used.has(slide.path!)) {
      used.add(slide.path!);
      const doc = (await readXml(zip, slide.path!))!;
      const rels = await loadRelsDoc(zip, slide.path!);
      const sctx: SlideCtx = { zip, slidePath: slide.path!, rels, ct, media, pending };
      if (patchSlide(doc, slide, loaded.original, sctx, false, loaded.slideOrig)) zip.file(slide.path!, enc(serializeXml(doc)));
      if ((slide.notesText ?? "") !== JSON.parse(loaded.slideOrig).notes) await writeNotes(pc, sctx, loaded.notesPath, slide.notesText ?? "");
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
    let slideOrig: string | undefined;
    let notesPath: string | undefined;
    if (srcPath) {
      doc = parseXml(await orig.file(srcPath)!.async("string"));
      const srcRels = await readRels(orig, srcPath);
      rels = await loadRelsDoc(zip, newPath);
      rels.doc = srcRels.doc ? { ...srcRels.doc, root: clone(srcRels.doc.root) } : rels.doc;
      // Ghi chú và biểu đồ: sao chép part riêng cho slide mới (không dùng chung với slide nguồn).
      for (const r of childrenNamed(rels.doc.root, "Relationship")) {
        const type = attr(r, "Type") ?? "";
        if (attr(r, "TargetMode") === "External") continue;
        const target = resolvePath(srcPath, attr(r, "Target") ?? "");
        if (type === REL_NOTES) {
          const copy = await clonePart(zip, ct, target, { from: srcPath, to: newPath }, orig);
          if (copy) {
            setAttr(r, "Target", relativePath(newPath, copy));
            notesPath = copy;
          } else removeChild(rels.doc.root, r);
        } else if (/\/chart$/.test(type)) {
          const copy = await clonePart(zip, ct, target, undefined, orig);
          if (copy) setAttr(r, "Target", relativePath(newPath, copy));
          // workbook nhúng của biểu đồ cũng phải là bản riêng
          if (copy) {
            const cr = await readRels(zip, copy);
            const pkg = cr.rels.find((x) => x.type === REL_PACKAGE && !x.external);
            if (pkg && cr.doc) {
              const ext = pkg.resolved.split(".").pop() ?? "xlsx";
              let n = 1;
              let dst: string;
              do dst = `ppt/embeddings/Microsoft_Excel_Worksheet_copy${n++}.${ext}`;
              while (zip.file(dst));
              const src = orig.file(pkg.resolved);
              if (src) {
                zip.file(dst, await src.async("uint8array"));
                for (const rr of childrenNamed(cr.doc.root, "Relationship")) if (attr(rr, "Id") === pkg.id) setAttr(rr, "Target", relativePath(copy, dst));
                zip.file(relsPathOf(copy), enc(serializeXml(cr.doc)));
              }
            }
          }
        }
      }
      // các quan hệ khác: đường dẫn tương đối giữ nguyên vì cùng thư mục ppt/slides
      rels.dirty = true;
      original = handle.slides.get(srcPath)!.original;
      slideOrig = handle.slides.get(srcPath)!.slideOrig;
    } else {
      doc = parseXml(BLANK_SLIDE);
      rels = await loadRelsDoc(zip, newPath);
      const layout = await pickLayout(zip, slide.layoutPath);
      if (layout) addRel(rels, REL_LAYOUT, relativePath(newPath, layout));
      rels.dirty = true;
    }
    const sctx: SlideCtx = { zip, slidePath: newPath, rels, ct, media, pending };
    patchSlide(doc, slide, original, sctx, true, slideOrig);
    if ((slide.notesText ?? "") !== (slideOrig ? JSON.parse(slideOrig).notes : "")) await writeNotes(pc, sctx, notesPath, slide.notesText ?? "");
    zip.file(newPath, enc(serializeXml(doc)));
    zip.file(rels.path, enc(serializeXml(rels.doc)));
    ct.addOverride(newPath, CT_SLIDE);
    const rid = addRel(presRels, REL_SLIDE, relativePath("ppt/presentation.xml", newPath));
    newList.push(el("p:sldId", { id: ++maxSldId, "r:id": rid }));
    presDirty = true;
  }

  // xóa slide bị bỏ
  const droppedCharts = new Set<string>();
  for (const [p] of handle.slides) {
    if (used.has(p)) continue;
    presDirty = true;
    const { rels } = await readRels(zip, p);
    for (const r of rels) if (r.type === REL_CHART && !r.external) droppedCharts.add(r.resolved);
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

  if (pc.createdNotesMaster) presDirty = true;
  const oldList = childrenNamed(sldIdLst, "p:sldId");
  if (presDirty || oldList.length !== newList.length || oldList.some((n, i) => n !== newList[i])) {
    sldIdLst.children = newList;
    syncSections(pres, newList.map((n) => attr(n, "id") ?? ""));
    zip.file("ppt/presentation.xml", enc(serializeXml(pres)));
  }
  if (presRels.dirty) zip.file(presRels.path, enc(serializeXml(presRels.doc)));
  await Promise.all(pending);
  if (droppedCharts.size) await removeOrphanCharts(zip, ct, droppedCharts);
  // Override trỏ tới part không tồn tại (pptxgenjs sinh slideMaster2..n) khiến PowerPoint đòi sửa tệp.
  for (const o of childrenNamed(ct.doc.root, "Override")) {
    const pn = (attr(o, "PartName") ?? "").replace(/^\//, "");
    if (pn && !zip.file(pn)) ct.removeOverride(pn);
  }
  if (ct.dirty) zip.file("[Content_Types].xml", enc(serializeXml(ct.doc)));
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 }, mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
}
