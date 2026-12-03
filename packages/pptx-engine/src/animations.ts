/* =====================================================================
 * Hoạt ảnh đối tượng (p:timing, chuỗi chính mainSeq).
 * Đọc thành danh sách hiệu ứng có thứ tự: kiểu (vào/nhấn mạnh/thoát), mẫu (xuất hiện, mờ dần, bay vào,
 * quét, thu phóng, nhịp đập), kích hoạt (khi bấm / cùng lúc / sau hiệu ứng trước), thời lượng, độ trễ.
 * Hiệu ứng ngoài danh sách hỗ trợ (đường chuyển động, theo đoạn văn, có âm thanh, lặp…) giữ nguyên
 * XML gốc và chỉ xem. Khi lưu: chỉ dựng lại p:timing nếu danh sách hiệu ứng đã đổi; phần ngoài
 * chuỗi chính (chuỗi tương tác…) giữ nguyên.
 * ===================================================================== */

import type { Shape } from "./model";
import { attr, child, childrenNamed, el, els, findAll, parseXml, serializeNode, setAttr, text, type XEl, type XNode } from "./xml";

export type AnimPreset = "appear" | "fade" | "fly" | "wipe" | "zoom" | "pulse" | "spin" | "grow";
export type AnimClass = "entr" | "emph" | "exit";
export type AnimTrigger = "click" | "with" | "after";
/** Hướng bay/quét: từ trên, dưới, trái, phải. */
export type AnimDir = "t" | "b" | "l" | "r";

export interface SlideAnimation {
  /** Mã trong phiên sửa. */
  id: string;
  /** Shape.id của đối tượng. */
  target: string;
  cls: AnimClass;
  /** null: hiệu ứng không hỗ trợ sửa (giữ nguyên XML gốc). */
  preset: AnimPreset | null;
  dir?: AnimDir;
  trigger: AnimTrigger;
  /** ms */
  duration: number;
  /** ms */
  delay: number;
  /** XML p:par gốc của hiệu ứng không hỗ trợ. */
  raw?: string;
  /** Tên hiển thị của hiệu ứng không hỗ trợ. */
  label?: string;
  /** Chỉ số đoạn văn đích (dựng theo đoạn: p:txEl/p:pRg, bldP build="p"). */
  para?: number;
  /** Shape.id của hình kích hoạt (chuỗi tương tác "khi bấm vào hình"). Không đặt: thuộc chuỗi chính. */
  onShape?: string;
  /** Thông tin phát lấy từ XML (đường chuyển động, xoay, phóng, đổi màu, lặp, âm thanh) — chỉ để phát, không ghi lại. */
  fx?: AnimFx;
  /** Chạy chữ theo từ / chữ cái (p:iterate type="wd"/"lt"). Không đặt: cả đối tượng (hoặc cả đoạn) một lúc. */
  iterate?: AnimIterate;
}

/**
 * Chạy theo từ/chữ cái: mỗi phần tử chạy hiệu ứng với thời lượng `duration`, phần tử sau bắt đầu trễ hơn một khoảng
 * `pct` × thời lượng (p:tmPct, val/100000) hoặc `ms` mili giây (p:tmAbs).
 */
export interface AnimIterate {
  type: "wd" | "lt";
  /** Khoảng trễ giữa hai phần tử theo tỉ lệ thời lượng (0–1). */
  pct?: number;
  /** Khoảng trễ tuyệt đối (ms) — ưu tiên hơn `pct`. */
  ms?: number;
  /** Chạy ngược (từ phần tử cuối) — chỉ đọc từ tệp. */
  backwards?: boolean;
}

/** Khoảng trễ (ms) giữa hai phần tử liên tiếp khi chạy theo từ/chữ cái. */
export function iterateGap(a: Pick<SlideAnimation, "iterate" | "duration">): number {
  const it = a.iterate;
  if (!it) return 0;
  if (it.ms !== undefined) return Math.max(0, it.ms);
  // Hiệu ứng thời lượng 0 (Xuất hiện): % của 0 là 0 → mọi phần tử hiện cùng lúc; dùng trễ mặc định như khi tạo mới.
  if (!(a.duration > 0)) return ITERATE_ZERO_DURATION_MS;
  return Math.max(0, (it.pct ?? 0.1) * a.duration);
}

/** Trễ mặc định giữa hai phần tử (ms, p:tmAbs) cho hiệu ứng có thời lượng 0 (Xuất hiện theo từ/chữ cái). */
export const ITERATE_ZERO_DURATION_MS = 50;
/** Trên ngưỡng này (phần tử/hình), chạy theo từ/chữ cái lùi về theo đoạn — cả khi tính thời gian lẫn khi vẽ (tránh hàng chục nghìn hoạt ảnh). */
export const MAX_ITERATE_UNITS = 2000;

/** Hình có đủ ít phần tử chữ (đếm trên mọi đoạn) để tách theo `type` không. */
export function iterateSplittable(shape: Pick<Shape, "paragraphs"> | undefined, type: "wd" | "lt"): boolean {
  let n = 0;
  for (const p of shape?.paragraphs ?? []) {
    n += textUnitRanges(p.runs.map((r) => r.text).join(""), type).length;
    if (n > MAX_ITERATE_UNITS) return false;
  }
  return true;
}

/**
 * Vị trí [đầu, cuối) của từng phần tử chữ: "wd" = cụm ký tự không phải khoảng trắng; "lt" = cụm grapheme (Intl.Segmenter)
 * không phải khoảng trắng — dấu tiếng Việt dạng tổ hợp (U+0300…) luôn đi cùng chữ gốc.
 */
export function textUnitRanges(text: string, type: "wd" | "lt"): [number, number][] {
  const out: [number, number][] = [];
  if (!text) return out;
  if (type === "wd") {
    for (const m of text.matchAll(/\S+/gu)) out.push([m.index!, m.index! + m[0].length]);
    return out;
  }
  const Seg = (Intl as unknown as { Segmenter?: new (l: string, o: { granularity: "grapheme" }) => { segment(t: string): Iterable<{ segment: string; index: number }> } }).Segmenter;
  if (Seg) {
    for (const g of new Seg("vi", { granularity: "grapheme" }).segment(text)) if (/\S/u.test(g.segment)) out.push([g.index, g.index + g.segment.length]);
    return out;
  }
  // Dự phòng: điểm mã + dấu tổ hợp theo sau.
  let i = 0;
  for (const ch of text.match(/\P{M}\p{M}*|\p{M}+/gu) ?? []) {
    if (/\S/u.test(ch)) out.push([i, i + ch.length]);
    i += ch.length;
  }
  return out;
}

/** Số phần tử chữ mà hiệu ứng chạy qua (đoạn đích hoặc mọi đoạn của hình); 1 nếu không chạy theo từ/chữ cái. */
export function iterateUnits(a: Pick<SlideAnimation, "iterate" | "para">, shape: Pick<Shape, "paragraphs"> | undefined): number {
  if (!a.iterate || !shape?.paragraphs) return 1;
  if (!iterateSplittable(shape, a.iterate.type)) return 1;
  const paras = a.para !== undefined ? shape.paragraphs.slice(a.para, a.para + 1) : shape.paragraphs;
  let n = 0;
  for (const p of paras) n += textUnitRanges(p.runs.map((r) => r.text).join(""), a.iterate.type).length;
  return Math.max(1, n);
}

/** Tổng thời gian của hiệu ứng (kể cả trễ giữa các phần tử khi chạy theo từ/chữ cái), chưa tính lặp. */
export function effectSpan(a: Pick<SlideAnimation, "iterate" | "duration">, units = 1): number {
  return Math.max(0, a.duration) + (a.iterate && units > 1 ? iterateGap(a) * (units - 1) : 0);
}

/** Số phần tử chữ của từng hiệu ứng (để tính thời gian chạy theo từ/chữ cái); mặc định 1. */
export type UnitsOf = (a: SlideAnimation) => number;

export interface AnimFx {
  /** Đường chuyển động p:animMotion@path (tọa độ theo tỉ lệ kích thước slide, tương đối vị trí hình). */
  motion?: string;
  /** Góc xoay (độ) của p:animRot@by. */
  rotate?: number;
  /** Tỉ lệ p:animScale/p:by (1 = 100%). */
  scale?: [number, number];
  /** Màu đích (hex) của p:animClr và thuộc tính đổi màu. */
  color?: string;
  colorProp?: "fill" | "text" | "line";
  /** Số lần lặp (repeatCount/1000) hoặc lặp đến hết bước. */
  repeat?: number | "indefinite";
  /** Tự đảo chiều sau mỗi lượt (autoRev). */
  autoRev?: boolean;
  /** Âm thanh nhúng: r:embed của p:sndTgt (trình nạp phân giải thành đường dẫn part trong `soundPart`). */
  soundRid?: string;
  soundPart?: string;
  soundName?: string;
}

/** Khóa đích hiển thị của hiệu ứng: hình, hoặc "hình#số đoạn" khi dựng theo đoạn. */
export const animTargetKey = (a: Pick<SlideAnimation, "target" | "para">) => (a.para !== undefined ? `${a.target}#${a.para}` : a.target);

export const ANIM_PRESET_LABEL: Record<AnimPreset, string> = { appear: "Xuất hiện", fade: "Mờ dần", fly: "Bay vào", wipe: "Quét", zoom: "Thu phóng", pulse: "Nhịp đập", spin: "Xoay tròn", grow: "Phóng to" };
export const ANIM_CLASS_LABEL: Record<AnimClass, string> = { entr: "Vào", emph: "Nhấn mạnh", exit: "Thoát" };
export const ANIM_TRIGGER_LABEL: Record<AnimTrigger, string> = { click: "Khi bấm", with: "Cùng hiệu ứng trước", after: "Sau hiệu ứng trước" };
export const ANIM_DIR_LABEL: Record<AnimDir, string> = { b: "Từ dưới", t: "Từ trên", l: "Từ trái", r: "Từ phải" };

/** Mẫu hợp lệ theo kiểu (nhịp đập chỉ là nhấn mạnh; còn lại là vào/thoát). */
export function presetsFor(cls: AnimClass): AnimPreset[] {
  return cls === "emph" ? ["pulse", "spin", "grow"] : ["appear", "fade", "fly", "wipe", "zoom"];
}
export const presetHasDir = (p: AnimPreset | null) => p === "fly" || p === "wipe";
/** Thời lượng mặc định theo PowerPoint (ms). */
export const defaultDuration = (p: AnimPreset) => (p === "appear" ? 0 : p === "spin" || p === "grow" ? 2000 : 500);

const PRESET_ID: Record<AnimPreset, number> = { appear: 1, fly: 2, fade: 10, wipe: 22, pulse: 26, zoom: 53, spin: 8, grow: 6 };
const DIR_SUBTYPE: Record<AnimDir, number> = { t: 1, r: 2, b: 4, l: 8 };
const SUBTYPE_DIR: Record<string, AnimDir> = { "1": "t", "2": "r", "4": "b", "8": "l" };
const CLASS_VI: Record<string, string> = { entr: "Vào", exit: "Thoát", emph: "Nhấn mạnh", path: "Đường chuyển động", mediacall: "Điều khiển media", verb: "Hành động" };

let seq = 0;
export const newAnimId = () => `an${Date.now().toString(36)}${(seq++).toString(36)}`;

/* ---------- Đọc ---------- */

function mainSeqCTn(timing: XEl | undefined): XEl | undefined {
  if (!timing) return undefined;
  return findAll(timing, "p:cTn").find((c) => attr(c, "nodeType") === "mainSeq");
}

function condDelay(ctn: XEl | undefined): number {
  const cond = childrenNamed(child(ctn, "p:stCondLst"), "p:cond")[0];
  const d = Number(attr(cond, "delay") ?? 0);
  return Number.isFinite(d) ? Math.max(0, d) : 0;
}

const EFFECT_ATTRS = new Set(["id", "presetID", "presetClass", "presetSubtype", "fill", "grpId", "nodeType"]);

/** p:iterate của hiệu ứng (con trực tiếp của p:cTn): chỉ theo từ/chữ cái; type="el" (mặc định) bỏ qua. */
export function readIterate(ctn: XEl | undefined): AnimIterate | undefined {
  const it = child(ctn, "p:iterate");
  const type = attr(it, "type");
  if (!it || (type !== "wd" && type !== "lt")) return undefined;
  const out: AnimIterate = { type };
  const abs = Number(attr(child(it, "p:tmAbs"), "val"));
  const pct = Number(attr(child(it, "p:tmPct"), "val"));
  if (child(it, "p:tmAbs") && Number.isFinite(abs) && abs >= 0) out.ms = Math.min(60_000, abs);
  else if (child(it, "p:tmPct") && Number.isFinite(pct) && pct >= 0) out.pct = Math.min(1, pct / 100000);
  else out.pct = 0.1;
  if (attr(it, "backwards") === "1" || attr(it, "backwards") === "true") out.backwards = true;
  return out;
}

/** p:iterate dựng lại được: type wd/lt, không chạy ngược, đúng một mốc thời gian tmPct/tmAbs. */
function simpleIterate(it: XEl): boolean {
  if (it.attrs.some(([k]) => k !== "type")) return false;
  const t = attr(it, "type");
  if (t !== "wd" && t !== "lt") return false;
  const kids = els(it);
  return kids.length === 1 && (kids[0].name === "p:tmPct" || kids[0].name === "p:tmAbs") && Number.isFinite(Number(attr(kids[0], "val")));
}
const BEHAVIORS = new Set(["p:set", "p:animEffect", "p:anim", "p:animScale", "p:animRot"]);

/** Hiệu ứng có cấu trúc đơn giản (không lặp, không âm thanh, không theo đoạn, không làm mờ sau…) để có thể dựng lại. */
function simpleEffect(ctn: XEl): boolean {
  if (ctn.attrs.some(([k]) => !EFFECT_ATTRS.has(k))) return false;
  if (els(ctn).some((c) => c.name !== "p:stCondLst" && c.name !== "p:childTnLst" && !(c.name === "p:iterate" && simpleIterate(c)))) return false;
  const kids = els(child(ctn, "p:childTnLst"));
  if (!kids.length || kids.some((k) => !BEHAVIORS.has(k.name))) return false;
  for (const t of findAll(ctn, "p:spTgt")) if (els(t).length && paraOf(t) === undefined) return false;
  for (const c of findAll(ctn, "p:cTn")) if (c !== ctn && (attr(c, "repeatCount") || attr(c, "autoRev") === "1" && attr(ctn, "presetID") !== "26")) return false;
  return true;
}

function effectDuration(ctn: XEl): number {
  let d = 0;
  for (const c of findAll(child(ctn, "p:childTnLst"), "p:cTn")) {
    const v = Number(attr(c, "dur"));
    if (Number.isFinite(v) && v > 1) d = Math.max(d, v * (attr(c, "autoRev") === "1" ? 2 : 1) + condDelay(c));
  }
  return d;
}

/** Đoạn đích của p:spTgt dạng p:txEl/p:pRg st=end (một đoạn); undefined nếu không phải. */
function paraOf(t: XEl | undefined): number | undefined {
  const kids = els(t);
  if (kids.length !== 1 || kids[0].name !== "p:txEl") return undefined;
  const pr = els(kids[0]);
  if (pr.length !== 1 || pr[0].name !== "p:pRg") return undefined;
  const st = Number(attr(pr[0], "st"));
  return Number.isInteger(st) && st >= 0 && attr(pr[0], "end") === String(st) ? st : undefined;
}

const hexOf = (c: XEl | undefined): string | undefined => {
  const v = attr(child(c, "a:srgbClr"), "val");
  return v && /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : undefined;
};

/** Thông tin phát của một hiệu ứng (đọc được cả khi hiệu ứng chỉ giữ nguyên XML). */
export function readFx(ctn: XEl): AnimFx | undefined {
  const fx: AnimFx = {};
  const motion = findAll(ctn, "p:animMotion")[0];
  const path = attr(motion, "path");
  if (path && path.length < 4000) fx.motion = path;
  const rot = Number(attr(findAll(ctn, "p:animRot")[0], "by"));
  if (Number.isFinite(rot) && rot) fx.rotate = rot / 60000;
  const by = child(findAll(ctn, "p:animScale")[0], "p:by");
  if (by) {
    const x = Number(attr(by, "x")), y = Number(attr(by, "y"));
    if (Number.isFinite(x) && Number.isFinite(y) && x > 0 && y > 0) fx.scale = [x / 100000, y / 100000];
  }
  const clr = findAll(ctn, "p:animClr")[0];
  if (clr) {
    const c = hexOf(child(clr, "p:to"));
    const an = findAll(clr, "p:attrName").map((n) => n.children.map((x) => (x.type === "text" ? x.raw : "")).join(""))[0] ?? "";
    if (c) {
      fx.color = c;
      fx.colorProp = /stroke/.test(an) ? "line" : /^style\.color$/.test(an) ? "text" : "fill";
    }
  }
  for (const c of [ctn, ...findAll(child(ctn, "p:childTnLst"), "p:cTn")]) {
    const r = attr(c, "repeatCount");
    if (r === "indefinite") fx.repeat = "indefinite";
    else if (r && Number(r) > 1000 && fx.repeat !== "indefinite") fx.repeat = Math.max(Number(fx.repeat ?? 0), Math.min(100, Number(r) / 1000));
    if (attr(c, "autoRev") === "1" && attr(ctn, "presetID") !== "26") fx.autoRev = true;
  }
  const snd = findAll(ctn, "p:sndTgt")[0];
  if (snd && attr(snd, "r:embed")) {
    fx.soundRid = attr(snd, "r:embed");
    fx.soundName = attr(snd, "name");
  }
  return Object.keys(fx).length ? fx : undefined;
}

function readSeq(seq: XEl, byId: Map<string, string>, out: SlideAnimation[], onShape?: string) {
  for (const click of childrenNamed(child(seq, "p:childTnLst"), "p:par")) {
    for (const step of childrenNamed(child(child(click, "p:cTn"), "p:childTnLst"), "p:par")) {
      for (const eff of childrenNamed(child(child(step, "p:cTn"), "p:childTnLst"), "p:par")) {
        const ctn = child(eff, "p:cTn");
        if (!ctn) continue;
        const clsRaw = attr(ctn, "presetClass") ?? "";
        const node = attr(ctn, "nodeType");
        const trigger: AnimTrigger = node === "withEffect" ? "with" : node === "afterEffect" ? "after" : "click";
        const spTgt = findAll(ctn, "p:spTgt")[0];
        const spid = attr(spTgt, "spid");
        const target = (spid && byId.get(spid)) ?? "";
        const para = paraOf(spTgt);
        // Đường chuyển động / hành động / điều khiển media không đổi trạng thái hiện–ẩn: xếp như nhấn mạnh.
        const cls: AnimClass = clsRaw === "exit" ? "exit" : clsRaw === "entr" ? "entr" : "emph";
        const pid = Number(attr(ctn, "presetID") ?? -1);
        const sub = attr(ctn, "presetSubtype") ?? "0";
        let preset: AnimPreset | null = null;
        let dir: AnimDir | undefined;
        if ((clsRaw === "entr" || clsRaw === "exit") && simpleEffect(ctn)) {
          if (pid === 1) preset = "appear";
          else if (pid === 10) preset = "fade";
          else if (pid === 53) preset = "zoom";
          else if ((pid === 2 || pid === 22) && SUBTYPE_DIR[sub]) {
            preset = pid === 2 ? "fly" : "wipe";
            dir = SUBTYPE_DIR[sub];
          }
        } else if (clsRaw === "emph" && simpleEffect(ctn)) {
          const kids = els(child(ctn, "p:childTnLst"));
          const by = child(kids[0], "p:by");
          if (pid === 26) preset = "pulse";
          else if (pid === 8 && kids.length === 1 && kids[0].name === "p:animRot" && attr(kids[0], "by") === "21600000") preset = "spin";
          else if (pid === 6 && kids.length === 1 && kids[0].name === "p:animScale" && attr(by, "x") === "150000" && attr(by, "y") === "150000") preset = "grow";
        }
        const a: SlideAnimation = { id: newAnimId(), target, cls, preset, trigger, duration: preset === "appear" ? 0 : effectDuration(ctn), delay: condDelay(ctn) };
        if (dir) a.dir = dir;
        if (para !== undefined) a.para = para;
        const iterate = readIterate(ctn);
        if (iterate) a.iterate = iterate;
        if (onShape) a.onShape = onShape;
        if (!preset) {
          a.raw = serializeNode(eff);
          a.label = `${CLASS_VI[clsRaw] ?? (clsRaw || "Hiệu ứng")} · mẫu ${pid >= 0 ? pid : "?"} (chỉ xem)`;
          const fx = readFx(ctn);
          if (fx) a.fx = fx;
        }
        out.push(a);
      }
    }
  }
}

/** Hình kích hoạt (spid) của chuỗi tương tác "khi bấm vào hình"; undefined nếu chuỗi kích hoạt kiểu khác (dấu trang media…). */
function interactiveTrigger(ctn: XEl): string | undefined {
  const conds = childrenNamed(child(ctn, "p:stCondLst"), "p:cond");
  if (conds.length !== 1 || attr(conds[0], "evt") !== "onClick") return undefined;
  const t = findAll(conds[0], "p:spTgt")[0];
  return t && !els(t).length ? attr(t, "spid") : undefined;
}

/** Đọc chuỗi hiệu ứng chính và các chuỗi tương tác "khi bấm vào hình" của slide. */
export function readSlideAnimations(root: XEl, shapes: Shape[]): SlideAnimation[] {
  const timing = child(root, "p:timing");
  const main = mainSeqCTn(timing);
  const byId = new Map<string, string>();
  const walk = (list: Shape[]) => {
    for (const s of list) {
      if (s.spId !== undefined) byId.set(String(s.spId), s.id);
      if (s.children) walk(s.children);
    }
  };
  walk(shapes);
  const out: SlideAnimation[] = [];
  if (main) readSeq(main, byId, out);
  for (const c of timing ? findAll(timing, "p:cTn") : []) {
    if (attr(c, "nodeType") !== "interactiveSeq") continue;
    const sp = interactiveTrigger(c);
    const on = sp && byId.get(sp);
    if (on) readSeq(c, byId, out, on);
  }
  return out;
}

/* ---------- Ghi ---------- */

const tgt = (spid: number) => el("p:tgtEl", {}, [el("p:spTgt", { spid })]);
const condList = (delay: number | "indefinite") => el("p:stCondLst", {}, [el("p:cond", { delay })]);
const attrNames = (...names: string[]) => el("p:attrNameLst", {}, names.map((n) => el("p:attrName", {}, [text(n)])));

function setVis(spid: number, visible: boolean, delay = 0): XEl {
  return el("p:set", {}, [
    el("p:cBhvr", {}, [el("p:cTn", { id: 0, dur: 1, fill: "hold" }, [condList(delay)]), tgt(spid), attrNames("style.visibility")]),
    el("p:to", {}, [el("p:strVal", { val: visible ? "visible" : "hidden" })]),
  ]);
}
function animEffect(spid: number, inOut: "in" | "out", filter: string, dur: number): XEl {
  return el("p:animEffect", { transition: inOut, filter }, [el("p:cBhvr", {}, [el("p:cTn", { id: 0, dur }), tgt(spid)])]);
}
function animProp(spid: number, prop: string, from: string, to: string, dur: number): XEl {
  return el("p:anim", { calcmode: "lin", valueType: "num" }, [
    el("p:cBhvr", { additive: "base" }, [el("p:cTn", { id: 0, dur, fill: "hold" }), tgt(spid), attrNames(prop)]),
    el("p:tavLst", {}, [
      el("p:tav", { tm: 0 }, [el("p:val", {}, [el("p:strVal", { val: from })])]),
      el("p:tav", { tm: 100000 }, [el("p:val", {}, [el("p:strVal", { val: to })])]),
    ]),
  ]);
}

const WIPE_FILTER: Record<AnimDir, string> = { t: "wipe(down)", b: "wipe(up)", l: "wipe(right)", r: "wipe(left)" };
const FLY_FROM: Record<AnimDir, [string, string]> = { t: ["ppt_y", "0-#ppt_h/2"], b: ["ppt_y", "1+#ppt_h/2"], l: ["ppt_x", "0-#ppt_w/2"], r: ["ppt_x", "1+#ppt_w/2"] };

/** Hành vi (behaviors) của một hiệu ứng hỗ trợ. */
function behaviors(a: SlideAnimation, spid: number): XEl[] {
  const dur = Math.max(1, Math.round(a.duration));
  const entr = a.cls === "entr";
  const dir = a.dir ?? "b";
  switch (a.preset) {
    case "appear":
      return [setVis(spid, entr)];
    case "fade":
      return entr ? [setVis(spid, true), animEffect(spid, "in", "fade", dur)] : [animEffect(spid, "out", "fade", dur), setVis(spid, false, dur - 1)];
    case "wipe":
      return entr ? [setVis(spid, true), animEffect(spid, "in", WIPE_FILTER[dir], dur)] : [animEffect(spid, "out", WIPE_FILTER[dir], dur), setVis(spid, false, dur - 1)];
    case "fly": {
      const [prop, off] = FLY_FROM[dir];
      const other = prop === "ppt_x" ? "ppt_y" : "ppt_x";
      const self = `#${prop}`;
      return entr
        ? [setVis(spid, true), animProp(spid, prop, off, self, dur), animProp(spid, other, `#${other}`, `#${other}`, dur)]
        : [animProp(spid, prop, self, off, dur), animProp(spid, other, `#${other}`, `#${other}`, dur), setVis(spid, false, dur - 1)];
    }
    case "zoom":
      return entr
        ? [setVis(spid, true), animProp(spid, "ppt_w", "0", "#ppt_w", dur), animProp(spid, "ppt_h", "0", "#ppt_h", dur), animEffect(spid, "in", "fade", dur)]
        : [animProp(spid, "ppt_w", "#ppt_w", "0", dur), animProp(spid, "ppt_h", "#ppt_h", "0", dur), animEffect(spid, "out", "fade", dur), setVis(spid, false, dur - 1)];
    case "pulse": {
      const half = Math.max(1, Math.round(dur / 2));
      return [el("p:animScale", {}, [el("p:cBhvr", {}, [el("p:cTn", { id: 0, dur: half, autoRev: 1, fill: "hold" }), tgt(spid)]), el("p:by", { x: 105000, y: 105000 })])];
    }
    case "spin":
      return [el("p:animRot", { by: 21600000 }, [el("p:cBhvr", {}, [el("p:cTn", { id: 0, dur, fill: "hold" }), tgt(spid), attrNames("r")])])];
    case "grow":
      return [el("p:animScale", {}, [el("p:cBhvr", {}, [el("p:cTn", { id: 0, dur, fill: "hold" }), tgt(spid)]), el("p:by", { x: 150000, y: 150000 })])];
    default:
      return [];
  }
}

function effectPar(a: SlideAnimation, spid: number, grpId: number): XEl {
  const node = a.trigger === "with" ? "withEffect" : a.trigger === "after" ? "afterEffect" : "clickEffect";
  const sub = a.preset === "fly" || a.preset === "wipe" ? DIR_SUBTYPE[a.dir ?? "b"] : a.preset === "zoom" ? 16 : 0;
  const it = a.iterate;
  // Thứ tự trong p:cTn (CT_TLCommonTimeNodeData): stCondLst, endCondLst, endSync, iterate, childTnLst.
  const iterEl = it
    ? [el("p:iterate", { type: it.type }, [it.ms !== undefined ? el("p:tmAbs", { val: Math.max(0, Math.round(it.ms)) }) : el("p:tmPct", { val: Math.max(0, Math.min(100000, Math.round((it.pct ?? 0.1) * 100000))) })])]
    : [];
  const par = el("p:par", {}, [
    el("p:cTn", { id: 0, presetID: PRESET_ID[a.preset!], presetClass: a.cls, presetSubtype: sub, fill: "hold", grpId, nodeType: node }, [
      condList(Math.max(0, Math.round(a.delay))),
      ...iterEl,
      el("p:childTnLst", {}, behaviors(a, spid)),
    ]),
  ]);
  if (a.para !== undefined) for (const t of findAll(par, "p:spTgt")) t.children = [el("p:txEl", {}, [el("p:pRg", { st: a.para, end: a.para })])];
  return par;
}

/** Đặt lại trigger/độ trễ của hiệu ứng giữ nguyên XML (vị trí trong chuỗi có thể đổi). */
function rawPar(a: SlideAnimation): XEl | null {
  try {
    const n = parseXml(a.raw!).root;
    const ctn = child(n, "p:cTn");
    if (ctn) setAttr(ctn, "nodeType", a.trigger === "with" ? "withEffect" : a.trigger === "after" ? "afterEffect" : "clickEffect");
    return n;
  } catch {
    return null;
  }
}

/** Thời điểm kết thúc của hiệu ứng (tính từ đầu bước thời gian chứa nó) để xếp "sau hiệu ứng trước". */
function effectEnd(a: SlideAnimation, units = 1): number {
  return Math.max(0, a.delay) + Math.max(a.preset === "appear" ? 1 : 0, effectSpan(a, units));
}

/**
 * Dựng p:timing mới: thay chuỗi chính và các chuỗi tương tác "khi bấm vào hình" đã đọc; giữ chuỗi tương tác khác (dấu trang media…).
 * `spidOf`: Shape.id → cNvPr id trên slide; `textTargets`: spid của p:sp có chữ (cần p:bldP);
 * `knownSpids`: mọi spid của hình trên slide (chuỗi tương tác kích hoạt bởi các hình này đã được đọc thành hiệu ứng, sẽ ghi lại).
 */
export function writeSlideAnimations(root: XEl, anims: SlideAnimation[], spidOf: (id: string) => number | undefined, textTargets: Set<number>, knownSpids?: Set<number>, unitsOf?: UnitsOf): void {
  const valid = anims.filter((a) => (a.raw ? a.target === "" || spidOf(a.target) !== undefined : !!a.preset && spidOf(a.target) !== undefined) && (!a.onShape || spidOf(a.onShape) !== undefined));
  let timing = child(root, "p:timing");
  // Bỏ chuỗi tương tác đã đọc (sẽ dựng lại từ danh sách hiệu ứng).
  const readTriggers = new Set<number>([...(knownSpids ?? []), ...valid.filter((a) => a.onShape).map((a) => spidOf(a.onShape!)!)]);
  if (timing) {
    for (const seqEl of findAll(timing, "p:seq")) {
      const c = child(seqEl, "p:cTn");
      if (!c || attr(c, "nodeType") !== "interactiveSeq") continue;
      const sp = interactiveTrigger(c);
      if (sp === undefined || !readTriggers.has(Number(sp))) continue;
      const holder = findAll(timing, "p:childTnLst").find((l) => l.children.includes(seqEl));
      if (holder) holder.children.splice(holder.children.indexOf(seqEl), 1);
    }
  }
  const mainA = valid.filter((a) => !a.onShape);
  const groups = new Map<string, SlideAnimation[]>();
  for (const a of valid) if (a.onShape) groups.set(a.onShape, [...(groups.get(a.onShape) ?? []), a]);
  // grpId: mỗi hiệu ứng của cùng một hình một grpId riêng (như PowerPoint), không trùng grpId của hiệu ứng giữ nguyên/chuỗi tương tác.
  // Hiệu ứng theo đoạn của cùng hình dùng chung một grpId (một mục dựng build="p").
  const usedGrp = new Map<number, Set<number>>();
  const markGrp = (spid: number | undefined, g: number) => {
    if (spid === undefined || !Number.isFinite(g)) return;
    if (!usedGrp.has(spid)) usedGrp.set(spid, new Set());
    usedGrp.get(spid)!.add(g);
  };
  for (const a of valid) if (a.raw) markGrp(Number(/spid="(\d+)"/.exec(a.raw)?.[1]), Number(/grpId="(\d+)"/.exec(a.raw)?.[1]));
  const mainNow = mainSeqCTn(timing);
  for (const c of timing ? findAll(child(timing, "p:tnLst"), "p:cTn") : []) {
    if (!attr(c, "presetClass") || (mainNow && findAll(mainNow, "p:cTn").includes(c))) continue;
    markGrp(Number(attr(findAll(c, "p:spTgt")[0], "spid")), Number(attr(c, "grpId")));
  }
  const builds: [number, number, boolean][] = [];
  const paraGrp = new Map<string, number>();
  const grpOf = (a: SlideAnimation, spid: number) => {
    const pk = `${a.onShape ?? ""}|${spid}|${a.cls}|${a.preset}`;
    if (a.para !== undefined && paraGrp.has(pk)) return paraGrp.get(pk)!;
    const set = usedGrp.get(spid) ?? new Set<number>();
    let g = 0;
    while (set.has(g)) g++;
    set.add(g);
    usedGrp.set(spid, set);
    builds.push([spid, g, a.para !== undefined]);
    if (a.para !== undefined) paraGrp.set(pk, g);
    return g;
  };
  const buildClicks = (list: SlideAnimation[], interactive: boolean): XEl[] => {
    const clicks: SlideAnimation[][][] = [];
    for (const a of list) {
      if (a.trigger === "click" || !clicks.length) clicks.push([[a]]);
      else if (a.trigger === "with") clicks[clicks.length - 1][clicks[clicks.length - 1].length - 1].push(a);
      else clicks[clicks.length - 1].push([a]);
    }
    return clicks.map((steps, ci) => {
      let offset = 0;
      const stepEls = steps.map((effs) => {
        const at = offset;
        const kids = effs.map((a, k) => {
          // Hiệu ứng đầu của chuỗi tương tác luôn là "khi bấm".
          const eff = interactive && ci === 0 && k === 0 && steps.indexOf(effs) === 0 ? { ...a, trigger: "click" as const } : a;
          if (!a.preset) return rawPar(eff);
          const spid = spidOf(a.target)!;
          return effectPar(eff, spid, grpOf(a, spid));
        }).filter((x): x is XEl => !!x);
        offset = at + Math.max(...effs.map((x) => effectEnd(x, unitsOf?.(x) ?? 1)));
        return el("p:par", {}, [el("p:cTn", { id: 0, fill: "hold" }, [condList(at), el("p:childTnLst", {}, kids)])]);
      });
      if (interactive) return el("p:par", {}, [el("p:cTn", { id: 0, fill: "hold" }, [condList(0), el("p:childTnLst", {}, stepEls)])]);
      // Nhóm đầu bắt đầu tự động nếu hiệu ứng đầu là "cùng/sau hiệu ứng trước".
      const auto = ci === 0 && steps[0][0].trigger !== "click";
      const st = auto
        ? el("p:stCondLst", {}, [el("p:cond", { delay: "indefinite" }), el("p:cond", { evt: "onBegin", delay: 0 }, [el("p:tn", { val: "MAINSEQ" })])])
        : condList("indefinite");
      return el("p:par", {}, [el("p:cTn", { id: 0, fill: "hold" }, [st, el("p:childTnLst", {}, stepEls)])]);
    });
  };
  const main = mainSeqCTn(timing);
  if (!mainA.length && timing && main) {
    const seqEl = findAll(timing, "p:seq").find((s) => child(s, "p:cTn") === main);
    const holder = seqEl ? findAll(timing, "p:childTnLst").find((l) => l.children.includes(seqEl)) : undefined;
    if (holder && seqEl) holder.children.splice(holder.children.indexOf(seqEl), 1);
  }
  if (!valid.length) {
    if (!timing) return;
    // Nếu p:timing không còn gì khác thì xóa hẳn.
    const rootPar = findAll(timing, "p:cTn").find((c) => attr(c, "nodeType") === "tmRoot");
    const left = rootPar ? els(child(rootPar, "p:childTnLst")).length : 0;
    if (!left) root.children.splice(root.children.indexOf(timing), 1);
    else pruneBld(timing);
    return;
  }
  if (!timing) {
    timing = el("p:timing", {}, [el("p:tnLst", {}, [el("p:par", {}, [el("p:cTn", { id: 0, dur: "indefinite", restart: "never", nodeType: "tmRoot" }, [el("p:childTnLst")])])])]);
    // Thứ tự trong p:sld: cSld, clrMapOvr, transition, timing, extLst.
    const ext = els(root).find((c) => c.name === "p:extLst");
    if (ext) root.children.splice(root.children.indexOf(ext), 0, timing);
    else root.children.push(timing);
  }
  const rootPar = findAll(timing, "p:cTn").find((c) => attr(c, "nodeType") === "tmRoot");
  let list = child(rootPar, "p:childTnLst");
  if (rootPar && !list) {
    list = el("p:childTnLst");
    rootPar.children.push(list);
  }
  if (mainA.length) {
    const seqNode = el("p:seq", { concurrent: 1, nextAc: "seek" }, [
      el("p:cTn", { id: 0, dur: "indefinite", nodeType: "mainSeq" }, [el("p:childTnLst", {}, buildClicks(mainA, false))]),
      el("p:prevCondLst", {}, [el("p:cond", { evt: "onPrev", delay: 0 }, [el("p:tgtEl", {}, [el("p:sldTgt")])])]),
      el("p:nextCondLst", {}, [el("p:cond", { evt: "onNext", delay: 0 }, [el("p:tgtEl", {}, [el("p:sldTgt")])])]),
    ]);
    const oldSeq = main ? findAll(timing, "p:seq").find((s) => child(s, "p:cTn") === main) : undefined;
    const holder = oldSeq ? findAll(timing, "p:childTnLst").find((l) => l.children.includes(oldSeq)) : undefined;
    if (oldSeq && holder) holder.children[holder.children.indexOf(oldSeq)] = seqNode;
    else list?.children.unshift(seqNode);
  }
  for (const [on, group] of groups) {
    const sp = spidOf(on)!;
    const trig = () => el("p:cond", { evt: "onClick", delay: 0 }, [el("p:tgtEl", {}, [el("p:spTgt", { spid: sp })])]);
    list?.children.push(
      el("p:seq", { concurrent: 1, nextAc: "seek" }, [
        el("p:cTn", { id: 0, restart: "whenNotActive", fill: "hold", evtFilter: "cancelBubble", nodeType: "interactiveSeq" }, [
          el("p:stCondLst", {}, [trig()]),
          el("p:endSync", { evt: "end", delay: 0 }, [el("p:rtn", { val: "all" })]),
          el("p:childTnLst", {}, buildClicks(group, true)),
        ]),
        el("p:nextCondLst", {}, [trig()]),
      ]),
    );
  }
  // Danh sách dựng (bldLst): mỗi cặp (p:sp có chữ, grpId) của hiệu ứng cần p:bldP; bỏ mục không còn hiệu ứng tham chiếu.
  pruneBld(timing);
  let bld = child(timing, "p:bldLst");
  for (const [spid, g, byPara] of builds) {
    if (!textTargets.has(spid)) continue;
    if (bld && els(bld).some((b) => attr(b, "spid") === String(spid) && (attr(b, "grpId") ?? "0") === String(g))) continue;
    if (!bld) {
      bld = el("p:bldLst");
      const ext = els(timing).find((c) => c.name === "p:extLst");
      if (ext) timing.children.splice(timing.children.indexOf(ext), 0, bld);
      else timing.children.push(bld);
    }
    bld.children.push(el("p:bldP", byPara ? { spid, grpId: g, build: "p" } : { spid, grpId: g, animBg: 1 }));
  }
  renumber(timing);
}

/** Bỏ mục bldLst không còn hiệu ứng nào (cùng spid và grpId) tham chiếu, trong mọi chuỗi. */
function pruneBld(timing: XEl) {
  const bld = child(timing, "p:bldLst");
  if (!bld) return;
  const pairs = new Set(findAll(child(timing, "p:tnLst"), "p:cTn").filter((c) => attr(c, "presetClass")).map((c) => `${attr(findAll(c, "p:spTgt")[0], "spid")}:${attr(c, "grpId") ?? "0"}`));
  bld.children = bld.children.filter((b) => b.type !== "el" || attr(b, "spid") === undefined || pairs.has(`${attr(b, "spid")}:${attr(b, "grpId") ?? "0"}`));
  if (!els(bld).length) timing.children.splice(timing.children.indexOf(bld), 1);
}

/** Đánh lại id cho mọi p:cTn (duy nhất, tăng dần theo thứ tự tài liệu); cập nhật p:tn tham chiếu. */
function renumber(timing: XEl) {
  const map = new Map<string, number>();
  let n = 1;
  const tns: XEl[] = [];
  const walk = (x: XNode) => {
    if (x.type !== "el") return;
    if (x.name === "p:cTn") {
      const old = attr(x, "id");
      const id = n++;
      if (old && old !== "0" && !map.has(old)) map.set(old, id);
      setAttr(x, "id", id);
    } else if (x.name === "p:tn") tns.push(x);
    x.children.forEach(walk);
  };
  walk(timing);
  const main = findAll(timing, "p:cTn").find((c) => attr(c, "nodeType") === "mainSeq");
  for (const t of tns) {
    const v = attr(t, "val");
    // Mốc onBegin của nhóm tự chạy trỏ tới chuỗi chính.
    if (v === "MAINSEQ" && main) setAttr(t, "val", attr(main, "id")!);
    else if (v && map.has(v)) setAttr(t, "val", map.get(v)!);
  }
}

/* ---------- Phát (trình chiếu) ---------- */

export interface AnimStepEffect {
  anim: SlideAnimation;
  /** ms từ lúc bắt đầu bước. */
  start: number;
}

/** Chia các hiệu ứng (của một chuỗi) thành bước bấm. */
function stepsOf(list: SlideAnimation[], unitsOf?: UnitsOf): { steps: AnimStepEffect[][]; autoFirst: boolean } {
  const steps: AnimStepEffect[][] = [];
  let autoFirst = false;
  let stepStart = 0; // mốc bắt đầu của "bước thời gian" hiện tại trong bước bấm
  let prevEnd = 0;
  list.forEach((a, i) => {
    if (a.trigger === "click" || i === 0) {
      if (i === 0 && a.trigger !== "click") autoFirst = true;
      steps.push([]);
      stepStart = 0;
      prevEnd = 0;
    }
    if (a.trigger === "after") stepStart = prevEnd;
    const start = stepStart + Math.max(0, a.delay);
    steps[steps.length - 1].push({ anim: a, start });
    // Lặp (repeatCount) kéo dài hiệu ứng: "sau hiệu ứng trước" chờ hết các lượt lặp (lặp đến hết bước → tính một lượt).
    const rep = typeof a.fx?.repeat === "number" ? Math.max(1, a.fx.repeat) : 1;
    prevEnd = Math.max(prevEnd, start + Math.max(a.preset === "appear" || !a.preset ? 1 : 0, effectSpan(a, unitsOf?.(a) ?? 1) * rep));
  });
  return { steps, autoFirst };
}

/** Chia chuỗi chính thành các bước bấm: bước 0 (nếu có) là các hiệu ứng tự chạy khi vào slide. */
export function animationSteps(anims: SlideAnimation[], unitsOf?: UnitsOf): { steps: AnimStepEffect[][]; autoFirst: boolean } {
  return stepsOf(anims.filter((a) => !a.onShape), unitsOf);
}

/** Các bước của chuỗi tương tác kích hoạt bởi hình `shapeId` (mỗi lần bấm vào hình chạy một bước). */
export function interactiveSteps(anims: SlideAnimation[], shapeId: string, unitsOf?: UnitsOf): AnimStepEffect[][] {
  const list = anims.filter((a) => a.onShape === shapeId);
  const units: UnitsOf | undefined = unitsOf && ((x) => unitsOf(list.find((y) => y.id === x.id) ?? x));
  return stepsOf(list.map((a, i) => (i === 0 ? { ...a, trigger: "click" } : a)), units).steps.map((st) => st.map((e) => ({ ...e, anim: list.find((x) => x.id === e.anim.id)! })));
}

/** Hình kích hoạt của các chuỗi tương tác (theo thứ tự xuất hiện). */
export function triggerShapes(anims: SlideAnimation[]): string[] {
  return [...new Set(anims.filter((a) => a.onShape).map((a) => a.onShape!))];
}

/** Các hiệu ứng đã chạy sau `done` bước chuỗi chính và `inter[hình]` bước của từng chuỗi tương tác. */
function doneEffects(anims: SlideAnimation[], done: number, inter?: Record<string, number>): SlideAnimation[] {
  const out = animationSteps(anims).steps.slice(0, done).flat().map((e) => e.anim);
  for (const [sh, n] of Object.entries(inter ?? {})) out.push(...interactiveSteps(anims, sh).slice(0, n).flat().map((e) => e.anim));
  return out;
}

/** Đối tượng (khóa `animKey`) ẩn sau khi đã chạy `done` bước (hiệu ứng vào chưa chạy → ẩn; thoát đã chạy → ẩn). */
export function hiddenAfter(anims: SlideAnimation[], done: number, inter?: Record<string, number>): Set<string> {
  const hidden = new Set<string>();
  const seen = new Set<string>();
  for (const a of anims) {
    const k = animTargetKey(a);
    if (seen.has(k)) continue;
    seen.add(k);
    if (a.cls === "entr") hidden.add(k);
  }
  for (const a of doneEffects(anims, done, inter)) {
    if (a.cls === "entr") hidden.delete(animTargetKey(a));
    else if (a.cls === "exit") hidden.add(animTargetKey(a));
  }
  return hidden;
}

/** Trạng thái giữ lại sau hiệu ứng (đường chuyển động, xoay, phóng to, đổi màu) — áp tĩnh sau khi chạy xong. */
export interface HeldFx {
  /** Độ dời theo tỉ lệ kích thước slide. */
  dx: number;
  dy: number;
  rot: number;
  sx: number;
  sy: number;
  color?: { prop: "fill" | "text" | "line"; value: string };
}

/** Điểm cuối của đường chuyển động PowerPoint (M/L/C… tọa độ tỉ lệ; "E" kết thúc). */
export function motionPoints(path: string): [number, number][] {
  const tok = path.match(/[A-Za-z]|-?\d*\.?\d+(?:e-?\d+)?/g) ?? [];
  const pts: [number, number][] = [];
  let cmd = "M";
  let cur: [number, number] = [0, 0];
  let i = 0;
  const num = () => Number(tok[i++]);
  while (i < tok.length) {
    if (/[A-Za-z]/.test(tok[i])) {
      cmd = tok[i++];
      if (cmd === "E" || cmd === "e" || cmd === "Z" || cmd === "z") continue;
    }
    const rel = cmd === cmd.toLowerCase();
    const C = cmd.toUpperCase();
    const pt = (): [number, number] => {
      const x = num(), y = num();
      return rel ? [cur[0] + x, cur[1] + y] : [x, y];
    };
    if (C === "M" || C === "L") {
      cur = pt();
      if (!Number.isFinite(cur[0]) || !Number.isFinite(cur[1])) break;
      pts.push(cur);
    } else if (C === "C") {
      const p0 = cur, p1 = pt(), p2 = pt(), p3 = pt();
      if (![p1, p2, p3].every((p) => Number.isFinite(p[0]) && Number.isFinite(p[1]))) break;
      for (let k = 1; k <= 12; k++) {
        const t = k / 12, u = 1 - t;
        pts.push([u * u * u * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t * t * t * p3[0], u * u * u * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t * t * t * p3[1]]);
      }
      cur = p3;
    } else break;
    if (pts.length > 2000) break;
  }
  return pts;
}

export function heldEffects(anims: SlideAnimation[], done: number, inter?: Record<string, number>): Map<string, HeldFx> {
  const out = new Map<string, HeldFx>();
  for (const a of doneEffects(anims, done, inter)) {
    const k = animTargetKey(a);
    const h = out.get(k) ?? { dx: 0, dy: 0, rot: 0, sx: 1, sy: 1 };
    const fx = a.fx;
    const back = fx?.autoRev;
    if (fx?.motion && !back) {
      const p = motionPoints(fx.motion);
      const last = p[p.length - 1];
      if (last) {
        h.dx += last[0];
        h.dy += last[1];
      }
    }
    if (a.preset === "grow" || (fx?.scale && !back && a.preset !== "pulse")) {
      const [x, y] = a.preset === "grow" ? [1.5, 1.5] : fx!.scale!;
      h.sx *= x;
      h.sy *= y;
    }
    if (fx?.rotate && !back) h.rot += fx.rotate;
    if (fx?.color && !back) h.color = { prop: fx.colorProp ?? "fill", value: fx.color };
    out.set(k, h);
  }
  for (const [k, h] of out) if (!h.dx && !h.dy && !(h.rot % 360) && h.sx === 1 && h.sy === 1 && !h.color) out.delete(k);
  return out;
}

/**
 * Bỏ các nút p:timing trỏ tới hình không còn: hiệu ứng (p:par có presetClass) → bỏ hiệu ứng; điều kiện kích hoạt của chuỗi
 * tương tác → bỏ cả chuỗi; p:bldP/p:bldGraphic… → bỏ mục. Dọn nhóm rỗng; p:timing rỗng → xóa. Trả true nếu có đổi.
 */
export function pruneTimingTargets(root: XEl, alive: Set<string>): boolean {
  const timing = child(root, "p:timing");
  if (!timing) return false;
  const dead = (x: XEl) => findAll(x, "p:spTgt").some((t) => !alive.has(attr(t, "spid") ?? ""));
  if (!findAll(timing, "p:spTgt").some((t) => !alive.has(attr(t, "spid") ?? "")) && !els(child(timing, "p:bldLst")).some((b) => attr(b, "spid") !== undefined && !alive.has(attr(b, "spid")!))) return false;
  const isEffect = (x: XEl) => x.name === "p:par" && !!attr(child(x, "p:cTn"), "presetClass");
  const walk = (node: XEl) => {
    node.children = node.children.filter((c) => {
      if (c.type !== "el") return true;
      if (isEffect(c) && dead(c)) return false;
      if (c.name === "p:seq") {
        // Chuỗi tương tác: kích hoạt bằng bấm vào hình đã xóa.
        const st = child(child(c, "p:cTn"), "p:stCondLst");
        if (st && dead(st)) return false;
      }
      walk(c);
      return true;
    });
  };
  walk(child(timing, "p:tnLst") ?? timing);
  // Dọn p:par/p:seq không còn hiệu ứng nào (trừ gốc tmRoot và chuỗi chính).
  const empty = (x: XEl): boolean => {
    const list = child(child(x, "p:cTn"), "p:childTnLst");
    return !!list && !els(list).length;
  };
  const clean = (node: XEl) => {
    for (const c of els(node)) clean(c);
    node.children = node.children.filter((c) => !(c.type === "el" && (c.name === "p:par" || c.name === "p:seq") && !isEffect(c) && empty(c) && attr(child(c, "p:cTn"), "nodeType") !== "tmRoot"));
  };
  clean(child(timing, "p:tnLst") ?? timing);
  const bld = child(timing, "p:bldLst");
  if (bld) {
    bld.children = bld.children.filter((b) => b.type !== "el" || attr(b, "spid") === undefined || alive.has(attr(b, "spid")!));
    if (!els(bld).length) timing.children.splice(timing.children.indexOf(bld), 1);
  }
  const rootCtn = findAll(timing, "p:cTn").find((c) => attr(c, "nodeType") === "tmRoot");
  if (!rootCtn || !els(child(rootCtn, "p:childTnLst")).length) root.children.splice(root.children.indexOf(timing), 1);
  return true;
}
