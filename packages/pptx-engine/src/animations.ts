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

export type AnimPreset = "appear" | "fade" | "fly" | "wipe" | "zoom" | "pulse";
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
}

export const ANIM_PRESET_LABEL: Record<AnimPreset, string> = { appear: "Xuất hiện", fade: "Mờ dần", fly: "Bay vào", wipe: "Quét", zoom: "Thu phóng", pulse: "Nhịp đập" };
export const ANIM_CLASS_LABEL: Record<AnimClass, string> = { entr: "Vào", emph: "Nhấn mạnh", exit: "Thoát" };
export const ANIM_TRIGGER_LABEL: Record<AnimTrigger, string> = { click: "Khi bấm", with: "Cùng hiệu ứng trước", after: "Sau hiệu ứng trước" };
export const ANIM_DIR_LABEL: Record<AnimDir, string> = { b: "Từ dưới", t: "Từ trên", l: "Từ trái", r: "Từ phải" };

/** Mẫu hợp lệ theo kiểu (nhịp đập chỉ là nhấn mạnh; còn lại là vào/thoát). */
export function presetsFor(cls: AnimClass): AnimPreset[] {
  return cls === "emph" ? ["pulse"] : ["appear", "fade", "fly", "wipe", "zoom"];
}
export const presetHasDir = (p: AnimPreset | null) => p === "fly" || p === "wipe";
/** Thời lượng mặc định theo PowerPoint (ms). */
export const defaultDuration = (p: AnimPreset) => (p === "appear" ? 0 : p === "pulse" ? 500 : p === "zoom" ? 500 : 500);

const PRESET_ID: Record<AnimPreset, number> = { appear: 1, fly: 2, fade: 10, wipe: 22, pulse: 26, zoom: 53 };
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
const BEHAVIORS = new Set(["p:set", "p:animEffect", "p:anim", "p:animScale"]);

/** Hiệu ứng có cấu trúc đơn giản (không lặp, không âm thanh, không theo đoạn, không làm mờ sau…) để có thể dựng lại. */
function simpleEffect(ctn: XEl): boolean {
  if (ctn.attrs.some(([k]) => !EFFECT_ATTRS.has(k))) return false;
  if (els(ctn).some((c) => c.name !== "p:stCondLst" && c.name !== "p:childTnLst")) return false;
  const kids = els(child(ctn, "p:childTnLst"));
  if (!kids.length || kids.some((k) => !BEHAVIORS.has(k.name))) return false;
  for (const t of findAll(ctn, "p:spTgt")) if (els(t).length) return false;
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

/** Đọc chuỗi hiệu ứng chính của slide. */
export function readSlideAnimations(root: XEl, shapes: Shape[]): SlideAnimation[] {
  const main = mainSeqCTn(child(root, "p:timing"));
  if (!main) return [];
  const byId = new Map<string, string>();
  const walk = (list: Shape[]) => {
    for (const s of list) {
      if (s.spId !== undefined) byId.set(String(s.spId), s.id);
      if (s.children) walk(s.children);
    }
  };
  walk(shapes);
  const out: SlideAnimation[] = [];
  for (const click of childrenNamed(child(main, "p:childTnLst"), "p:par")) {
    for (const step of childrenNamed(child(child(click, "p:cTn"), "p:childTnLst"), "p:par")) {
      for (const eff of childrenNamed(child(child(step, "p:cTn"), "p:childTnLst"), "p:par")) {
        const ctn = child(eff, "p:cTn");
        if (!ctn) continue;
        const clsRaw = attr(ctn, "presetClass") ?? "";
        const node = attr(ctn, "nodeType");
        const trigger: AnimTrigger = node === "withEffect" ? "with" : node === "afterEffect" ? "after" : "click";
        const spid = attr(findAll(ctn, "p:spTgt")[0], "spid");
        const target = (spid && byId.get(spid)) ?? "";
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
        } else if (clsRaw === "emph" && pid === 26 && simpleEffect(ctn)) preset = "pulse";
        const a: SlideAnimation = { id: newAnimId(), target, cls, preset, trigger, duration: preset === "appear" ? 0 : effectDuration(ctn), delay: condDelay(ctn) };
        if (dir) a.dir = dir;
        if (!preset) {
          a.raw = serializeNode(eff);
          a.label = `${CLASS_VI[clsRaw] ?? (clsRaw || "Hiệu ứng")} · mẫu ${pid >= 0 ? pid : "?"} (chỉ xem)`;
        }
        out.push(a);
      }
    }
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
    default:
      return [];
  }
}

function effectPar(a: SlideAnimation, spid: number, grpId: number): XEl {
  const node = a.trigger === "with" ? "withEffect" : a.trigger === "after" ? "afterEffect" : "clickEffect";
  const sub = a.preset === "fly" || a.preset === "wipe" ? DIR_SUBTYPE[a.dir ?? "b"] : a.preset === "zoom" ? 16 : 0;
  return el("p:par", {}, [
    el("p:cTn", { id: 0, presetID: PRESET_ID[a.preset!], presetClass: a.cls, presetSubtype: sub, fill: "hold", grpId, nodeType: node }, [
      condList(Math.max(0, Math.round(a.delay))),
      el("p:childTnLst", {}, behaviors(a, spid)),
    ]),
  ]);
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
function effectEnd(a: SlideAnimation): number {
  return Math.max(0, a.delay) + Math.max(a.preset === "appear" ? 1 : 0, a.duration);
}

/**
 * Dựng p:timing mới: giữ chuỗi tương tác và bldLst sẵn có, thay chuỗi chính.
 * `spidOf`: Shape.id → cNvPr id trên slide; `textTargets`: spid của p:sp có chữ (cần p:bldP).
 */
export function writeSlideAnimations(root: XEl, anims: SlideAnimation[], spidOf: (id: string) => number | undefined, textTargets: Set<number>): void {
  const valid = anims.filter((a) => (a.raw ? a.target === "" || spidOf(a.target) !== undefined : !!a.preset && spidOf(a.target) !== undefined));
  let timing = child(root, "p:timing");
  // Nhóm theo lần bấm, rồi theo bước thời gian (cùng lúc → cùng bước; sau → bước mới).
  const clicks: SlideAnimation[][][] = [];
  for (const a of valid) {
    if (a.trigger === "click" || !clicks.length) clicks.push([[a]]);
    else if (a.trigger === "with") clicks[clicks.length - 1][clicks[clicks.length - 1].length - 1].push(a);
    else clicks[clicks.length - 1].push([a]);
  }
  // grpId: mỗi hiệu ứng của cùng một hình một grpId riêng (như PowerPoint), không trùng grpId của hiệu ứng giữ nguyên/chuỗi tương tác.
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
  const builds: [number, number][] = [];
  const grpOf = (spid: number) => {
    const set = usedGrp.get(spid) ?? new Set<number>();
    let g = 0;
    while (set.has(g)) g++;
    set.add(g);
    usedGrp.set(spid, set);
    builds.push([spid, g]);
    return g;
  };
  const parts: XEl[] = clicks.map((steps, ci) => {
    let offset = 0;
    const stepEls = steps.map((effs) => {
      const at = offset;
      const kids = effs.map((a) => {
        if (!a.preset) return rawPar(a);
        const spid = spidOf(a.target)!;
        return effectPar(a, spid, grpOf(spid));
      }).filter((x): x is XEl => !!x);
      offset = at + Math.max(...effs.map(effectEnd));
      return el("p:par", {}, [el("p:cTn", { id: 0, fill: "hold" }, [condList(at), el("p:childTnLst", {}, kids)])]);
    });
    // Nhóm đầu bắt đầu tự động nếu hiệu ứng đầu là "cùng/sau hiệu ứng trước".
    const auto = ci === 0 && steps[0][0].trigger !== "click";
    const st = auto
      ? el("p:stCondLst", {}, [el("p:cond", { delay: "indefinite" }), el("p:cond", { evt: "onBegin", delay: 0 }, [el("p:tn", { val: "MAINSEQ" })])])
      : condList("indefinite");
    return el("p:par", {}, [el("p:cTn", { id: 0, fill: "hold" }, [st, el("p:childTnLst", {}, stepEls)])]);
  });
  const main = mainSeqCTn(timing);
  if (!valid.length) {
    if (!timing) return;
    // Bỏ chuỗi chính; nếu p:timing không còn gì khác thì xóa hẳn.
    const seqEl = main ? findAll(timing, "p:seq").find((s) => child(s, "p:cTn") === main) : undefined;
    const holder = seqEl ? findAll(timing, "p:childTnLst").find((l) => l.children.includes(seqEl)) : undefined;
    if (holder && seqEl) holder.children.splice(holder.children.indexOf(seqEl), 1);
    const rootPar = findAll(timing, "p:cTn").find((c) => attr(c, "nodeType") === "tmRoot");
    const left = rootPar ? els(child(rootPar, "p:childTnLst")).length : 0;
    if (!left) root.children.splice(root.children.indexOf(timing), 1);
    else pruneBld(timing);
    return;
  }
  const seqNode = el("p:seq", { concurrent: 1, nextAc: "seek" }, [
    el("p:cTn", { id: 0, dur: "indefinite", nodeType: "mainSeq" }, [el("p:childTnLst", {}, parts)]),
    el("p:prevCondLst", {}, [el("p:cond", { evt: "onPrev", delay: 0 }, [el("p:tgtEl", {}, [el("p:sldTgt")])])]),
    el("p:nextCondLst", {}, [el("p:cond", { evt: "onNext", delay: 0 }, [el("p:tgtEl", {}, [el("p:sldTgt")])])]),
  ]);
  if (main && timing) {
    const oldSeq = findAll(timing, "p:seq").find((s) => child(s, "p:cTn") === main)!;
    const holder = findAll(timing, "p:childTnLst").find((l) => l.children.includes(oldSeq))!;
    holder.children[holder.children.indexOf(oldSeq)] = seqNode;
  } else if (timing) {
    const rootPar = findAll(timing, "p:cTn").find((c) => attr(c, "nodeType") === "tmRoot");
    let list = child(rootPar, "p:childTnLst");
    if (rootPar && !list) {
      list = el("p:childTnLst");
      rootPar.children.push(list);
    }
    if (list) list.children.unshift(seqNode);
  } else {
    timing = el("p:timing", {}, [
      el("p:tnLst", {}, [el("p:par", {}, [el("p:cTn", { id: 0, dur: "indefinite", restart: "never", nodeType: "tmRoot" }, [el("p:childTnLst", {}, [seqNode])])])]),
    ]);
    // Thứ tự trong p:sld: cSld, clrMapOvr, transition, timing, extLst.
    const ext = els(root).find((c) => c.name === "p:extLst");
    if (ext) root.children.splice(root.children.indexOf(ext), 0, timing);
    else root.children.push(timing);
  }
  // Danh sách dựng (bldLst): mỗi cặp (p:sp có chữ, grpId) của hiệu ứng cần p:bldP; bỏ mục không còn hiệu ứng tham chiếu.
  pruneBld(timing);
  let bld = child(timing, "p:bldLst");
  for (const [spid, g] of builds) {
    if (!textTargets.has(spid)) continue;
    if (bld && els(bld).some((b) => attr(b, "spid") === String(spid) && (attr(b, "grpId") ?? "0") === String(g))) continue;
    if (!bld) {
      bld = el("p:bldLst");
      const ext = els(timing).find((c) => c.name === "p:extLst");
      if (ext) timing.children.splice(timing.children.indexOf(ext), 0, bld);
      else timing.children.push(bld);
    }
    bld.children.push(el("p:bldP", { spid, grpId: g, animBg: 1 }));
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

/** Chia thành các bước bấm: bước 0 (nếu có) là các hiệu ứng tự chạy khi vào slide. */
export function animationSteps(anims: SlideAnimation[]): { steps: AnimStepEffect[][]; autoFirst: boolean } {
  const steps: AnimStepEffect[][] = [];
  let autoFirst = false;
  let stepStart = 0; // mốc bắt đầu của "bước thời gian" hiện tại trong bước bấm
  let prevEnd = 0;
  anims.forEach((a, i) => {
    if (a.trigger === "click" || i === 0) {
      if (i === 0 && a.trigger !== "click") autoFirst = true;
      steps.push([]);
      stepStart = 0;
      prevEnd = 0;
    }
    if (a.trigger === "after") stepStart = prevEnd;
    const start = stepStart + Math.max(0, a.delay);
    steps[steps.length - 1].push({ anim: a, start });
    prevEnd = Math.max(prevEnd, start + Math.max(a.preset === "appear" || !a.preset ? 1 : 0, a.duration));
  });
  return { steps, autoFirst };
}

/** Đối tượng ẩn sau khi đã chạy `done` bước (hiệu ứng vào chưa chạy → ẩn; thoát đã chạy → ẩn). */
export function hiddenAfter(anims: SlideAnimation[], done: number): Set<string> {
  const { steps } = animationSteps(anims);
  const hidden = new Set<string>();
  const seen = new Set<string>();
  for (const a of anims) {
    if (seen.has(a.target)) continue;
    seen.add(a.target);
    if (a.cls === "entr") hidden.add(a.target);
  }
  steps.slice(0, done).forEach((st) =>
    st.forEach(({ anim }) => {
      if (anim.cls === "entr") hidden.delete(anim.target);
      else if (anim.cls === "exit") hidden.add(anim.target);
    }),
  );
  return hidden;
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
