import type { AnimationInfo, Shape, Transition, TransitionType } from "./model";
import { attr, child, els, el, findAll, type XEl } from "./xml";

const SPEED_MS: Record<string, number> = { fast: 500, med: 750, slow: 1000 };

/** Node chuyển trang của slide: p:transition trực tiếp hoặc bọc trong mc:AlternateContent. */
export function transitionNode(root: XEl): { node: XEl; holder: XEl } | null {
  for (const c of els(root)) {
    if (c.name === "p:transition") return { node: c, holder: c };
    if (c.name === "mc:AlternateContent") {
      const inner = [...els(c)].flatMap((b) => els(b)).find((x) => x.name === "p:transition");
      if (inner) return { node: inner, holder: c };
    }
  }
  return null;
}

export function parseTransition(root: XEl): Transition | undefined {
  const t = transitionNode(root);
  if (!t) return undefined;
  // Ưu tiên nhánh Fallback (chuẩn ECMA) nếu có AlternateContent
  let node = t.node;
  if (t.holder.name === "mc:AlternateContent") {
    const fb = child(t.holder, "mc:Fallback");
    const fbT = fb ? child(fb, "p:transition") : undefined;
    if (fbT) node = fbT;
  }
  const p14dur = attr(t.node, "p14:dur") ?? attr(node, "p14:dur");
  const duration = p14dur ? Number(p14dur) : SPEED_MS[attr(node, "spd") ?? "fast"] ?? 500;
  const kind = els(node).find((c) => c.name !== "p:sndAc" && c.name !== "p:extLst");
  if (!kind) return { type: "none", duration };
  const name = kind.name.replace(/^p\d*:/, "");
  const dirAttr = attr(kind, "dir");
  const dir = dirAttr === "l" || dirAttr === "r" || dirAttr === "u" || dirAttr === "d" ? dirAttr : undefined;
  const known: Record<string, TransitionType> = { fade: "fade", push: "push", wipe: "wipe", split: "split", cover: "cover" };
  if (known[name]) return { type: known[name], dir, duration };
  return { type: "fade", duration, original: name };
}

function speedOf(ms: number): string {
  return ms <= 600 ? "fast" : ms <= 900 ? "med" : "slow";
}

/** p:transition chuẩn ECMA (spd). Thời lượng chính xác không có trong schema gốc nên làm tròn theo tốc độ. */
export function buildTransition(t: Transition): XEl | null {
  if (t.type === "none") return null;
  const kids: XEl[] = [];
  if (t.type === "fade") kids.push(el("p:fade"));
  else if (t.type === "push") kids.push(el("p:push", { dir: t.dir ?? "u" }));
  else if (t.type === "wipe") kids.push(el("p:wipe", { dir: t.dir ?? "r" }));
  else if (t.type === "split") kids.push(el("p:split", { orient: "vert", dir: "out" }));
  else if (t.type === "cover") kids.push(el("p:cover", { dir: t.dir ?? "l" }));
  return el("p:transition", { spd: speedOf(t.duration) }, kids);
}

/** Đặt/xóa chuyển trang trong p:sld theo đúng thứ tự (cSld, clrMapOvr, transition, timing, extLst). */
export function writeTransition(root: XEl, t: Transition | undefined) {
  const cur = transitionNode(root);
  if (cur) root.children.splice(root.children.indexOf(cur.holder), 1);
  if (!t) return;
  const node = buildTransition(t);
  if (!node) return;
  const after = els(root).find((c) => c.name === "p:clrMapOvr") ?? els(root).find((c) => c.name === "p:cSld");
  const idx = after ? root.children.indexOf(after) + 1 : root.children.length;
  root.children.splice(idx, 0, node);
}

const CLASS_VI: Record<string, string> = { entr: "Xuất hiện", exit: "Biến mất", emph: "Nhấn mạnh", path: "Đường chuyển động", mediacall: "Điều khiển media", verb: "Hành động" };

/** Danh sách hoạt ảnh có sẵn (chỉ xem). */
export function readAnimations(root: XEl, shapes: Shape[]): AnimationInfo[] {
  const timing = child(root, "p:timing");
  if (!timing) return [];
  const out: AnimationInfo[] = [];
  for (const ctn of findAll(timing, "p:cTn")) {
    const cls = attr(ctn, "presetClass");
    if (!cls) continue;
    const tgt = findAll(ctn, "p:spTgt")[0];
    const spid = attr(tgt, "spid");
    const shape = shapes.find((s) => String(s.spId) === spid);
    out.push({ kind: CLASS_VI[cls] ?? cls, target: shape?.name || (spid ? `Đối tượng ${spid}` : "Slide") });
  }
  return out;
}
