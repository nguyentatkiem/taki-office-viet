/** Tách CSS @fontsource (400.css, 700-italic.css…) thành các mặt phông; chỉ giữ bộ latin và vietnamese. */
export interface FaceBlock {
  family: string;
  style: "normal" | "italic";
  weight: number;
  range: string;
  /** Tên tệp woff2 trong thư mục files/ của gói. */
  file: string;
  subset: "latin" | "vietnamese";
}

const KEEP = new Set(["latin", "vietnamese"]);

export function faceBlocks(css: string): FaceBlock[] {
  const out: FaceBlock[] = [];
  for (const m of css.matchAll(/@font-face\s*\{([^}]*)\}/g)) {
    const body = m[1];
    const get = (k: string) => new RegExp(`${k}\\s*:\\s*([^;]+);`).exec(body)?.[1].trim();
    const file = /url\(\.\/files\/([\w.-]+\.woff2)\)/.exec(body)?.[1];
    const range = get("unicode-range");
    const family = get("font-family")?.replace(/^['"]|['"]$/g, "");
    const weight = Number(get("font-weight"));
    const style = get("font-style") === "italic" ? "italic" : "normal";
    // Tên tệp: <gói>-<bộ>-<đậm>-<kiểu>.woff2 — bộ “latin-ext” bị loại (chồng dải với vietnamese).
    const subset = file ? /-([a-z]+(?:-ext)?)-\d{3}-(?:normal|italic)\.woff2$/.exec(file)?.[1] : undefined;
    if (!file || !range || !family || !weight || !subset || !KEEP.has(subset)) continue;
    out.push({ family, style, weight, range, file, subset: subset as FaceBlock["subset"] });
  }
  return out;
}
