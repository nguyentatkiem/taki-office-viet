import { ICON_SETS, type CfBar, type IconGlyph } from "@taki/xlsx-gateway";

/* SVG của biểu tượng định dạng có điều kiện (dùng cho lưới và bản in/PDF). Màu lấy từ bảng hằng → an toàn để chèn HTML. */

const safe = (c: string) => (/^#[0-9A-Fa-f]{6}$/.test(c) ? c : "#808080");

function glyphBody(g: IconGlyph): string {
  const c = safe(g.color);
  switch (g.shape) {
    case "arrow":
      return `<g transform="rotate(${g.angle ?? 0} 8 8)"><path d="M8 2 L13.5 8 H10 V14 H6 V8 H2.5 Z" fill="${c}"/></g>`;
    case "circle":
      return `<circle cx="8" cy="8" r="6" fill="${c}"/>`;
    case "ring":
      return `<circle cx="8" cy="8" r="6" fill="${c}" stroke="#333" stroke-width="1.2"/>`;
    case "diamond":
      return `<path d="M8 1.5 L14.5 8 L8 14.5 L1.5 8 Z" fill="${c}"/>`;
    case "triUp":
      return `<path d="M8 2.5 L14 13 H2 Z" fill="${c}"/>`;
    case "triDown":
      return `<path d="M2 3 H14 L8 13.5 Z" fill="${c}"/>`;
    case "dash":
      return `<rect x="3" y="6.5" width="10" height="3" rx="1" fill="${c}"/>`;
    case "x":
      return g.circled
        ? `<circle cx="8" cy="8" r="7" fill="${c}"/><path d="M5 5 L11 11 M11 5 L5 11" stroke="#fff" stroke-width="2" stroke-linecap="round"/>`
        : `<path d="M3.5 3.5 L12.5 12.5 M12.5 3.5 L3.5 12.5" stroke="${c}" stroke-width="2.6" stroke-linecap="round"/>`;
    case "excl":
      return g.circled
        ? `<circle cx="8" cy="8" r="7" fill="${c}"/><rect x="7" y="3.5" width="2" height="6" rx="1" fill="#fff"/><circle cx="8" cy="12" r="1.2" fill="#fff"/>`
        : `<rect x="6.6" y="2" width="2.8" height="8" rx="1.2" fill="${c}"/><circle cx="8" cy="13" r="1.6" fill="${c}"/>`;
    case "check":
      return g.circled
        ? `<circle cx="8" cy="8" r="7" fill="${c}"/><path d="M4.5 8.2 L7 10.7 L11.6 5.6" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>`
        : `<path d="M3 8.5 L6.6 12 L13 4.5" fill="none" stroke="${c}" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>`;
    case "flag":
      return `<rect x="3" y="2" width="1.6" height="12.5" fill="#555"/><path d="M4.6 2.5 H13 L11 5.5 L13 8.5 H4.6 Z" fill="${c}"/>`;
    case "star": {
      const pts = "8,1.5 9.9,6 14.6,6.2 10.9,9.1 12.2,13.8 8,11.1 3.8,13.8 5.1,9.1 1.4,6.2 6.1,6";
      const lv = g.level ?? 0;
      if (lv >= 1) return `<polygon points="${pts}" fill="${c}"/>`;
      if (lv > 0) return `<defs><clipPath id="h"><rect x="0" y="0" width="8" height="16"/></clipPath></defs><polygon points="${pts}" fill="none" stroke="${c}" stroke-width="1"/><polygon points="${pts}" fill="${c}" clip-path="url(#h)"/>`;
      return `<polygon points="${pts}" fill="none" stroke="${c}" stroke-width="1"/>`;
    }
    case "bars": {
      const n = Math.round((g.level ?? 0) * 4);
      return [0, 1, 2, 3].map((i) => `<rect x="${2 + i * 3.3}" y="${12 - i * 3}" width="2.4" height="${2 + i * 3}" fill="${i < n ? c : "#D0D0D0"}"/>`).join("");
    }
    case "quarter": {
      const lv = g.level ?? 0;
      let wedge = "";
      if (lv >= 1) wedge = `<circle cx="8" cy="8" r="6" fill="${c}"/>`;
      else if (lv > 0) {
        const a = lv * 2 * Math.PI;
        const x = 8 + 6 * Math.sin(a);
        const y = 8 - 6 * Math.cos(a);
        wedge = `<path d="M8 8 L8 2 A6 6 0 ${lv > 0.5 ? 1 : 0} 1 ${x.toFixed(2)} ${y.toFixed(2)} Z" fill="${c}"/>`;
      }
      return `<circle cx="8" cy="8" r="6" fill="#fff" stroke="${c}" stroke-width="1.2"/>${wedge}`;
    }
    case "boxes": {
      const n = Math.round((g.level ?? 0) * 4);
      return [0, 1, 2, 3].map((i) => `<rect x="${2 + (i % 2) * 6.5}" y="${2 + Math.floor(i / 2) * 6.5}" width="5.5" height="5.5" fill="${i < n ? c : "#D0D0D0"}"/>`).join("");
    }
  }
}

/** SVG (chuỗi) của biểu tượng `index` trong bộ `set`; rỗng nếu không biết. */
export function iconSvg(set: string, index: number, size = 14): string {
  const g = ICON_SETS[set]?.[index];
  if (!g) return "";
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 16 16" aria-hidden="true">${glyphBody(g)}</svg>`;
}

/** CSS nền của thanh dữ liệu (chuyển màu hoặc màu đặc). */
export function barBackground(b: CfBar): string {
  const c = safe(b.color);
  return b.gradient ? `linear-gradient(90deg, ${c} 0%, ${c}33 100%)` : c;
}
