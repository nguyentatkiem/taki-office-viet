import { useEffect, useState } from "react";
import { Banner, Button } from "@taki/ui";
import type { ConversionInfo } from "../shared/api";

const KIND_LABEL: Record<string, string> = {
  doc: "Word 97–2003 (.doc)",
  xls: "Excel 97–2003 (.xls)",
  ppt: "PowerPoint 97–2003 (.ppt)",
  odt: "OpenDocument văn bản (.odt)",
  ods: "OpenDocument bảng tính (.ods)",
  odp: "OpenDocument trình chiếu (.odp)",
  docm: "Word có macro (.docm)",
  xlsm: "Excel có macro (.xlsm)",
  pptm: "PowerPoint có macro (.pptm)",
  rtf: "RTF",
  image: "ảnh",
};

/**
 * Phát hiện phông chưa cài bằng cách so độ rộng chữ mẫu với phông dự phòng (không cần Node/fs).
 * Một phông được coi là có nếu ít nhất một phông dự phòng cho kết quả khác.
 */
export function missingFonts(fonts: string[], measure?: (font: string) => number): string[] {
  let m = measure;
  if (!m) {
    const ctx = typeof document !== "undefined" ? document.createElement("canvas").getContext("2d") : null;
    if (!ctx) return [];
    const sample = "mmmmmmmmmmlliWWQ@#ỆẫờốAaĐđ 0123456789";
    m = (font: string) => {
      ctx.font = `72px ${font}`;
      return ctx.measureText(sample).width;
    };
  }
  const bases = ["monospace", "serif", "sans-serif"];
  const baseW = bases.map((b) => m!(b));
  return fonts.filter((f) => {
    const q = `"${f.replace(/["\\]/g, "")}"`;
    return bases.every((b, i) => Math.abs(m!(`${q}, ${b}`) - baseW[i]) < 0.5);
  });
}

/** Dải thông báo cho tài liệu là bản sao chuyển từ định dạng cũ/ODF (tệp gốc không đổi). */
export function ConvertedBanner({ info, format, busy, onReconvert, onClose }: { info: ConversionInfo; format: string; busy?: boolean; onReconvert?: () => void; onClose: () => void }) {
  const [missing, setMissing] = useState<string[]>([]);
  useEffect(() => {
    try {
      setMissing(missingFonts(info.fonts.filter((f) => !info.legacyVnFonts.includes(f))).slice(0, 12));
    } catch {
      setMissing([]);
    }
  }, [info]);
  return (
    <Banner kind={info.notes.length || missing.length ? "warning" : "info"} onClose={onClose}>
      <div className="lg-banner" data-testid="converted-banner">
        <strong>
          Bản sao {format.toUpperCase()} chuyển từ “{info.sourceName}” ({KIND_LABEL[info.from] ?? info.from}) — tệp gốc không bị thay đổi.
        </strong>{" "}
        Bấm Lưu để chọn nơi lưu tệp mới.
        <div className="lg-fidelity">
          {info.engine === "libreoffice" ? "" : "Chuyển được: "}
          {info.fidelity}
        </div>
        {(info.notes.length > 0 || missing.length > 0) && (
          <ul className="lg-notes">
            {info.notes.map((n) => (
              <li key={n}>{n}</li>
            ))}
            {missing.length > 0 && <li>Thiếu phông trên máy: {missing.join(", ")} — chữ sẽ hiển thị bằng phông thay thế.</li>}
          </ul>
        )}
        {info.libreOffice && onReconvert && (
          <Button onClick={onReconvert} disabled={busy}>
            {busy ? "Đang chuyển bằng LibreOffice…" : "Chuyển lại bằng LibreOffice (chất lượng cao hơn)"}
          </Button>
        )}
      </div>
    </Banner>
  );
}
