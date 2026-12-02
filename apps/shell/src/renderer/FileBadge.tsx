import type { DocFormat } from "@taki/core";

const COLORS: Record<string, string> = {
  docx: "#2b6cdf",
  xlsx: "#1e8a4c",
  csv: "#1e8a4c",
  tsv: "#1e8a4c",
  pptx: "#e2621b",
  pdf: "#d63a30",
  html: "#7a4ad8",
  md: "#5b6678",
};
const LABEL: Record<string, string> = { docx: "DOCX", xlsx: "XLSX", csv: "CSV", tsv: "TSV", pptx: "PPTX", pdf: "PDF", html: "HTML", md: "MD" };

/** Biểu tượng tệp có màu theo định dạng (tự vẽ SVG). */
export function FileBadge({ format, size = 24 }: { format: DocFormat | string; size?: number }) {
  const c = COLORS[format] ?? "#5b6678";
  const label = LABEL[format] ?? String(format).toUpperCase();
  const big = size >= 40;
  return (
    <svg className="file-badge" width={size} height={size} viewBox="0 0 48 48" aria-hidden="true" focusable="false">
      <path d="M9 3h21l10 10v30a2 2 0 0 1-2 2H9a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z" fill={c} />
      <path d="M30 3v8a2 2 0 0 0 2 2h8z" fill="#fff" opacity=".45" />
      {big ? (
        <>
          <Glyph format={format} />
          <rect x="7" y="31" width="33" height="14" fill="rgba(0,0,0,.18)" />
          <text x="23.5" y="41.6" textAnchor="middle" fontSize={label.length > 3 ? 9.4 : 11} fontWeight="700" fill="#fff" fontFamily="Segoe UI, Arial, sans-serif">
            {label}
          </text>
        </>
      ) : (
        <Glyph format={format} small />
      )}
    </svg>
  );
}

function Glyph({ format, small }: { format: string; small?: boolean }) {
  const s = small ? { transform: "translate(0 6)" } : {};
  const st = { stroke: "#fff", strokeWidth: 2.6, fill: "none", strokeLinecap: "round" as const, strokeLinejoin: "round" as const };
  switch (format) {
    case "docx":
      return (
        <g {...s} {...st}>
          <path d="M14 13h17M14 18.5h17M14 24h11" />
        </g>
      );
    case "xlsx":
    case "csv":
    case "tsv":
      return (
        <g {...s} {...st} strokeWidth={2.2}>
          <rect x="13" y="11" width="20" height="15" rx="1.5" />
          <path d="M13 18.5h20M23 11v15" />
        </g>
      );
    case "pptx":
      return (
        <g {...s}>
          <circle cx="23" cy="18.5" r="7.5" fill="#fff" />
          <path d="M23 11v7.5h7.5A7.5 7.5 0 0 0 23 11z" fill="rgba(0,0,0,.25)" />
        </g>
      );
    case "pdf":
      return (
        <g {...s} {...st} strokeWidth={2.2}>
          <path d="M15 26c3-4 6-10 7-15 1 5 5 10 9 12-5-1-11 0-16 3z" />
        </g>
      );
    case "html":
      return (
        <g {...s} {...st}>
          <path d="M18 13l-5 5.5 5 5.5M29 13l5 5.5-5 5.5M25 11.5l-3 14" />
        </g>
      );
    default:
      return (
        <g {...s} {...st}>
          <path d="M13 24V13l5 6 5-6v11M30 13v11M27 21l3 3 3-3" />
        </g>
      );
  }
}

export function FormatTag({ format }: { format: DocFormat | string }) {
  return (
    <span className={`fmt-tag fmt-${format}`}>{LABEL[format] ?? String(format).toUpperCase()}</span>
  );
}
