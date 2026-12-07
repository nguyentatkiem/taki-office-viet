import type { ChartModel } from "@taki/pptx-engine";

const PALETTE = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];
const nf = new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 2 });

/** Mốc trục giá trị "đẹp" (1, 2, 5 × 10^n). */
function niceTicks(min: number, max: number, count = 5): number[] {
  if (min === max) max = min + 1;
  const span = max - min;
  const raw = span / count;
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => span / s <= count) ?? 10 * mag;
  const lo = Math.floor(min / step) * step;
  const hi = Math.ceil(max / step) * step;
  const out: number[] = [];
  for (let v = lo; v <= hi + step / 2; v += step) out.push(+v.toFixed(10));
  return out;
}

/** Biểu đồ SVG (cột, thanh, đường, vùng, tròn) từ ChartModel — dùng cho canvas, trình chiếu và xuất PDF. */
export function ChartView({ chart, width, height }: { chart: ChartModel; width: number; height: number }) {
  const W = Math.max(40, width);
  const H = Math.max(40, height);
  const fs = Math.max(9, Math.min(16, H / 22));
  const titleH = chart.title ? fs * 2.2 : fs * 0.6;
  const legendOn = chart.showLegend !== false && chart.series.length > 0;
  const color = (i: number) => "#" + (chart.series[i]?.color ?? PALETTE[i % PALETTE.length]);
  const cats = chart.categories;

  if (chart.type === "pie") {
    const s = chart.series[0];
    const vals = (s?.values ?? []).map((v) => Math.max(0, v ?? 0));
    const total = vals.reduce((a, b) => a + b, 0) || 1;
    // Chú giải rộng theo nhãn dài nhất (ước lượng ~0,55 em/ký tự), tối đa 45% bề rộng, để tên danh mục không bị cắt.
    const longest = cats.reduce((m, c) => Math.max(m, String(c ?? "").length), 0);
    const legendW = legendOn ? Math.min(W * 0.45, Math.max(60, fs * 1.2 + longest * fs * 0.55 + 12)) : 0;
    const r = Math.max(10, Math.min(W - legendW - 20, H - titleH - 16) / 2);
    const cx = (W - legendW) / 2;
    const cy = titleH + (H - titleH) / 2;
    let a0 = -Math.PI / 2;
    return (
      <svg width={W} height={H} viewBox={`0 0 ${W} ${H}`} role="img" aria-label={chart.title ?? "Biểu đồ tròn"} style={{ display: "block", fontFamily: "Arial, sans-serif" }}>
        {chart.title && <text x={W / 2} y={fs * 1.5} textAnchor="middle" fontSize={fs * 1.25} fontWeight={700} fill="#333">{chart.title}</text>}
        {vals.map((v, i) => {
          const a1 = a0 + (v / total) * Math.PI * 2;
          const large = a1 - a0 > Math.PI ? 1 : 0;
          const p0 = [cx + r * Math.cos(a0), cy + r * Math.sin(a0)];
          const p1 = [cx + r * Math.cos(a1), cy + r * Math.sin(a1)];
          const mid = (a0 + a1) / 2;
          const d = vals.length === 1 || v >= total ? `M${cx - r},${cy}a${r},${r} 0 1,0 ${2 * r},0a${r},${r} 0 1,0 ${-2 * r},0` : `M${cx},${cy}L${p0[0]},${p0[1]}A${r},${r} 0 ${large} 1 ${p1[0]},${p1[1]}Z`;
          const el = (
            <g key={i}>
              <path d={d} fill={"#" + PALETTE[i % PALETTE.length]} stroke="#fff" strokeWidth={1.5} />
              {chart.showLabels && v > 0 && (
                <text x={cx + r * 0.65 * Math.cos(mid)} y={cy + r * 0.65 * Math.sin(mid)} textAnchor="middle" dominantBaseline="middle" fontSize={fs} fill="#fff" fontWeight={700}>
                  {Math.round((v / total) * 100)}%
                </text>
              )}
            </g>
          );
          a0 = a1;
          return el;
        })}
        {legendOn &&
          cats.map((c, i) => (
            <g key={i} transform={`translate(${W - legendW + 6},${titleH + 8 + i * fs * 1.6})`}>
              <rect width={fs * 0.8} height={fs * 0.8} fill={"#" + PALETTE[i % PALETTE.length]} />
              <text x={fs * 1.2} y={fs * 0.75} fontSize={fs} fill="#444">{c}</text>
            </g>
          ))}
      </svg>
    );
  }

  const all = chart.series.flatMap((s) => s.values.filter((v): v is number => v !== null && Number.isFinite(v)));
  const ticks = niceTicks(Math.min(0, ...all), Math.max(0, ...all, 1));
  const vmin = ticks[0];
  const vmax = ticks[ticks.length - 1];
  const legendH = legendOn ? fs * 2 : 0;
  const horiz = chart.type === "bar";
  const labelW = horiz ? Math.min(W * 0.3, Math.max(...cats.map((c) => c.length), 3) * fs * 0.6 + 8) : Math.max(...ticks.map((t) => nf.format(t).length)) * fs * 0.6 + 10;
  const left = labelW;
  const right = 12;
  const top = titleH + 4;
  const bottom = legendH + (horiz ? fs * 1.8 : fs * 2);
  const pw = Math.max(10, W - left - right);
  const ph = Math.max(10, H - top - bottom);
  const n = Math.max(1, cats.length);
  const scale = (v: number) => (v - vmin) / (vmax - vmin || 1);
  const band = (horiz ? ph : pw) / n;
  const sCount = Math.max(1, chart.series.length);
  const barW = (band * 0.7) / sCount;

  const valPos = (v: number) => (horiz ? left + scale(v) * pw : top + ph - scale(v) * ph);
  const catPos = (i: number) => (horiz ? top + band * i + band / 2 : left + band * i + band / 2);
  const zero = valPos(0);

  return (
    <svg width={W} height={H} viewBox={`0 0 ${W} ${H}`} role="img" aria-label={chart.title ?? "Biểu đồ"} style={{ display: "block", fontFamily: "Arial, sans-serif" }}>
      {chart.title && <text x={W / 2} y={fs * 1.5} textAnchor="middle" fontSize={fs * 1.25} fontWeight={700} fill="#333">{chart.title}</text>}
      {ticks.map((t) => {
        const p = valPos(t);
        return horiz ? (
          <g key={t}>
            <line x1={p} x2={p} y1={top} y2={top + ph} stroke="#e3e3e3" />
            <text x={p} y={top + ph + fs * 1.2} textAnchor="middle" fontSize={fs * 0.9} fill="#666">{nf.format(t)}</text>
          </g>
        ) : (
          <g key={t}>
            <line x1={left} x2={left + pw} y1={p} y2={p} stroke="#e3e3e3" />
            <text x={left - 6} y={p} textAnchor="end" dominantBaseline="middle" fontSize={fs * 0.9} fill="#666">{nf.format(t)}</text>
          </g>
        );
      })}
      {cats.map((c, i) =>
        horiz ? (
          <text key={i} x={left - 6} y={catPos(i)} textAnchor="end" dominantBaseline="middle" fontSize={fs * 0.9} fill="#444">{c}</text>
        ) : (
          <text key={i} x={catPos(i)} y={top + ph + fs * 1.3} textAnchor="middle" fontSize={fs * 0.9} fill="#444">{c}</text>
        ),
      )}
      {(chart.type === "col" || chart.type === "bar") &&
        chart.series.map((s, si) =>
          s.values.slice(0, n).map((v, i) => {
            if (v === null || !Number.isFinite(v)) return null;
            const off = -band * 0.35 + barW * si;
            const p = valPos(v);
            const rect = horiz
              ? { x: Math.min(zero, p), y: catPos(i) + off, width: Math.abs(p - zero), height: barW * 0.95 }
              : { x: catPos(i) + off, y: Math.min(zero, p), width: barW * 0.95, height: Math.abs(p - zero) };
            return (
              <g key={`${si}-${i}`}>
                <rect {...rect} fill={color(si)} />
                {chart.showLabels && (
                  <text x={horiz ? rect.x + rect.width + 4 : rect.x + rect.width / 2} y={horiz ? rect.y + rect.height / 2 : rect.y - 4} textAnchor={horiz ? "start" : "middle"} dominantBaseline={horiz ? "middle" : "auto"} fontSize={fs * 0.85} fill="#333">
                    {nf.format(v)}
                  </text>
                )}
              </g>
            );
          }),
        )}
      {(chart.type === "line" || chart.type === "area") &&
        chart.series.map((s, si) => {
          const pts = s.values.slice(0, n).map((v, i) => (v === null || !Number.isFinite(v) ? null : [catPos(i), valPos(v)]));
          const segs = pts.filter((p): p is number[] => !!p);
          if (!segs.length) return null;
          const d = segs.map((p, k) => `${k ? "L" : "M"}${p[0]},${p[1]}`).join("");
          return (
            <g key={si}>
              {chart.type === "area" && <path d={`${d}L${segs[segs.length - 1][0]},${zero}L${segs[0][0]},${zero}Z`} fill={color(si)} opacity={0.55} />}
              <path d={d} fill="none" stroke={color(si)} strokeWidth={chart.type === "line" ? 2.5 : 1.5} />
              {chart.type === "line" && segs.map((p, k) => <circle key={k} cx={p[0]} cy={p[1]} r={3} fill={color(si)} />)}
              {chart.showLabels &&
                pts.map((p, k) => (p ? <text key={k} x={p[0]} y={p[1] - 6} textAnchor="middle" fontSize={fs * 0.85} fill="#333">{nf.format(s.values[k] as number)}</text> : null))}
            </g>
          );
        })}
      <line x1={horiz ? zero : left} x2={horiz ? zero : left + pw} y1={horiz ? top : zero} y2={horiz ? top + ph : zero} stroke="#999" />
      {legendOn && (
        <g transform={`translate(${left},${H - fs * 1.2})`}>
          {chart.series.map((s, i) => (
            <g key={i} transform={`translate(${(pw / sCount) * i},0)`}>
              <rect y={-fs * 0.75} width={fs * 0.8} height={fs * 0.8} fill={color(i)} />
              <text x={fs * 1.2} y={0} fontSize={fs} fill="#444">{s.name}</text>
            </g>
          ))}
        </g>
      )}
    </svg>
  );
}
