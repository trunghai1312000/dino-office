import { useMemo, useRef } from "react";
import { Download, Trash2, X } from "lucide-react";
import { Dialog, btnGhost, btnPrimary, inputCls } from "@/modules/xlsx/ribbon/dialogs";
import { primaryBlock, getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";
import { blockToA1 } from "@/modules/xlsx/ribbon/ribbonUtils";
import {
  CHART_KIND_LABELS,
  CHART_PALETTES,
  RECOMMEND_REASON_LABELS,
  recommendCharts,
  type ChartKind,
  type ParsedChartData,
  type WorkbookChartItem,
} from "@/modules/xlsx/features/chartEngine";

const ALL_CHART_KINDS: readonly ChartKind[] = [
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
  "radar",
  "combo",
];

function getPaletteColors(paletteId: string): readonly string[] {
  return CHART_PALETTES.find((p) => p.id === paletteId)?.colors ?? CHART_PALETTES[0]!.colors;
}

/* -------------------------- SVG Chart Renderer ---------------------------- */

export function ChartSvgRenderer({
  kind,
  data,
  paletteId = "office",
  title,
  legendPos = "bottom",
  showLabels = false,
  showGridlines = true,
  width = 420,
  height = 240,
  compact = false,
  svgRef,
}: {
  kind: ChartKind;
  data: ParsedChartData;
  paletteId?: string;
  title?: string;
  legendPos?: WorkbookChartItem["legendPos"];
  showLabels?: boolean;
  showGridlines?: boolean;
  width?: number;
  height?: number;
  compact?: boolean;
  svgRef?: React.RefObject<SVGSVGElement | null>;
}) {
  const colors = getPaletteColors(paletteId);
  const topPad = title && !compact ? 26 : 10;
  const botPad = compact ? 10 : legendPos === "bottom" ? 42 : 24;
  const leftPad = compact ? 10 : kind === "bar" ? 68 : 42;
  const rightPad = compact ? 10 : legendPos === "right" ? 90 : 14;
  const plotW = Math.max(40, width - leftPad - rightPad);
  const plotH = Math.max(40, height - topPad - botPad);

  const flatVals = data.series.flatMap((s) => s.values);
  const rawMax = Math.max(0, ...flatVals);
  const rawMin = Math.min(0, ...flatVals);
  const span = rawMax - rawMin || 1;
  const yOf = (v: number) => topPad + plotH - ((v - rawMin) / span) * plotH;
  const zeroY = yOf(0);
  const cats = data.categories;
  const n = Math.max(1, cats.length);

  const renderBody = () => {
    if (kind === "pie" || kind === "doughnut") {
      const s0 = data.series[0];
      const vals = (s0?.values ?? []).map((v) => Math.max(0, v));
      const total = vals.reduce((sum, v) => sum + v, 0) || 1;
      const cx = leftPad + plotW / 2;
      const cy = topPad + plotH / 2;
      const r = Math.max(16, Math.min(plotW, plotH) / 2 - 4);
      let angle = -Math.PI / 2;
      return (
        <g>
          {vals.map((v, i) => {
            const sweep = (v / total) * Math.PI * 2;
            const start = angle;
            angle += sweep;
            if (sweep <= 0) return null;
            const x1 = cx + r * Math.cos(start);
            const y1 = cy + r * Math.sin(start);
            const x2 = cx + r * Math.cos(angle);
            const y2 = cy + r * Math.sin(angle);
            const d =
              sweep >= Math.PI * 2 - 0.001
                ? `M ${cx - r},${cy} A ${r},${r} 0 1,0 ${cx + r},${cy} A ${r},${r} 0 1,0 ${cx - r},${cy} Z`
                : `M ${cx},${cy} L ${x1.toFixed(1)},${y1.toFixed(1)} A ${r},${r} 0 ${sweep > Math.PI ? 1 : 0} 1 ${x2.toFixed(1)},${y2.toFixed(1)} Z`;
            const mid = start + sweep / 2;
            const lx = cx + r * 0.65 * Math.cos(mid);
            const ly = cy + r * 0.65 * Math.sin(mid);
            return (
              <g key={i}>
                <path d={d} fill={colors[i % colors.length]} stroke="#fff" strokeWidth={1} />
                {showLabels && !compact && sweep > 0.25 && (
                  <text
                    x={lx}
                    y={ly}
                    textAnchor="middle"
                    dominantBaseline="middle"
                    fontSize={9}
                    fill="#fff"
                    fontWeight={600}
                  >
                    {Math.round((v / total) * 100)}%
                  </text>
                )}
              </g>
            );
          })}
          {kind === "doughnut" && <circle cx={cx} cy={cy} r={r * 0.52} fill="#fff" />}
        </g>
      );
    }

    if (kind === "radar") {
      const cx = leftPad + plotW / 2;
      const cy = topPad + plotH / 2;
      const r = Math.max(16, Math.min(plotW, plotH) / 2 - 10);
      const maxAbs = Math.max(1, ...flatVals.map(Math.abs));
      const ang = (i: number) => -Math.PI / 2 + (i / n) * Math.PI * 2;
      return (
        <g>
          {[0.33, 0.66, 1].map((lv) => (
            <polygon
              key={lv}
              fill="none"
              stroke="#e2e8f0"
              strokeWidth={1}
              points={cats
                .map((_, i) => `${(cx + r * lv * Math.cos(ang(i))).toFixed(1)},${(cy + r * lv * Math.sin(ang(i))).toFixed(1)}`)
                .join(" ")}
            />
          ))}
          {cats.map((label, i) => (
            <g key={i}>
              <line
                x1={cx}
                y1={cy}
                x2={cx + r * Math.cos(ang(i))}
                y2={cy + r * Math.sin(ang(i))}
                stroke="#cbd5e1"
                strokeWidth={0.8}
              />
              {!compact && (
                <text
                  x={cx + (r + 10) * Math.cos(ang(i))}
                  y={cy + (r + 10) * Math.sin(ang(i))}
                  fontSize={8.5}
                  textAnchor="middle"
                  dominantBaseline="middle"
                  fill="#475569"
                >
                  {label.slice(0, 10)}
                </text>
              )}
            </g>
          ))}
          {data.series.map((s, si) => {
            const pts = s.values
              .map((v, i) => {
                const rad = (Math.max(0, v) / maxAbs) * r;
                return `${(cx + rad * Math.cos(ang(i))).toFixed(1)},${(cy + rad * Math.sin(ang(i))).toFixed(1)}`;
              })
              .join(" ");
            return (
              <polygon
                key={si}
                points={pts}
                fill={colors[si % colors.length]}
                fillOpacity={0.22}
                stroke={colors[si % colors.length]}
                strokeWidth={1.8}
              />
            );
          })}
        </g>
      );
    }

    if (kind === "bar") {
      const band = plotH / n;
      const barH = Math.max(3, (band * 0.72) / Math.max(1, data.series.length));
      return (
        <g>
          {showGridlines &&
            [0, 0.25, 0.5, 0.75, 1].map((t) => {
              const x = leftPad + t * plotW;
              return <line key={t} x1={x} y1={topPad} x2={x} y2={topPad + plotH} stroke="#e2e8f0" strokeWidth={0.8} />;
            })}
          {cats.map((label, i) =>
            !compact ? (
              <text
                key={i}
                x={leftPad - 6}
                y={topPad + i * band + band / 2}
                textAnchor="end"
                dominantBaseline="middle"
                fontSize={9}
                fill="#475569"
              >
                {label.slice(0, 12)}
              </text>
            ) : null
          )}
          {data.series.map((s, si) =>
            s.values.map((v, i) => {
              const x0 = leftPad + ((0 - rawMin) / span) * plotW;
              const xv = leftPad + ((v - rawMin) / span) * plotW;
              const x = Math.min(x0, xv);
              const w = Math.max(1, Math.abs(xv - x0));
              const y = topPad + i * band + band * 0.14 + si * barH;
              return (
                <g key={`${si}-${i}`}>
                  <rect x={x} y={y} width={w} height={Math.max(2, barH - 1)} fill={colors[si % colors.length]} rx={1} />
                  {showLabels && !compact && (
                    <text x={x + w + 3} y={y + barH / 2} dominantBaseline="middle" fontSize={8} fill="#334155">
                      {Math.round(v)}
                    </text>
                  )}
                </g>
              );
            })
          )}
        </g>
      );
    }

    if (kind === "scatter") {
      const s0 = data.series[0]?.values ?? [];
      const s1 = data.series[1]?.values ?? s0;
      const xMin = Math.min(...s0, 0);
      const xMax = Math.max(...s0, 1);
      const xSpan = xMax - xMin || 1;
      const yMin = Math.min(...s1, 0);
      const yMax = Math.max(...s1, 1);
      const ySpan = yMax - yMin || 1;
      return (
        <g>
          {showGridlines &&
            [0, 0.5, 1].map((t) => (
              <g key={t}>
                <line x1={leftPad} y1={topPad + t * plotH} x2={leftPad + plotW} y2={topPad + t * plotH} stroke="#e2e8f0" strokeWidth={0.8} />
                <line x1={leftPad + t * plotW} y1={topPad} x2={leftPad + t * plotW} y2={topPad + plotH} stroke="#e2e8f0" strokeWidth={0.8} />
              </g>
            ))}
          {s0.map((xv, i) => {
            const yv = s1[i] ?? 0;
            const cx = leftPad + ((xv - xMin) / xSpan) * plotW;
            const cy = topPad + plotH - ((yv - yMin) / ySpan) * plotH;
            return <circle key={i} cx={cx} cy={cy} r={compact ? 2.5 : 4} fill={colors[0]} fillOpacity={0.85} />;
          })}
        </g>
      );
    }

    // column, line, area, combo
    const band = plotW / n;
    const xCenter = (i: number) => leftPad + i * band + band / 2;
    const ticks = [0, 0.25, 0.5, 0.75, 1];
    return (
      <g>
        {showGridlines &&
          ticks.map((t) => {
            const y = topPad + t * plotH;
            const val = rawMax - t * span;
            return (
              <g key={t}>
                <line x1={leftPad} y1={y} x2={leftPad + plotW} y2={y} stroke="#e2e8f0" strokeWidth={0.8} />
                {!compact && (
                  <text x={leftPad - 5} y={y} textAnchor="end" dominantBaseline="middle" fontSize={8.5} fill="#64748b">
                    {Math.abs(val) >= 1000 ? `${(val / 1000).toFixed(1)}k` : Math.round(val)}
                  </text>
                )}
              </g>
            );
          })}
        <line x1={leftPad} y1={zeroY} x2={leftPad + plotW} y2={zeroY} stroke="#94a3b8" strokeWidth={1} />
        {!compact &&
          cats.map((label, i) => {
            if (n > 10 && i % Math.ceil(n / 8) !== 0) return null;
            return (
              <text
                key={i}
                x={xCenter(i)}
                y={topPad + plotH + 12}
                textAnchor="middle"
                fontSize={8.5}
                fill="#475569"
              >
                {label.slice(0, 10)}
              </text>
            );
          })}

        {data.series.map((s, si) => {
          const color = colors[si % colors.length]!;
          const drawAsBar = kind === "column" || (kind === "combo" && si === 0);
          if (drawAsBar) {
            const barCount = kind === "combo" ? 1 : data.series.length;
            const bw = Math.max(3, (band * 0.68) / barCount);
            return (
              <g key={si}>
                {s.values.map((v, i) => {
                  const yv = yOf(v);
                  const y = Math.min(yv, zeroY);
                  const h = Math.max(1, Math.abs(zeroY - yv));
                  const x = leftPad + i * band + band * 0.16 + si * bw;
                  return (
                    <g key={i}>
                      <rect x={x} y={y} width={Math.max(2, bw - 1)} height={h} fill={color} rx={1} />
                      {showLabels && !compact && (
                        <text x={x + bw / 2} y={y - 3} textAnchor="middle" fontSize={8} fill="#334155">
                          {Math.round(v)}
                        </text>
                      )}
                    </g>
                  );
                })}
              </g>
            );
          }

          const linePts = s.values.map((v, i) => `${xCenter(i).toFixed(1)},${yOf(v).toFixed(1)}`).join(" ");
          const areaPts = `${xCenter(0).toFixed(1)},${zeroY.toFixed(1)} ${linePts} ${xCenter(s.values.length - 1).toFixed(1)},${zeroY.toFixed(1)}`;
          return (
            <g key={si}>
              {kind === "area" && <polygon points={areaPts} fill={color} fillOpacity={0.22} />}
              <polyline fill="none" stroke={color} strokeWidth={compact ? 1.6 : 2.1} points={linePts} />
              {!compact &&
                s.values.map((v, i) => (
                  <g key={i}>
                    <circle cx={xCenter(i)} cy={yOf(v)} r={2.8} fill={color} />
                    {showLabels && (
                      <text x={xCenter(i)} y={yOf(v) - 6} textAnchor="middle" fontSize={8} fill="#334155">
                        {Math.round(v)}
                      </text>
                    )}
                  </g>
                ))}
            </g>
          );
        })}
      </g>
    );
  };

  return (
    <svg
      ref={svgRef}
      viewBox={`0 0 ${width} ${height}`}
      className="w-full h-full block bg-white"
      xmlns="http://www.w3.org/2000/svg"
    >
      {title && !compact && (
        <text x={width / 2} y={16} textAnchor="middle" fontSize={12} fontWeight={700} fill="#0f172a">
          {title}
        </text>
      )}
      {renderBody()}
      {!compact && legendPos !== "none" && data.series.length > 0 && (
        <g>
          {legendPos === "bottom" &&
            data.series.map((s, i) => {
              const step = plotW / Math.max(1, data.series.length);
              const x = leftPad + i * step;
              const y = height - 10;
              return (
                <g key={i}>
                  <rect x={x} y={y - 7} width={8} height={8} rx={1} fill={colors[i % colors.length]} />
                  <text x={x + 12} y={y} fontSize={9} fill="#334155">
                    {s.name.slice(0, 14)}
                  </text>
                </g>
              );
            })}
          {legendPos === "right" &&
            data.series.map((s, i) => (
              <g key={i}>
                <rect x={width - rightPad + 8} y={topPad + i * 16} width={8} height={8} rx={1} fill={colors[i % colors.length]} />
                <text x={width - rightPad + 20} y={topPad + i * 16 + 7} fontSize={9} fill="#334155">
                  {s.name.slice(0, 12)}
                </text>
              </g>
            ))}
        </g>
      )}
    </svg>
  );
}

/* ---------------------- Recommended Charts Dialog ------------------------- */

export function RecommendedChartsDialog({
  api,
  onInsert,
  onClose,
}: {
  api: SheetsApi;
  onInsert: (chart: Omit<WorkbookChartItem, "id" | "sheetId" | "x" | "y" | "width" | "height">) => void;
  onClose: () => void;
}) {
  const recInfo = useMemo(() => {
    const ctx = getCtx(api);
    const block = primaryBlock(api);
    if (!ctx || !block) return null;
    const rows = Math.min(200, block.endRow - block.startRow + 1);
    const cols = Math.min(20, block.endColumn - block.startColumn + 1);
    const values = ctx.ws.getRange(block.startRow, block.startColumn, rows, cols).getValues();
    const rec = recommendCharts(values);
    if (!rec) return null;
    return { rec, sourceRange: blockToA1(block) };
  }, [api]);

  return (
    <Dialog
      title="Biểu đồ gợi ý (Recommended Charts)"
      width={680}
      onClose={onClose}
      footer={
        <button type="button" className={btnGhost} onClick={onClose}>
          Đóng
        </button>
      }
    >
      {!recInfo ? (
        <p className="text-slate-500 py-6 text-center">
          Hãy chọn một vùng dữ liệu có ít nhất 2 hàng và có cột số (ví dụ: bảng Doanh thu theo tháng) trước khi tạo biểu đồ.
        </p>
      ) : (
        <div className="space-y-3">
          <p className="text-[11.5px] text-slate-600">
            Vùng dữ liệu: <span className="font-mono font-semibold">{recInfo.sourceRange}</span> — Nhấp chọn một biểu đồ để chèn vào trang tính:
          </p>
          <div className="grid grid-cols-3 gap-3 max-h-[380px] overflow-y-auto pr-1">
            {recInfo.rec.items.map((item) => (
              <button
                key={item.kind}
                type="button"
                onClick={() => {
                  onInsert({
                    kind: item.kind,
                    title: `Biểu đồ ${CHART_KIND_LABELS[item.kind]}`,
                    sourceRange: recInfo.sourceRange,
                    paletteId: "office",
                    legendPos: "bottom",
                    showLabels: false,
                    showGridlines: true,
                  });
                  onClose();
                }}
                className="text-left rounded-lg border border-slate-200 hover:border-emerald-500 hover:shadow-md bg-white overflow-hidden transition-all"
              >
                <div className="h-[104px] border-b border-slate-100 p-1">
                  <ChartSvgRenderer
                    kind={item.kind}
                    data={recInfo.rec.parsed}
                    width={180}
                    height={100}
                    compact
                  />
                </div>
                <div className="p-2">
                  <div className="font-semibold text-xs text-slate-900">
                    {CHART_KIND_LABELS[item.kind]}
                  </div>
                  <div className="text-[10.5px] text-slate-500 mt-0.5 line-clamp-2">
                    {RECOMMEND_REASON_LABELS[item.reason]}
                  </div>
                </div>
              </button>
            ))}
          </div>
        </div>
      )}
    </Dialog>
  );
}

/* ------------------------ Chart Customize Panel --------------------------- */

export function ChartCustomizePanel({
  chart,
  data,
  onChange,
  onDelete,
  onClose,
}: {
  chart: WorkbookChartItem;
  data: ParsedChartData | null;
  onChange: (next: WorkbookChartItem) => void;
  onDelete: () => void;
  onClose: () => void;
}) {
  const hiddenSvgRef = useRef<SVGSVGElement | null>(null);

  const downloadSvg = () => {
    const svg = hiddenSvgRef.current;
    if (!svg) return;
    const serialized = new XMLSerializer().serializeToString(svg);
    const blob = new Blob([serialized], { type: "image/svg+xml;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `${chart.title.replace(/[^\w\s-]/g, "_") || "bieu-do"}.svg`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <aside className="w-72 shrink-0 border-l border-slate-200 bg-white flex flex-col min-h-0">
      <div className="flex items-center justify-between px-3 py-2 border-b border-slate-200 bg-slate-50">
        <h3 className="text-xs font-semibold text-slate-900">Tùy chỉnh biểu đồ</h3>
        <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-200" aria-label="Đóng">
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-3 space-y-3 text-xs">
        <label className="block">
          <span className="block mb-1 font-medium">Tiêu đề biểu đồ</span>
          <input
            className={`${inputCls} w-full`}
            value={chart.title}
            onChange={(e) => onChange({ ...chart, title: e.target.value })}
          />
        </label>

        <label className="block">
          <span className="block mb-1 font-medium">Loại biểu đồ</span>
          <select
            className={`${inputCls} w-full`}
            value={chart.kind}
            onChange={(e) => onChange({ ...chart, kind: e.target.value as ChartKind })}
          >
            {ALL_CHART_KINDS.map((k) => (
              <option key={k} value={k}>
                {CHART_KIND_LABELS[k]}
              </option>
            ))}
          </select>
        </label>

        <label className="block">
          <span className="block mb-1 font-medium">Vùng dữ liệu</span>
          <input
            className={`${inputCls} w-full font-mono`}
            value={chart.sourceRange}
            onChange={(e) => onChange({ ...chart, sourceRange: e.target.value })}
          />
        </label>

        <label className="block">
          <span className="block mb-1 font-medium">Bảng màu</span>
          <select
            className={`${inputCls} w-full`}
            value={chart.paletteId}
            onChange={(e) => onChange({ ...chart, paletteId: e.target.value })}
          >
            {CHART_PALETTES.map((p) => (
              <option key={p.id} value={p.id}>
                {p.label}
              </option>
            ))}
          </select>
        </label>

        <label className="block">
          <span className="block mb-1 font-medium">Vị trí chú giải (Legend)</span>
          <select
            className={`${inputCls} w-full`}
            value={chart.legendPos}
            onChange={(e) =>
              onChange({ ...chart, legendPos: e.target.value as WorkbookChartItem["legendPos"] })
            }
          >
            <option value="bottom">Bên dưới</option>
            <option value="right">Bên phải</option>
            <option value="none">Ẩn chú giải</option>
          </select>
        </label>

        <div className="space-y-1.5 pt-1 border-t border-slate-100">
          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={chart.showGridlines}
              onChange={(e) => onChange({ ...chart, showGridlines: e.target.checked })}
            />
            Hiện đường lưới giá trị
          </label>
          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={chart.showLabels}
              onChange={(e) => onChange({ ...chart, showLabels: e.target.checked })}
            />
            Hiện nhãn số liệu
          </label>
        </div>

        <div className="hidden">
          {data && (
            <ChartSvgRenderer
              svgRef={hiddenSvgRef}
              kind={chart.kind}
              data={data}
              paletteId={chart.paletteId}
              title={chart.title}
              legendPos={chart.legendPos}
              showLabels={chart.showLabels}
              showGridlines={chart.showGridlines}
              width={640}
              height={360}
            />
          )}
        </div>
      </div>

      <div className="p-3 border-t border-slate-200 bg-slate-50 flex items-center justify-between gap-2">
        <button
          type="button"
          className={`${btnGhost} inline-flex items-center gap-1 px-2.5 text-red-600 border-red-200 hover:bg-red-50`}
          onClick={onDelete}
        >
          <Trash2 className="w-3.5 h-3.5" />
          Xóa
        </button>
        <button
          type="button"
          disabled={!data}
          className={`${btnPrimary} inline-flex items-center gap-1 px-3 bg-emerald-700 hover:bg-emerald-800`}
          onClick={downloadSvg}
        >
          <Download className="w-3.5 h-3.5" />
          Xuất SVG
        </button>
      </div>
    </aside>
  );
}
