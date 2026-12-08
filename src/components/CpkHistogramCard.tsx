import { memo, useState, useMemo, type Key } from "react";
import { formatLteHeader, formatWifiHeader } from "../utils/formatters";

export interface CpkDataPoint {
  val: number;
  config: string;
}

export interface GoldenSampleValue {
  sn: string;
  val: number;
}

export interface CpkHistogramCardProps {
  key?: Key;
  header: string;
  category: string;
  values?: number[];
  dataPoints?: CpkDataPoint[];
  minSpec?: number | null;
  maxSpec?: number | null;
  selectedConfigs?: string[];
  colorByConfig?: boolean;
  goldenValues?: GoldenSampleValue[];
  showWithinCurve?: boolean;
  showOverallCurve?: boolean;
}

// Config Color Palette with Semi-transparent Fill (RGBA) and Crisp Outline
export const CONFIG_COLOR_PALETTE = [
  { bg: "rgba(59, 130, 246, 0.65)", stroke: "#1d4ed8", solid: "#3b82f6", name: "Blue" },    // 藍色 (Blue)
  { bg: "rgba(34, 197, 94, 0.65)", stroke: "#15803d", solid: "#22c55e", name: "Green" },   // 綠色 (Green)
  { bg: "rgba(234, 179, 8, 0.70)", stroke: "#a16207", solid: "#eab308", name: "Yellow" },  // 黃色 (Yellow)
  { bg: "rgba(249, 115, 22, 0.65)", stroke: "#c2410c", solid: "#f97316", name: "Orange" },  // 橘色 (Orange)
  { bg: "rgba(168, 85, 247, 0.65)", stroke: "#7e22ce", solid: "#a855f7", name: "Purple" },  // 紫色 (Purple)
  { bg: "rgba(6, 182, 212, 0.65)", stroke: "#0e7490", solid: "#06b6d4", name: "Cyan" },    // 青藍 (Cyan)
  { bg: "rgba(236, 72, 153, 0.65)", stroke: "#be185d", solid: "#ec4899", name: "Pink" },    // 粉紅 (Pink)
  { bg: "rgba(20, 184, 166, 0.65)", stroke: "#0f766e", solid: "#14b8a6", name: "Teal" },    // 藍綠 (Teal)
  { bg: "rgba(239, 68, 68, 0.65)", stroke: "#b91c1c", solid: "#ef4444", name: "Red" },     // 紅色 (Red)
  { bg: "rgba(99, 102, 241, 0.65)", stroke: "#4338ca", solid: "#6366f1", name: "Indigo" }, // 靛青 (Indigo)
];

export function getConfigColor(index: number) {
  return CONFIG_COLOR_PALETTE[index % CONFIG_COLOR_PALETTE.length];
}

// Helper for normal distribution probability density function
function normalPdf(x: number, mean: number, stdev: number): number {
  if (stdev <= 0) return 0;
  const exponent = -0.5 * Math.pow((x - mean) / stdev, 2);
  return (1 / (stdev * Math.sqrt(2 * Math.PI))) * Math.exp(exponent);
}

function CpkHistogramCard({
  header,
  category,
  values,
  dataPoints,
  minSpec,
  maxSpec,
  goldenValues = [],
  showWithinCurve = true,
  showOverallCurve = true,
}: CpkHistogramCardProps) {
  const [hoveredBin, setHoveredBin] = useState<{
    min: number;
    max: number;
    count: number;
    pct: number;
  } | null>(null);

  // Extract valid numeric values
  const validVals = useMemo(() => {
    if (values && values.length > 0) {
      return values.filter((v) => v !== undefined && v !== null && !isNaN(v) && isFinite(v));
    }
    if (dataPoints && dataPoints.length > 0) {
      return dataPoints
        .map((p) => p.val)
        .filter((v) => v !== undefined && v !== null && !isNaN(v) && isFinite(v));
    }
    return [];
  }, [values, dataPoints]);

  const n = validVals.length;

  // LSL and USL
  let lsl = minSpec !== undefined && minSpec !== null && !isNaN(minSpec) ? minSpec : null;
  let usl = maxSpec !== undefined && maxSpec !== null && !isNaN(maxSpec) ? maxSpec : null;
  if (lsl !== null && usl !== null && lsl > usl) {
    const temp = lsl;
    lsl = usl;
    usl = temp;
  }

  const target =
    lsl !== null && usl !== null ? (lsl + usl) / 2 : lsl !== null ? lsl : usl !== null ? usl : null;

  if (n < 2) {
    return (
      <div className="bg-white border border-gray-300 rounded-lg p-5 shadow-xs mb-6">
        <div className="flex items-center justify-between border-b pb-3 mb-4">
          <div className="flex items-center gap-2">
            <span className="text-xs font-semibold px-2 py-0.5 rounded bg-blue-100 text-blue-800">
              {category}
            </span>
            <h3 className="font-bold text-gray-900 text-base font-mono">{header}</h3>
          </div>
          <span className="text-xs text-gray-500">樣本數 N = {n}</span>
        </div>
        <div className="py-12 text-center text-gray-500 text-sm">
          數據點不足（至少需要 2 個量測值），無法生成 CPK 直方圖。
        </div>
      </div>
    );
  }

  // Sample Mean
  const mean = validVals.reduce((a, b) => a + b, 0) / n;

  // Sample Standard Deviation (Overall s)
  const variance =
    validVals.reduce((acc, val) => acc + Math.pow(val - mean, 2), 0) / (n - 1);
  const overallStdev = Math.sqrt(variance);

  // Within Standard Deviation (using Average Moving Range / d2, d2=1.128 for subgroup size 1)
  let mrSum = 0;
  for (let i = 1; i < n; i++) {
    mrSum += Math.abs(validVals[i] - validVals[i - 1]);
  }
  const avgMr = mrSum / (n - 1);
  const withinStdev = avgMr > 0 ? avgMr / 1.128 : overallStdev;

  // Capability Metrics: Potential (Within)
  const cpu = usl !== null && withinStdev > 0 ? (usl - mean) / (3 * withinStdev) : null;
  const cpl = lsl !== null && withinStdev > 0 ? (mean - lsl) / (3 * withinStdev) : null;
  const cp =
    usl !== null && lsl !== null && withinStdev > 0
      ? (usl - lsl) / (6 * withinStdev)
      : null;
  const cpk =
    cpu !== null && cpl !== null
      ? Math.min(cpu, cpl)
      : cpu !== null
      ? cpu
      : cpl !== null
      ? cpl
      : null;

  // Capability Metrics: Overall
  const ppu = usl !== null && overallStdev > 0 ? (usl - mean) / (3 * overallStdev) : null;
  const ppl = lsl !== null && overallStdev > 0 ? (mean - lsl) / (3 * overallStdev) : null;
  const pp =
    usl !== null && lsl !== null && overallStdev > 0
      ? (usl - lsl) / (6 * overallStdev)
      : null;
  const ppk =
    ppu !== null && ppl !== null
      ? Math.min(ppu, ppl)
      : ppu !== null
      ? ppu
      : ppl !== null
      ? ppl
      : null;
  const cpm =
    usl !== null && lsl !== null && target !== null && overallStdev > 0
      ? (usl - lsl) / (6 * Math.sqrt(Math.pow(overallStdev, 2) + Math.pow(mean - target, 2)))
      : null;

  // Binning for Histogram
  const minVal = Math.min(...validVals);
  const maxVal = Math.max(...validVals);
  const valSpan = maxVal - minVal;

  // Number of bins (between 6 and 16)
  const numBins = Math.max(6, Math.min(16, Math.ceil(Math.sqrt(n)) + 3));
  const rawBinWidth = valSpan > 0 ? valSpan / numBins : 0.1;
  const binWidth = rawBinWidth;

  interface BinItem {
    min: number;
    max: number;
    mid: number;
    count: number;
  }

  const bins: BinItem[] = [];
  const binStart0 = minVal;
  for (let i = 0; i < numBins; i++) {
    const bMin = binStart0 + i * binWidth;
    const bMax = bMin + binWidth;
    bins.push({
      min: bMin,
      max: bMax,
      mid: (bMin + bMax) / 2,
      count: 0,
    });
  }

  // Distribute valid points into bins
  validVals.forEach((val) => {
    let placed = false;
    for (let i = 0; i < numBins; i++) {
      if (i === numBins - 1) {
        if (val >= bins[i].min && val <= bins[i].max + 0.00001) {
          bins[i].count++;
          placed = true;
          break;
        }
      } else {
        if (val >= bins[i].min && val < bins[i].max) {
          bins[i].count++;
          placed = true;
          break;
        }
      }
    }
    if (!placed) {
      const idx = val < bins[0].min ? 0 : numBins - 1;
      bins[idx].count++;
    }
  });

  // Calculate Y-axis height based on max bin count and normal curves
  const maxBinCount = Math.max(...bins.map((b) => b.count), 1);
  const peakWithinCount =
    showWithinCurve && withinStdev > 0 ? n * binWidth * normalPdf(mean, mean, withinStdev) : 0;
  const peakOverallCount =
    showOverallCurve && overallStdev > 0 ? n * binWidth * normalPdf(mean, mean, overallStdev) : 0;
  const maxYValue =
    Math.max(maxBinCount, peakWithinCount, peakOverallCount) * 1.18;

  // Plot X-axis range
  const sigmaMax = Math.max(overallStdev, withinStdev, 0.01);
  const dataLower = Math.min(minVal, lsl !== null ? lsl : minVal, mean - 3.5 * sigmaMax);
  const dataUpper = Math.max(maxVal, usl !== null ? usl : maxVal, mean + 3.5 * sigmaMax);
  const plotSpan = Math.max(dataUpper - dataLower, 0.2);

  const plotMinX = dataLower - plotSpan * 0.08;
  const plotMaxX = dataUpper + plotSpan * 0.08;

  // SVG dimensions
  const svgWidth = 540;
  const svgHeight = 350;
  const padLeft = 45;
  const padRight = 30;
  const padTop = 32;
  const padBottom = 48;
  const chartW = svgWidth - padLeft - padRight;
  const chartH = svgHeight - padTop - padBottom;

  const toPx = (x: number) => padLeft + ((x - plotMinX) / (plotMaxX - plotMinX)) * chartW;
  const toPy = (y: number) => padTop + chartH - (y / maxYValue) * chartH;

  // Build normal distribution curve paths
  const curvePoints = 80;
  const withinPoints: [number, number][] = [];
  const overallPoints: [number, number][] = [];

  for (let i = 0; i <= curvePoints; i++) {
    const x = plotMinX + (i / curvePoints) * (plotMaxX - plotMinX);
    const yWithin = withinStdev > 0 ? n * binWidth * normalPdf(x, mean, withinStdev) : 0;
    const yOverall = overallStdev > 0 ? n * binWidth * normalPdf(x, mean, overallStdev) : 0;
    withinPoints.push([toPx(x), toPy(yWithin)]);
    overallPoints.push([toPx(x), toPy(yOverall)]);
  }

  const makePathD = (pts: [number, number][]) =>
    pts.map((p, i) => `${i === 0 ? "M" : "L"} ${p[0].toFixed(2)} ${p[1].toFixed(2)}`).join(" ");

  const withinPath = makePathD(withinPoints);
  const overallPath = makePathD(overallPoints);

  // X ticks
  const xTickCount = 7;
  const xTicks: { val: number; px: number }[] = [];
  for (let i = 0; i < xTickCount; i++) {
    const v = plotMinX + (i / (xTickCount - 1)) * (plotMaxX - plotMinX);
    xTicks.push({ val: v, px: toPx(v) });
  }

  // Y ticks
  const yTickCount = 5;
  const yTicks: { val: number; py: number }[] = [];
  for (let i = 0; i < yTickCount; i++) {
    const v = Math.round((i / (yTickCount - 1)) * maxYValue);
    yTicks.push({ val: v, py: toPy(v) });
  }

  // Format numbers cleanly
  const fmt = (val: number | null | undefined, digits = 2) => {
    if (val === null || val === undefined || isNaN(val)) return "*";
    return val.toFixed(digits);
  };

  // Status badge styling based on Cpk
  const getCpkBadge = (val: number | null) => {
    if (val === null) return { text: "N/A", bg: "bg-gray-100 text-gray-700 border-gray-300" };
    if (val >= 1.67) return { text: `Cpk ${fmt(val)} (優良)`, bg: "bg-emerald-100 text-emerald-800 border-emerald-300" };
    if (val >= 1.33) return { text: `Cpk ${fmt(val)} (合格)`, bg: "bg-green-100 text-green-800 border-green-300" };
    if (val >= 1.0) return { text: `Cpk ${fmt(val)} (警戒)`, bg: "bg-amber-100 text-amber-800 border-amber-300" };
    return { text: `Cpk ${fmt(val)} (不合格)`, bg: "bg-rose-100 text-rose-800 border-rose-300" };
  };

  const badge = getCpkBadge(cpk);

  return (
    <div
      className="cpk-card-exportable bg-white border border-gray-300 rounded-lg p-4 shadow-xs mb-6 hover:shadow-md transition-shadow"
      data-category={category}
    >
      {/* Title & Info Bar */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 border-b border-gray-200 pb-3 mb-3">
        <div className="flex items-center gap-2 flex-wrap">
          <span className="text-xs font-bold px-2 py-0.5 rounded bg-indigo-50 text-indigo-700 border border-indigo-200">
            {category}
          </span>
          <h3 className="font-bold text-gray-900 text-sm sm:text-base font-mono break-all flex items-center gap-2 flex-wrap">
            <span>{header}</span>
            {formatLteHeader(header) !== header && (
              <span className="text-xs font-bold px-2 py-0.5 rounded bg-blue-100 text-blue-800 border border-blue-200">
                {formatLteHeader(header)}
              </span>
            )}
            {formatWifiHeader(header) !== header && (
              <span className="text-xs font-bold px-2 py-0.5 rounded bg-emerald-100 text-emerald-800 border border-emerald-200">
                {formatWifiHeader(header)}
              </span>
            )}
          </h3>
        </div>
        <div className="flex items-center gap-3">
          <span
            className={`text-xs font-semibold px-2.5 py-1 rounded-full border ${badge.bg}`}
          >
            {badge.text}
          </span>
          <span className="text-xs text-gray-500 font-mono">N = {n}</span>
        </div>
      </div>

      {/* Main Content Area: Left Chart, Right Tables */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
        {/* Left Side: Histogram & Curves Chart */}
        <div className="lg:col-span-8 flex flex-col items-center">
          <div className="w-full relative bg-[#faf9f6] border border-gray-400 rounded p-1">
            <svg
              viewBox={`0 0 ${svgWidth} ${svgHeight}`}
              className="w-full h-auto select-none"
              style={{ maxHeight: "420px" }}
            >
              {/* Background */}
              <rect
                x={padLeft}
                y={padTop}
                width={chartW}
                height={chartH}
                fill="#ffffff"
                stroke="#444444"
                strokeWidth="1.2"
              />

              {/* Gridlines */}
              {yTicks.map((t, idx) => (
                <line
                  key={`ygrid-${idx}`}
                  x1={padLeft}
                  y1={t.py}
                  x2={padLeft + chartW}
                  y2={t.py}
                  stroke="#f0f0f0"
                  strokeWidth="1"
                />
              ))}

              {/* Standard Single-Color Gray Histogram Bars */}
              {bins.map((bin, i) => {
                const x0 = toPx(bin.min);
                const x1 = toPx(bin.max);
                const barW = Math.max(x1 - x0, 2);
                const barH = (bin.count / maxYValue) * chartH;
                const barY = padTop + chartH - barH;

                return (
                  <g
                    key={`bar-${i}`}
                    onMouseEnter={() =>
                      setHoveredBin({
                        min: bin.min,
                        max: bin.max,
                        count: bin.count,
                        pct: Number(((bin.count / n) * 100).toFixed(1)),
                      })
                    }
                    onMouseLeave={() => setHoveredBin(null)}
                    className="cursor-pointer group"
                  >
                    <rect
                      x={x0}
                      y={barY}
                      width={barW}
                      height={barH}
                      fill="rgba(184, 184, 184, 0.7)"
                      stroke="#333333"
                      strokeWidth="1"
                      className="hover:fill-blue-500/80 transition-colors"
                    />
                  </g>
                );
              })}

              {/* Normal Distribution Curve (Within - Red Solid) */}
              {showWithinCurve && (
                <path
                  d={withinPath}
                  fill="none"
                  stroke="#d32f2f"
                  strokeWidth="2"
                  strokeLinecap="round"
                />
              )}

              {/* Normal Distribution Curve (Overall - Black Dashed) */}
              {showOverallCurve && (
                <path
                  d={overallPath}
                  fill="none"
                  stroke="#222222"
                  strokeWidth="2"
                  strokeDasharray="6 4"
                  strokeLinecap="round"
                />
              )}

              {/* LSL Vertical Line & Header */}
              {lsl !== null && (
                <g>
                  <line
                    x1={toPx(lsl)}
                    y1={padTop}
                    x2={toPx(lsl)}
                    y2={padTop + chartH}
                    stroke="#d32f2f"
                    strokeWidth="1.8"
                    strokeDasharray="5 4"
                  />
                  <text
                    x={toPx(lsl)}
                    y={padTop - 8}
                    textAnchor="middle"
                    fill="#d32f2f"
                    fontSize="11"
                    fontWeight="bold"
                  >
                    LSL
                  </text>
                  <text
                    x={toPx(lsl)}
                    y={padTop + chartH + 32}
                    textAnchor="middle"
                    fill="#d32f2f"
                    fontSize="10"
                    fontWeight="600"
                  >
                    {lsl}
                  </text>
                </g>
              )}

              {/* Target Vertical Line & Header */}
              {target !== null && (
                <g>
                  <line
                    x1={toPx(target)}
                    y1={padTop}
                    x2={toPx(target)}
                    y2={padTop + chartH}
                    stroke="#2e7d32"
                    strokeWidth="1.6"
                    strokeDasharray="4 3"
                  />
                  <text
                    x={toPx(target)}
                    y={padTop - 8}
                    textAnchor="middle"
                    fill="#2e7d32"
                    fontSize="11"
                    fontWeight="bold"
                  >
                    Target
                  </text>
                </g>
              )}

              {/* USL Vertical Line & Header */}
              {usl !== null && (
                <g>
                  <line
                    x1={toPx(usl)}
                    y1={padTop}
                    x2={toPx(usl)}
                    y2={padTop + chartH}
                    stroke="#d32f2f"
                    strokeWidth="1.8"
                    strokeDasharray="5 4"
                  />
                  <text
                    x={toPx(usl)}
                    y={padTop - 8}
                    textAnchor="middle"
                    fill="#d32f2f"
                    fontSize="11"
                    fontWeight="bold"
                  >
                    USL
                  </text>
                  <text
                    x={toPx(usl)}
                    y={padTop + chartH + 32}
                    textAnchor="middle"
                    fill="#d32f2f"
                    fontSize="10"
                    fontWeight="600"
                  >
                    {usl}
                  </text>
                </g>
              )}

              {/* Golden Sample Vertical Reference Line & Top Label (Orange Thick Dashed Line) */}
              {goldenValues && goldenValues.length > 0 && goldenValues.map((gv, gIdx) => {
                if (gv.val === null || gv.val === undefined || isNaN(gv.val) || !isFinite(gv.val)) return null;
                const gx = toPx(gv.val);
                return (
                  <g key={`golden-line-${gIdx}`}>
                    <line
                      x1={gx}
                      y1={padTop}
                      x2={gx}
                      y2={padTop + chartH}
                      stroke="#f59e0b"
                      strokeWidth="3.2"
                      strokeDasharray="6 3"
                    />
                    <text
                      x={gx}
                      y={padTop - 18 - gIdx * 12}
                      textAnchor="middle"
                      fill="#d97706"
                      fontSize="11"
                      fontWeight="bold"
                    >
                      {gv.sn}
                    </text>
                    <text
                      x={gx}
                      y={padTop + chartH + 32}
                      textAnchor="middle"
                      fill="#d97706"
                      fontSize="10"
                      fontWeight="bold"
                    >
                      {gv.val}
                    </text>
                  </g>
                );
              })}

              {/* Curve Legend Box (Top Right) */}
              {(() => {
                const legendItems: {
                  key: string;
                  label: string;
                  stroke: string;
                  strokeWidth: string;
                  strokeDasharray?: string;
                  textColor: string;
                  fontSize: string;
                  fontWeight?: string;
                }[] = [];
                if (showWithinCurve) {
                  legendItems.push({
                    key: "within",
                    label: "Within",
                    stroke: "#d32f2f",
                    strokeWidth: "2",
                    textColor: "#333333",
                    fontSize: "11",
                  });
                }
                if (showOverallCurve) {
                  legendItems.push({
                    key: "overall",
                    label: "Overall",
                    stroke: "#222222",
                    strokeWidth: "2",
                    strokeDasharray: "5 3",
                    textColor: "#333333",
                    fontSize: "11",
                  });
                }
                if (goldenValues && goldenValues.length > 0) {
                  legendItems.push({
                    key: "golden",
                    label: "Golden Sample",
                    stroke: "#f59e0b",
                    strokeWidth: "3",
                    strokeDasharray: "5 2",
                    textColor: "#d97706",
                    fontSize: "10",
                    fontWeight: "bold",
                  });
                }
                if (legendItems.length === 0) return null;

                return (
                  <g transform={`translate(${svgWidth - padRight - 120}, ${padTop + 6})`}>
                    <rect
                      x="0"
                      y="0"
                      width="112"
                      height={14 + legendItems.length * 16}
                      fill="#ffffff"
                      stroke="#888888"
                      strokeWidth="1"
                      rx="3"
                    />
                    {legendItems.map((item, idx) => {
                      const lineY = 15 + idx * 16;
                      const textY = 19 + idx * 16;
                      return (
                        <g key={item.key}>
                          <line
                            x1="8"
                            y1={lineY}
                            x2="34"
                            y2={lineY}
                            stroke={item.stroke}
                            strokeWidth={item.strokeWidth}
                            strokeDasharray={item.strokeDasharray}
                          />
                          <text
                            x="40"
                            y={textY}
                            fontSize={item.fontSize}
                            fill={item.textColor}
                            fontWeight={item.fontWeight}
                          >
                            {item.label}
                          </text>
                        </g>
                      );
                    })}
                  </g>
                );
              })()}

              {/* Y Axis Ticks & Labels */}
              {yTicks.map((t, idx) => (
                <g key={`ytick-${idx}`}>
                  <line
                    x1={padLeft - 5}
                    y1={t.py}
                    x2={padLeft}
                    y2={t.py}
                    stroke="#444444"
                    strokeWidth="1"
                  />
                  <text
                    x={padLeft - 8}
                    y={t.py + 4}
                    textAnchor="end"
                    fontSize="10"
                    fill="#555555"
                  >
                    {t.val}
                  </text>
                </g>
              ))}

              {/* X Axis Ticks & Labels */}
              {xTicks.map((t, idx) => (
                <g key={`xtick-${idx}`}>
                  <line
                    x1={t.px}
                    y1={padTop + chartH}
                    x2={t.px}
                    y2={padTop + chartH + 5}
                    stroke="#444444"
                    strokeWidth="1"
                  />
                  <text
                    x={t.px}
                    y={padTop + chartH + 18}
                    textAnchor="middle"
                    fontSize="10"
                    fill="#555555"
                  >
                    {t.val.toFixed(2)}
                  </text>
                </g>
              ))}
            </svg>

            {/* Hover Tooltip Overlay */}
            {hoveredBin && (
              <div className="absolute top-2 left-12 bg-slate-900/95 text-white text-xs p-2.5 rounded-md shadow-lg pointer-events-none z-20 flex flex-col gap-1 border border-slate-700 min-w-44 font-mono">
                <div className="font-bold text-slate-200 border-b border-slate-700 pb-1 flex justify-between gap-2">
                  <span>區間: [{hoveredBin.min.toFixed(2)} ~ {hoveredBin.max.toFixed(2)}]</span>
                </div>
                <div className="flex justify-between gap-4 text-slate-300">
                  <span>總次數 (N): <strong>{hoveredBin.count}</strong></span>
                  <span>佔比: {hoveredBin.pct}%</span>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Right Side: Statistics Boxes */}
        <div className="lg:col-span-4 flex flex-col gap-3 text-xs font-sans">
          {/* Potential (Within) Capability Box */}
          <div className="border border-gray-400 bg-white shadow-xs rounded overflow-hidden">
            <div className="bg-gray-100 px-3 py-1.5 font-bold text-gray-800 border-b border-gray-300">
              Potential (Within) Capability
            </div>
            <div className="p-2.5 divide-y divide-gray-100">
              <div className="flex justify-between py-1 px-1">
                <span className="text-gray-600 font-medium">Cp</span>
                <span className="font-mono font-bold text-gray-900">{fmt(cp)}</span>
              </div>
              <div className="flex justify-between py-1 px-1">
                <span className="text-gray-600 font-medium">CPL</span>
                <span className="font-mono font-bold text-gray-900">{fmt(cpl)}</span>
              </div>
              <div className="flex justify-between py-1 px-1">
                <span className="text-gray-600 font-medium">CPU</span>
                <span className="font-mono font-bold text-gray-900">{fmt(cpu)}</span>
              </div>
              <div className="flex justify-between py-1 px-1 bg-blue-50/50 rounded">
                <span className="text-blue-900 font-bold">Cpk</span>
                <span className="font-mono font-bold text-blue-900">{fmt(cpk)}</span>
              </div>
            </div>
          </div>

          {/* Overall Capability Box */}
          <div className="border border-gray-400 bg-white shadow-xs rounded overflow-hidden">
            <div className="bg-gray-100 px-3 py-1.5 font-bold text-gray-800 border-b border-gray-300">
              Overall Capability
            </div>
            <div className="p-2.5 divide-y divide-gray-100">
              <div className="flex justify-between py-1 px-1">
                <span className="text-gray-600 font-medium">Pp</span>
                <span className="font-mono font-bold text-gray-900">{fmt(pp)}</span>
              </div>
              <div className="flex justify-between py-1 px-1">
                <span className="text-gray-600 font-medium">PPL</span>
                <span className="font-mono font-bold text-gray-900">{fmt(ppl)}</span>
              </div>
              <div className="flex justify-between py-1 px-1">
                <span className="text-gray-600 font-medium">PPU</span>
                <span className="font-mono font-bold text-gray-900">{fmt(ppu)}</span>
              </div>
              <div className="flex justify-between py-1 px-1 bg-amber-50/50 rounded">
                <span className="text-amber-900 font-bold">Ppk</span>
                <span className="font-mono font-bold text-amber-900">{fmt(ppk)}</span>
              </div>
              <div className="flex justify-between py-1 px-1">
                <span className="text-gray-600 font-medium">Cpm</span>
                <span className="font-mono font-bold text-gray-900">{fmt(cpm)}</span>
              </div>
            </div>
          </div>

          {/* Process Data & Limit Specs */}
          <div className="border border-gray-300 bg-gray-50/60 rounded p-2.5 text-[11px] text-gray-700">
            <div className="font-bold text-gray-800 mb-1 border-b border-gray-200 pb-1">
              Process Data
            </div>
            <div className="grid grid-cols-2 gap-x-2 gap-y-1 pt-1 font-mono">
              <div>LSL: <strong>{lsl !== null ? lsl : "None"}</strong></div>
              <div>USL: <strong>{usl !== null ? usl : "None"}</strong></div>
              <div>Target: <strong>{target !== null ? target.toFixed(2) : "None"}</strong></div>
              <div>Sample N: <strong>{n}</strong></div>
              <div>Mean: <strong>{mean.toFixed(2)}</strong></div>
              <div>StDev(w): <strong>{withinStdev.toFixed(3)}</strong></div>
              <div>StDev(o): <strong>{overallStdev.toFixed(3)}</strong></div>
              <div>Range: <strong>{valSpan.toFixed(2)}</strong></div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

export default memo(CpkHistogramCard);
