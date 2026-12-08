import React, { useState, useMemo, useRef } from "react";
import { TableRow } from "../data";
import { formatLteHeader, formatWifiHeader, getRowValue } from "../utils/formatters";
import { Upload, FolderUp, Sparkles, RefreshCw, BarChart2, Presentation, Loader2, X } from "lucide-react";
import { ItemRule } from "./LteSettingView";
import { exportChartsToPpt } from "../utils/exportPpt";

export interface ChartCategoryConfig {
  id: string;
  label: string;
  tabKey: string;
}

interface ChartViewProps {
  title: string;
  categories: ChartCategoryConfig[];
  rows: TableRow[];
  minRow: TableRow;
  maxRow: TableRow;
  getHeadersForTab: (tab: string) => string[];
  isMetaHeader?: (header: string) => boolean;
  onImportClick: () => void;
  onImportFolderClick?: () => void;
  onLoadDemoData?: () => void;
  dateRangeFilterNode?: React.ReactNode;
  itemRules?: ItemRule[];
}

export interface MetricLineConfig {
  key: "Maximum" | "Average" | "Minimum" | "MaxMin" | "STDEV" | "CPK" | "UpperLimit" | "LowerLimit";
  label: string;
  color: string;
  bgColor: string;
  borderColor: string;
  dashed?: boolean;
}

export const METRIC_CONFIGS: MetricLineConfig[] = [
  {
    key: "Maximum",
    label: "Maximum",
    color: "#ef4444",
    bgColor: "#fef2f2",
    borderColor: "#ef4444",
  },
  {
    key: "Average",
    label: "Average",
    color: "#3b82f6",
    bgColor: "#eff6ff",
    borderColor: "#3b82f6",
    dashed: true,
  },
  {
    key: "Minimum",
    label: "Minimum",
    color: "#22c55e",
    bgColor: "#f0fdf4",
    borderColor: "#22c55e",
  },
  {
    key: "MaxMin",
    label: "Max-Min",
    color: "#a855f7",
    bgColor: "#faf5ff",
    borderColor: "#a855f7",
  },
  {
    key: "STDEV",
    label: "STDEV",
    color: "#06b6d4",
    bgColor: "#ecfeff",
    borderColor: "#06b6d4",
  },
  {
    key: "CPK",
    label: "CPK",
    color: "#f97316",
    bgColor: "#fff7ed",
    borderColor: "#f97316",
  },
  {
    key: "UpperLimit",
    label: "Upper Limit",
    color: "#6b7280",
    bgColor: "#f9fafb",
    borderColor: "#6b7280",
    dashed: true,
  },
  {
    key: "LowerLimit",
    label: "Lower Limit",
    color: "#6b7280",
    bgColor: "#f9fafb",
    borderColor: "#6b7280",
    dashed: true,
  },
];

const IGNORED_KEYS = [
  "Average",
  "Measure_MIN",
  "Measure_MAX",
  "GAP (abs(Max-Min))",
  "GAP_SPEC",
  "GAP_SPEC(+/-)",
  "STDEV",
  "CPK",
  "SPEC & ROWDATA",
  "Except",
];

export interface ChartItemStat {
  header: string;
  displayTitle: string;
  Maximum: number | null;
  Average: number | null;
  Minimum: number | null;
  MaxMin: number | null;
  STDEV: number | null;
  CPK: number | null;
  UpperLimit: number | null;
  LowerLimit: number | null;
}

// Compute metrics for item headers of a given category
export function computeCategoryStats(
  headers: string[],
  dataOnly: TableRow[],
  minRow: TableRow,
  maxRow: TableRow,
  itemRules?: ItemRule[]
): ChartItemStat[] {
  return headers.map((header) => {
    const vals: number[] = [];
    dataOnly.forEach((row) => {
      const val = getRowValue(row, header, itemRules);
      if (val !== undefined && val !== "") {
        const strVal = String(val).trim().toUpperCase();
        if (strVal !== "PASS" && strVal !== "FAIL" && strVal !== "RE") {
          const num = parseFloat(strVal);
          if (!isNaN(num)) vals.push(num);
        }
      }
    });

    const displayTitle =
      formatLteHeader(header) !== header
        ? formatLteHeader(header)
        : formatWifiHeader(header) !== header
        ? formatWifiHeader(header)
        : header;

    if (vals.length === 0) {
      return {
        header,
        displayTitle,
        Maximum: null,
        Average: null,
        Minimum: null,
        MaxMin: null,
        STDEV: null,
        CPK: null,
        UpperLimit: null,
        LowerLimit: null,
      };
    }

    const maxVal = Math.max(...vals);
    const minVal = Math.min(...vals);
    const sum = vals.reduce((a, b) => a + b, 0);
    const avgVal = sum / vals.length;
    const maxMinVal = maxVal - minVal;

    // Sample STDEV
    let stdevVal = 0;
    if (vals.length > 1) {
      const variance =
        vals.reduce((a, b) => a + Math.pow(b - avgVal, 2), 0) /
        (vals.length - 1);
      stdevVal = Math.sqrt(variance);
    }

    // CPK
    let cpkVal: number | null = null;
    let mr = 0;
    for (let i = 1; i < vals.length; i++) mr += Math.abs(vals[i] - vals[i - 1]);
    const within = mr / (vals.length - 1) / 1.128;

    let lsl = parseFloat(getRowValue(minRow, header, itemRules));
    let usl = parseFloat(getRowValue(maxRow, header, itemRules));
    if (!isNaN(lsl) && !isNaN(usl) && lsl > usl) {
      const t = lsl;
      lsl = usl;
      usl = t;
    }

    if (within > 0) {
      const cpu = !isNaN(usl) ? (usl - avgVal) / (3 * within) : null;
      const cpl = !isNaN(lsl) ? (avgVal - lsl) / (3 * within) : null;
      cpkVal = cpu !== null && cpl !== null ? Math.min(cpu, cpl) : (cpu ?? cpl);
    }

    return {
      header,
      displayTitle,
      Maximum: maxVal,
      Average: avgVal,
      Minimum: minVal,
      MaxMin: maxMinVal,
      STDEV: stdevVal,
      CPK: cpkVal,
      UpperLimit: !isNaN(usl) ? usl : null,
      LowerLimit: !isNaN(lsl) ? lsl : null,
    };
  });
}

// Compute Y-Axis Range & Ticks
export function computeCategoryYScale(
  itemStats: ChartItemStat[],
  visibleLines: Record<string, boolean>,
  customMinInput?: string,
  customMaxInput?: string,
  customStepInput?: string
) {
  let minFound = Infinity;
  let maxFound = -Infinity;

  itemStats.forEach((stat) => {
    METRIC_CONFIGS.forEach((cfg) => {
      if (!visibleLines[cfg.key]) return;
      const val = stat[cfg.key];
      if (val !== null && val !== undefined && !isNaN(val)) {
        if (val < minFound) minFound = val;
        if (val > maxFound) maxFound = val;
      }
    });
  });

  if (minFound === Infinity || maxFound === -Infinity) {
    minFound = -10;
    maxFound = 10;
  }

  let min = minFound;
  let max = maxFound;

  const customMin = customMinInput ? parseFloat(customMinInput) : NaN;
  if (!isNaN(customMin)) min = customMin;

  const customMax = customMaxInput ? parseFloat(customMaxInput) : NaN;
  if (!isNaN(customMax)) max = customMax;

  if (min === max) {
    min -= 1;
    max += 1;
  }

  if (isNaN(customMin) || isNaN(customMax)) {
    const range = max - min;
    const pad = range * 0.1 || 1;
    if (isNaN(customMin)) min = min - pad;
    if (isNaN(customMax)) max = max + pad;
  }

  const customStep = customStepInput ? parseFloat(customStepInput) : NaN;
  const tickCount = 5;
  const ticks: number[] = [];

  if (!isNaN(customStep) && customStep > 0) {
    for (let v = min; v <= max + customStep * 0.001; v += customStep) {
      ticks.push(v);
    }
  } else {
    const step = (max - min) / (tickCount - 1);
    for (let i = 0; i < tickCount; i++) {
      ticks.push(min + i * step);
    }
  }

  return { yMin: min, yMax: max, yTicks: ticks };
}

export default function ChartView({
  title,
  categories,
  rows,
  minRow,
  maxRow,
  getHeadersForTab,
  isMetaHeader,
  onImportClick,
  onImportFolderClick,
  onLoadDemoData,
  dateRangeFilterNode,
  itemRules,
}: ChartViewProps) {
  const [selectedCategoryId, setSelectedCategoryId] = useState<string>(
    categories[0]?.id || ""
  );

  // Line Visibility Toggles
  const [visibleLines, setVisibleLines] = useState<Record<string, boolean>>({
    Maximum: true,
    Average: true,
    Minimum: true,
    MaxMin: true,
    STDEV: true,
    CPK: true,
    UpperLimit: true,
    LowerLimit: true,
  });

  // Y-Axis Manual Scale Controls for Active View
  const [yMinInput, setYMinInput] = useState<string>("");
  const [yMaxInput, setYMaxInput] = useState<string>("");
  const [yStepInput, setYStepInput] = useState<string>("");

  // Hovered item index for tooltip
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);

  // PPT Export State
  const [isExportingPpt, setIsExportingPpt] = useState<boolean>(false);
  const [exportMode, setExportMode] = useState<"all" | "current">("all");
  const [exportProgress, setExportProgress] = useState<number>(0);
  const [exportTotal, setExportTotal] = useState<number>(0);
  const [exportStatusMsg, setExportStatusMsg] = useState<string>("");
  const abortControllerRef = useRef<AbortController | null>(null);

  const checkIsMeta = (header: string) => {
    if (isMetaHeader && isMetaHeader(header)) return true;
    const lower = header.toLowerCase().trim();
    return (
      lower === "sn" ||
      lower === "time" ||
      lower === "station" ||
      lower === "mode" ||
      lower === "config" ||
      lower === "chamber" ||
      lower === "實測值" ||
      lower.includes("實測") ||
      lower.includes("measured") ||
      lower === "get_product" ||
      lower.startsWith("qspr_")
    );
  };

  // Filter out non-data rows
  const dataOnly = useMemo(() => {
    return rows.filter(
      (r) =>
        r["SN"] &&
        r["SN"] !== "MIN" &&
        r["SN"] !== "MAX" &&
        !IGNORED_KEYS.includes(r["SN"])
    );
  }, [rows]);

  const activeCategory =
    categories.find((c) => c.id === selectedCategoryId) || categories[0];

  // Candidate RF test headers for active category (without scanning dataOnly first)
  const candidateItemHeaders = useMemo(() => {
    if (!activeCategory) return [];
    return getHeadersForTab(activeCategory.tabKey).filter(
      (h) => h && !IGNORED_KEYS.includes(h) && !checkIsMeta(h)
    );
  }, [activeCategory, getHeadersForTab, isMetaHeader]);

  // Compute stats for active test items in a single pass, keeping only items with valid numerical data
  const itemStats = useMemo(() => {
    if (candidateItemHeaders.length === 0 || dataOnly.length === 0) return [];
    return computeCategoryStats(candidateItemHeaders, dataOnly, minRow, maxRow, itemRules).filter(
      (s) => s.Average !== null
    );
  }, [candidateItemHeaders, dataOnly, minRow, maxRow, itemRules]);

  // Compute Y-Axis Range for active category
  const { yMin, yMax, yTicks } = useMemo(() => {
    return computeCategoryYScale(
      itemStats,
      visibleLines,
      yMinInput,
      yMaxInput,
      yStepInput
    );
  }, [itemStats, visibleLines, yMinInput, yMaxInput, yStepInput]);

  // Calculate data for all categories ONLY when "匯出 PPT (所有子分頁)" is triggered
  const validCategoriesForExport = useMemo(() => {
    if (!isExportingPpt || exportMode !== "all") return [];
    return categories
      .map((cat) => {
        const candidateHeaders = getHeadersForTab(cat.tabKey).filter(
          (h) => h && !IGNORED_KEYS.includes(h) && !checkIsMeta(h)
        );
        if (candidateHeaders.length === 0) return null;
        const stats = computeCategoryStats(candidateHeaders, dataOnly, minRow, maxRow, itemRules).filter(
          (s) => s.Average !== null
        );
        if (stats.length === 0) return null;
        const scale = computeCategoryYScale(stats, visibleLines);
        return {
          cat,
          itemStats: stats,
          ...scale,
        };
      })
      .filter((c): c is NonNullable<typeof c> => c !== null);
  }, [isExportingPpt, exportMode, categories, dataOnly, minRow, maxRow, itemRules, visibleLines, getHeadersForTab, isMetaHeader]);

  const toggleLine = (key: string) => {
    setVisibleLines((prev) => ({ ...prev, [key]: !prev[key] }));
  };

  const resetYScale = () => {
    setYMinInput("");
    setYMaxInput("");
    setYStepInput("");
  };

  const handleCancelExport = () => {
    if (abortControllerRef.current) {
      abortControllerRef.current.abort();
    }
    setIsExportingPpt(false);
  };

  // Export ALL sub-tabs as requested by user
  const handleExportAllPpt = async () => {
    if (dataOnly.length === 0) {
      alert("目前尚無有效圖表數據可供匯出。請先確認已有測試資料。");
      return;
    }
    const abortCtrl = new AbortController();
    abortControllerRef.current = abortCtrl;
    setIsExportingPpt(true);
    setExportMode("all");
    setExportProgress(0);
    setExportTotal(categories.length);
    setExportStatusMsg("準備擷取所有子分頁圖表...");

    try {
      // Yield one frame to let the DOM render #charts-ppt-export-container
      await new Promise((r) => setTimeout(r, 60));
      await exportChartsToPpt(title, "#charts-ppt-export-container", {
        skipDividers: true,
        reportSubtitle: `${title} 完整分析報告 (全子分頁)`,
        onProgress: (current, total, msg) => {
          setExportProgress(current);
          setExportTotal(total);
          setExportStatusMsg(msg);
        },
        signal: abortCtrl.signal,
        customFileName: `${title.replace(/\s+/g, "_")}_All_SubTabs_${new Date().toISOString().slice(0, 10)}.pptx`,
      });
    } catch (err: any) {
      if (err?.message !== "EXPORT_CANCELLED") {
        alert(err?.message || "匯出 PPT 失敗，請稍後再試。");
      }
    } finally {
      setIsExportingPpt(false);
      abortControllerRef.current = null;
    }
  };

  // Export CURRENT sub-tab only
  const handleExportCurrentPpt = async () => {
    if (dataOnly.length === 0 || itemStats.length === 0) {
      alert("當前子分頁無有效圖表數據可供匯出。");
      return;
    }
    const abortCtrl = new AbortController();
    abortControllerRef.current = abortCtrl;
    setIsExportingPpt(true);
    setExportMode("current");
    setExportProgress(0);
    setExportTotal(1);
    setExportStatusMsg(`準備擷取 ${activeCategory?.label || "當前圖表"}...`);

    try {
      await new Promise((r) => setTimeout(r, 100));
      await exportChartsToPpt(title, "#charts-export-container", {
        skipDividers: true,
        reportSubtitle: `${title} - ${activeCategory?.label || "圖表"}`,
        onProgress: (current, total, msg) => {
          setExportProgress(current);
          setExportTotal(total);
          setExportStatusMsg(msg);
        },
        signal: abortCtrl.signal,
        customFileName: `${title.replace(/\s+/g, "_")}_${(activeCategory?.label || "Current").replace(/\s+/g, "_")}_${new Date().toISOString().slice(0, 10)}.pptx`,
      });
    } catch (err: any) {
      if (err?.message !== "EXPORT_CANCELLED") {
        alert(err?.message || "匯出 PPT 失敗，請稍後再試。");
      }
    } finally {
      setIsExportingPpt(false);
      abortControllerRef.current = null;
    }
  };

  // Layout dimensions for SVG chart
  const chartHeight = 460;
  const marginTop = 20;
  const marginBottom = 130;
  const marginLeft = 60;
  const marginRight = 30;
  const plotWidth = 1100;
  const plotHeight = chartHeight - marginTop - marginBottom;

  const renderSvgChart = (
    stats: ChartItemStat[],
    cMin: number,
    cMax: number,
    cTicks: number[],
    isInteractive: boolean = true
  ) => {
    const getItemX = (idx: number) => {
      if (stats.length <= 1) return marginLeft + plotWidth / 2;
      const step = plotWidth / (stats.length - 1);
      return marginLeft + idx * step;
    };

    const getYPos = (val: number) => {
      if (cMax === cMin) return marginTop + plotHeight / 2;
      const norm = (val - cMin) / (cMax - cMin);
      return marginTop + plotHeight - norm * plotHeight;
    };

    return (
      <div className="overflow-x-auto relative w-full border border-gray-200 rounded-lg bg-white p-2">
        <svg
          viewBox={`0 0 ${marginLeft + plotWidth + marginRight} ${chartHeight}`}
          className="w-full h-auto min-w-[800px]"
          style={{ maxHeight: "600px" }}
        >
          {/* Horizontal Gridlines & Y-Axis Labels */}
          {cTicks.map((tickVal, i) => {
            const yPos = getYPos(tickVal);
            return (
              <g key={i}>
                <line
                  x1={marginLeft}
                  y1={yPos}
                  x2={marginLeft + plotWidth}
                  y2={yPos}
                  stroke="#e5e7eb"
                  strokeDasharray={tickVal === 0 ? "none" : "3 3"}
                  strokeWidth={tickVal === 0 ? 1.5 : 1}
                />
                <text
                  x={marginLeft - 8}
                  y={yPos + 4}
                  textAnchor="end"
                  className="text-[11px] fill-gray-500 font-mono font-medium"
                >
                  {Number.isInteger(tickVal) ? tickVal : tickVal.toFixed(1)}
                </text>
              </g>
            );
          })}

          {/* Vertical Gridlines & X-Axis Labels */}
          {stats.map((stat, idx) => {
            const xPos = getItemX(idx);
            const isHovered = isInteractive && hoveredIdx === idx;
            return (
              <g key={idx}>
                <line
                  x1={xPos}
                  y1={marginTop}
                  x2={xPos}
                  y2={marginTop + plotHeight}
                  stroke={isHovered ? "#93c5fd" : "#f3f4f6"}
                  strokeWidth={isHovered ? 2 : 1}
                />

                {/* Rotated Test Item Label */}
                <text
                  x={xPos}
                  y={marginTop + plotHeight + 12}
                  transform={`rotate(-90, ${xPos}, ${marginTop + plotHeight + 12})`}
                  textAnchor="end"
                  className={`text-[10px] font-mono transition-colors ${
                    isHovered ? "fill-blue-600 font-bold" : "fill-gray-600 font-medium"
                  }`}
                  onMouseEnter={() => isInteractive && setHoveredIdx(idx)}
                  onMouseLeave={() => isInteractive && setHoveredIdx(null)}
                >
                  {stat.displayTitle}
                </text>

                {/* Hover Hitbox Overlay */}
                {isInteractive && (
                  <rect
                    x={xPos - (plotWidth / Math.max(stats.length, 1)) / 2}
                    y={marginTop}
                    width={plotWidth / Math.max(stats.length, 1)}
                    height={plotHeight + 100}
                    fill="transparent"
                    className="cursor-pointer"
                    onMouseEnter={() => setHoveredIdx(idx)}
                    onMouseLeave={() => setHoveredIdx(null)}
                  />
                )}
              </g>
            );
          })}

          {/* Render Series Lines */}
          {METRIC_CONFIGS.map((cfg) => {
            if (!visibleLines[cfg.key]) return null;

            const points: { x: number; y: number; val: number }[] = [];
            stats.forEach((stat, idx) => {
              const val = stat[cfg.key];
              if (val !== null && val !== undefined && !isNaN(val)) {
                points.push({
                  x: getItemX(idx),
                  y: getYPos(val),
                  val,
                });
              }
            });

            if (points.length === 0) return null;

            const pathD = points
              .map((p, i) => `${i === 0 ? "M" : "L"} ${p.x} ${p.y}`)
              .join(" ");

            return (
              <g key={cfg.key}>
                <path
                  d={pathD}
                  fill="none"
                  stroke={cfg.color}
                  strokeWidth={2}
                  strokeDasharray={cfg.dashed ? "4 4" : "none"}
                  className="transition-all"
                />

                {isInteractive &&
                  points.map((p, pi) =>
                    hoveredIdx === pi ? (
                      <circle
                        key={pi}
                        cx={p.x}
                        cy={p.y}
                        r={4}
                        fill="#ffffff"
                        stroke={cfg.color}
                        strokeWidth={2}
                      />
                    ) : null
                  )}
              </g>
            );
          })}

          {/* Y-Axis Line */}
          <line
            x1={marginLeft}
            y1={marginTop}
            x2={marginLeft}
            y2={marginTop + plotHeight}
            stroke="#9ca3af"
            strokeWidth={1.5}
          />

          {/* X-Axis Baseline */}
          <line
            x1={marginLeft}
            y1={marginTop + plotHeight}
            x2={marginLeft + plotWidth}
            y2={marginTop + plotHeight}
            stroke="#9ca3af"
            strokeWidth={1.5}
          />
        </svg>

        {/* Hover Tooltip Card */}
        {isInteractive && hoveredIdx !== null && stats[hoveredIdx] && (
          <div
            className="absolute z-30 bg-gray-900/90 backdrop-blur-xs text-white rounded-lg p-3 text-xs shadow-xl pointer-events-none border border-gray-700 min-w-[200px]"
            style={{
              left: `${Math.min(
                getItemX(hoveredIdx) + 15,
                marginLeft + plotWidth - 180
              )}px`,
              top: `${marginTop + 30}px`,
            }}
          >
            <div className="font-bold border-b border-gray-700 pb-1.5 mb-2 text-blue-300 truncate">
              {stats[hoveredIdx].displayTitle}
            </div>
            <div className="flex flex-col gap-1 font-mono">
              {METRIC_CONFIGS.map((cfg) => {
                if (!visibleLines[cfg.key]) return null;
                const val = stats[hoveredIdx][cfg.key];
                return (
                  <div key={cfg.key} className="flex items-center justify-between gap-3">
                    <span style={{ color: cfg.color }} className="font-semibold">
                      {cfg.label}:
                    </span>
                    <span>
                      {val !== null && val !== undefined
                        ? typeof val === "number"
                          ? val.toFixed(2)
                          : val
                        : "N/A"}
                    </span>
                  </div>
                );
              })}
            </div>
          </div>
        )}
      </div>
    );
  };

  const exportCardsNodes = useMemo(() => {
    if (!isExportingPpt || exportMode !== "all") return null;
    return validCategoriesForExport.map((catItem) => (
      <div
        key={catItem.cat.id}
        className="rf-chart-card bg-white border border-gray-300 rounded-xl shadow-sm p-5 flex flex-col gap-3"
        data-category={catItem.cat.label}
      >
        <div className="flex items-center justify-between border-b border-gray-200 pb-2">
          <h2 className="text-xl font-extrabold text-gray-900 tracking-tight">
            {catItem.cat.label}
          </h2>
          <span className="text-xs font-bold text-gray-500 font-mono">
            測項數: {catItem.itemStats.length} 項 | 數據筆數: {dataOnly.length} 筆
          </span>
        </div>

        <div className="flex items-center justify-center gap-4 flex-wrap text-xs font-semibold py-1">
          {METRIC_CONFIGS.map((cfg) => {
            if (!visibleLines[cfg.key]) return null;
            return (
              <div key={cfg.key} className="flex items-center gap-1.5">
                <span
                  className="w-2.5 h-2.5 rounded-full inline-block"
                  style={{ backgroundColor: cfg.color }}
                />
                <span style={{ color: cfg.color }}>{cfg.label}</span>
              </div>
            );
          })}
        </div>

        {renderSvgChart(catItem.itemStats, catItem.yMin, catItem.yMax, catItem.yTicks, false)}
      </div>
    ));
  }, [isExportingPpt, exportMode, validCategoriesForExport, dataOnly.length, visibleLines]);

  return (
    <div className="flex-1 flex flex-col bg-gray-100 min-h-0 overflow-y-auto">
      {/* Top Bar: 顯示線條 Buttons + 日期區間 Filter */}
      <div className="bg-white border-b border-gray-200 px-4 py-2.5 flex flex-col lg:flex-row items-start lg:items-center justify-between gap-3 shadow-2xs">
        {/* Left: 顯示線條 Buttons */}
        <div className="flex items-center gap-1.5 flex-wrap">
          <span className="text-xs font-bold text-gray-700 mr-1 whitespace-nowrap">
            顯示線條:
          </span>
          {METRIC_CONFIGS.map((cfg) => {
            const isActive = visibleLines[cfg.key];
            return (
              <button
                key={cfg.key}
                onClick={() => toggleLine(cfg.key)}
                style={{
                  borderColor: isActive ? cfg.borderColor : "#d1d5db",
                  color: isActive ? cfg.color : "#6b7280",
                  backgroundColor: isActive ? cfg.bgColor : "#ffffff",
                }}
                className={`px-3 py-1 text-xs font-semibold rounded-md border transition-all cursor-pointer shadow-2xs ${
                  isActive ? "ring-1 ring-offset-0 ring-opacity-30" : "hover:bg-gray-50"
                }`}
              >
                {cfg.label}
              </button>
            );
          })}
        </div>

        {/* Right: Date Range Filter */}
        <div className="flex items-center gap-2">{dateRangeFilterNode}</div>
      </div>

      {/* Category Tabs Bar */}
      <div className="bg-white border-b border-gray-200 px-4 py-2 flex flex-wrap items-center justify-between gap-4">
        {/* Sub-tabs List as shown in Image 1 */}
        <div className="flex items-center gap-1 bg-gray-100 p-1 rounded-lg border border-gray-200 overflow-x-auto max-w-full">
          {categories.map((cat) => {
            const isSel = selectedCategoryId === cat.id;
            return (
              <button
                key={cat.id}
                onClick={() => setSelectedCategoryId(cat.id)}
                className={`px-3 py-1 text-xs font-bold rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  isSel
                    ? "bg-white text-blue-700 shadow-xs border border-gray-200"
                    : "text-gray-600 hover:text-gray-900 hover:bg-gray-200/60"
                }`}
              >
                {cat.label}
              </button>
            );
          })}
        </div>

        {/* Export Buttons: Export Current + Export ALL PPT as requested */}
        <div className="flex items-center gap-2">
          {/* Secondary: Export Current Subtab */}
          <button
            onClick={handleExportCurrentPpt}
            disabled={isExportingPpt || dataOnly.length === 0}
            className="flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded-md hover:bg-gray-50 transition-colors shadow-2xs cursor-pointer disabled:opacity-50 disabled:pointer-events-none"
            title="僅匯出當前選取的子分頁圖表"
          >
            <Presentation size={14} className="text-gray-600" />
            <span>匯出當前 PPT</span>
          </button>

          {/* Primary: Export ALL Subtabs as requested */}
          <button
            onClick={handleExportAllPpt}
            disabled={isExportingPpt || dataOnly.length === 0}
            className="flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-bold text-white bg-orange-600 border border-orange-700 rounded-md hover:bg-orange-700 transition-colors shadow-xs cursor-pointer disabled:opacity-50 disabled:pointer-events-none"
            title="一鍵將所有子分頁 (如 RAW DATA, TX, RX...) 之圖表全部匯出成一份完整 PPT 簡報"
          >
            {isExportingPpt && exportMode === "all" ? (
              <>
                <Loader2 size={14} className="animate-spin" />
                <span>匯出所有 PPT 中...</span>
              </>
            ) : (
              <>
                <Presentation size={14} />
                <span>匯出 PPT (所有子分頁)</span>
              </>
            )}
          </button>

          <div className="text-xs text-gray-500 font-medium hidden sm:block pl-2">
            目前類別測項數: <strong className="text-gray-800">{itemStats.length}</strong> 項 | 數據筆數:{" "}
            <strong className="text-gray-800">{dataOnly.length}</strong> 筆
          </div>
        </div>
      </div>

      {/* Main Chart Card View */}
      <div id="charts-export-container" className="p-4 flex-1">
        {dataOnly.length === 0 ? (
          <div className="bg-white border border-dashed border-gray-300 rounded-xl p-10 text-center max-w-2xl mx-auto my-8 shadow-xs">
            <div className="w-14 h-14 mx-auto mb-4 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center">
              <BarChart2 size={28} />
            </div>
            <h3 className="text-lg font-bold text-gray-800 mb-2">尚未匯入測試資料</h3>
            <p className="text-sm text-gray-500 mb-6 max-w-md mx-auto leading-relaxed">
              <strong>{title}</strong> 分頁會針對{" "}
              {categories.map((c) => c.label).join("、")} 的每個 Title 顯示多線條趨勢變化與規格圖。
            </p>
            <div className="flex flex-col sm:flex-row items-center justify-center gap-3">
              <button
                onClick={onImportClick}
                className="flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow transition-colors cursor-pointer"
              >
                <Upload size={16} />
                匯入測試 Excel 檔案
              </button>
              {onImportFolderClick && (
                <button
                  onClick={onImportFolderClick}
                  className="flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-indigo-600 hover:bg-indigo-700 rounded-lg shadow transition-colors cursor-pointer"
                >
                  <FolderUp size={16} />
                  匯入資料夾 (全部 Excel)
                </button>
              )}
              {onLoadDemoData && (
                <button
                  onClick={onLoadDemoData}
                  className="flex items-center gap-2 px-4 py-2 text-sm font-medium text-gray-700 bg-gray-100 hover:bg-gray-200 border border-gray-300 rounded-lg transition-colors cursor-pointer"
                >
                  <Sparkles size={16} className="text-amber-600" />
                  載入示範測試資料預覽
                </button>
              )}
            </div>
          </div>
        ) : (
          <div
            className="rf-chart-card bg-white border border-gray-300 rounded-xl shadow-sm p-4 relative flex flex-col gap-3"
            data-category={activeCategory?.label || title}
          >
            {/* Chart Title Header & Y-Axis Manual Controls */}
            <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3 border-b border-gray-100 pb-3">
              <h2 className="text-lg font-extrabold text-gray-800 tracking-tight">
                {activeCategory?.label || title}
              </h2>

              {/* Y-Axis Scale Inputs */}
              <div className="flex items-center gap-2 text-xs font-semibold text-gray-600 flex-wrap">
                <span>Y-Axis Scale:</span>
                <label className="flex items-center gap-1">
                  <span>Min:</span>
                  <input
                    type="text"
                    placeholder="Auto"
                    value={yMinInput}
                    onChange={(e) => setYMinInput(e.target.value)}
                    className="w-16 px-1.5 py-0.5 border border-gray-300 rounded bg-gray-50 focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 font-mono text-center"
                  />
                </label>

                <label className="flex items-center gap-1">
                  <span>Max:</span>
                  <input
                    type="text"
                    placeholder="Auto"
                    value={yMaxInput}
                    onChange={(e) => setYMaxInput(e.target.value)}
                    className="w-16 px-1.5 py-0.5 border border-gray-300 rounded bg-gray-50 focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 font-mono text-center"
                  />
                </label>

                <label className="flex items-center gap-1">
                  <span>Step:</span>
                  <input
                    type="text"
                    placeholder="Auto"
                    value={yStepInput}
                    onChange={(e) => setYStepInput(e.target.value)}
                    className="w-16 px-1.5 py-0.5 border border-gray-300 rounded bg-gray-50 focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 font-mono text-center"
                  />
                </label>

                <button
                  onClick={resetYScale}
                  className="px-2 py-0.5 border border-gray-300 rounded bg-white hover:bg-gray-100 text-gray-700 shadow-2xs cursor-pointer flex items-center gap-1"
                  title="重設 Y 軸刻度為自動縮放"
                >
                  <RefreshCw size={12} />
                  <span>Reset</span>
                </button>
              </div>
            </div>

            {/* Custom Chart Legend Header Bar */}
            <div className="flex items-center justify-center gap-4 flex-wrap text-xs font-semibold py-1">
              {METRIC_CONFIGS.map((cfg) => {
                const isActive = visibleLines[cfg.key];
                return (
                  <div
                    key={cfg.key}
                    onClick={() => toggleLine(cfg.key)}
                    style={{ opacity: isActive ? 1 : 0.35 }}
                    className="flex items-center gap-1.5 cursor-pointer select-none transition-opacity"
                  >
                    <span
                      className="w-2.5 h-2.5 rounded-full inline-block"
                      style={{ backgroundColor: cfg.color }}
                    />
                    <span style={{ color: cfg.color }}>{cfg.label}</span>
                  </div>
                );
              })}
            </div>

            {/* Interactive SVG Chart Viewport */}
            {renderSvgChart(itemStats, yMin, yMax, yTicks, true)}
          </div>
        )}
      </div>

      {/* Background Container for Multi-Category PPT export */}
      {isExportingPpt && exportMode === "all" && (
        <div
          id="charts-ppt-export-container"
          className="fixed top-0 left-0 w-[1240px] bg-gray-50 flex flex-col gap-6 pointer-events-none"
          style={{
            zIndex: 10,
            opacity: 1,
            visibility: "visible",
          }}
        >
          {exportCardsNodes}
        </div>
      )}

      {/* Exporting Progress Modal Overlay */}
      {isExportingPpt && (
        <div className="fixed inset-0 bg-black/60 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-2xl p-6 max-w-md w-full border border-gray-200">
            <div className="flex items-center justify-between mb-4">
              <div className="flex items-center gap-2">
                <Presentation className="text-orange-600 w-5 h-5" />
                <h3 className="font-bold text-gray-900 text-base">
                  {exportMode === "all" ? "正在匯出所有子分頁圖表 PPT" : "正在匯出當前圖表 PPT"}
                </h3>
              </div>
              <button
                onClick={handleCancelExport}
                className="text-gray-400 hover:text-gray-600 p-1 rounded-lg cursor-pointer"
              >
                <X size={18} />
              </button>
            </div>

            <div className="space-y-3">
              <div className="flex justify-between text-xs text-gray-600 font-medium">
                <span className="truncate pr-2">{exportStatusMsg || "處理中..."}</span>
                <span className="font-mono font-bold text-orange-600">
                  {exportTotal > 0 ? `${Math.round((exportProgress / exportTotal) * 100)}%` : "0%"}
                </span>
              </div>

              {/* Progress bar */}
              <div className="w-full bg-gray-200 rounded-full h-2.5 overflow-hidden">
                <div
                  className="bg-orange-600 h-2.5 rounded-full transition-all duration-200"
                  style={{
                    width: `${exportTotal > 0 ? Math.max((exportProgress / exportTotal) * 100, 5) : 5}%`,
                  }}
                />
              </div>

              <p className="text-[11px] text-gray-500 text-center pt-1">
                包含各子分頁完整高畫質圖表、規格線與數據趨勢，請稍候...
              </p>

              <div className="pt-2 flex justify-end">
                <button
                  onClick={handleCancelExport}
                  className="px-4 py-1.5 text-xs font-semibold text-gray-600 bg-gray-100 hover:bg-gray-200 rounded-lg transition-colors cursor-pointer"
                >
                  取消
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
