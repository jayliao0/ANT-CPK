import React, { useState, useMemo, useRef } from "react";
import { TableRow } from "../data";
import {
  formatLteHeader,
  formatWifiHeader,
  getRowValue,
  sortLteHeadersByFrequency,
  sortWifiHeadersByFrequency,
  getExactHeaderFreqMHz,
  extractDateOnly,
} from "../utils/formatters";
import {
  Upload,
  FolderUp,
  Presentation,
  RefreshCw,
  CheckSquare,
  Square,
  Loader2,
  X,
} from "lucide-react";
import { ItemRule } from "./LteSettingView";
import { exportChartsToPpt } from "../utils/exportPpt";

export interface GrrCategoryConfig {
  id: string;
  label: string;
  tabKey: string;
}

interface GrrViewProps {
  title: string;
  categories: GrrCategoryConfig[];
  rows: TableRow[];
  minRow: TableRow;
  maxRow: TableRow;
  getHeadersForTab: (tab: string) => string[];
  isMetaHeader?: (header: string) => boolean;
  onImportClick: () => void;
  onImportFolderClick?: () => void;
  dateRangeFilterNode?: React.ReactNode;
  itemRules?: ItemRule[];
  modePrefix?: string;
  isWifiTab?: boolean;
  sortByFreq?: boolean;
}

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

interface StaticRawLineItem {
  id: string;
  dateKey: string;
  configKey: string;
  color: string;
  points: string;
}

const StaticRawLinesLayer = React.memo(function StaticRawLinesLayer({
  lines,
  baseOpacity,
  baseStrokeWidth,
  dimmed,
}: {
  lines: StaticRawLineItem[];
  baseOpacity: number;
  baseStrokeWidth: number;
  dimmed: boolean;
}) {
  return (
    <g
      opacity={dimmed ? 0.22 : 1}
      pointerEvents="none"
      className="transition-opacity duration-150"
    >
      {lines.map((line) => (
        <polyline
          key={line.id}
          points={line.points}
          fill="none"
          stroke={line.color}
          strokeWidth={baseStrokeWidth}
          strokeOpacity={baseOpacity}
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      ))}
    </g>
  );
});

// High-contrast color palette for Date groups (same day = same color)
const PALETTE = [
  "#2563eb", // blue-600
  "#ea580c", // orange-600
  "#059669", // emerald-600
  "#9333ea", // purple-600
  "#db2777", // pink-600
  "#0891b2", // cyan-600
  "#ca8a04", // yellow-600
  "#4f46e5", // indigo-600
  "#0d9488", // teal-600
  "#e11d48", // rose-600
  "#65a30d", // lime-600
  "#7c3aed", // violet-600
  "#b45309", // amber-700
  "#0284c7", // sky-600
  "#c026d3", // fuchsia-600
  "#475569", // slate-600
];

// High-contrast palette for Config Average thick dashed lines (used only when 同Config平均 is enabled)
const CONFIG_PALETTE = [
  "#0f172a", // slate-900
  "#4f46e5", // indigo-600
  "#be123c", // rose-700
  "#047857", // emerald-700
  "#b45309", // amber-700
  "#7e22ce", // purple-700
  "#0369a1", // sky-700
  "#a21caf", // fuchsia-700
  "#1d4ed8", // blue-700
  "#c2410c", // orange-700
  "#0f766e", // teal-700
  "#4d7c0f", // lime-700
];

const UNKNOWN_DATE_LABEL = "(空白日期)";
const UNKNOWN_CONFIG_LABEL = "(空白Config)";

function findFieldVal(rowObj: TableRow, targetNames: string[]): string {
  for (const name of targetNames) {
    const direct = rowObj[name];
    if (direct !== undefined && direct !== null && String(direct).trim() !== "") {
      return String(direct).trim();
    }
  }
  const lowerSet = new Set(targetNames.map((n) => n.toLowerCase()));
  for (const k of Object.keys(rowObj)) {
    if (lowerSet.has(k.trim().toLowerCase())) {
      const val = rowObj[k];
      if (val !== undefined && val !== null && String(val).trim() !== "") {
        return String(val).trim();
      }
    }
  }
  return "";
}

function getRowDateKey(row: TableRow): string {
  const raw = findFieldVal(row, ["Time", "Date", "Start_Time", "StartTime", "Test_Time"]);
  if (!raw) return UNKNOWN_DATE_LABEL;
  const iso = extractDateOnly(raw);
  if (iso) {
    const parts = iso.split("-");
    if (parts.length === 3) {
      return `${parts[0]}-${parts[1].padStart(2, "0")}-${parts[2].padStart(2, "0")}`;
    }
    return iso;
  }
  const mdMatch = raw.match(/^(\d{1,2})[-/](\d{1,2})$/);
  if (mdMatch) {
    return `${mdMatch[1].padStart(2, "0")}-${mdMatch[2].padStart(2, "0")}`;
  }
  return raw.slice(0, 10);
}

function getRowConfigKey(row: TableRow): string {
  const raw = findFieldVal(row, ["Config"]);
  if (!raw) return UNKNOWN_CONFIG_LABEL;
  const cleaned = raw.replace(/^Config[:\s]*/i, "").trim();
  return cleaned || UNKNOWN_CONFIG_LABEL;
}

const SHORT_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function formatShortMonthDay(dateKey: string): string {
  if (!dateKey || dateKey === UNKNOWN_DATE_LABEL) return dateKey;
  const ymd = dateKey.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (ymd) {
    const mIdx = parseInt(ymd[2], 10) - 1;
    const day = parseInt(ymd[3], 10);
    if (mIdx >= 0 && mIdx < 12 && !isNaN(day)) {
      return `${SHORT_MONTHS[mIdx]} ${day}`;
    }
  }
  const md = dateKey.match(/^(\d{1,2})[-/](\d{1,2})$/);
  if (md) {
    const mIdx = parseInt(md[1], 10) - 1;
    const day = parseInt(md[2], 10);
    if (mIdx >= 0 && mIdx < 12 && !isNaN(day)) {
      return `${SHORT_MONTHS[mIdx]} ${day}`;
    }
  }
  return dateKey;
}

function formatShortDateTime(timeRaw: string, dateKey: string): string {
  const shortDate = formatShortMonthDay(dateKey);
  if (!timeRaw) return shortDate;
  const tm = timeRaw.match(/\b(\d{1,2}):(\d{2})(?::\d{2})?\b/);
  if (tm) {
    return `${shortDate} ${tm[1].padStart(2, "0")}:${tm[2]}`;
  }
  return shortDate;
}

function formatCompactLimit(val: number): string {
  if (Number.isInteger(val)) return String(val);
  return parseFloat(val.toFixed(2)).toString();
}

export interface PlotRecord {
  id: string;
  rowIndex: number;
  sn: string;
  dateKey: string;
  configKey: string;
  timeRaw: string;
  row: TableRow;
}

export interface DateStat {
  avg: number;
  min: number;
  max: number;
  count: number;
}

export interface GrrItemData {
  header: string;
  displayTitle: string;
  freq: number;
  lsl: number | null;
  usl: number | null;
  recordValues: Record<string, number | null>;
  dateStats: Record<string, DateStat | null>;
  configStats: Record<string, DateStat | null>;
  avg: number | null;
  min: number | null;
  max: number | null;
}

export default function GrrView({
  title,
  categories,
  rows,
  minRow,
  maxRow,
  getHeadersForTab,
  isMetaHeader,
  onImportClick,
  onImportFolderClick,
  dateRangeFilterNode,
  itemRules,
  modePrefix = "LTE",
  isWifiTab = false,
  sortByFreq = true,
}: GrrViewProps) {
  const [selectedCategoryId, setSelectedCategoryId] = useState<string>(
    categories[0]?.id || "ALL"
  );

  // Sort by frequency state (defaults to true)
  const [sortByFreqState, setSortByFreqState] = useState<boolean>(sortByFreq);

  // Show Outlier Labels on Graph state (defaults to false)
  const [showOutlierLabels, setShowOutlierLabels] = useState<boolean>(false);
  // Display raw individual lines & thick daily average lines (both ON by default); Config average OFF by default
  const [showRawLines, setShowRawLines] = useState<boolean>(true);
  const [showDailyAvgLines, setShowDailyAvgLines] = useState<boolean>(true);
  const [showConfigAvgLines, setShowConfigAvgLines] = useState<boolean>(false);

  // Y-Axis Manual Scale Controls per category (persisted in localStorage)
  const Y_SCALE_STORAGE_KEY = "rf_plot_y_scale_v1";
  const [yScaleMap, setYScaleMap] = useState<
    Record<string, { yMin: string; yMax: string; yStep: string }>
  >(() => {
    try {
      const saved = localStorage.getItem(Y_SCALE_STORAGE_KEY);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (parsed && typeof parsed === "object") return parsed;
      }
    } catch {
      // ignore
    }
    return {};
  });

  const persistYScaleMap = (next: Record<string, { yMin: string; yMax: string; yStep: string }>) => {
    try {
      localStorage.setItem(Y_SCALE_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore
    }
  };

  const currentYScale = useMemo(() => {
    return yScaleMap[selectedCategoryId] || { yMin: "", yMax: "", yStep: "" };
  }, [yScaleMap, selectedCategoryId]);

  const handleYMinChange = (val: string) => {
    setYScaleMap((prev) => {
      const next = {
        ...prev,
        [selectedCategoryId]: {
          yMin: val,
          yMax: prev[selectedCategoryId]?.yMax || "",
          yStep: prev[selectedCategoryId]?.yStep || "",
        },
      };
      persistYScaleMap(next);
      return next;
    });
  };

  const handleYMaxChange = (val: string) => {
    setYScaleMap((prev) => {
      const next = {
        ...prev,
        [selectedCategoryId]: {
          yMin: prev[selectedCategoryId]?.yMin || "",
          yMax: val,
          yStep: prev[selectedCategoryId]?.yStep || "",
        },
      };
      persistYScaleMap(next);
      return next;
    });
  };

  const handleYStepChange = (val: string) => {
    setYScaleMap((prev) => {
      const next = {
        ...prev,
        [selectedCategoryId]: {
          yMin: prev[selectedCategoryId]?.yMin || "",
          yMax: prev[selectedCategoryId]?.yMax || "",
          yStep: val,
        },
      };
      persistYScaleMap(next);
      return next;
    });
  };

  const resetYScale = () => {
    setYScaleMap((prev) => {
      const next = {
        ...prev,
        [selectedCategoryId]: { yMin: "", yMax: "", yStep: "" },
      };
      persistYScaleMap(next);
      return next;
    });
  };

  // Hidden Dates & Configs state
  const [hiddenDateMap, setHiddenDateMap] = useState<Record<string, boolean>>({});
  const [hiddenConfigMap, setHiddenConfigMap] = useState<Record<string, boolean>>({});

  // Hovered item index, hovered date, hovered config, hovered avg line point, & hovered FAIL point for tooltip/highlighting
  const [hoveredItemIdx, setHoveredItemIdx] = useState<number | null>(null);
  const [hoveredDate, setHoveredDate] = useState<string | null>(null);
  const [hoveredConfig, setHoveredConfig] = useState<string | null>(null);
  const [hoveredAvgPoint, setHoveredAvgPoint] = useState<{
    type: "date" | "config";
    label: string;
    color: string;
    itemIdx: number;
    displayTitle: string;
    mean: number;
    min: number;
    max: number;
    count: number;
    lsl: number | null;
    usl: number | null;
    svgX: number;
    svgY: number;
    svgWidth: number;
    svgHeight: number;
  } | null>(null);
  const [hoveredFailPoint, setHoveredFailPoint] = useState<{
    pointKey: string;
    itemIdx: number;
    displayTitle: string;
    lsl: number | null;
    usl: number | null;
    entries: {
      recordId: string;
      sn: string;
      dateKey: string;
      timeRaw: string;
      station: string;
      config: string;
      box: string;
      val: number;
      reason: string;
      diffText: string;
      color: string;
    }[];
    recordIds: Set<string>;
    dateKeys: Set<string>;
    svgX: number;
    svgY: number;
    svgWidth: number;
    svgHeight: number;
  } | null>(null);
  const [hoveredRawPoint, setHoveredRawPoint] = useState<{
    recordId: string;
    itemIdx: number;
    svgX: number;
    svgY: number;
    svgWidth: number;
    svgHeight: number;
  } | null>(null);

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

  // Filter out non-data rows (preserving every valid test row from DATA tab)
  const dataOnly = useMemo(() => {
    return rows.filter((r) => {
      const snVal = String(r["SN"] || "").trim();
      if (snVal === "MIN" || snVal === "MAX" || IGNORED_KEYS.includes(snVal)) {
        return false;
      }
      return snVal !== "" || Object.keys(r).length > 1;
    });
  }, [rows]);

  // Build normalized records with dateKey & configKey from DATA tab rows
  const plotRecords = useMemo<PlotRecord[]>(() => {
    return dataOnly.map((row, idx) => ({
      id: `row_${idx}`,
      rowIndex: idx,
      sn: String(row["SN"] || "").trim() || `Row_${idx + 1}`,
      dateKey: getRowDateKey(row),
      configKey: getRowConfigKey(row),
      timeRaw: findFieldVal(row, ["Time", "Date", "Start_Time", "StartTime", "Test_Time"]),
      row,
    }));
  }, [dataOnly]);

  const recordById = useMemo(() => {
    const map = new Map<string, PlotRecord>();
    for (let i = 0; i < plotRecords.length; i++) {
      map.set(plotRecords[i].id, plotRecords[i]);
    }
    return map;
  }, [plotRecords]);

  const activeCategory =
    categories.find((c) => c.id === selectedCategoryId) || categories[0];

  const isRxCategory = useMemo(() => {
    const catLabel = activeCategory?.label || "";
    const lower = catLabel.toLowerCase();
    return lower.includes("rx") || lower.includes("sens") || lower.includes("rssi") || lower.includes("per");
  }, [activeCategory]);

  // Candidate headers for current active category
  const candidateItemHeaders = useMemo(() => {
    if (!activeCategory) return [];
    const rawHeaders = getHeadersForTab(activeCategory.tabKey).filter(
      (h) => h && !IGNORED_KEYS.includes(h) && !checkIsMeta(h)
    );
    if (sortByFreqState) {
      return isWifiTab
        ? sortWifiHeadersByFrequency(rawHeaders)
        : sortLteHeadersByFrequency(rawHeaders, isRxCategory);
    }
    return rawHeaders;
  }, [activeCategory, getHeadersForTab, isMetaHeader, sortByFreqState, isWifiTab, isRxCategory]);

  // Unique Dates & Unique Configs from data (colors strictly tied to uniqueDates)
  const { uniqueDates, uniqueConfigs } = useMemo(() => {
    const dateSet = new Set<string>();
    const configSet = new Set<string>();
    for (let i = 0; i < plotRecords.length; i++) {
      dateSet.add(plotRecords[i].dateKey);
      configSet.add(plotRecords[i].configKey);
    }
    const dates = Array.from(dateSet).sort((a, b) => {
      if (a === UNKNOWN_DATE_LABEL) return 1;
      if (b === UNKNOWN_DATE_LABEL) return -1;
      return a.localeCompare(b);
    });
    const configs = Array.from(configSet).sort((a, b) => {
      if (a === UNKNOWN_CONFIG_LABEL) return 1;
      if (b === UNKNOWN_CONFIG_LABEL) return -1;
      return a.localeCompare(b, undefined, { numeric: true });
    });
    return { uniqueDates: dates, uniqueConfigs: configs };
  }, [plotRecords]);

  // Dynamic counts: Date counts reflect selected Configs; Config counts reflect selected Dates
  const { dateCounts, configCounts, configDatesMap } = useMemo(() => {
    const dCounts: Record<string, number> = {};
    const cCounts: Record<string, number> = {};
    const cDates: Record<string, Set<string>> = {};
    for (let i = 0; i < plotRecords.length; i++) {
      const rec = plotRecords[i];
      if (!hiddenConfigMap[rec.configKey]) {
        dCounts[rec.dateKey] = (dCounts[rec.dateKey] || 0) + 1;
      }
      if (!hiddenDateMap[rec.dateKey]) {
        cCounts[rec.configKey] = (cCounts[rec.configKey] || 0) + 1;
        if (!cDates[rec.configKey]) cDates[rec.configKey] = new Set<string>();
        cDates[rec.configKey].add(rec.dateKey);
      }
    }
    return { dateCounts: dCounts, configCounts: cCounts, configDatesMap: cDates };
  }, [plotRecords, hiddenDateMap, hiddenConfigMap]);

  // Color mapping per Date (same day = same color, never changes by Config)
  const dateColorMap = useMemo(() => {
    const map: Record<string, string> = {};
    uniqueDates.forEach((dateKey, idx) => {
      map[dateKey] = PALETTE[idx % PALETTE.length];
    });
    return map;
  }, [uniqueDates]);

  // Color mapping per Config (used only when 同Config平均 thick dashed lines are toggled on)
  const configColorMap = useMemo(() => {
    const map: Record<string, string> = {};
    uniqueConfigs.forEach((cfg, idx) => {
      map[cfg] = CONFIG_PALETTE[idx % CONFIG_PALETTE.length];
    });
    return map;
  }, [uniqueConfigs]);

  // Visible Dates & Visible Configs lists
  const visibleDates = useMemo(() => {
    return uniqueDates.filter((d) => !hiddenDateMap[d]);
  }, [uniqueDates, hiddenDateMap]);

  const visibleConfigs = useMemo(() => {
    return uniqueConfigs.filter((c) => !hiddenConfigMap[c]);
  }, [uniqueConfigs, hiddenConfigMap]);

  const visiblePlotRecords = useMemo(() => {
    return plotRecords.filter(
      (rec) => !hiddenDateMap[rec.dateKey] && !hiddenConfigMap[rec.configKey]
    );
  }, [plotRecords, hiddenDateMap, hiddenConfigMap]);

  const toggleDate = (dateKey: string) => {
    setHiddenDateMap((prev) => ({ ...prev, [dateKey]: !prev[dateKey] }));
  };

  const toggleAllDates = () => {
    if (visibleDates.length === uniqueDates.length) {
      const next: Record<string, boolean> = {};
      uniqueDates.forEach((d) => (next[d] = true));
      setHiddenDateMap(next);
    } else {
      setHiddenDateMap({});
    }
  };

  const toggleConfig = (configKey: string) => {
    setHiddenConfigMap((prev) => ({ ...prev, [configKey]: !prev[configKey] }));
  };

  const toggleAllConfigs = () => {
    if (visibleConfigs.length === uniqueConfigs.length) {
      const next: Record<string, boolean> = {};
      uniqueConfigs.forEach((c) => (next[c] = true));
      setHiddenConfigMap(next);
    } else {
      setHiddenConfigMap({});
    }
  };

  // Helper to compute Plot item data, daily averages & per-Config averages
  const computeGrrItems = (headers: string[], isRx: boolean): GrrItemData[] => {
    const result: GrrItemData[] = [];
    for (let hIdx = 0; hIdx < headers.length; hIdx++) {
      const header = headers[hIdx];
      const recordValues: Record<string, number | null> = {};
      const dateBuckets: Record<string, { sum: number; min: number; max: number; count: number }> = {};
      const configBuckets: Record<string, { sum: number; min: number; max: number; count: number }> = {};
      const visibleValidNums: number[] = [];
      let hasAnyValid = false;

      for (let rIdx = 0; rIdx < plotRecords.length; rIdx++) {
        const rec = plotRecords[rIdx];
        const val = getRowValue(rec.row, header, itemRules);
        if (val !== undefined && val !== "") {
          const strVal = String(val).trim().toUpperCase();
          if (strVal !== "PASS" && strVal !== "FAIL" && strVal !== "RE") {
            const num = parseFloat(strVal);
            if (!isNaN(num)) {
              hasAnyValid = true;
              recordValues[rec.id] = num;
              if (!hiddenConfigMap[rec.configKey]) {
                const bucket = dateBuckets[rec.dateKey];
                if (!bucket) {
                  dateBuckets[rec.dateKey] = { sum: num, min: num, max: num, count: 1 };
                } else {
                  bucket.sum += num;
                  if (num < bucket.min) bucket.min = num;
                  if (num > bucket.max) bucket.max = num;
                  bucket.count += 1;
                }
                if (!hiddenDateMap[rec.dateKey]) {
                  visibleValidNums.push(num);
                }
              }
              if (!hiddenDateMap[rec.dateKey]) {
                const cfgBucket = configBuckets[rec.configKey];
                if (!cfgBucket) {
                  configBuckets[rec.configKey] = { sum: num, min: num, max: num, count: 1 };
                } else {
                  cfgBucket.sum += num;
                  if (num < cfgBucket.min) cfgBucket.min = num;
                  if (num > cfgBucket.max) cfgBucket.max = num;
                  cfgBucket.count += 1;
                }
              }
              continue;
            }
          }
        }
        recordValues[rec.id] = null;
      }

      if (!hasAnyValid) continue;

      const dateStats: Record<string, DateStat | null> = {};
      for (let dIdx = 0; dIdx < uniqueDates.length; dIdx++) {
        const dKey = uniqueDates[dIdx];
        const bucket = dateBuckets[dKey];
        dateStats[dKey] = bucket
          ? {
              avg: bucket.sum / bucket.count,
              min: bucket.min,
              max: bucket.max,
              count: bucket.count,
            }
          : null;
      }

      const configStats: Record<string, DateStat | null> = {};
      for (let cIdx = 0; cIdx < uniqueConfigs.length; cIdx++) {
        const cKey = uniqueConfigs[cIdx];
        const cfgBucket = configBuckets[cKey];
        configStats[cKey] = cfgBucket
          ? {
              avg: cfgBucket.sum / cfgBucket.count,
              min: cfgBucket.min,
              max: cfgBucket.max,
              count: cfgBucket.count,
            }
          : null;
      }

      const exactInfo = getExactHeaderFreqMHz(header, isRx);
      const displayTitle =
        exactInfo.displayLabel || (isWifiTab ? formatWifiHeader(header) : formatLteHeader(header));
      const freq = exactInfo.freqMHz;

      let lsl = parseFloat(getRowValue(minRow, header, itemRules));
      let usl = parseFloat(getRowValue(maxRow, header, itemRules));
      if (!isNaN(lsl) && !isNaN(usl) && lsl > usl) {
        const t = lsl;
        lsl = usl;
        usl = t;
      }

      let avgVal: number | null = null;
      let minVal: number | null = null;
      let maxVal: number | null = null;
      if (visibleValidNums.length > 0) {
        let sum = 0;
        minVal = visibleValidNums[0];
        maxVal = visibleValidNums[0];
        for (let i = 0; i < visibleValidNums.length; i++) {
          const v = visibleValidNums[i];
          sum += v;
          if (v < minVal) minVal = v;
          if (v > maxVal) maxVal = v;
        }
        avgVal = sum / visibleValidNums.length;
      }

      result.push({
        header,
        displayTitle,
        freq,
        lsl: !isNaN(lsl) ? lsl : null,
        usl: !isNaN(usl) ? usl : null,
        recordValues,
        dateStats,
        configStats,
        avg: avgVal,
        min: minVal,
        max: maxVal,
      });
    }
    return result;
  };

  // Active items
  const itemDataList = useMemo(() => {
    if (candidateItemHeaders.length === 0 || plotRecords.length === 0) return [];
    return computeGrrItems(candidateItemHeaders, isRxCategory);
  }, [
    candidateItemHeaders,
    isRxCategory,
    minRow,
    maxRow,
    plotRecords,
    uniqueDates,
    uniqueConfigs,
    hiddenDateMap,
    hiddenConfigMap,
    itemRules,
    isWifiTab,
  ]);

  // Outliers across active view (separating visible outliers, date badges, and config badges)
  const { outliers, outlierDateSet, outlierConfigSet } = useMemo(() => {
    const visibleList: {
      recordId: string;
      sn: string;
      dateKey: string;
      configKey: string;
      header: string;
      displayTitle: string;
      val: number;
      lsl: number | null;
      usl: number | null;
      reason: string;
    }[] = [];
    const dateSet = new Set<string>();
    const configSet = new Set<string>();

    itemDataList.forEach((item) => {
      Object.entries(item.recordValues).forEach(([recId, rawVal]) => {
        const val = rawVal as number | null;
        if (val === null) return;
        const rec = recordById.get(recId);
        if (!rec) return;
        const isBelow = item.lsl !== null && val < item.lsl;
        const isAbove = item.usl !== null && val > item.usl;
        if (!isBelow && !isAbove) return;

        if (!hiddenConfigMap[rec.configKey]) {
          dateSet.add(rec.dateKey);
        }
        if (!hiddenDateMap[rec.dateKey]) {
          configSet.add(rec.configKey);
        }
        if (!hiddenDateMap[rec.dateKey] && !hiddenConfigMap[rec.configKey]) {
          visibleList.push({
            recordId: recId,
            sn: rec.sn,
            dateKey: rec.dateKey,
            configKey: rec.configKey,
            header: item.header,
            displayTitle: item.displayTitle,
            val,
            lsl: item.lsl,
            usl: item.usl,
            reason: isBelow
              ? `低於 Lower Limit (${item.lsl})`
              : `高於 Upper Limit (${item.usl})`,
          });
        }
      });
    });
    return { outliers: visibleList, outlierDateSet: dateSet, outlierConfigSet: configSet };
  }, [itemDataList, recordById, hiddenDateMap, hiddenConfigMap]);

  // Helper to compute Y-Axis Limits for any category
  const computeCategoryYScale = (
    items: GrrItemData[],
    scaleConfig?: { yMin?: string; yMax?: string; yStep?: string }
  ) => {
    let minFound = Infinity;
    let maxFound = -Infinity;

    items.forEach((item) => {
      if (item.lsl !== null) {
        minFound = Math.min(minFound, item.lsl);
        maxFound = Math.max(maxFound, item.lsl);
      }
      if (item.usl !== null) {
        minFound = Math.min(minFound, item.usl);
        maxFound = Math.max(maxFound, item.usl);
      }
      if (showRawLines) {
        Object.entries(item.recordValues).forEach(([recId, rawVal]) => {
          const val = rawVal as number | null;
          if (val === null) return;
          const rec = recordById.get(recId);
          if (rec && !hiddenDateMap[rec.dateKey] && !hiddenConfigMap[rec.configKey]) {
            minFound = Math.min(minFound, val);
            maxFound = Math.max(maxFound, val);
          }
        });
      }
      if (showDailyAvgLines) {
        Object.entries(item.dateStats).forEach(([dateKey, stat]) => {
          if (stat && !hiddenDateMap[dateKey]) {
            minFound = Math.min(minFound, stat.avg);
            maxFound = Math.max(maxFound, stat.avg);
          }
        });
      }
      if (showConfigAvgLines) {
        Object.entries(item.configStats).forEach(([cfgKey, stat]) => {
          if (stat && !hiddenConfigMap[cfgKey]) {
            minFound = Math.min(minFound, stat.avg);
            maxFound = Math.max(maxFound, stat.avg);
          }
        });
      }
    });

    if (minFound === Infinity || maxFound === -Infinity) {
      minFound = 0;
      maxFound = 30;
    }

    let min = minFound;
    let max = maxFound;

    const customMin = scaleConfig?.yMin !== undefined && scaleConfig.yMin.trim() !== ""
      ? parseFloat(scaleConfig.yMin)
      : NaN;
    const customMax = scaleConfig?.yMax !== undefined && scaleConfig.yMax.trim() !== ""
      ? parseFloat(scaleConfig.yMax)
      : NaN;
    const customStepRaw = scaleConfig?.yStep !== undefined && scaleConfig.yStep.trim() !== ""
      ? parseFloat(scaleConfig.yStep)
      : NaN;
    const customStep = !isNaN(customStepRaw) && customStepRaw > 0 ? customStepRaw : NaN;

    if (!isNaN(customMin)) min = customMin;
    if (!isNaN(customMax)) max = customMax;

    if (isNaN(customMin) || isNaN(customMax)) {
      const span = Math.max(Math.abs(max - min), 1);
      const pad = span * 0.12 || 2;
      if (isNaN(customMin)) min = Math.floor(min - pad);
      if (isNaN(customMax)) max = Math.ceil(max + pad);
    }

    // Prevent inverted or zero-span axis while typing or when custom bounds cross
    if (min >= max) {
      if (!isNaN(customMin) && isNaN(customMax)) {
        max = min + (!isNaN(customStep) ? customStep * 4 : 5);
      } else if (isNaN(customMin) && !isNaN(customMax)) {
        min = max - (!isNaN(customStep) ? customStep * 4 : 5);
      } else {
        max = min + (!isNaN(customStep) ? customStep : 1);
      }
    }

    // Snap auto bounds cleanly to customStep multiples when Min/Max are left Auto
    if (!isNaN(customStep)) {
      if (isNaN(customMin)) {
        min = Math.floor(min / customStep) * customStep;
      }
      if (isNaN(customMax)) {
        max = Math.ceil(max / customStep) * customStep;
      }
    }

    const tickCount = 7;
    const ticks: number[] = [];

    if (!isNaN(customStep)) {
      const span = max - min;
      const maxTicks = 45;
      const safeStep = span / customStep > maxTicks ? span / maxTicks : customStep;
      for (let i = 0; i <= maxTicks; i++) {
        const v = min + i * safeStep;
        if (v > max + safeStep * 0.001) break;
        ticks.push(Math.round(v * 1e6) / 1e6);
      }
      if (ticks.length === 0) {
        ticks.push(min, max);
      }
    } else {
      const step = (max - min) / (tickCount - 1);
      for (let i = 0; i < tickCount; i++) {
        ticks.push(min + i * step);
      }
    }

    return { yMin: min, yMax: max, yTicks: ticks };
  };

  // Compute active Y-scale
  const { yMin, yMax, yTicks } = useMemo(() => {
    return computeCategoryYScale(itemDataList, currentYScale);
  }, [
    itemDataList,
    hiddenDateMap,
    hiddenConfigMap,
    showRawLines,
    showDailyAvgLines,
    showConfigAvgLines,
    currentYScale,
    recordById,
  ]);

  // Calculate data for all categories ONLY when "一鍵匯出所有 PPT" is triggered
  const validGrrCategoriesForExport = useMemo(() => {
    if (!isExportingPpt || exportMode !== "all") return [];
    return categories
      .map((cat) => {
        const isRx =
          cat.label.toLowerCase().includes("rx") ||
          cat.label.toLowerCase().includes("sens") ||
          cat.label.toLowerCase().includes("rssi") ||
          cat.label.toLowerCase().includes("per");
        const rawHeaders = getHeadersForTab(cat.tabKey).filter(
          (h) => h && !IGNORED_KEYS.includes(h) && !checkIsMeta(h)
        );
        const sortedHeaders = sortByFreqState
          ? isWifiTab
            ? sortWifiHeadersByFrequency(rawHeaders)
            : sortLteHeadersByFrequency(rawHeaders, isRx)
          : rawHeaders;
        if (sortedHeaders.length === 0) return null;
        const items = computeGrrItems(sortedHeaders, isRx);
        if (items.length === 0) return null;
        const scale = computeCategoryYScale(items, yScaleMap[cat.id]);
        return {
          cat,
          isRx,
          items,
          ...scale,
        };
      })
      .filter((c): c is NonNullable<typeof c> => c !== null);
  }, [
    isExportingPpt,
    exportMode,
    categories,
    plotRecords,
    uniqueDates,
    uniqueConfigs,
    recordById,
    minRow,
    maxRow,
    itemRules,
    sortByFreqState,
    isWifiTab,
    hiddenDateMap,
    hiddenConfigMap,
    showRawLines,
    showDailyAvgLines,
    showConfigAvgLines,
    yScaleMap,
    getHeadersForTab,
    isMetaHeader,
  ]);

  // Layout dimensions for SVG chart
  const chartHeight = 480;
  const marginTop = 30;
  const marginBottom = 140; // space for rotated 45deg x-axis labels
  const marginLeft = 65;
  const marginRight = 40;
  const plotWidth = 1120;
  const plotHeight = chartHeight - marginTop - marginBottom;

  // Precompute visible raw polyline strings & lookup maps for the active interactive chart
  const activeRawLineGeometry = useMemo(() => {
    const empty = {
      lines: [] as StaticRawLineItem[],
      byId: new Map<string, StaticRawLineItem>(),
      byDate: new Map<string, StaticRawLineItem[]>(),
      byConfig: new Map<string, StaticRawLineItem[]>(),
    };
    if (!showRawLines || itemDataList.length === 0 || plotRecords.length === 0) return empty;

    const itemCount = itemDataList.length;
    const xStep = itemCount > 1 ? plotWidth / (itemCount - 1) : 0;
    const xCoords = new Array<number>(itemCount);
    for (let i = 0; i < itemCount; i++) {
      xCoords[i] = itemCount <= 1 ? marginLeft + plotWidth / 2 : marginLeft + i * xStep;
    }
    const ySpan = yMax - yMin;
    const getY = (val: number) =>
      ySpan === 0 ? marginTop + plotHeight / 2 : marginTop + plotHeight - ((val - yMin) / ySpan) * plotHeight;

    const lines: StaticRawLineItem[] = [];
    const byId = new Map<string, StaticRawLineItem>();
    const byDate = new Map<string, StaticRawLineItem[]>();
    const byConfig = new Map<string, StaticRawLineItem[]>();

    for (let rIdx = 0; rIdx < plotRecords.length; rIdx++) {
      const rec = plotRecords[rIdx];
      if (hiddenDateMap[rec.dateKey] || hiddenConfigMap[rec.configKey]) continue;

      const pts: string[] = [];
      for (let idx = 0; idx < itemCount; idx++) {
        const val = itemDataList[idx].recordValues[rec.id];
        if (val !== undefined && val !== null) {
          pts.push(`${xCoords[idx].toFixed(1)},${getY(val).toFixed(1)}`);
        }
      }
      if (pts.length === 0) continue;

      const entry: StaticRawLineItem = {
        id: rec.id,
        dateKey: rec.dateKey,
        configKey: rec.configKey,
        color: dateColorMap[rec.dateKey],
        points: pts.join(" "),
      };
      lines.push(entry);
      byId.set(rec.id, entry);

      let dateArr = byDate.get(rec.dateKey);
      if (!dateArr) {
        dateArr = [];
        byDate.set(rec.dateKey, dateArr);
      }
      dateArr.push(entry);

      let cfgArr = byConfig.get(rec.configKey);
      if (!cfgArr) {
        cfgArr = [];
        byConfig.set(rec.configKey, cfgArr);
      }
      cfgArr.push(entry);
    }

    return { lines, byId, byDate, byConfig };
  }, [
    showRawLines,
    itemDataList,
    plotRecords,
    hiddenDateMap,
    hiddenConfigMap,
    dateColorMap,
    yMin,
    yMax,
    marginLeft,
    marginTop,
    plotWidth,
    plotHeight,
  ]);

  const handleCancelExport = () => {
    if (abortControllerRef.current) {
      abortControllerRef.current.abort();
    }
    setIsExportingPpt(false);
  };

  // Export ALL sub-tabs as requested by user ("一鍵匯出所有 PPT")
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
      await new Promise((r) => setTimeout(r, 60));
      await exportChartsToPpt(title, "#grr-ppt-export-container", {
        skipDividers: true,
        reportSubtitle: `${title} 分析報告 (全子分頁)`,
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
    if (dataOnly.length === 0 || itemDataList.length === 0) {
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
      await exportChartsToPpt(title, "#grr-current-chart-card", {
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

  // Reusable SVG renderer for GRR chart
  const renderSvgGrrChart = (
    items: GrrItemData[],
    yMinVal: number,
    yMaxVal: number,
    ticks: number[],
    isRx: boolean,
    isExport: boolean = false
  ) => {
    if (items.length === 0) {
      return (
        <div className="h-72 flex flex-col items-center justify-center text-gray-400">
          <p className="text-sm font-semibold">當前類別未包含有效數值欄位</p>
          <p className="text-xs text-gray-400 mt-1">請切換子分頁或匯入更多 RF 測試數據</p>
        </div>
      );
    }

    const getItemX = (idx: number) => {
      if (items.length <= 1) return marginLeft + plotWidth / 2;
      const step = plotWidth / (items.length - 1);
      return marginLeft + idx * step;
    };

    const getYPos = (val: number) => {
      if (yMaxVal === yMinVal) return marginTop + plotHeight / 2;
      const norm = (val - yMinVal) / (yMaxVal - yMinVal);
      return marginTop + plotHeight - norm * plotHeight;
    };

    const freqs = items.map((i) => i.freq).filter((f) => f > 0);
    const freqRange = freqs.length > 0 ? ` (Frequency Low -> High ${Math.min(...freqs)}–${Math.max(...freqs)} MHz)` : "";

    const svgWidth = marginLeft + plotWidth + marginRight;
    const clipId = `grr-plot-clip-${isExport ? "exp" : "main"}`;

    return (
      <div className="relative min-w-[900px] flex flex-col items-center">
        <svg
          width="100%"
          viewBox={`0 0 ${svgWidth} ${chartHeight}`}
          className="overflow-visible font-sans"
          onMouseLeave={
            !isExport
              ? () => {
                  setHoveredRawPoint(null);
                  setHoveredAvgPoint(null);
                  setHoveredFailPoint(null);
                }
              : undefined
          }
        >
          <defs>
            <clipPath id={clipId}>
              <rect
                x={marginLeft - 6}
                y={marginTop - 6}
                width={plotWidth + 12}
                height={plotHeight + 12}
              />
            </clipPath>
          </defs>

          {/* Background Grid Lines */}
          {ticks.map((tick, idx) => {
            const y = getYPos(tick);
            return (
              <g key={idx}>
                <line
                  x1={marginLeft}
                  y1={y}
                  x2={marginLeft + plotWidth}
                  y2={y}
                  stroke="#f1f5f9"
                  strokeWidth="1.5"
                />
                <text
                  x={marginLeft - 10}
                  y={y + 4}
                  textAnchor="end"
                  className="text-[11px] fill-gray-500 font-medium"
                >
                  {tick.toFixed(2)}
                </text>
              </g>
            );
          })}

          {/* Y-Axis Label */}
          <text
            x={-(marginTop + plotHeight / 2)}
            y={18}
            transform="rotate(-90)"
            textAnchor="middle"
            className="text-xs fill-gray-600 font-bold"
          >
            {isRx ? "Rx Sensitivity (dBm)" : "Tx Power (dBm)"} / Measured Value
          </text>

          {/* X-Axis Main Baseline Line */}
          <line
            x1={marginLeft}
            y1={marginTop + plotHeight}
            x2={marginLeft + plotWidth}
            y2={marginTop + plotHeight}
            stroke="#cbd5e1"
            strokeWidth="2"
          />

          {/* X-Axis Ticks & Rotated Text Labels */}
          {items.map((item, idx) => {
            const x = getItemX(idx);
            const isHovered = !isExport && hoveredItemIdx === idx;

            return (
              <g
                key={idx}
                className={!isExport ? "cursor-pointer" : undefined}
                onMouseEnter={!isExport ? () => setHoveredItemIdx(idx) : undefined}
              >
                {/* Vertical Grid Line on Hover */}
                {isHovered && (
                  <line
                    x1={x}
                    y1={marginTop}
                    x2={x}
                    y2={marginTop + plotHeight}
                    stroke="#3b82f6"
                    strokeWidth="1.5"
                    strokeDasharray="3 3"
                  />
                )}
                {/* Tick Mark */}
                <line
                  x1={x}
                  y1={marginTop + plotHeight}
                  x2={x}
                  y2={marginTop + plotHeight + 6}
                  stroke="#64748b"
                  strokeWidth="1.5"
                />
                {/* Rotated Item Label */}
                <text
                  x={x}
                  y={marginTop + plotHeight + 16}
                  transform={`rotate(-45 ${x} ${marginTop + plotHeight + 16})`}
                  textAnchor="end"
                  className={`text-[10px] font-mono transition-colors ${
                    isHovered ? "fill-blue-700 font-bold text-[11px]" : "fill-gray-700 font-medium"
                  }`}
                >
                  {item.displayTitle}
                </text>
              </g>
            );
          })}

          {/* Clipped Plot Area (keeps zoomed Y-axis lines/dots inside chart bounds) */}
          <g clipPath={`url(#${clipId})`}>
          {/* Lower_Limit (Red Dashed Connected Line) */}
          {(() => {
            const points: string[] = [];
            items.forEach((item, idx) => {
              if (item.lsl !== null) {
                const x = getItemX(idx);
                const y = getYPos(item.lsl);
                points.push(`${x},${y}`);
              }
            });
            if (points.length === 0) return null;
            return (
              <polyline
                points={points.join(" ")}
                fill="none"
                stroke="#ef4444"
                strokeWidth="2"
                strokeDasharray="5 5"
              />
            );
          })()}

          {/* Upper_Limit (Red Dashed Connected Line) */}
          {(() => {
            const points: string[] = [];
            items.forEach((item, idx) => {
              if (item.usl !== null) {
                const x = getItemX(idx);
                const y = getYPos(item.usl);
                points.push(`${x},${y}`);
              }
            });
            if (points.length === 0) return null;
            return (
              <polyline
                points={points.join(" ")}
                fill="none"
                stroke="#ef4444"
                strokeWidth="2"
                strokeDasharray="5 5"
              />
            );
          })()}

          {/* Layer 1: Individual Test Data Lines (Colored by Date, thin translucent lines, interactive hover) */}
          {showRawLines && (() => {
            const baseOpacity = showDailyAvgLines || showConfigAvgLines ? 0.32 : 0.78;
            const baseStrokeWidth = showDailyAvgLines || showConfigAvgLines ? 1.25 : 1.8;

            // Static PPT export branch (may render non-active categories)
            if (isExport) {
              return (
                <g>
                  {plotRecords.map((rec) => {
                    if (hiddenDateMap[rec.dateKey] || hiddenConfigMap[rec.configKey]) return null;
                    const color = dateColorMap[rec.dateKey];
                    const pts: string[] = [];
                    for (let idx = 0; idx < items.length; idx++) {
                      const val = items[idx].recordValues[rec.id];
                      if (val !== undefined && val !== null) {
                        pts.push(`${getItemX(idx).toFixed(1)},${getYPos(val).toFixed(1)}`);
                      }
                    }
                    if (pts.length === 0) return null;
                    return (
                      <polyline
                        key={rec.id}
                        points={pts.join(" ")}
                        fill="none"
                        stroke={color}
                        strokeWidth={baseStrokeWidth}
                        strokeOpacity={baseOpacity}
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    );
                  })}
                </g>
              );
            }

            // Interactive main chart: O(1) X-column snap + nearest-Y lookup on a single hit rect
            const handleRawLinesHover = (e: React.MouseEvent<SVGGElement>) => {
              const svgEl = e.currentTarget.ownerSVGElement;
              if (!svgEl || items.length === 0 || activeRawLineGeometry.lines.length === 0) return;
              const rect = svgEl.getBoundingClientRect();
              if (rect.width <= 0 || rect.height <= 0) return;

              const mouseSvgX = ((e.clientX - rect.left) / rect.width) * svgWidth;
              const mouseSvgY = ((e.clientY - rect.top) / rect.height) * chartHeight;

              const closestIdx =
                items.length <= 1
                  ? 0
                  : Math.max(
                      0,
                      Math.min(
                        items.length - 1,
                        Math.round((mouseSvgX - marginLeft) / (plotWidth / (items.length - 1)))
                      )
                    );

              const targetItem = items[closestIdx];
              let bestRecId: string | null = null;
              let bestY = 0;
              let minYDist = Infinity;

              const visibleLines = activeRawLineGeometry.lines;
              for (let i = 0; i < visibleLines.length; i++) {
                const line = visibleLines[i];
                const val = targetItem.recordValues[line.id];
                if (val === undefined || val === null) continue;
                const yPos = getYPos(val);
                if (yPos < marginTop - 10 || yPos > marginTop + plotHeight + 10) continue;
                const dy = Math.abs(yPos - mouseSvgY);
                if (dy < minYDist) {
                  minYDist = dy;
                  bestRecId = line.id;
                  bestY = yPos;
                }
              }

              if (!bestRecId || minYDist > 26) {
                setHoveredRawPoint((prev) => (prev === null ? prev : null));
                return;
              }

              const nextSvgX = getItemX(closestIdx);
              setHoveredItemIdx((prev) => (prev === closestIdx ? prev : closestIdx));
              setHoveredAvgPoint((prev) => (prev === null ? prev : null));
              setHoveredFailPoint((prev) => (prev === null ? prev : null));
              setHoveredRawPoint((prev) =>
                prev &&
                prev.recordId === bestRecId &&
                prev.itemIdx === closestIdx &&
                Math.abs(prev.svgY - bestY) < 0.2
                  ? prev
                  : {
                      recordId: bestRecId,
                      itemIdx: closestIdx,
                      svgX: nextSvgX,
                      svgY: bestY,
                      svgWidth,
                      svgHeight: chartHeight,
                    }
              );
            };

            const hasAnyHighlight = Boolean(
              hoveredFailPoint || hoveredRawPoint || hoveredDate !== null || hoveredConfig !== null
            );
            const activeHoveredRawRec = hoveredRawPoint
              ? recordById.get(hoveredRawPoint.recordId) || null
              : null;
            const activeHoveredRawLine = hoveredRawPoint
              ? activeRawLineGeometry.byId.get(hoveredRawPoint.recordId) || null
              : null;

            return (
              <g
                className="cursor-pointer"
                onMouseEnter={handleRawLinesHover}
                onMouseMove={handleRawLinesHover}
                onMouseLeave={() => setHoveredRawPoint((prev) => (prev === null ? prev : null))}
              >
                {/* Single transparent hit surface replacing thousands of invisible hit polylines */}
                <rect
                  x={marginLeft}
                  y={marginTop}
                  width={plotWidth}
                  height={plotHeight}
                  fill="transparent"
                />

                {/* Memoized static raw lines (zero re-render while scrubbing across records) */}
                <StaticRawLinesLayer
                  lines={activeRawLineGeometry.lines}
                  baseOpacity={baseOpacity}
                  baseStrokeWidth={baseStrokeWidth}
                  dimmed={hasAnyHighlight}
                />

                {/* Lightweight overlay rendering ONLY the actively highlighted line(s) */}
                {hasAnyHighlight && (
                  <g pointerEvents="none">
                    {hoveredFailPoint ? (
                      Array.from(hoveredFailPoint.recordIds).map((recId) => {
                        const line = activeRawLineGeometry.byId.get(recId);
                        if (!line) return null;
                        return (
                          <polyline
                            key={`hl-fail-${recId}`}
                            points={line.points}
                            fill="none"
                            stroke="#dc2626"
                            strokeWidth={2.6}
                            strokeOpacity={0.95}
                            strokeLinecap="round"
                            strokeLinejoin="round"
                          />
                        );
                      })
                    ) : hoveredRawPoint && activeHoveredRawLine ? (
                      <polyline
                        points={activeHoveredRawLine.points}
                        fill="none"
                        stroke={activeHoveredRawLine.color}
                        strokeWidth={2.6}
                        strokeOpacity={0.98}
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    ) : hoveredConfig !== null ? (
                      (activeRawLineGeometry.byConfig.get(hoveredConfig) || []).map((line) => (
                        <polyline
                          key={`hl-cfg-${line.id}`}
                          points={line.points}
                          fill="none"
                          stroke={line.color}
                          strokeWidth={2.1}
                          strokeOpacity={0.85}
                          strokeLinecap="round"
                          strokeLinejoin="round"
                        />
                      ))
                    ) : hoveredDate !== null ? (
                      (activeRawLineGeometry.byDate.get(hoveredDate) || []).map((line) => (
                        <polyline
                          key={`hl-date-${line.id}`}
                          points={line.points}
                          fill="none"
                          stroke={line.color}
                          strokeWidth={1.8}
                          strokeOpacity={0.55}
                          strokeLinecap="round"
                          strokeLinejoin="round"
                        />
                      ))
                    ) : null}
                  </g>
                )}

                {/* Highlighted marker dot for the actively hovered single record point */}
                {hoveredRawPoint && activeHoveredRawRec && (
                  <g pointerEvents="none">
                    <circle
                      cx={hoveredRawPoint.svgX}
                      cy={hoveredRawPoint.svgY}
                      r={9}
                      fill={dateColorMap[activeHoveredRawRec.dateKey]}
                      fillOpacity={0.22}
                      stroke={dateColorMap[activeHoveredRawRec.dateKey]}
                      strokeWidth="1.5"
                    />
                    <circle
                      cx={hoveredRawPoint.svgX}
                      cy={hoveredRawPoint.svgY}
                      r={4.8}
                      fill={dateColorMap[activeHoveredRawRec.dateKey]}
                      stroke="#ffffff"
                      strokeWidth="1.8"
                    />
                  </g>
                )}
              </g>
            );
          })()}

          {/* Layer 2: Daily Average Thick Lines (Same color as the Date, rendered prominently on top) */}
          {showDailyAvgLines &&
            uniqueDates.map((dateKey) => {
              if (hiddenDateMap[dateKey]) return null;
              const color = dateColorMap[dateKey];
              const isDateHovered = !isExport && hoveredDate === dateKey;
              const hoveredConfigHasDate =
                hoveredConfig !== null && Boolean(configDatesMap[hoveredConfig]?.has(dateKey));
              const isOtherDateHovered =
                !isExport &&
                ((hoveredDate !== null && hoveredDate !== dateKey) ||
                  (hoveredFailPoint !== null && !hoveredFailPoint.dateKeys.has(dateKey)) ||
                  (hoveredConfig !== null && !hoveredConfigHasDate));
              const avgPoints: { x: number; y: number; val: number; idx: number; stat: DateStat }[] = [];

              items.forEach((item, idx) => {
                const stat = item.dateStats[dateKey];
                if (stat !== undefined && stat !== null) {
                  const x = getItemX(idx);
                  const y = getYPos(stat.avg);
                  avgPoints.push({ x, y, val: stat.avg, idx, stat });
                }
              });

              if (avgPoints.length === 0) return null;

              const polylinePoints = avgPoints.map((p) => `${p.x},${p.y}`).join(" ");

              const handleDateLineHover = (e: React.MouseEvent<SVGGElement>) => {
                const svgEl = e.currentTarget.ownerSVGElement;
                if (!svgEl) return;
                const rect = svgEl.getBoundingClientRect();
                if (rect.width <= 0) return;
                const mouseSvgX = ((e.clientX - rect.left) / rect.width) * svgWidth;
                let closest = avgPoints[0];
                let minDist = Math.abs(closest.x - mouseSvgX);
                for (let i = 1; i < avgPoints.length; i++) {
                  const dist = Math.abs(avgPoints[i].x - mouseSvgX);
                  if (dist < minDist) {
                    minDist = dist;
                    closest = avgPoints[i];
                  }
                }
                const targetItem = items[closest.idx];
                setHoveredDate(dateKey);
                setHoveredItemIdx(closest.idx);
                setHoveredRawPoint(null);
                setHoveredAvgPoint({
                  type: "date",
                  label: dateKey,
                  color,
                  itemIdx: closest.idx,
                  displayTitle: targetItem.displayTitle,
                  mean: closest.stat.avg,
                  min: closest.stat.min,
                  max: closest.stat.max,
                  count: closest.stat.count,
                  lsl: targetItem.lsl,
                  usl: targetItem.usl,
                  svgX: closest.x,
                  svgY: closest.y,
                  svgWidth,
                  svgHeight: chartHeight,
                });
              };

              return (
                <g
                  key={`avg_${dateKey}`}
                  className={!isExport ? "transition-opacity duration-150 cursor-pointer" : undefined}
                  opacity={
                    isOtherDateHovered
                      ? 0.15
                      : !isExport && hoveredConfig !== null && showRawLines
                      ? 0.45
                      : 1
                  }
                  onMouseEnter={!isExport ? handleDateLineHover : undefined}
                  onMouseMove={!isExport ? handleDateLineHover : undefined}
                  onMouseLeave={
                    !isExport
                      ? () => {
                          setHoveredDate(null);
                          setHoveredAvgPoint(null);
                        }
                      : undefined
                  }
                >
                  {/* Generous transparent hit area for smooth line hovering */}
                  {!isExport && (
                    <polyline
                      points={polylinePoints}
                      fill="none"
                      stroke="transparent"
                      strokeWidth={14}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                    />
                  )}
                  {/* Subtle white casing so the thick daily average pops clearly above same-color thin lines */}
                  <polyline
                    points={polylinePoints}
                    fill="none"
                    stroke="#ffffff"
                    strokeWidth={isDateHovered ? 8.5 : 7}
                    strokeOpacity={0.85}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                  {/* Thick Daily Average Line */}
                  <polyline
                    points={polylinePoints}
                    fill="none"
                    stroke={color}
                    strokeWidth={isDateHovered ? 5.5 : 4.2}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                  {/* Highlight vertex markers when date is hovered or at the hovered X-axis item */}
                  {avgPoints.map((p, i) => {
                    const isItemHovered = !isExport && hoveredItemIdx === p.idx;
                    const isSnappedPoint =
                      !isExport &&
                      hoveredAvgPoint?.type === "date" &&
                      hoveredAvgPoint.label === dateKey &&
                      hoveredAvgPoint.itemIdx === p.idx;
                    if (!isDateHovered && !isItemHovered && avgPoints.length > 1) return null;
                    return (
                      <g key={i}>
                        {isSnappedPoint && (
                          <circle
                            cx={p.x}
                            cy={p.y}
                            r={9.5}
                            fill={color}
                            fillOpacity={0.22}
                            stroke={color}
                            strokeWidth="1.5"
                          />
                        )}
                        <circle
                          cx={p.x}
                          cy={p.y}
                          r={isSnappedPoint ? 6 : isItemHovered ? 5 : 4}
                          fill={color}
                          stroke="#ffffff"
                          strokeWidth="2"
                        />
                      </g>
                    );
                  })}
                </g>
              );
            })}

          {/* Layer 2B: Config Average Thick Solid Lines */}
          {showConfigAvgLines &&
            uniqueConfigs.map((cfg) => {
              if (hiddenConfigMap[cfg]) return null;
              const color = configColorMap[cfg];
              const isConfigHovered = !isExport && hoveredConfig === cfg;
              const dateHoveredMatchesConfig =
                hoveredDate !== null && Boolean(configDatesMap[cfg]?.has(hoveredDate));
              const isDimmed =
                !isExport &&
                ((hoveredConfig !== null && hoveredConfig !== cfg) ||
                  (hoveredDate !== null && !dateHoveredMatchesConfig) ||
                  hoveredFailPoint !== null);
              const avgPoints: { x: number; y: number; val: number; idx: number; stat: DateStat }[] = [];

              items.forEach((item, idx) => {
                const stat = item.configStats[cfg];
                if (stat !== undefined && stat !== null) {
                  const x = getItemX(idx);
                  const y = getYPos(stat.avg);
                  avgPoints.push({ x, y, val: stat.avg, idx, stat });
                }
              });

              if (avgPoints.length === 0) return null;

              const polylinePoints = avgPoints.map((p) => `${p.x},${p.y}`).join(" ");

              const handleConfigLineHover = (e: React.MouseEvent<SVGGElement>) => {
                const svgEl = e.currentTarget.ownerSVGElement;
                if (!svgEl) return;
                const rect = svgEl.getBoundingClientRect();
                if (rect.width <= 0) return;
                const mouseSvgX = ((e.clientX - rect.left) / rect.width) * svgWidth;
                let closest = avgPoints[0];
                let minDist = Math.abs(closest.x - mouseSvgX);
                for (let i = 1; i < avgPoints.length; i++) {
                  const dist = Math.abs(avgPoints[i].x - mouseSvgX);
                  if (dist < minDist) {
                    minDist = dist;
                    closest = avgPoints[i];
                  }
                }
                const targetItem = items[closest.idx];
                setHoveredConfig(cfg);
                setHoveredItemIdx(closest.idx);
                setHoveredRawPoint(null);
                setHoveredAvgPoint({
                  type: "config",
                  label: cfg,
                  color,
                  itemIdx: closest.idx,
                  displayTitle: targetItem.displayTitle,
                  mean: closest.stat.avg,
                  min: closest.stat.min,
                  max: closest.stat.max,
                  count: closest.stat.count,
                  lsl: targetItem.lsl,
                  usl: targetItem.usl,
                  svgX: closest.x,
                  svgY: closest.y,
                  svgWidth,
                  svgHeight: chartHeight,
                });
              };

              return (
                <g
                  key={`cfg_avg_${cfg}`}
                  className={!isExport ? "transition-opacity duration-150 cursor-pointer" : undefined}
                  opacity={isDimmed ? 0.16 : 1}
                  onMouseEnter={!isExport ? handleConfigLineHover : undefined}
                  onMouseMove={!isExport ? handleConfigLineHover : undefined}
                  onMouseLeave={
                    !isExport
                      ? () => {
                          setHoveredConfig(null);
                          setHoveredAvgPoint(null);
                        }
                      : undefined
                  }
                >
                  {/* Generous transparent hit area for smooth line hovering */}
                  {!isExport && (
                    <polyline
                      points={polylinePoints}
                      fill="none"
                      stroke="transparent"
                      strokeWidth={14}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                    />
                  )}
                  {/* White casing for legibility over date lines */}
                  <polyline
                    points={polylinePoints}
                    fill="none"
                    stroke="#ffffff"
                    strokeWidth={isConfigHovered ? 8.5 : 7}
                    strokeOpacity={0.85}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                  {/* Thick Solid Config Average Line */}
                  <polyline
                    points={polylinePoints}
                    fill="none"
                    stroke={color}
                    strokeWidth={isConfigHovered ? 5.5 : 4.2}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                  {/* Square vertex markers on hover or single point */}
                  {avgPoints.map((p, i) => {
                    const isItemHovered = !isExport && hoveredItemIdx === p.idx;
                    const isSnappedPoint =
                      !isExport &&
                      hoveredAvgPoint?.type === "config" &&
                      hoveredAvgPoint.label === cfg &&
                      hoveredAvgPoint.itemIdx === p.idx;
                    if (!isConfigHovered && !isItemHovered && avgPoints.length > 1) return null;
                    const size = isSnappedPoint ? 11 : isItemHovered ? 9 : 7.5;
                    return (
                      <g key={i}>
                        {isSnappedPoint && (
                          <circle
                            cx={p.x}
                            cy={p.y}
                            r={10}
                            fill={color}
                            fillOpacity={0.22}
                            stroke={color}
                            strokeWidth="1.5"
                          />
                        )}
                        <rect
                          x={p.x - size / 2}
                          y={p.y - size / 2}
                          width={size}
                          height={size}
                          rx="1.5"
                          fill={color}
                          stroke="#ffffff"
                          strokeWidth="1.8"
                        />
                      </g>
                    );
                  })}
                </g>
              );
            })}

          {/* Layer 3: Individual Per-Line FAIL (Out-of-Spec) Markers on top of all lines (no clustering) */}
          {showRawLines && items.map((item, idx) => {
            const x = getItemX(idx);
            const rawFails: {
              pointKey: string;
              recordId: string;
              sn: string;
              dateKey: string;
              timeRaw: string;
              station: string;
              config: string;
              box: string;
              val: number;
              y: number;
              reason: string;
              diffText: string;
              color: string;
            }[] = [];

            for (let rIdx = 0; rIdx < plotRecords.length; rIdx++) {
              const rec = plotRecords[rIdx];
              if (hiddenDateMap[rec.dateKey] || hiddenConfigMap[rec.configKey]) continue;
              const val = item.recordValues[rec.id];
              if (val === undefined || val === null) continue;
              const isBelow = item.lsl !== null && val < item.lsl;
              const isAbove = item.usl !== null && val > item.usl;
              if (!isBelow && !isAbove) continue;

              const y = getYPos(val);
              const reason = isBelow
                ? `低於 Lower Limit (${item.lsl})`
                : `高於 Upper Limit (${item.usl})`;
              const diff = isBelow
                ? val - (item.lsl as number)
                : val - (item.usl as number);
              const diffText = `${diff >= 0 ? "+" : ""}${diff.toFixed(2)}`;
              rawFails.push({
                pointKey: `${idx}_${rec.id}`,
                recordId: rec.id,
                sn: rec.sn,
                dateKey: rec.dateKey,
                timeRaw: rec.timeRaw,
                station: findFieldVal(rec.row, ["Station", "Station_ID", "Chamber"]),
                config: findFieldVal(rec.row, ["Config"]),
                box: findFieldVal(rec.row, ["BOX", "Box"]),
                val,
                y,
                reason,
                diffText,
                color: dateColorMap[rec.dateKey],
              });
            }

            if (rawFails.length === 0) return null;

            // Sort consistently by SVG y, date, SN (stable DOM order prevents hover flicker)
            rawFails.sort((a, b) => a.y - b.y || a.dateKey.localeCompare(b.dateKey) || a.sn.localeCompare(b.sn));

            const selectClosestFailPoint = (
              e: React.MouseEvent<SVGGElement>,
              fallbackPt: (typeof rawFails)[number]
            ) => {
              let targetPt = fallbackPt;
              const svgEl = e.currentTarget.ownerSVGElement;
              if (svgEl) {
                const rect = svgEl.getBoundingClientRect();
                if (rect.height > 0) {
                  const mouseSvgY = ((e.clientY - rect.top) / rect.height) * chartHeight;
                  let minDist = Math.abs(rawFails[0].y - mouseSvgY);
                  let closest = rawFails[0];
                  for (let i = 1; i < rawFails.length; i++) {
                    const dist = Math.abs(rawFails[i].y - mouseSvgY);
                    if (dist < minDist) {
                      minDist = dist;
                      closest = rawFails[i];
                    }
                  }
                  targetPt = closest;
                }
              }

              // Include co-located points only if literally overlapping at the exact same pixel (< 0.8px)
              const exactMatches = rawFails.filter((p) => Math.abs(p.y - targetPt.y) < 0.8);
              const matchedEntries = exactMatches.length > 0 ? exactMatches : [targetPt];
              setHoveredItemIdx(idx);
              setHoveredAvgPoint(null);
              setHoveredRawPoint(null);
              setHoveredFailPoint({
                pointKey: targetPt.pointKey,
                itemIdx: idx,
                displayTitle: item.displayTitle,
                lsl: item.lsl,
                usl: item.usl,
                entries: matchedEntries,
                recordIds: new Set(matchedEntries.map((m) => m.recordId)),
                dateKeys: new Set(matchedEntries.map((m) => m.dateKey)),
                svgX: x,
                svgY: targetPt.y,
                svgWidth,
                svgHeight: chartHeight,
              });
            };

            const activeHoveredPt =
              !isExport && hoveredFailPoint && hoveredFailPoint.itemIdx === idx
                ? rawFails.find((pt) => pt.pointKey === hoveredFailPoint.pointKey) || null
                : null;

            return (
              <g key={`fail_col_${idx}`}>
                {rawFails.map((pt) => {
                  const isThisHovered =
                    !isExport &&
                    hoveredFailPoint?.itemIdx === idx &&
                    hoveredFailPoint.recordIds.has(pt.recordId);
                  const isOtherFailHovered = !isExport && hoveredFailPoint !== null && !isThisHovered;

                  return (
                    <g
                      key={pt.pointKey}
                      className={!isExport ? "cursor-pointer" : undefined}
                      opacity={isOtherFailHovered ? 0.35 : 1}
                      onMouseEnter={!isExport ? (e) => selectClosestFailPoint(e, pt) : undefined}
                      onMouseMove={!isExport ? (e) => selectClosestFailPoint(e, pt) : undefined}
                      onMouseLeave={
                        !isExport
                          ? () => {
                              setHoveredFailPoint(null);
                            }
                          : undefined
                      }
                    >
                      {/* Individual FAIL marker dot for this specific line */}
                      <circle
                        cx={x}
                        cy={pt.y}
                        r={3.8}
                        fill="#dc2626"
                        stroke="#ffffff"
                        strokeWidth="1.4"
                      />
                      {/* Invisible hover hit target (nearest-Y resolver ensures nearby points never block each other) */}
                      {!isExport && (
                        <circle
                          cx={x}
                          cy={pt.y}
                          r={8}
                          fill="transparent"
                        />
                      )}
                      {/* Static outlier label tag if checkbox enabled */}
                      {showOutlierLabels && (
                        <g transform={`translate(${x + 8}, ${pt.y - 8})`} pointerEvents="none">
                          <rect
                            x="-2"
                            y="-11"
                            width={78}
                            height="16"
                            rx="3"
                            fill="#fef2f2"
                            stroke="#ef4444"
                            strokeWidth="1"
                          />
                          <text
                            x="2"
                            y="0"
                            className="text-[10px] font-bold font-mono fill-red-700"
                          >
                            {pt.sn.slice(-4)}_outlier
                          </text>
                        </g>
                      )}
                    </g>
                  );
                })}
                {/* Non-interactive overlay for hovered FAIL dot + halo so it always renders cleanly on top */}
                {activeHoveredPt && (
                  <g pointerEvents="none">
                    <circle
                      cx={x}
                      cy={activeHoveredPt.y}
                      r={10}
                      fill="#dc2626"
                      fillOpacity={0.22}
                      stroke="#dc2626"
                      strokeWidth="1.5"
                    />
                    <circle
                      cx={x}
                      cy={activeHoveredPt.y}
                      r={5.5}
                      fill="#dc2626"
                      stroke="#ffffff"
                      strokeWidth="1.6"
                    />
                  </g>
                )}
              </g>
            );
          })}
          </g>

          {/* X-Axis Bottom Axis Title */}
          <text
            x={marginLeft + plotWidth / 2}
            y={chartHeight - 15}
            textAnchor="middle"
            className="text-xs fill-gray-800 font-bold"
          >
            {modePrefix} {isRx ? "DL" : "UL"} Band / Carrier — Frequency Low -&gt; High {freqRange}
          </text>
        </svg>

        {/* Floating Interactive Tooltip for Hovered Single Data Line (Ranked Distribution Card) */}
        {!isExport && !hoveredFailPoint && hoveredRawPoint && items[hoveredRawPoint.itemIdx] && (() => {
          const item = items[hoveredRawPoint.itemIdx];
          const hoveredRec = recordById.get(hoveredRawPoint.recordId);
          if (!hoveredRec) return null;

          // Gather all visible records with valid values at this item, sorted descending by value
          const allEntries: {
            recordId: string;
            sn: string;
            dateKey: string;
            timeRaw: string;
            val: number;
            color: string;
            isFail: boolean;
          }[] = [];

          for (let rIdx = 0; rIdx < plotRecords.length; rIdx++) {
            const rec = plotRecords[rIdx];
            if (hiddenDateMap[rec.dateKey] || hiddenConfigMap[rec.configKey]) continue;
            const val = item.recordValues[rec.id];
            if (val === undefined || val === null) continue;
            const isFail =
              (item.lsl !== null && val < item.lsl) || (item.usl !== null && val > item.usl);
            allEntries.push({
              recordId: rec.id,
              sn: rec.sn,
              dateKey: rec.dateKey,
              timeRaw: rec.timeRaw,
              val,
              color: dateColorMap[rec.dateKey],
              isFail,
            });
          }

          if (allEntries.length === 0) return null;

          allEntries.sort((a, b) => {
            if (b.val !== a.val) return b.val - a.val;
            return (a.timeRaw || a.dateKey).localeCompare(b.timeRaw || b.dateKey) || a.sn.localeCompare(b.sn);
          });

          const totalN = allEntries.length;
          const hoveredRank = allEntries.findIndex((e) => e.recordId === hoveredRawPoint.recordId);

          const included = new Set<number>();
          if (totalN <= 14) {
            for (let i = 0; i < totalN; i++) included.add(i);
          } else {
            // Top 4 highest values
            for (let i = 0; i < Math.min(4, totalN); i++) included.add(i);
            // Active hovered record
            if (hoveredRank >= 0) included.add(hoveredRank);
            // Bottom FAIL entries (up to 9), or bottom 3 lowest entries if no FAILs
            const failIndices: number[] = [];
            for (let i = 0; i < totalN; i++) {
              if (allEntries[i].isFail) failIndices.push(i);
            }
            if (failIndices.length > 0) {
              const tailFails = failIndices.slice(-9);
              tailFails.forEach((fi) => included.add(fi));
            } else {
              for (let i = Math.max(0, totalN - 3); i < totalN; i++) included.add(i);
            }
          }

          const sortedShown = Array.from(included).sort((a, b) => a - b);
          // Fill single-item gaps directly instead of showing "1 more between"
          const displayBlocks: ({ type: "entry"; idx: number } | { type: "gap"; count: number })[] = [];
          for (let k = 0; k < sortedShown.length; k++) {
            const currIdx = sortedShown[k];
            if (k > 0) {
              const prevIdx = sortedShown[k - 1];
              const gap = currIdx - prevIdx - 1;
              if (gap === 1) {
                displayBlocks.push({ type: "entry", idx: prevIdx + 1 });
              } else if (gap > 1) {
                displayBlocks.push({ type: "gap", count: gap });
              }
            }
            displayBlocks.push({ type: "entry", idx: currIdx });
          }

          const hoveredDateStat = item.dateStats[hoveredRec.dateKey];
          const hoveredDateShort = formatShortMonthDay(hoveredRec.dateKey);

          const rawLeftPct = (hoveredRawPoint.svgX / hoveredRawPoint.svgWidth) * 100;
          const rawTopPct = (hoveredRawPoint.svgY / hoveredRawPoint.svgHeight) * 100;

          const placeRight = rawLeftPct < 56;
          const leftPct = placeRight
            ? Math.min(rawLeftPct + 2.0, 62)
            : Math.max(rawLeftPct - 2.0, 38);
          const tx = placeRight ? "0%" : "-100%";

          let topPct = rawTopPct;
          let ty = "-50%";
          if (displayBlocks.length >= 9 || rawTopPct < 28) {
            topPct = 2;
            ty = "0%";
          } else if (rawTopPct > 72) {
            topPct = 98;
            ty = "-100%";
          }

          return (
            <div
              className="pointer-events-none absolute z-30 bg-white/95 backdrop-blur-xs text-slate-800 text-xs rounded-lg shadow-xl px-3.5 py-2.5 border border-slate-200/90 whitespace-nowrap min-w-[290px]"
              style={{
                left: `${leftPct}%`,
                top: `${topPct}%`,
                transform: `translate(${tx}, ${ty})`,
              }}
            >
              {/* Header: Full test item name */}
              <div className="font-semibold text-[13px] text-slate-900 leading-snug mb-1.5">
                {item.header || item.displayTitle}
              </div>

              {/* Spec Limit & Date Mean summary rows */}
              <div className="space-y-0.5 text-[12px] pb-1.5 mb-1.5 border-b border-slate-200/80 tabular-nums">
                {(item.lsl !== null || item.usl !== null) && (
                  <div className="flex items-center justify-between gap-6">
                    <span className="text-slate-500">limit (newest run)</span>
                    <span className="font-bold text-slate-900">
                      {item.lsl !== null ? formatCompactLimit(item.lsl) : "-∞"} ...{" "}
                      {item.usl !== null ? formatCompactLimit(item.usl) : "+∞"}
                    </span>
                  </div>
                )}
                {hoveredDateStat && (
                  <div className="flex items-center justify-between gap-6">
                    <span className="text-slate-500">{hoveredDateShort} mean</span>
                    <span className="font-bold text-slate-900">
                      {hoveredDateStat.avg.toFixed(3)}
                    </span>
                  </div>
                )}
              </div>

              {/* Ranked list of measurements at this item */}
              <div className="space-y-0.5 text-[12px] leading-[1.35] tabular-nums">
                {displayBlocks.map((block, bIdx) => {
                  if (block.type === "gap") {
                    return (
                      <div
                        key={`gap_${bIdx}`}
                        className="italic text-[11px] text-slate-500 py-0.5"
                      >
                        {block.count} more between
                      </div>
                    );
                  }

                  const entry = allEntries[block.idx];
                  const isHoveredRow = entry.recordId === hoveredRawPoint.recordId;
                  const formattedVal = entry.isFail
                    ? `${
                        Math.abs(entry.val) >= 100 || Number.isInteger(entry.val)
                          ? entry.val.toFixed(1)
                          : entry.val.toFixed(2)
                      } FAIL`
                    : entry.val.toFixed(2);

                  return (
                    <div
                      key={entry.recordId}
                      className={`flex items-center justify-between gap-6 rounded px-0.5 ${
                        isHoveredRow ? "bg-slate-100/90" : ""
                      }`}
                    >
                      <span className="flex items-center gap-1.5 min-w-0">
                        <span
                          className="w-2.5 h-2.5 rounded-full inline-block shrink-0"
                          style={{ backgroundColor: entry.color }}
                        />
                        <span
                          className={
                            isHoveredRow
                              ? "font-bold text-slate-950"
                              : "text-slate-600"
                          }
                        >
                          {formatShortDateTime(entry.timeRaw, entry.dateKey)} {entry.sn}
                        </span>
                      </span>
                      <span
                        className={
                          entry.isFail
                            ? "font-semibold text-red-600"
                            : isHoveredRow
                            ? "font-semibold text-slate-900"
                            : "font-bold text-slate-900"
                        }
                      >
                        {formattedVal}
                      </span>
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })()}

        {/* Floating Interactive Tooltip for Hovered Daily Avg / Config Avg Line */}
        {!isExport && !hoveredFailPoint && !hoveredRawPoint && hoveredAvgPoint && (() => {
          const rawLeftPct = (hoveredAvgPoint.svgX / hoveredAvgPoint.svgWidth) * 100;
          const rawTopPct = (hoveredAvgPoint.svgY / hoveredAvgPoint.svgHeight) * 100;

          const placeRight = rawLeftPct < 62;
          const leftPct = placeRight
            ? Math.min(rawLeftPct + 1.8, 72)
            : Math.max(rawLeftPct - 1.8, 28);
          const tx = placeRight ? "0%" : "-100%";

          let topPct = rawTopPct;
          let ty = "-50%";
          if (rawTopPct < 22) {
            topPct = Math.max(rawTopPct - 2, 2);
            ty = "0%";
          } else if (rawTopPct > 74) {
            topPct = Math.min(rawTopPct + 2, 95);
            ty = "-100%";
          }

          return (
            <div
              className="pointer-events-none absolute z-30 bg-slate-900/95 text-white text-xs rounded-lg shadow-2xl px-3 py-2 border border-slate-600/80 font-mono whitespace-nowrap"
              style={{
                left: `${leftPct}%`,
                top: `${topPct}%`,
                transform: `translate(${tx}, ${ty})`,
              }}
            >
              <div className="flex items-center gap-2 border-b border-slate-700/90 pb-1.5 mb-1.5">
                <span
                  className="w-4 h-1.5 rounded-full shrink-0 inline-block"
                  style={{ backgroundColor: hoveredAvgPoint.color }}
                />
                <span className="px-1.5 py-0.5 rounded bg-slate-700 text-slate-200 text-[10px] font-semibold">
                  {hoveredAvgPoint.type === "date" ? "同日平均" : "同Config平均"}
                </span>
                <span className="font-bold text-white">{hoveredAvgPoint.label}</span>
              </div>

              <div className="text-[11px] text-amber-300 font-semibold mb-1">
                {hoveredAvgPoint.displayTitle}
              </div>

              <div className="flex items-baseline justify-between gap-4">
                <span className="text-slate-300 text-[11px]">Mean:</span>
                <span className="text-base font-extrabold text-cyan-300 tracking-tight">
                  {hoveredAvgPoint.mean.toFixed(2)}
                </span>
              </div>

              <div className="text-[10px] text-slate-300 mt-1 flex items-center justify-between gap-3">
                <span>n={hoveredAvgPoint.count}</span>
                <span>
                  Range: {hoveredAvgPoint.min.toFixed(2)} ~ {hoveredAvgPoint.max.toFixed(2)}
                </span>
              </div>

              {(hoveredAvgPoint.lsl !== null || hoveredAvgPoint.usl !== null) && (
                <div className="text-[10px] text-slate-400 mt-0.5">
                  Spec: {hoveredAvgPoint.lsl !== null ? hoveredAvgPoint.lsl.toFixed(2) : "-∞"} ~{" "}
                  {hoveredAvgPoint.usl !== null ? hoveredAvgPoint.usl.toFixed(2) : "+∞"}
                </div>
              )}
            </div>
          );
        })()}

        {/* Floating Interactive Tooltip for Hovered Individual FAIL Point */}
        {!isExport && hoveredFailPoint && (() => {
          const rawLeftPct = (hoveredFailPoint.svgX / hoveredFailPoint.svgWidth) * 100;
          const rawTopPct = (hoveredFailPoint.svgY / hoveredFailPoint.svgHeight) * 100;
          const totalCount = hoveredFailPoint.entries.length;

          // Place to the right of the dot on left half of chart, or left of the dot on right half
          const placeRight = rawLeftPct < 56;
          const leftPct = placeRight
            ? Math.min(rawLeftPct + 2.2, 66)
            : Math.max(rawLeftPct - 2.2, 34);
          const tx = placeRight ? "0%" : "-100%";

          // Vertical anchor: never clip top edge (even for Upper Limit fails near top) or bottom edge
          let topPct = rawTopPct;
          let ty = "-50%";
          if (rawTopPct < 24 || totalCount >= 3) {
            topPct = Math.max(Math.min(rawTopPct - 3, 24), 2);
            ty = "0%";
          } else if (rawTopPct > 74) {
            topPct = Math.min(rawTopPct + 2, 96);
            ty = "-100%";
          }

          return (
            <div
              className="pointer-events-none absolute z-30 bg-slate-900/95 text-white text-xs rounded-lg shadow-2xl px-3.5 py-2.5 border border-red-500/75 font-mono whitespace-nowrap max-h-[380px] overflow-y-auto"
              style={{
                left: `${leftPct}%`,
                top: `${topPct}%`,
                transform: `translate(${tx}, ${ty})`,
              }}
            >
              <div className="flex items-center justify-between gap-4 border-b border-slate-700 pb-1.5 mb-2">
                <div className="flex items-center gap-1.5">
                  <span className="px-1.5 py-0.5 rounded bg-red-600 text-white text-[10px] font-bold tracking-wide">
                    FAIL{totalCount > 1 ? ` (同數值 ×${totalCount})` : ""}
                  </span>
                  <span className="font-bold text-amber-300">{hoveredFailPoint.displayTitle}</span>
                </div>
                <span className="text-[10px] text-slate-300">
                  Spec: {hoveredFailPoint.lsl !== null ? hoveredFailPoint.lsl.toFixed(2) : "-∞"} ~{" "}
                  {hoveredFailPoint.usl !== null ? hoveredFailPoint.usl.toFixed(2) : "+∞"}
                </span>
              </div>

              <div className="space-y-1.5">
                {hoveredFailPoint.entries.map((entry, index) => {
                  const metaParts = [
                    entry.station ? `Station: ${entry.station}` : "",
                    entry.config ? `Config: ${entry.config}` : "",
                    entry.box ? `BOX: ${entry.box}` : "",
                  ].filter(Boolean);

                  return (
                    <div
                      key={`${entry.recordId}_${index}`}
                      className="bg-slate-800/80 rounded-md px-2.5 py-1.5 border border-slate-700/80 space-y-0.5 text-[11px]"
                    >
                      <div className="flex items-center justify-between gap-4">
                        <span className="flex items-center gap-1.5 font-bold text-white">
                          <span
                            className="w-2.5 h-2.5 rounded-full inline-block shrink-0"
                            style={{ backgroundColor: entry.color }}
                          />
                          <span>{entry.sn}</span>
                        </span>
                        <span className="font-bold text-red-400">
                          {entry.val.toFixed(2)}{" "}
                          <span className="text-[10px] font-semibold">({entry.diffText})</span>
                        </span>
                      </div>
                      <div className="flex items-center justify-between gap-4 text-[10px]">
                        <span className="text-red-300">{entry.reason}</span>
                        <span className="text-blue-200">{entry.timeRaw || entry.dateKey}</span>
                      </div>
                      {metaParts.length > 0 && (
                        <div className="text-[10px] text-slate-300">{metaParts.join(" | ")}</div>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          );
        })()}
      </div>
    );
  };

  const exportCardsNodes = useMemo(() => {
    if (!isExportingPpt || exportMode !== "all") return null;
    return validGrrCategoriesForExport.map((catItem) => (
      <div
        key={catItem.cat.id}
        className="grr-chart-card bg-white p-6 rounded-xl border border-gray-300 shadow-sm flex flex-col space-y-4"
        data-category={catItem.cat.label}
      >
        <div className="flex items-center justify-between border-b pb-3 border-gray-200">
          <div>
            <h3 className="text-xl font-bold text-gray-900 tracking-tight flex items-center gap-2">
              <span className="w-2.5 h-6 bg-blue-600 rounded-full inline-block"></span>
              {catItem.cat.label}
            </h3>
            <p className="text-xs text-gray-500 mt-1">
              {modePrefix} {catItem.isRx ? "DL (RX)" : "UL (TX)"} Band 依日期區分顏色（細線：單筆資料、粗線：同日平均）
            </p>
          </div>
          <div className="flex items-center gap-4 text-xs font-mono">
            <span className="text-gray-500">測項數: {catItem.items.length}</span>
            {showRawLines && (
              <div className="flex items-center gap-2">
                <span className="w-5 h-0 border-t border-gray-500 opacity-50 inline-block"></span>
                <span className="text-gray-600 font-semibold">單筆資料</span>
              </div>
            )}
            {showDailyAvgLines && (
              <div className="flex items-center gap-2">
                <span className="w-5 h-1 rounded-full bg-gray-700 inline-block"></span>
                <span className="text-gray-800 font-bold">同日平均</span>
              </div>
            )}
            {showConfigAvgLines && (
              <div className="flex items-center gap-2">
                <span className="w-5 h-1 rounded-full bg-indigo-700 inline-block"></span>
                <span className="text-indigo-900 font-bold">同Config平均</span>
              </div>
            )}
            <div className="flex items-center gap-2">
              <span className="w-4 h-0 border-t-2 border-dashed border-red-500 inline-block"></span>
              <span className="text-red-600 font-semibold">Lower / Upper Limit</span>
            </div>
          </div>
        </div>

        <div className="flex flex-col gap-1.5 text-xs bg-gray-50 p-2.5 rounded-lg border border-gray-200">
          <div className="flex items-center gap-2 flex-wrap">
            <span className="font-semibold text-gray-600 mr-1">日期分組:</span>
            {uniqueDates.map((dateKey) => {
              if (hiddenDateMap[dateKey]) return null;
              const color = dateColorMap[dateKey];
              const count = dateCounts[dateKey] || 0;
              return (
                <div key={dateKey} className="flex items-center gap-1.5 px-2 py-0.5 rounded bg-white border border-gray-200">
                  <span className="w-4 h-1.5 rounded-full flex-shrink-0" style={{ backgroundColor: color }} />
                  <span className="font-mono text-xs font-semibold text-gray-800">{dateKey}</span>
                  <span className="text-[10px] text-gray-500 font-mono">(n={count})</span>
                </div>
              );
            })}
          </div>
          {uniqueConfigs.length > 0 && (
            <div className="flex items-center gap-2 flex-wrap pt-1.5 border-t border-gray-200/80">
              <span className="font-semibold text-gray-600 mr-1">Config:</span>
              {visibleConfigs.map((cfg) => (
                <div key={cfg} className="flex items-center gap-1.5 px-2 py-0.5 rounded bg-white border border-gray-200">
                  {showConfigAvgLines && (
                    <span
                      className="w-4 h-1.5 rounded-full flex-shrink-0"
                      style={{ backgroundColor: configColorMap[cfg] }}
                    />
                  )}
                  <span className="font-mono text-xs font-semibold text-gray-800">{cfg}</span>
                  <span className="text-[10px] text-gray-500 font-mono">(n={configCounts[cfg] || 0})</span>
                </div>
              ))}
            </div>
          )}
        </div>

        {renderSvgGrrChart(catItem.items, catItem.yMin, catItem.yMax, catItem.yTicks, catItem.isRx, true)}
      </div>
    ));
  }, [
    isExportingPpt,
    exportMode,
    validGrrCategoriesForExport,
    modePrefix,
    uniqueDates,
    uniqueConfigs,
    visibleConfigs,
    dateCounts,
    configCounts,
    hiddenDateMap,
    hiddenConfigMap,
    dateColorMap,
    configColorMap,
    showOutlierLabels,
    showRawLines,
    showDailyAvgLines,
    showConfigAvgLines,
    plotRecords,
  ]);

  const subTabLabel = activeCategory?.label || "RAW DATA";

  return (
    <div className="flex-1 flex flex-col bg-gray-100 overflow-y-auto p-4 space-y-4">
      {/* Top Header Card */}
      <div className="bg-white p-4 rounded-xl shadow-xs border border-gray-200 flex flex-col md:flex-row items-start md:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-bold text-gray-900 flex items-center gap-2">
            <span className="w-2.5 h-6 bg-blue-600 rounded-full inline-block"></span>
            Plot ({subTabLabel})
          </h2>
          <p className="text-xs text-gray-500 mt-0.5">
            依 DATA 分頁資料以日期區分顏色（同日同色），細線為各筆實測值、粗線為同日期平均值
          </p>
        </div>

        {/* Global Toolbar Buttons */}
        <div className="flex items-center gap-2 flex-wrap">
          {dateRangeFilterNode}
          <button
            onClick={onImportClick}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-blue-600 hover:bg-blue-700 text-white text-xs font-semibold rounded-lg shadow-2xs transition-colors cursor-pointer"
          >
            <Upload className="w-3.5 h-3.5" />
            匯入 Excel
          </button>
          {onImportFolderClick && (
            <button
              onClick={onImportFolderClick}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold rounded-lg shadow-2xs transition-colors cursor-pointer"
              title="直接選取資料夾，自動讀取裡面所有 Excel / CSV 檔案"
            >
              <FolderUp className="w-3.5 h-3.5" />
              匯入資料夾
            </button>
          )}
          <button
            onClick={handleExportCurrentPpt}
            disabled={isExportingPpt}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-gray-50 text-gray-700 border border-gray-300 text-xs font-semibold rounded-lg shadow-2xs transition-colors cursor-pointer disabled:opacity-50"
            title="僅匯出目前所選子分頁圖表"
          >
            <Presentation className="w-3.5 h-3.5 text-blue-600" />
            匯出當前 PPT
          </button>
          <button
            onClick={handleExportAllPpt}
            disabled={isExportingPpt}
            className="flex items-center gap-1.5 px-3 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold rounded-lg shadow-2xs transition-colors cursor-pointer disabled:opacity-50"
            title="一次匯出所有子分頁圖表 PPT 報告"
          >
            {isExportingPpt && exportMode === "all" ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <Presentation className="w-3.5 h-3.5" />
            )}
            {isExportingPpt && exportMode === "all" ? "正在匯出所有 PPT..." : "一鍵匯出所有 PPT"}
          </button>
        </div>
      </div>

      {/* Subtab Selector */}
      <div className="bg-white p-3 rounded-xl shadow-xs border border-gray-200 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2 flex-wrap">
          <span className="text-xs font-semibold text-gray-500 uppercase tracking-wider">
            子分頁/測項類別:
          </span>
          <div className="inline-flex bg-gray-100 p-1 rounded-lg border border-gray-200 gap-1 flex-wrap">
            {categories.map((cat) => {
              const isSelected = cat.id === selectedCategoryId;
              return (
                <button
                  key={cat.id}
                  onClick={() => setSelectedCategoryId(cat.id)}
                  className={`px-3 py-1 text-xs font-medium rounded-md transition-all whitespace-nowrap cursor-pointer ${
                    isSelected
                      ? "bg-white text-blue-700 shadow-xs font-bold border border-gray-300"
                      : "text-gray-600 hover:text-gray-900 hover:bg-gray-200/60"
                  }`}
                >
                  {cat.label}
                </button>
              );
            })}
          </div>

          <label className="flex items-center gap-1.5 cursor-pointer ml-2 bg-gray-50 px-2.5 py-1 rounded-lg border border-gray-200 hover:bg-gray-100 transition-colors">
            <input
              type="checkbox"
              checked={sortByFreqState}
              onChange={(e) => setSortByFreqState(e.target.checked)}
              className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 w-4 h-4 cursor-pointer"
            />
            <span className="text-xs font-semibold text-gray-700 whitespace-nowrap">依頻率排序</span>
          </label>

          <label className="flex items-center gap-1.5 cursor-pointer bg-gray-50 px-2.5 py-1 rounded-lg border border-gray-200 hover:bg-gray-100 transition-colors">
            <input
              type="checkbox"
              checked={showOutlierLabels}
              onChange={(e) => setShowOutlierLabels(e.target.checked)}
              className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 w-4 h-4 cursor-pointer"
            />
            <span className="text-xs font-semibold text-gray-700 whitespace-nowrap">標示異常點 (Outlier)</span>
          </label>
        </div>
      </div>

      {/* Prominent Y-Axis Upper/Lower Limit & Scale Bar (always directly above the chart, excluded from PPT capture) */}
      <div className="bg-white px-4 py-2.5 rounded-xl shadow-xs border border-gray-200 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5 text-xs text-gray-700">
          <span className="font-bold text-gray-800 flex items-center gap-1.5">
            <span className="w-1.5 h-4 bg-blue-600 rounded-full inline-block"></span>
            Y軸上下限 &amp; Scale ({subTabLabel.replace(/^[A-Z]+\s+/, "")}):
          </span>
          <label className="flex items-center gap-1.5 bg-gray-50 px-2.5 py-1 rounded-lg border border-gray-200">
            <span className="text-gray-600 font-medium">下限 (Min):</span>
            <input
              type="number"
              step="any"
              value={currentYScale.yMin}
              onChange={(e) => handleYMinChange(e.target.value)}
              placeholder="自動"
              className="w-20 px-2 py-0.5 border border-gray-300 rounded bg-white text-center text-xs font-mono focus:ring-1 focus:ring-blue-500 focus:outline-hidden"
            />
          </label>
          <label className="flex items-center gap-1.5 bg-gray-50 px-2.5 py-1 rounded-lg border border-gray-200">
            <span className="text-gray-600 font-medium">上限 (Max):</span>
            <input
              type="number"
              step="any"
              value={currentYScale.yMax}
              onChange={(e) => handleYMaxChange(e.target.value)}
              placeholder="自動"
              className="w-20 px-2 py-0.5 border border-gray-300 rounded bg-white text-center text-xs font-mono focus:ring-1 focus:ring-blue-500 focus:outline-hidden"
            />
          </label>
          <label className="flex items-center gap-1.5 bg-gray-50 px-2.5 py-1 rounded-lg border border-gray-200" title="Y 軸每一格刻度間距 (Scale / Step)">
            <span className="text-gray-600 font-medium">Scale (刻度):</span>
            <input
              type="number"
              step="any"
              min="0"
              value={currentYScale.yStep}
              onChange={(e) => handleYStepChange(e.target.value)}
              placeholder="自動"
              className="w-20 px-2 py-0.5 border border-gray-300 rounded bg-white text-center text-xs font-mono focus:ring-1 focus:ring-blue-500 focus:outline-hidden"
            />
          </label>

          <button
            type="button"
            onClick={() => {
              let minLsl = Infinity;
              let maxUsl = -Infinity;
              itemDataList.forEach((it) => {
                if (it.lsl !== null) minLsl = Math.min(minLsl, it.lsl);
                if (it.usl !== null) maxUsl = Math.max(maxUsl, it.usl);
              });
              if (minLsl !== Infinity && maxUsl !== -Infinity) {
                const pad = Math.max(1, Math.round((maxUsl - minLsl) * 0.15));
                const nextMin = String(Math.floor(minLsl - pad));
                const nextMax = String(Math.ceil(maxUsl + pad));
                setYScaleMap((prev) => {
                  const next = {
                    ...prev,
                    [selectedCategoryId]: {
                      yMin: nextMin,
                      yMax: nextMax,
                      yStep: prev[selectedCategoryId]?.yStep || "",
                    },
                  };
                  persistYScaleMap(next);
                  return next;
                });
              }
            }}
            title="依照此分頁的 Spec 上下限自動設定 Y 軸範圍（可避免 -999 等異常值拉開尺度）"
            className="px-2.5 py-1 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg transition-colors cursor-pointer"
          >
            對齊 Spec 範圍
          </button>

          <button
            type="button"
            onClick={resetYScale}
            title="重設 Y 軸為自動刻度"
            className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-gray-600 bg-white hover:bg-gray-100 border border-gray-300 rounded-lg transition-colors cursor-pointer"
          >
            <RefreshCw className="w-3.5 h-3.5" />
            <span>重設自動</span>
          </button>
        </div>

        <div className="text-[11px] text-gray-500 font-mono">
          目前範圍: {Number(yMin.toFixed(2))} ~ {Number(yMax.toFixed(2))}
          {yTicks.length >= 2 ? `（Scale ≈ ${Number(Math.abs(yTicks[1] - yTicks[0]).toFixed(2))}）` : ""}
        </div>
      </div>

      {/* Main Chart Card (Tagged as .grr-chart-card for capture) */}
      <div
        id="grr-current-chart-card"
        className="grr-chart-card bg-white p-5 rounded-xl shadow-xs border border-gray-200 flex flex-col space-y-4"
        data-category={subTabLabel}
      >
        {/* Chart Header Title & Legend */}
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3 pb-2 border-b border-gray-100">
          <div>
            <h3 className="text-base font-extrabold text-gray-900 tracking-tight">
              {subTabLabel}
            </h3>
            <p className="text-xs text-gray-500 mt-0.5">
              橫軸為 RF {isRxCategory ? "DL" : "UL"} Band / Carrier 頻率排序，依日期區分顏色（細線：單筆資料、粗線：同日平均）
            </p>
          </div>
          <div className="flex items-center gap-3 text-xs text-gray-600 flex-wrap">
            <label
              className={`flex items-center gap-1.5 px-2.5 py-1 rounded-lg border transition-all cursor-pointer select-none ${
                showRawLines
                  ? "bg-white border-gray-300 text-gray-700 shadow-2xs hover:bg-gray-50"
                  : "bg-gray-100 border-gray-200 text-gray-400 opacity-70 hover:opacity-100"
              }`}
              title="勾選以顯示或隱藏單筆資料細線"
            >
              <input
                type="checkbox"
                checked={showRawLines}
                onChange={(e) => {
                  const checked = e.target.checked;
                  setShowRawLines(checked);
                  if (!checked) {
                    setHoveredFailPoint(null);
                    setHoveredRawPoint(null);
                  }
                }}
                className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 cursor-pointer"
              />
              <span className="w-5 h-0 border-t-2 border-gray-500 opacity-50 inline-block"></span>
              <span className={showRawLines ? "font-medium text-gray-700" : "line-through text-gray-400"}>
                單筆資料 (同日同色)
              </span>
            </label>
            <label
              className={`flex items-center gap-1.5 px-2.5 py-1 rounded-lg border transition-all cursor-pointer select-none ${
                showDailyAvgLines
                  ? "bg-white border-gray-300 text-gray-800 font-semibold shadow-2xs hover:bg-gray-50"
                  : "bg-gray-100 border-gray-200 text-gray-400 opacity-70 hover:opacity-100"
              }`}
              title="勾選以顯示同日平均粗線（與同Config平均二選一）"
            >
              <input
                type="checkbox"
                checked={showDailyAvgLines}
                onChange={(e) => {
                  const checked = e.target.checked;
                  setShowDailyAvgLines(checked);
                  if (checked) setShowConfigAvgLines(false);
                }}
                className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 cursor-pointer"
              />
              <span className="w-5 h-1.5 rounded-full bg-gray-700 inline-block"></span>
              <span className={showDailyAvgLines ? "font-semibold text-gray-800" : "line-through text-gray-400"}>
                同日平均 (粗線)
              </span>
            </label>
            <label
              className={`flex items-center gap-1.5 px-2.5 py-1 rounded-lg border transition-all cursor-pointer select-none ${
                showConfigAvgLines
                  ? "bg-white border-indigo-300 text-indigo-900 font-semibold shadow-2xs hover:bg-indigo-50/40"
                  : "bg-gray-100 border-gray-200 text-gray-400 opacity-70 hover:opacity-100"
              }`}
              title="勾選以顯示同 Config 平均粗線（與同日平均二選一）"
            >
              <input
                type="checkbox"
                checked={showConfigAvgLines}
                onChange={(e) => {
                  const checked = e.target.checked;
                  setShowConfigAvgLines(checked);
                  if (checked) setShowDailyAvgLines(false);
                }}
                className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 cursor-pointer"
              />
              <span className="w-5 h-1.5 rounded-full bg-indigo-700 inline-block"></span>
              <span className={showConfigAvgLines ? "font-semibold text-indigo-900" : "line-through text-gray-400"}>
                同Config平均 (粗線)
              </span>
            </label>
            {showRawLines && outliers.length > 0 && (
              <div className="flex items-center gap-1.5 font-semibold text-red-600">
                <span className="w-2.5 h-2.5 rounded-full bg-red-600 border border-white ring-1 ring-red-400 inline-block"></span>
                <span>FAIL 異常點 ({outliers.length} 筆，移上檢視詳情)</span>
              </div>
            )}
          </div>
        </div>

        {/* Date & Config Legend & Toggles (Line colors always follow Date) */}
        <div className="flex flex-col gap-2 bg-gray-50 p-2.5 rounded-lg border border-gray-200">
          {/* Row 1: Date Toggles (Same Date = Same Color) */}
          <div className="flex items-center gap-2 flex-wrap text-xs w-full">
            <span className="font-semibold text-gray-500 shrink-0 min-w-[44px]">日期:</span>
            <button
              onClick={toggleAllDates}
              className="flex items-center gap-1 font-semibold text-blue-700 hover:text-blue-900 transition-colors mr-1 cursor-pointer shrink-0"
            >
              {visibleDates.length === uniqueDates.length ? (
                <>
                  <CheckSquare className="w-3.5 h-3.5" />
                  全部取消
                </>
              ) : (
                <>
                  <Square className="w-3.5 h-3.5" />
                  全部選取 ({visibleDates.length}/{uniqueDates.length})
                </>
              )}
            </button>

            {/* Unique Date Legend Items */}
            {uniqueDates.map((dateKey) => {
              const isHidden = !!hiddenDateMap[dateKey];
              const color = dateColorMap[dateKey];
              const isHovered = hoveredDate === dateKey;
              const hasOutlier = outlierDateSet.has(dateKey);
              const count = dateCounts[dateKey] || 0;

              return (
                <button
                  key={dateKey}
                  onClick={() => toggleDate(dateKey)}
                  onMouseEnter={() => setHoveredDate(dateKey)}
                  onMouseLeave={() => setHoveredDate(null)}
                  className={`flex items-center gap-1.5 px-2.5 py-1 rounded border transition-all cursor-pointer ${
                    isHidden
                      ? "bg-gray-100 border-gray-300 text-gray-400 line-through opacity-60"
                      : isHovered
                      ? "bg-blue-50 border-blue-400 text-blue-900 font-bold shadow-2xs scale-105"
                      : "bg-white border-gray-200 text-gray-800 hover:bg-gray-50"
                  }`}
                >
                  <span
                    className="w-4 h-1.5 rounded-full flex-shrink-0"
                    style={{ backgroundColor: color }}
                  />
                  <span className="font-mono text-xs font-semibold">{dateKey}</span>
                  <span className="text-[10px] text-gray-500 font-mono">(n={count})</span>
                  {hasOutlier && (
                    <span className="text-[10px] bg-red-100 text-red-700 font-bold px-1 rounded">
                      outlier
                    </span>
                  )}
                </button>
              );
            })}

            {/* Limit Line Legends */}
            <div className="flex items-center gap-3 ml-auto pl-3 border-l border-gray-300">
              <div className="flex items-center gap-1.5 text-xs text-red-600 font-semibold">
                <span className="w-5 h-0 border-t-2 border-dashed border-red-500 inline-block"></span>
                <span>Lower_Limit</span>
              </div>
              <div className="flex items-center gap-1.5 text-xs text-red-600 font-semibold">
                <span className="w-5 h-0 border-t-2 border-dashed border-red-500 inline-block"></span>
                <span>Upper_Limit</span>
              </div>
            </div>
          </div>

          {/* Row 2: Config Classification Toggles (Line colors stay by Date) */}
          {uniqueConfigs.length > 0 && (
            <div className="flex items-center gap-2 flex-wrap text-xs w-full pt-2 border-t border-gray-200/80">
              <span className="font-semibold text-gray-500 shrink-0 min-w-[44px]">Config:</span>
              <button
                onClick={toggleAllConfigs}
                className="flex items-center gap-1 font-semibold text-indigo-700 hover:text-indigo-900 transition-colors mr-1 cursor-pointer shrink-0"
              >
                {visibleConfigs.length === uniqueConfigs.length ? (
                  <>
                    <CheckSquare className="w-3.5 h-3.5" />
                    全部取消
                  </>
                ) : (
                  <>
                    <Square className="w-3.5 h-3.5" />
                    全部選取 ({visibleConfigs.length}/{uniqueConfigs.length})
                  </>
                )}
              </button>

              {uniqueConfigs.map((cfg) => {
                const isHidden = !!hiddenConfigMap[cfg];
                const isHovered = hoveredConfig === cfg;
                const hasOutlier = outlierConfigSet.has(cfg);
                const count = configCounts[cfg] || 0;

                return (
                  <button
                    key={cfg}
                    onClick={() => toggleConfig(cfg)}
                    onMouseEnter={() => setHoveredConfig(cfg)}
                    onMouseLeave={() => setHoveredConfig(null)}
                    className={`flex items-center gap-1.5 px-2.5 py-1 rounded border transition-all cursor-pointer ${
                      isHidden
                        ? "bg-gray-100 border-gray-300 text-gray-400 line-through opacity-60"
                        : isHovered
                        ? "bg-indigo-50 border-indigo-400 text-indigo-900 font-bold shadow-2xs scale-105"
                        : "bg-white border-gray-200 text-gray-800 hover:bg-gray-50"
                    }`}
                  >
                    {isHidden ? (
                      <Square className="w-3 h-3 text-gray-400 shrink-0" />
                    ) : (
                      <CheckSquare className="w-3 h-3 text-indigo-600 shrink-0" />
                    )}
                    {showConfigAvgLines && (
                      <span
                        className="w-4 h-1.5 rounded-full shrink-0"
                        style={{ backgroundColor: configColorMap[cfg] }}
                      />
                    )}
                    <span className="font-mono text-xs font-semibold">{cfg}</span>
                    <span className="text-[10px] text-gray-500 font-mono">(n={count})</span>
                    {hasOutlier && (
                      <span className="text-[10px] bg-red-100 text-red-700 font-bold px-1 rounded">
                        outlier
                      </span>
                    )}
                  </button>
                );
              })}

              <span className="text-[11px] text-gray-400 ml-auto">
                {showConfigAvgLines
                  ? "單筆資料依日期分色 · 同Config平均以粗實線區分"
                  : "線條顏色固定依日期區分"}
              </span>
            </div>
          )}
        </div>

        {/* SVG Chart Render Area */}
        <div id="export-chart-canvas" className="relative w-full overflow-x-auto bg-white pt-2">
          {renderSvgGrrChart(itemDataList, yMin, yMax, yTicks, isRxCategory, false)}
        </div>

        {/* Hovered Item Detail Tooltip Card (Per-Date Averages, Range & FAIL list) */}
        {hoveredItemIdx !== null && itemDataList[hoveredItemIdx] && (() => {
          const activeItem = itemDataList[hoveredItemIdx];
          const itemFails: { sn: string; dateKey: string; val: number; color: string; reason: string }[] = [];
          Object.entries(activeItem.recordValues).forEach(([recId, rawVal]) => {
            const val = rawVal as number | null;
            if (val === null) return;
            const rec = recordById.get(recId);
            if (!rec || hiddenDateMap[rec.dateKey] || hiddenConfigMap[rec.configKey]) return;
            if (activeItem.lsl !== null && val < activeItem.lsl) {
              itemFails.push({
                sn: rec.sn,
                dateKey: rec.dateKey,
                val,
                color: dateColorMap[rec.dateKey],
                reason: `< LSL (${activeItem.lsl})`,
              });
            } else if (activeItem.usl !== null && val > activeItem.usl) {
              itemFails.push({
                sn: rec.sn,
                dateKey: rec.dateKey,
                val,
                color: dateColorMap[rec.dateKey],
                reason: `> USL (${activeItem.usl})`,
              });
            }
          });

          return (
            <div className="bg-blue-50/80 border border-blue-200 p-3 rounded-lg flex flex-col gap-2.5 text-xs">
              <div className="flex flex-col md:flex-row items-start md:items-center justify-between gap-3">
                <div className="shrink-0">
                  <span className="font-bold text-blue-900 text-sm">
                    📌 當前測項: {activeItem.displayTitle}
                  </span>
                  <span className="text-gray-600 ml-3 font-mono">
                    Lower Spec: {activeItem.lsl ?? "無"} | Upper Spec: {activeItem.usl ?? "無"}
                  </span>
                </div>
                <div className="flex items-center gap-2 flex-wrap font-mono">
                  {visibleDates.map((dateKey) => {
                    const stat = activeItem.dateStats[dateKey];
                    if (!stat) return null;
                    const color = dateColorMap[dateKey];
                    return (
                      <div
                        key={dateKey}
                        className="flex items-center gap-1.5 bg-white px-2.5 py-1 rounded border border-gray-200 shadow-2xs"
                      >
                        <span className="w-3.5 h-1.5 rounded-full shrink-0" style={{ backgroundColor: color }} />
                        <span className="font-semibold text-gray-700">{dateKey}</span>
                        <span className="font-bold text-gray-900">Avg {stat.avg.toFixed(2)}</span>
                        <span className="text-[10px] text-gray-500">
                          (n={stat.count}, {stat.min.toFixed(2)}~{stat.max.toFixed(2)})
                        </span>
                      </div>
                    );
                  })}
                </div>
              </div>

              {showConfigAvgLines && visibleConfigs.length > 0 && (
                <div className="flex items-center gap-2 flex-wrap font-mono pt-1.5 border-t border-blue-200/70">
                  <span className="font-semibold text-indigo-800 text-[11px] shrink-0">
                    同Config平均:
                  </span>
                  {visibleConfigs.map((cfg) => {
                    const stat = activeItem.configStats[cfg];
                    if (!stat) return null;
                    const color = configColorMap[cfg];
                    return (
                      <div
                        key={cfg}
                        className="flex items-center gap-1.5 bg-white px-2.5 py-1 rounded border border-indigo-200 shadow-2xs"
                      >
                        <span
                          className="w-3.5 h-1.5 rounded-full shrink-0"
                          style={{ backgroundColor: color }}
                        />
                        <span className="font-semibold text-indigo-900">{cfg}</span>
                        <span className="font-bold text-gray-900">Avg {stat.avg.toFixed(2)}</span>
                        <span className="text-[10px] text-gray-500">
                          (n={stat.count}, {stat.min.toFixed(2)}~{stat.max.toFixed(2)})
                        </span>
                      </div>
                    );
                  })}
                </div>
              )}

              {itemFails.length > 0 && (
                <div className="bg-red-50 border border-red-200 rounded-md px-2.5 py-2 flex items-center gap-2 flex-wrap font-mono">
                  <span className="px-1.5 py-0.5 rounded bg-red-600 text-white text-[10px] font-bold shrink-0">
                    FAIL ({itemFails.length})
                  </span>
                  {itemFails.map((f, i) => (
                    <div
                      key={`${f.sn}_${f.dateKey}_${i}`}
                      className="flex items-center gap-1.5 bg-white px-2 py-0.5 rounded border border-red-200 text-red-800"
                    >
                      <span className="w-2 h-2 rounded-full shrink-0" style={{ backgroundColor: f.color }} />
                      <span className="font-bold">{f.sn}</span>
                      <span className="text-[10px] text-gray-500">({f.dateKey})</span>
                      <span className="font-bold text-red-600">{f.val.toFixed(2)}</span>
                      <span className="text-[10px] text-red-500">{f.reason}</span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          );
        })()}
      </div>

      {/* Plot Data Table Summary */}
      <div className="bg-white p-4 rounded-xl shadow-xs border border-gray-200">
        <h3 className="text-sm font-bold text-gray-900 mb-3 flex items-center justify-between">
          <span>數據統計彙整 (Plot Summary Table)</span>
          <span className="text-xs font-normal text-gray-500">
            共 {itemDataList.length} 個頻率測項 · {visibleDates.length} 個日期 · {visibleConfigs.length} 個 Config · {visiblePlotRecords.length} 筆資料
          </span>
        </h3>
        <div className="overflow-x-auto border border-gray-200 rounded-lg">
          <table className="w-full text-left text-xs border-collapse">
            <thead>
              <tr className="bg-gray-100 text-gray-700 font-semibold border-b border-gray-200">
                <th className="p-2 border-r border-gray-200 whitespace-nowrap">測項 / 頻率</th>
                <th className="p-2 border-r border-gray-200 text-center whitespace-nowrap">Lower_Limit</th>
                <th className="p-2 border-r border-gray-200 text-center whitespace-nowrap">Upper_Limit</th>
                <th className="p-2 border-r border-gray-200 text-center whitespace-nowrap">MIN</th>
                <th className="p-2 border-r border-gray-200 text-center whitespace-nowrap">MAX</th>
                <th className="p-2 border-r border-gray-200 text-center whitespace-nowrap">AVERAGE</th>
                {visibleDates.map((dateKey) => (
                  <th
                    key={dateKey}
                    className="p-2 border-r border-gray-200 text-center whitespace-nowrap"
                  >
                    <div className="inline-flex items-center gap-1.5">
                      <span
                        className="w-3 h-1.5 rounded-full inline-block"
                        style={{ backgroundColor: dateColorMap[dateKey] }}
                      />
                      <span>{dateKey} Avg</span>
                    </div>
                  </th>
                ))}
                {showConfigAvgLines &&
                  visibleConfigs.map((cfg) => (
                    <th
                      key={`cfg_th_${cfg}`}
                      className="p-2 border-r border-gray-200 text-center whitespace-nowrap bg-indigo-50/60"
                    >
                      <div className="inline-flex items-center gap-1.5">
                        <span
                          className="w-3 h-1.5 rounded-full inline-block"
                          style={{ backgroundColor: configColorMap[cfg] }}
                        />
                        <span className="text-indigo-900">{cfg} Avg</span>
                      </div>
                    </th>
                  ))}
                <th className="p-2 border-r border-gray-200 text-center whitespace-nowrap">GAP (Max-Min)</th>
                <th className="p-2 text-center whitespace-nowrap">異常狀況 (Outliers)</th>
              </tr>
            </thead>
            <tbody>
              {itemDataList.map((item, idx) => {
                const gap = item.max !== null && item.min !== null ? item.max - item.min : null;
                const itemOutliers: { sn: string; dateKey: string }[] = [];
                const seenOutlierKeys = new Set<string>();
                Object.entries(item.recordValues).forEach(([recId, val]) => {
                  if (val === null) return;
                  const rec = recordById.get(recId);
                  if (!rec || hiddenDateMap[rec.dateKey] || hiddenConfigMap[rec.configKey]) return;
                  if (
                    (item.lsl !== null && val < item.lsl) ||
                    (item.usl !== null && val > item.usl)
                  ) {
                    const key = `${rec.sn}@${rec.dateKey}`;
                    if (!seenOutlierKeys.has(key)) {
                      seenOutlierKeys.add(key);
                      itemOutliers.push({ sn: rec.sn, dateKey: rec.dateKey });
                    }
                  }
                });

                return (
                  <tr
                    key={idx}
                    className={`border-b border-gray-100 hover:bg-gray-50 ${
                      itemOutliers.length > 0 ? "bg-red-50/50" : ""
                    }`}
                  >
                    <td className="p-2 font-mono font-medium text-gray-800 border-r border-gray-200 whitespace-nowrap">
                      {item.displayTitle}
                    </td>
                    <td className="p-2 text-center font-mono text-red-600 border-r border-gray-200">
                      {item.lsl !== null ? item.lsl.toFixed(2) : "-"}
                    </td>
                    <td className="p-2 text-center font-mono text-red-600 border-r border-gray-200">
                      {item.usl !== null ? item.usl.toFixed(2) : "-"}
                    </td>
                    <td className="p-2 text-center font-mono text-gray-700 border-r border-gray-200">
                      {item.min !== null ? item.min.toFixed(2) : "-"}
                    </td>
                    <td className="p-2 text-center font-mono text-gray-700 border-r border-gray-200">
                      {item.max !== null ? item.max.toFixed(2) : "-"}
                    </td>
                    <td className="p-2 text-center font-mono font-semibold text-blue-700 border-r border-gray-200">
                      {item.avg !== null ? item.avg.toFixed(2) : "-"}
                    </td>
                    {visibleDates.map((dateKey) => {
                      const stat = item.dateStats[dateKey];
                      return (
                        <td
                          key={dateKey}
                          className="p-2 text-center font-mono font-semibold text-gray-800 border-r border-gray-200 whitespace-nowrap"
                        >
                          {stat ? stat.avg.toFixed(2) : "-"}
                        </td>
                      );
                    })}
                    {showConfigAvgLines &&
                      visibleConfigs.map((cfg) => {
                        const stat = item.configStats[cfg];
                        return (
                          <td
                            key={`cfg_td_${cfg}`}
                            className="p-2 text-center font-mono font-semibold text-indigo-900 bg-indigo-50/30 border-r border-gray-200 whitespace-nowrap"
                          >
                            {stat ? stat.avg.toFixed(2) : "-"}
                          </td>
                        );
                      })}
                    <td className="p-2 text-center font-mono text-purple-700 border-r border-gray-200">
                      {gap !== null ? gap.toFixed(2) : "-"}
                    </td>
                    <td className="p-2 text-center whitespace-nowrap">
                      {itemOutliers.length > 0 ? (
                        <span className="text-red-700 font-bold bg-red-100 px-2 py-0.5 rounded text-[11px]">
                          {itemOutliers.slice(0, 5).map((o) => o.sn).join(", ")}
                          {itemOutliers.length > 5 ? ` 等 ${itemOutliers.length} 筆` : ""} 越界
                        </span>
                      ) : (
                        <span className="text-emerald-700 font-semibold bg-emerald-50 px-2 py-0.5 rounded text-[11px]">
                          PASS
                        </span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      {/* Background Container for Full PPT Export */}
      {isExportingPpt && exportMode === "all" && (
        <div
          id="grr-ppt-export-container"
          className="fixed left-[-9999px] top-0 w-[1240px] pointer-events-none bg-gray-50 flex flex-col gap-8 p-6"
          style={{ zIndex: 10 }}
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
                <Presentation className="text-emerald-600 w-5 h-5" />
                <h3 className="font-bold text-gray-900 text-base">
                  {exportMode === "all" ? "正在匯出所有子分頁 Plot 圖表 PPT" : "正在匯出當前 Plot 圖表 PPT"}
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
                <span className="font-mono font-bold text-emerald-600">
                  {exportTotal > 0 ? `${Math.round((exportProgress / exportTotal) * 100)}%` : "0%"}
                </span>
              </div>

              {/* Progress bar */}
              <div className="w-full bg-gray-200 rounded-full h-2.5 overflow-hidden">
                <div
                  className="bg-emerald-600 h-2.5 rounded-full transition-all duration-200"
                  style={{
                    width: `${exportTotal > 0 ? Math.max((exportProgress / exportTotal) * 100, 5) : 5}%`,
                  }}
                />
              </div>

              <p className="text-[11px] text-gray-500 text-center pt-1">
                包含各子分頁完整高畫質 Plot 頻率趨勢線與規格上下限，請稍候...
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
