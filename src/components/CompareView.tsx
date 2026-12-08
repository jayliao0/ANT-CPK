/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import html2canvas from "html2canvas-pro";
import { TableRow } from "../data";
import { ItemRule } from "./LteSettingView";
import {
  formatLteHeader,
  formatWifiHeader,
  getRowValue,
  extractDateOnly,
  formatDateTime,
} from "../utils/formatters";
import {
  BarChart3,
  Calendar,
  Download,
  FileSpreadsheet,
  Filter,
  Layers,
  Sparkles,
  CheckSquare,
  Square,
  Sliders,
  RotateCcw,
  ArrowUp,
  ArrowDown,
  ArrowUpDown,
} from "lucide-react";

export interface CompareViewProps {
  rows?: TableRow[];
  headers?: string[];
  maxRow?: TableRow;
  minRow?: TableRow;
  itemRules?: ItemRule[];
  modePrefix?: string;
  isWifiTab?: boolean;
  title?: string;
  categories?: any[];
  getHeadersForTab?: (tab: string) => string[];
  isMetaHeader?: (header: string) => boolean;
  onImportClick?: () => void;
  onLoadDemoData?: () => void;
  dateRangeFilterNode?: React.ReactNode;
}

export type GroupByDimension = "config_box" | "config" | "box" | "date";
type DateDotColorMode = "single" | "date" | "config" | "box";

const DIMENSION_LABELS: Record<GroupByDimension, string> = {
  config_box: "Config + Box",
  config: "Config",
  box: "Box",
  date: "Date",
};

function computeNiceStep(span: number, targetTicks = 5): number {
  if (!isFinite(span) || span <= 0) return 1;
  const roughStep = span / Math.max(targetTicks, 1);
  const mag = Math.pow(10, Math.floor(Math.log10(roughStep)));
  const norm = roughStep / mag;
  let niceNorm = 1;
  if (norm <= 1.2) niceNorm = 1;
  else if (norm <= 2.2) niceNorm = 2;
  else if (norm <= 5.5) niceNorm = 5;
  else niceNorm = 10;
  return niceNorm * mag;
}

function formatTickValue(val: number): string {
  if (Math.abs(val) < 1e-9) return "0";
  return Number(val.toFixed(3)).toString();
}

function formatDateAxisLabel(dateKey: string, sameYear: boolean): string {
  const m = dateKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    return sameYear ? `${m[2]}/${m[3]}` : `${m[1].slice(2)}/${m[2]}/${m[3]}`;
  }
  const md = dateKey.match(/^(\d{2})-(\d{2})$/);
  if (md) {
    return `${md[1]}/${md[2]}`;
  }
  const compactMd = dateKey.match(/^(\d{2})(\d{2})$/);
  if (compactMd) {
    return `${compactMd[1]}/${compactMd[2]}`;
  }
  return dateKey;
}

// Distinct vibrant colors for multi-group comparison bars (matching Image 2 & 3)
const GROUP_COLORS = [
  "#3b82f6", // Blue
  "#22c55e", // Green
  "#eab308", // Yellow / Amber
  "#f97316", // Orange
  "#a855f7", // Purple
  "#14b8a6", // Teal
  "#f43f5e", // Rose
  "#6366f1", // Indigo
  "#06b6d4", // Cyan
  "#84cc16", // Lime
  "#ec4899", // Pink
  "#64748b", // Slate
];

export default function CompareView({
  rows = [],
  headers = [],
  maxRow = {},
  minRow = {},
  itemRules = [],
  modePrefix = "LTE",
  isWifiTab = false,
  title,
  categories = [],
  getHeadersForTab,
  isMetaHeader: customIsMetaHeader,
  onImportClick,
  onLoadDemoData,
  dateRangeFilterNode,
}: CompareViewProps) {
  // Filter out non-DUT metadata rows (e.g. MIN, MAX, Average)
  const dutRows = useMemo(() => {
    return (rows || []).filter(
      (r) =>
        r &&
        r["SN"] &&
        r["SN"] !== "MIN" &&
        r["SN"] !== "MAX" &&
        r["SN"] !== "Average" &&
        r["SN"] !== "Measure_MIN" &&
        r["SN"] !== "Measure_MAX" &&
        r["SN"] !== "GAP (abs(Max-Min))" &&
        r["SN"] !== "STDEV" &&
        r["SN"] !== "CPK" &&
        r["SN"] !== "SPEC & ROWDATA"
    );
  }, [rows]);

  const isMeta = (h: string) => {
    if (!h) return true;
    if (customIsMetaHeader && customIsMetaHeader(h)) return true;
    const lower = h.toLowerCase().trim();
    return (
      lower === "sn" ||
      lower === "time" ||
      lower === "config" ||
      lower === "mode" ||
      lower === "station" ||
      lower === "box" ||
      lower === "chamber" ||
      lower === "實測值" ||
      lower.includes("實測") ||
      lower.includes("measured") ||
      lower === "get_product" ||
      lower.startsWith("qspr_")
    );
  };

  // Derive candidate headers list from passed headers, getHeadersForTab or rows
  const rawHeadersList = useMemo(() => {
    if (headers && Array.isArray(headers) && headers.length > 0) {
      return headers;
    }
    if (getHeadersForTab && categories && categories.length > 0) {
      const set = new Set<string>();
      categories.forEach((cat) => {
        const tabHeaders = getHeadersForTab(cat.tabKey);
        (tabHeaders || []).forEach((h) => {
          if (h) set.add(h);
        });
      });
      if (set.size > 0) return Array.from(set);
    }
    // Fallback: extract from rows keys
    const set = new Set<string>();
    dutRows.forEach((r) => {
      Object.keys(r || {}).forEach((k) => {
        if (!isMeta(k)) set.add(k);
      });
    });
    return Array.from(set);
  }, [headers, getHeadersForTab, categories, dutRows, customIsMetaHeader]);

  // List of candidate RF test items (excluding meta fields)
  const rfHeaders = useMemo(() => {
    return (rawHeadersList || []).filter((h) => !isMeta(h));
  }, [rawHeadersList, customIsMetaHeader]);

  // Currently selected test item for comparison
  const [selectedHeader, setSelectedHeader] = useState<string>(() => {
    return rfHeaders.length > 0 ? rfHeaders[0] : "";
  });

  // Group dimension: config_box (Config + BOX), config, box (BOX), date (依照日期)
  const [dimension, setDimension] = useState<GroupByDimension>("config_box");

  // Histogram bar display mode: overlay (半透明相疊) vs sideBySide (並排)
  const [barDisplayMode, setBarDisplayMode] = useState<"overlay" | "sideBySide">("overlay");

  // Date scatter plot display options
  const [dateDotColorMode, setDateDotColorMode] = useState<DateDotColorMode>("single");
  const [showDateMeanLine, setShowDateMeanLine] = useState<boolean>(false);
  const [showDateSpecLines, setShowDateSpecLines] = useState<boolean>(true);
  const [customYMin, setCustomYMin] = useState<string>("");
  const [customYMax, setCustomYMax] = useState<string>("");
  const [customYTickStep, setCustomYTickStep] = useState<string>("");
  const [hoveredDatePoint, setHoveredDatePoint] = useState<{
    dateKey: string;
    dateLabel: string;
    timeStr: string;
    sn: string;
    config: string;
    box: string;
    value: number;
    svgX: number;
    svgY: number;
    svgWidth: number;
    svgHeight: number;
    color: string;
  } | null>(null);
  const [hoveredDateMean, setHoveredDateMean] = useState<{
    dateKey: string;
    dateLabel: string;
    meanVal: number;
    minVal: number;
    maxVal: number;
    count: number;
    svgX: number;
    svgY: number;
    svgWidth: number;
    svgHeight: number;
  } | null>(null);

  // Custom X-axis & Bin settings (Histogram mode)
  const [customXMin, setCustomXMin] = useState<string>("");
  const [customXMax, setCustomXMax] = useState<string>("");
  const [customBinWidth, setCustomBinWidth] = useState<string>("");
  const [customXTickStep, setCustomXTickStep] = useState<string>("");

  // Search filter for test items
  const [itemSearchText, setItemSearchText] = useState<string>("");

  // Summary table column sort state (null = default group order)
  type SummarySortKey =
    | "groupName"
    | "cpk"
    | "n"
    | "lowerLimit"
    | "upperLimit"
    | "failQty"
    | "failRate"
    | "min"
    | "max"
    | "mean"
    | "median"
    | "stdev";
  const [tableSort, setTableSort] = useState<{ key: SummarySortKey; dir: "asc" | "desc" } | null>(null);

  const findFieldVal = (rowObj: TableRow, targetNames: string[]): string => {
    for (const targetName of targetNames) {
      const direct = rowObj[targetName];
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
  };

  const getRowTimeRaw = (row: TableRow): string => {
    return findFieldVal(row, ["Time", "Date", "Start_Time", "StartTime", "Test_Time"]);
  };

  const getRowDateKey = (row: TableRow): string => {
    const raw = getRowTimeRaw(row);
    if (!raw) return "(空白日期)";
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
  };

  // Helper to extract group key for a row (Config, BOX, Config+BOX, or Date)
  const getGroupKey = (row: TableRow, dim: GroupByDimension): string => {
    if (dim === "date") {
      return getRowDateKey(row);
    }

    const rawCfg = findFieldVal(row, ["Config"]);
    const rawBox = findFieldVal(row, ["BOX"]);

    const cfg = rawCfg.replace(/^Config[:\s]*/i, "").trim() || "(空白Config)";
    const box = rawBox.replace(/^BOX[:\s]*/i, "").trim() || "(空白BOX)";

    if (dim === "config") return cfg;
    if (dim === "box") return box;
    // default: config_box combination (e.g. "P1 / BOX01")
    return `${cfg} / ${box}`;
  };

  // Available unique group keys for the current dataset & selected dimension
  const availableGroups = useMemo(() => {
    const set = new Set<string>();
    dutRows.forEach((r) => {
      const k = getGroupKey(r, dimension);
      if (k) set.add(k);
    });
    const list = Array.from(set);
    if (dimension === "date") {
      return list.sort((a, b) => {
        if (a === "(空白日期)") return 1;
        if (b === "(空白日期)") return -1;
        return a.localeCompare(b, undefined, { numeric: true });
      });
    }
    return list.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  }, [dutRows, dimension]);

  // Selected groups checkbox state (default all checked)
  const [selectedGroups, setSelectedGroups] = useState<string[]>([]);
  const [prevGroupsSig, setPrevGroupsSig] = useState<string>("");

  // Auto-sync selected groups when availableGroups changes
  const currentGroupsSig = availableGroups.join("||");
  if (currentGroupsSig !== prevGroupsSig) {
    setPrevGroupsSig(currentGroupsSig);
    setSelectedGroups(availableGroups);
  }

  // Active test item header (fallback to first available if needed)
  const activeHeader = useMemo(() => {
    if (selectedHeader && rfHeaders.includes(selectedHeader)) {
      return selectedHeader;
    }
    return rfHeaders.length > 0 ? rfHeaders[0] : "";
  }, [selectedHeader, rfHeaders]);

  // Spec limits for active header
  const minSpec = useMemo(() => {
    if (!activeHeader) return null;
    const ruleMatch = itemRules.find(
      (r) => r.displayName.trim().toLowerCase() === activeHeader.trim().toLowerCase()
    );
    if (ruleMatch && ruleMatch.min) {
      const parsed = parseFloat(ruleMatch.min);
      if (!isNaN(parsed)) return parsed;
    }
    const val = getRowValue(minRow, activeHeader, itemRules);
    if (val) {
      const parsed = parseFloat(val);
      if (!isNaN(parsed)) return parsed;
    }
    return null;
  }, [activeHeader, itemRules, minRow]);

  const maxSpec = useMemo(() => {
    if (!activeHeader) return null;
    const ruleMatch = itemRules.find(
      (r) => r.displayName.trim().toLowerCase() === activeHeader.trim().toLowerCase()
    );
    if (ruleMatch && ruleMatch.max) {
      const parsed = parseFloat(ruleMatch.max);
      if (!isNaN(parsed)) return parsed;
    }
    const val = getRowValue(maxRow, activeHeader, itemRules);
    if (val) {
      const parsed = parseFloat(val);
      if (!isNaN(parsed)) return parsed;
    }
    return null;
  }, [activeHeader, itemRules, maxRow]);

  const selectedGroupSet = useMemo(() => new Set(selectedGroups), [selectedGroups]);

  // Keep selected groups in deterministic sorted order (chronological for date mode)
  const orderedSelectedGroups = useMemo(() => {
    return availableGroups.filter((g) => selectedGroupSet.has(g));
  }, [availableGroups, selectedGroupSet]);

  // Group numeric data points per selected group
  const groupDataMap = useMemo(() => {
    const map = new Map<string, number[]>();
    selectedGroups.forEach((g) => map.set(g, []));

    for (let i = 0; i < dutRows.length; i++) {
      const r = dutRows[i];
      const g = getGroupKey(r, dimension);
      if (selectedGroupSet.has(g)) {
        const rawVal = getRowValue(r, activeHeader, itemRules);
        if (rawVal !== undefined && rawVal !== null && rawVal !== "") {
          const num = parseFloat(String(rawVal).trim());
          if (!isNaN(num) && isFinite(num)) {
            map.get(g)?.push(num);
          }
        }
      }
    }

    return map;
  }, [dutRows, activeHeader, dimension, selectedGroups, selectedGroupSet, itemRules]);

  // Normalized lower/upper spec limits (guard against swapped min/max)
  const { lowerLimit, upperLimit } = useMemo(() => {
    let ll = minSpec;
    let ul = maxSpec;
    if (ll !== null && ul !== null && ll > ul) {
      const tmp = ll;
      ll = ul;
      ul = tmp;
    }
    return { lowerLimit: ll, upperLimit: ul };
  }, [minSpec, maxSpec]);

  // Group statistics calculation
  const groupStats = useMemo(() => {
    return orderedSelectedGroups.map((groupName, idx) => {
      const vals = groupDataMap.get(groupName) || [];
      const n = vals.length;
      const color = GROUP_COLORS[idx % GROUP_COLORS.length];

      if (n === 0) {
        return {
          groupName,
          color,
          n: 0,
          lowerLimit,
          upperLimit,
          failQty: 0,
          failRate: null as number | null,
          mean: null as number | null,
          median: null as number | null,
          stdev: null as number | null,
          min: null as number | null,
          max: null as number | null,
          gap: null as number | null,
          cpk: null as number | null,
          passRate: null as number | null,
        };
      }

      const mean = vals.reduce((a, b) => a + b, 0) / n;
      const sorted = [...vals].sort((a, b) => a - b);
      const mid = Math.floor(n / 2);
      const median = n % 2 === 1 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
      const min = sorted[0];
      const max = sorted[n - 1];
      const gap = Math.abs(max - min);

      let stdev = 0;
      if (n > 1) {
        const variance = vals.reduce((a, b) => a + Math.pow(b - mean, 2), 0) / (n - 1);
        stdev = Math.sqrt(variance);
      }

      let cpk: number | null = null;
      let failQty = 0;

      for (let i = 0; i < n; i++) {
        const v = vals[i];
        if ((lowerLimit !== null && v < lowerLimit) || (upperLimit !== null && v > upperLimit)) {
          failQty++;
        }
      }

      const failRate = (failQty / n) * 100;
      const passRate = ((n - failQty) / n) * 100;

      if (stdev > 0) {
        const cpks: number[] = [];
        if (upperLimit !== null) cpks.push((upperLimit - mean) / (3 * stdev));
        if (lowerLimit !== null) cpks.push((mean - lowerLimit) / (3 * stdev));
        if (cpks.length > 0) {
          cpk = Math.min(...cpks);
        }
      }

      return {
        groupName,
        color,
        n,
        lowerLimit,
        upperLimit,
        failQty,
        failRate,
        mean,
        median,
        stdev,
        min,
        max,
        gap,
        cpk,
        passRate,
      };
    });
  }, [orderedSelectedGroups, groupDataMap, lowerLimit, upperLimit]);

  const sortedGroupStats = useMemo(() => {
    if (!tableSort) return groupStats;
    const { key, dir } = tableSort;
    const mult = dir === "asc" ? 1 : -1;
    return [...groupStats].sort((a, b) => {
      if (key === "groupName") {
        return a.groupName.localeCompare(b.groupName, undefined, { numeric: true }) * mult;
      }
      const va = a[key];
      const vb = b[key];
      if (va === null && vb === null) return 0;
      if (va === null) return 1;
      if (vb === null) return -1;
      return (va - vb) * mult;
    });
  }, [groupStats, tableSort]);

  const handleToggleTableSort = (key: SummarySortKey) => {
    setTableSort((prev) => {
      if (!prev || prev.key !== key) return { key, dir: "asc" };
      if (prev.dir === "asc") return { key, dir: "desc" };
      return null;
    });
  };

  // Date scatter plot dataset & SVG layout (X = Date, Y = Measured Value, each point = 1 measurement)
  const dateScatterData = useMemo(() => {
    if (dimension !== "date") {
      return null;
    }

    const rawPoints: {
      dateKey: string;
      timeStr: string;
      sn: string;
      config: string;
      box: string;
      value: number;
    }[] = [];

    for (let i = 0; i < dutRows.length; i++) {
      const r = dutRows[i];
      const dateKey = getRowDateKey(r);
      if (!selectedGroupSet.has(dateKey)) continue;
      const rawVal = getRowValue(r, activeHeader, itemRules);
      if (rawVal === undefined || rawVal === null || rawVal === "") continue;
      const num = parseFloat(String(rawVal).trim());
      if (isNaN(num) || !isFinite(num)) continue;

      const rawTime = getRowTimeRaw(r);
      const rawCfg = findFieldVal(r, ["Config"]).replace(/^Config[:\s]*/i, "").trim() || "(空白Config)";
      const rawBox = findFieldVal(r, ["BOX"]).replace(/^BOX[:\s]*/i, "").trim() || "(空白BOX)";

      rawPoints.push({
        dateKey,
        timeStr: formatDateTime(rawTime) || rawTime || dateKey,
        sn: String(r["SN"] || ""),
        config: rawCfg,
        box: rawBox,
        value: num,
      });
    }

    // Check whether all selected ISO dates share the same year -> format as MMDD (e.g. 1123, 1124)
    const years = new Set<string>();
    orderedSelectedGroups.forEach((d) => {
      const m = d.match(/^(\d{4})-\d{2}-\d{2}$/);
      if (m) years.add(m[1]);
    });
    const sameYear = years.size <= 1;

    // Color lookup maps for Config / BOX dot coloring
    const uniqueConfigs = Array.from(new Set(rawPoints.map((p) => p.config))).sort((a, b) =>
      a.localeCompare(b, undefined, { numeric: true })
    );
    const uniqueBoxes = Array.from(new Set(rawPoints.map((p) => p.box))).sort((a, b) =>
      a.localeCompare(b, undefined, { numeric: true })
    );
    const configColorMap = new Map<string, string>();
    uniqueConfigs.forEach((c, idx) => configColorMap.set(c, GROUP_COLORS[idx % GROUP_COLORS.length]));
    const boxColorMap = new Map<string, string>();
    uniqueBoxes.forEach((b, idx) => boxColorMap.set(b, GROUP_COLORS[idx % GROUP_COLORS.length]));

    // Determine Y-axis domain & clean ticks
    const allVals = rawPoints.map((p) => p.value);
    let autoMin = allVals.length > 0 ? Math.min(...allVals) : 0;
    let autoMax = allVals.length > 0 ? Math.max(...allVals) : 30;

    if (showDateSpecLines) {
      if (minSpec !== null && !isNaN(minSpec) && isFinite(minSpec)) {
        autoMin = Math.min(autoMin, minSpec);
      }
      if (maxSpec !== null && !isNaN(maxSpec) && isFinite(maxSpec)) {
        autoMax = Math.max(autoMax, maxSpec);
      }
    }

    const rawSpan = Math.max(autoMax - autoMin, 0.5);
    const parsedYMin = parseFloat(customYMin);
    const parsedYMax = parseFloat(customYMax);
    const parsedYStep = parseFloat(customYTickStep);

    const niceStep =
      !isNaN(parsedYStep) && parsedYStep > 0 ? parsedYStep : computeNiceStep(rawSpan, 5);

    const plotMinY = !isNaN(parsedYMin)
      ? parsedYMin
      : Math.floor((autoMin - rawSpan * 0.08) / niceStep) * niceStep;
    let plotMaxY =
      !isNaN(parsedYMax) && parsedYMax > plotMinY
        ? parsedYMax
        : Math.ceil((autoMax + rawSpan * 0.08) / niceStep) * niceStep;

    if (plotMaxY <= plotMinY) {
      plotMaxY = plotMinY + niceStep * 4;
    }

    // Build Y ticks
    const yTicks: number[] = [];
    const tickStart = !isNaN(parsedYMin)
      ? plotMinY
      : Math.ceil(plotMinY / niceStep - 1e-9) * niceStep;
    const maxTickCount = 40;
    for (let i = 0; i <= maxTickCount; i++) {
      const v = tickStart + i * niceStep;
      if (v > plotMaxY + niceStep * 1e-4) break;
      yTicks.push(Number(v.toFixed(6)));
    }
    if (yTicks.length === 0) {
      yTicks.push(plotMinY, plotMaxY);
    }

    // SVG dimensions (reserve a dedicated top Mean strip when daily mean is shown so numbers never sit next to dots)
    const numDates = orderedSelectedGroups.length;
    const svgWidth = Math.max(1200, 140 + numDates * 96);
    const padLeft = 86;
    const padRight = 38;
    const padTop = showDateMeanLine ? 78 : 44;
    const padBottom = 74;
    const plotH = 302;
    const svgHeight = padTop + plotH + padBottom;
    const plotW = svgWidth - padLeft - padRight;

    const valToY = (v: number) => {
      const ratio = (v - plotMinY) / (plotMaxY - plotMinY);
      return padTop + plotH - ratio * plotH;
    };

    const colW = plotW / Math.max(numDates, 1);
    const dotRadius = rawPoints.length > 200 ? 3.8 : rawPoints.length > 80 ? 4.5 : 5.5;
    const maxSpread = Math.min(colW * 0.34, 38);
    const stepX = dotRadius * 1.45;
    const minDist = dotRadius * 1.9;

    // Group raw points by date
    const byDate = new Map<string, typeof rawPoints>();
    orderedSelectedGroups.forEach((d) => byDate.set(d, []));
    rawPoints.forEach((pt) => {
      byDate.get(pt.dateKey)?.push(pt);
    });

    const columns = orderedSelectedGroups.map((dateKey, dateIdx) => {
      const cx = padLeft + colW * (dateIdx + 0.5);
      const dateLabel = formatDateAxisLabel(dateKey, sameYear);
      const pts = [...(byDate.get(dateKey) || [])].sort((a, b) => a.value - b.value);

      // Deterministic beeswarm placement so overlapping values gently separate horizontally
      const placed: { x: number; y: number }[] = [];
      const positionedPoints = pts.map((pt, ptIdx) => {
        const py = valToY(pt.value);
        let chosenX = cx;

        if (placed.length > 0) {
          const candidates: number[] = [0];
          const maxSteps = Math.max(1, Math.floor(maxSpread / stepX));
          for (let s = 1; s <= maxSteps; s++) {
            candidates.push(s * stepX, -s * stepX);
          }

          let foundClear = false;
          for (const off of candidates) {
            const tx = cx + off;
            let collides = false;
            for (let j = placed.length - 1; j >= 0; j--) {
              const dy = py - placed[j].y;
              if (Math.abs(dy) >= minDist) continue;
              const dx = tx - placed[j].x;
              if (dx * dx + dy * dy < minDist * minDist) {
                collides = true;
                break;
              }
            }
            if (!collides) {
              chosenX = tx;
              foundClear = true;
              break;
            }
          }

          if (!foundClear) {
            // Dense cluster fallback: pick candidate maximizing nearest-neighbor distance
            let bestOff = 0;
            let bestMinD2 = -1;
            for (const off of candidates) {
              const tx = cx + off;
              let minD2 = Infinity;
              for (let j = placed.length - 1; j >= 0; j--) {
                const dy = py - placed[j].y;
                if (Math.abs(dy) > minDist * 3) continue;
                const dx = tx - placed[j].x;
                const d2 = dx * dx + dy * dy;
                if (d2 < minD2) minD2 = d2;
              }
              if (minD2 > bestMinD2) {
                bestMinD2 = minD2;
                bestOff = off;
              }
            }
            chosenX = cx + bestOff;
          }
        }

        placed.push({ x: chosenX, y: py });

        let color = "#3b82f6";
        if (dateDotColorMode === "date") {
          color = GROUP_COLORS[dateIdx % GROUP_COLORS.length];
        } else if (dateDotColorMode === "config") {
          color = configColorMap.get(pt.config) || "#3b82f6";
        } else if (dateDotColorMode === "box") {
          color = boxColorMap.get(pt.box) || "#3b82f6";
        }

        return {
          ...pt,
          id: `${dateKey}-${ptIdx}-${pt.sn}`,
          dateLabel,
          px: chosenX,
          py,
          color,
        };
      });

      const meanVal =
        pts.length > 0 ? pts.reduce((acc, p) => acc + p.value, 0) / pts.length : null;
      const minVal = pts.length > 0 ? pts[0].value : null;
      const maxVal = pts.length > 0 ? pts[pts.length - 1].value : null;

      return {
        dateKey,
        dateLabel,
        cx,
        points: positionedPoints,
        meanVal,
        meanY: meanVal !== null ? valToY(meanVal) : null,
        minVal,
        maxVal,
        color: GROUP_COLORS[dateIdx % GROUP_COLORS.length],
      };
    });

    return {
      rawPoints,
      columns,
      yTicks,
      plotMinY,
      plotMaxY,
      valToY,
      svgWidth,
      svgHeight,
      padLeft,
      padRight,
      padTop,
      padBottom,
      plotW,
      plotH,
      colW,
      dotRadius,
      sameYear,
      uniqueConfigs,
      uniqueBoxes,
      configColorMap,
      boxColorMap,
    };
  }, [
    dimension,
    dutRows,
    activeHeader,
    itemRules,
    orderedSelectedGroups,
    selectedGroupSet,
    minSpec,
    maxSpec,
    showDateSpecLines,
    showDateMeanLine,
    customYMin,
    customYMax,
    customYTickStep,
    dateDotColorMode,
  ]);

  // Bins for histogram chart with customizable X-domain & Bin Width
  const histogramBins = useMemo(() => {
    const allVals: number[] = [];
    orderedSelectedGroups.forEach((g) => {
      const arr = groupDataMap.get(g) || [];
      allVals.push(...arr);
    });

    let autoMin = allVals.length > 0 ? Math.min(...allVals) : 0;
    let autoMax = allVals.length > 0 ? Math.max(...allVals) : 20;

    if (minSpec !== null && !isNaN(minSpec)) {
      autoMin = Math.min(autoMin, minSpec);
    }
    if (maxSpec !== null && !isNaN(maxSpec)) {
      autoMax = Math.max(autoMax, maxSpec);
    }

    const span = Math.max(autoMax - autoMin, 0.5);

    const parsedXMin = parseFloat(customXMin);
    const parsedXMax = parseFloat(customXMax);

    const plotMinX = !isNaN(parsedXMin) ? parsedXMin : autoMin - span * 0.08;
    const plotMaxX =
      !isNaN(parsedXMax) && parsedXMax > plotMinX ? parsedXMax : autoMax + span * 0.08;

    const domainSpan = Math.max(plotMaxX - plotMinX, 0.001);

    const parsedBinW = parseFloat(customBinWidth);
    let binWidth = 0;
    let numBins = 0;

    if (!isNaN(parsedBinW) && parsedBinW > 0) {
      binWidth = parsedBinW;
      numBins = Math.max(1, Math.min(120, Math.ceil(domainSpan / binWidth)));
    } else {
      numBins = Math.max(8, Math.min(16, Math.ceil(Math.sqrt(allVals.length || 1)) + 4));
      binWidth = domainSpan / numBins;
    }

    const bins: {
      label: string;
      bMin: number;
      bMax: number;
      mid: number;
      counts: Record<string, number>;
    }[] = [];

    for (let i = 0; i < numBins; i++) {
      const bMin = plotMinX + i * binWidth;
      const bMax = bMin + binWidth;
      const mid = (bMin + bMax) / 2;
      const counts: Record<string, number> = {};
      orderedSelectedGroups.forEach((g) => (counts[g] = 0));

      bins.push({
        label: Number(mid.toFixed(2)).toString(),
        bMin,
        bMax,
        mid,
        counts,
      });
    }

    // Distribute values per group into bins in O(1) per value
    orderedSelectedGroups.forEach((g) => {
      const vals = groupDataMap.get(g) || [];
      for (let k = 0; k < vals.length; k++) {
        const v = vals[k];
        let idx = Math.floor((v - plotMinX) / binWidth);
        if (idx < 0) idx = 0;
        else if (idx >= numBins) idx = numBins - 1;
        bins[idx].counts[g]++;
      }
    });

    return { bins, binWidth, plotMinX, plotMaxX, hasData: allVals.length > 0 };
  }, [
    orderedSelectedGroups,
    groupDataMap,
    minSpec,
    maxSpec,
    customXMin,
    customXMax,
    customBinWidth,
  ]);

  const chartRef = useRef<HTMLDivElement>(null);

  // Export comparison table to Excel
  const handleExportExcel = () => {
    const summaryRows = sortedGroupStats.map((s) => ({
      [DIMENSION_LABELS[dimension]]: s.groupName,
      CPK: s.cpk !== null ? Number(s.cpk.toFixed(2)) : "N/A",
      樣本數: s.n,
      "Lower limit": s.lowerLimit !== null ? s.lowerLimit : "",
      "Upper limit": s.upperLimit !== null ? s.upperLimit : "",
      "Fail Qty": s.failQty,
      "Fail rate(%)": s.failRate !== null ? `${s.failRate.toFixed(2)}%` : "",
      Min: s.min !== null ? Number(s.min.toFixed(2)) : "",
      Max: s.max !== null ? Number(s.max.toFixed(2)) : "",
      Mean: s.mean !== null ? Number(s.mean.toFixed(2)) : "",
      Median: s.median !== null ? Number(s.median.toFixed(2)) : "",
      STDEV: s.stdev !== null ? Number(s.stdev.toFixed(3)) : "",
    }));

    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(summaryRows);
    XLSX.utils.book_append_sheet(wb, ws, "Compare_Summary");

    if (dimension === "date" && dateScatterData && dateScatterData.rawPoints.length > 0) {
      const rawPointRows = dateScatterData.rawPoints.map((pt) => ({
        日期: pt.dateKey,
        完整時間: pt.timeStr,
        SN: pt.sn,
        Config: pt.config,
        BOX: pt.box,
        測項: activeHeader,
        量測值: pt.value,
      }));
      const wsRaw = XLSX.utils.json_to_sheet(rawPointRows);
      XLSX.utils.book_append_sheet(wb, wsRaw, "Date_Raw_Points");
    }

    XLSX.writeFile(
      wb,
      `${modePrefix}_Compare_${dimension === "date" ? "ByDate_" : ""}${activeHeader}.xlsx`
    );
  };

  // Export comparison chart image
  const handleExportPNG = async () => {
    if (!chartRef.current) return;
    try {
      const canvas = await html2canvas(chartRef.current, {
        scale: 2,
        backgroundColor: "#ffffff",
      });
      const image = canvas.toDataURL("image/png");
      const a = document.createElement("a");
      a.href = image;
      a.download = `${modePrefix}_Compare_${dimension === "date" ? "ByDate_" : ""}${activeHeader}.png`;
      a.click();
    } catch (err) {
      console.error("Export PNG failed", err);
    }
  };

  // Filtered headers for the dropdown search
  const filteredRfHeaders = useMemo(() => {
    if (!itemSearchText.trim()) return rfHeaders;
    const q = itemSearchText.toLowerCase().trim();
    return rfHeaders.filter((h) => {
      const formatted = isWifiTab ? formatWifiHeader(h) : formatLteHeader(h);
      return h.toLowerCase().includes(q) || formatted.toLowerCase().includes(q);
    });
  }, [rfHeaders, itemSearchText, isWifiTab]);

  // Compute clean integer Y-axis ticks & upper bound so every gridline aligns exactly with bar heights
  const { maxYCount, histogramYTicks } = useMemo(() => {
    let maxData = 1;
    histogramBins.bins.forEach((b) => {
      Object.values(b.counts).forEach((cnt) => {
        const num = Number(cnt);
        if (num > maxData) maxData = num;
      });
    });

    const paddedMax = Math.max(1, Math.ceil(maxData * 1.15));
    const step = Math.max(1, Math.round(computeNiceStep(paddedMax, 6)));
    const topTick = Math.max(step, Math.ceil(paddedMax / step) * step);

    const ticks: number[] = [];
    for (let v = 0; v <= topTick; v += step) {
      ticks.push(v);
    }
    return { maxYCount: topTick, histogramYTicks: ticks };
  }, [histogramBins]);

  return (
    <div className="flex-1 flex flex-col bg-gray-50 overflow-y-auto p-3 sm:p-4 min-h-0">
      <div className="w-full space-y-4">
        {/* Top Header & Dimension Selection Bar */}
        <div className="bg-white border border-gray-300 rounded-lg p-4 shadow-2xs flex flex-col lg:flex-row items-start lg:items-center justify-between gap-4">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-gray-900 flex items-center gap-2">
              {dimension === "date" ? (
                <Calendar size={20} className="text-blue-600" />
              ) : (
                <BarChart3 size={20} className="text-blue-600" />
              )}
              <span>
                {dimension === "date"
                  ? `${modePrefix} COMPARE (依日期散佈比較)`
                  : `${modePrefix} COMPARE (多組數據與 BOX / CONFIG 跨組對比)`}
              </span>
            </h2>
            <p className="text-gray-500 text-sm mt-0.5">
              {dimension === "date"
                ? "依據 DATA 分頁數據，X 軸為日期、Y 軸為量測值，每一個量測值繪製為一個點，便於追蹤每日分佈與漂移。"
                : "依據 DATA 分頁數據，選擇測項後以 Config、BOX 或日期切換比較直方圖與數據分佈。"}
            </p>
          </div>

          <div className="flex items-center gap-2 flex-wrap w-full lg:w-auto">
            {dateRangeFilterNode}
            {/* Dimension selector */}
            <div className="flex items-center gap-1 bg-gray-100 p-1 rounded-md border border-gray-300">
              <span className="text-sm font-semibold text-gray-600 px-2 flex items-center gap-1">
                <Layers size={14} />
                分組維度:
              </span>
              {(["config_box", "config", "box", "date"] as GroupByDimension[]).map((id) => ({
                id,
                label: DIMENSION_LABELS[id],
              })).map((item) => (
                <button
                  key={item.id}
                  onClick={() => {
                    setHoveredDatePoint(null);
                    setHoveredDateMean(null);
                    setDimension(item.id as GroupByDimension);
                  }}
                  className={`px-2.5 py-1 text-sm font-medium rounded transition-colors cursor-pointer ${
                    dimension === item.id
                      ? "bg-white text-blue-700 font-bold shadow-2xs border border-gray-200"
                      : "text-gray-600 hover:text-gray-900 hover:bg-gray-200/60"
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>

            {/* Chart Style selector */}
            {dimension === "date" ? (
              <div className="flex items-center gap-1 bg-gray-100 p-1 rounded-md border border-gray-300 flex-wrap">
                <span className="text-sm font-semibold text-gray-600 px-2 flex items-center gap-1">
                  <Calendar size={14} />
                  點位顏色:
                </span>
                {[
                  { id: "single", label: "單一藍色" },
                  { id: "date", label: "依日期" },
                  { id: "config", label: "依 Config" },
                  { id: "box", label: "依 BOX" },
                ].map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setDateDotColorMode(opt.id as DateDotColorMode)}
                    className={`px-2.5 py-1 text-sm font-medium rounded transition-colors cursor-pointer ${
                      dateDotColorMode === opt.id
                        ? "bg-white text-blue-700 font-bold shadow-2xs border border-gray-200"
                        : "text-gray-600 hover:text-gray-900 hover:bg-gray-200/60"
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            ) : (
              <div className="flex items-center gap-1 bg-gray-100 p-1 rounded-md border border-gray-300">
                <span className="text-sm font-semibold text-gray-600 px-2 flex items-center gap-1">
                  <BarChart3 size={14} />
                  樣式:
                </span>
                <button
                  type="button"
                  onClick={() => setBarDisplayMode("overlay")}
                  className={`px-2.5 py-1 text-sm font-medium rounded transition-colors cursor-pointer ${
                    barDisplayMode === "overlay"
                      ? "bg-white text-blue-700 font-bold shadow-2xs border border-gray-200"
                      : "text-gray-600 hover:text-gray-900 hover:bg-gray-200/60"
                  }`}
                >
                  透明相疊
                </button>
                <button
                  type="button"
                  onClick={() => setBarDisplayMode("sideBySide")}
                  className={`px-2.5 py-1 text-sm font-medium rounded transition-colors cursor-pointer ${
                    barDisplayMode === "sideBySide"
                      ? "bg-white text-blue-700 font-bold shadow-2xs border border-gray-200"
                      : "text-gray-600 hover:text-gray-900 hover:bg-gray-200/60"
                  }`}
                >
                  並排顯示
                </button>
              </div>
            )}

            {/* Export buttons */}
            <button
              onClick={handleExportExcel}
              className="flex items-center gap-1.5 px-3.5 py-1.5 text-sm font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs cursor-pointer"
              title="匯出比較數據成 Excel 表格"
            >
              <FileSpreadsheet size={15} className="text-green-600" />
              匯出 Excel
            </button>
            <button
              onClick={handleExportPNG}
              className="flex items-center gap-1.5 px-3.5 py-1.5 text-sm font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs cursor-pointer"
              title="將圖表導出成 PNG 圖片"
            >
              <Download size={15} className="text-blue-600" />
              導出圖表圖片
            </button>
          </div>
        </div>

        {/* Test Item & Multi-Group Checkbox Control Panel */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
          {/* Test Item Selection Box (4 cols) */}
          <div className="lg:col-span-4 bg-white border border-gray-300 rounded-lg p-3.5 shadow-2xs flex flex-col gap-2">
            <label className="text-sm font-bold text-gray-800 flex items-center justify-between gap-2">
              <span className="flex items-center gap-1.5">
                <Sparkles size={15} className="text-blue-600" />
                選擇比較測項 ({filteredRfHeaders.length})
              </span>
              {activeHeader && (
                <span className="text-xs font-mono text-blue-700 bg-blue-50 px-2 py-0.5 rounded border border-blue-200">
                  {isWifiTab ? formatWifiHeader(activeHeader) : formatLteHeader(activeHeader)}
                </span>
              )}
            </label>

            <input
              type="text"
              placeholder="搜尋測項名稱..."
              value={itemSearchText}
              onChange={(e) => setItemSearchText(e.target.value)}
              className="w-full px-2.5 py-1.5 text-sm border border-gray-300 rounded focus:ring-1 focus:ring-blue-500"
            />

            <select
              value={activeHeader}
              onChange={(e) => setSelectedHeader(e.target.value)}
              size={6}
              className="w-full border border-gray-300 rounded text-sm font-mono p-1 bg-white focus:ring-1 focus:ring-blue-500 overflow-y-auto"
            >
              {filteredRfHeaders.map((h) => {
                const formatted = isWifiTab ? formatWifiHeader(h) : formatLteHeader(h);
                return (
                  <option key={h} value={h} className="p-1 hover:bg-blue-50 cursor-pointer">
                    {formatted !== h ? `${formatted} (${h})` : h}
                  </option>
                );
              })}
            </select>

            {/* Spec Limits Display */}
            <div className="mt-1 p-2 bg-gray-50 rounded border border-gray-200 text-sm flex items-center justify-between font-mono">
              <span>LSL (LL 下限): <strong className="text-red-600">{minSpec !== null ? minSpec : "未設定"}</strong></span>
              <span>USL (UL 上限): <strong className="text-amber-600">{maxSpec !== null ? maxSpec : "未設定"}</strong></span>
            </div>
          </div>

          {/* Group Multi-Select Panel (8 cols) */}
          <div className="lg:col-span-8 bg-white border border-gray-300 rounded-lg p-3.5 shadow-2xs flex flex-col gap-2">
            <div className="flex items-center justify-between border-b border-gray-200 pb-2">
              <span className="text-sm font-bold text-gray-800 flex items-center gap-1.5">
                <Filter size={15} className="text-teal-600" />
                {dimension === "date"
                  ? `勾選比較日期 (共 ${availableGroups.length} 天 / 已選 ${orderedSelectedGroups.length} 天)`
                  : `勾選比較群組 (共 ${availableGroups.length} 組 / 已選 ${orderedSelectedGroups.length} 組)`}
              </span>
              <div className="flex items-center gap-2.5">
                <button
                  type="button"
                  onClick={() => setSelectedGroups(availableGroups)}
                  className="text-sm text-blue-600 hover:text-blue-800 flex items-center gap-1 font-medium cursor-pointer"
                >
                  <CheckSquare size={14} />
                  全選
                </button>
                <button
                  type="button"
                  onClick={() => setSelectedGroups([])}
                  className="text-sm text-gray-500 hover:text-gray-700 flex items-center gap-1 font-medium cursor-pointer"
                >
                  <Square size={14} />
                  全取消
                </button>
              </div>
            </div>

            <div className="max-h-40 overflow-y-auto grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 xl:grid-cols-4 2xl:grid-cols-5 gap-1.5 pt-1">
              {availableGroups.map((groupKey, idx) => {
                const isChecked = selectedGroupSet.has(groupKey);
                const color = GROUP_COLORS[idx % GROUP_COLORS.length];
                const count = (groupDataMap.get(groupKey) || []).length;

                return (
                  <label
                    key={groupKey}
                    className={`flex items-center gap-2 p-1.5 rounded border text-sm font-medium cursor-pointer transition-colors ${
                      isChecked
                        ? "bg-blue-50/50 border-blue-300 text-gray-900"
                        : "bg-gray-50 border-gray-200 text-gray-400 hover:bg-gray-100"
                    }`}
                  >
                    <input
                      type="checkbox"
                      checked={isChecked}
                      onChange={(e) => {
                        if (e.target.checked) {
                          setSelectedGroups((prev) => [...prev, groupKey]);
                        } else {
                          setSelectedGroups((prev) => prev.filter((g) => g !== groupKey));
                        }
                      }}
                      className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 accent-blue-600 cursor-pointer"
                    />
                    <span
                      className="w-3 h-3 rounded-xs shrink-0 border border-black/20"
                      style={{ backgroundColor: color }}
                    />
                    <span className="truncate flex-1 font-mono" title={groupKey}>
                      {groupKey}
                    </span>
                    <span className="text-xs bg-gray-200 text-gray-700 px-1.5 rounded-full font-mono shrink-0">
                      N={count}
                    </span>
                  </label>
                );
              })}
            </div>
          </div>
        </div>

        {/* Main Compare Chart Section */}
        <div ref={chartRef} className="bg-white border border-gray-300 rounded-lg p-4 shadow-sm space-y-4">
          <div className="flex items-center justify-between border-b border-gray-200 pb-3 flex-wrap gap-2">
            <div>
              <h3 className="font-bold text-gray-900 text-base flex items-center gap-2 flex-wrap">
                <span>{activeHeader}</span>
                {minSpec !== null && <span className="text-sm font-bold text-red-600">LL (LSL): {minSpec}</span>}
                {maxSpec !== null && <span className="text-sm font-bold text-amber-600">UL (USL): {maxSpec}</span>}
              </h3>
              <p className="text-gray-500 text-sm mt-0.5">
                {dimension === "date"
                  ? "依日期量測值散佈點圖 (Y 軸：量測值 Measure Value，X 軸：日期 Date，每個點代表單筆量測值)"
                  : "各 Config / BOX 群組數值分佈比較直方圖 (含 LL/UL 規格虛線標記)"}
              </p>
            </div>
            <div className="flex items-center gap-3 text-sm text-gray-500 font-mono">
              {dimension === "date" && dateScatterData ? (
                <span className="text-sm text-blue-800 bg-blue-50 px-2.5 py-1 rounded border border-blue-200 font-semibold">
                  已選 {dateScatterData.columns.length} 個日期 / 繪製 {dateScatterData.rawPoints.length} 個量測點
                </span>
              ) : (
                <span className="text-sm text-blue-800 bg-blue-50 px-2.5 py-1 rounded border border-blue-200 font-semibold">
                  一格組距 = {histogramBins.binWidth.toFixed(2)} (共 {histogramBins.bins.length} 格)
                </span>
              )}
              <span>總數據點 N = {dutRows.length}</span>
            </div>
          </div>

          {/* Axis Customization Toolbar */}
          {dimension === "date" ? (
            <div className="bg-gray-50 border border-gray-300 rounded-md p-2.5 flex flex-wrap items-center gap-2.5 text-sm">
              <div className="flex items-center gap-1.5 font-bold text-gray-800 shrink-0 pr-1">
                <Sliders size={14} className="text-blue-600" />
                <span>Y 軸與圖表自訂設定:</span>
              </div>

              <div className="flex items-center gap-1">
                <label className="text-gray-600 font-semibold">Y 下限 (Min):</label>
                <input
                  type="number"
                  step="any"
                  placeholder="Auto"
                  value={customYMin}
                  onChange={(e) => setCustomYMin(e.target.value)}
                  className="w-24 px-2 py-1 bg-white border border-gray-300 rounded text-sm font-mono focus:ring-1 focus:ring-blue-500"
                />
              </div>

              <div className="flex items-center gap-1">
                <label className="text-gray-600 font-semibold">Y 上限 (Max):</label>
                <input
                  type="number"
                  step="any"
                  placeholder="Auto"
                  value={customYMax}
                  onChange={(e) => setCustomYMax(e.target.value)}
                  className="w-24 px-2 py-1 bg-white border border-gray-300 rounded text-sm font-mono focus:ring-1 focus:ring-blue-500"
                />
              </div>

              <div className="flex items-center gap-1">
                <label className="text-gray-600 font-semibold">Y 刻度間隔:</label>
                <input
                  type="number"
                  step="any"
                  placeholder="Auto"
                  value={customYTickStep}
                  onChange={(e) => setCustomYTickStep(e.target.value)}
                  className="w-24 px-2 py-1 bg-white border border-gray-300 rounded text-sm font-mono focus:ring-1 focus:ring-blue-500"
                />
              </div>

              <label className="flex items-center gap-1.5 px-2.5 py-1 bg-white border border-gray-300 rounded cursor-pointer select-none hover:bg-gray-100">
                <input
                  type="checkbox"
                  checked={showDateSpecLines}
                  onChange={(e) => setShowDateSpecLines(e.target.checked)}
                  className="accent-blue-600 cursor-pointer"
                />
                <span className="text-gray-700 font-medium">顯示 LL/UL 規格線</span>
              </label>

              <label className="flex items-center gap-1.5 px-2.5 py-1 bg-white border border-gray-300 rounded cursor-pointer select-none hover:bg-gray-100">
                <input
                  type="checkbox"
                  checked={showDateMeanLine}
                  onChange={(e) => {
                    setShowDateMeanLine(e.target.checked);
                    if (!e.target.checked) setHoveredDateMean(null);
                  }}
                  className="accent-amber-600 cursor-pointer"
                />
                <span className="text-gray-700 font-medium">顯示每日平均線</span>
              </label>

              {(customYMin || customYMax || customYTickStep) && (
                <button
                  type="button"
                  onClick={() => {
                    setCustomYMin("");
                    setCustomYMax("");
                    setCustomYTickStep("");
                  }}
                  className="flex items-center gap-1 px-2.5 py-1 text-sm text-rose-700 bg-rose-50 border border-rose-200 rounded hover:bg-rose-100 transition-colors cursor-pointer font-medium ml-auto"
                  title="重置所有自訂 Y 軸設定為自動"
                >
                  <RotateCcw size={13} />
                  重置為自動
                </button>
              )}
            </div>
          ) : (
            <div className="bg-gray-50 border border-gray-300 rounded-md p-2.5 flex flex-wrap items-center gap-2.5 text-sm">
              <div className="flex items-center gap-1.5 font-bold text-gray-800 shrink-0 pr-1">
                <Sliders size={15} className="text-blue-600" />
                <span>X 軸與組距自訂設定:</span>
              </div>

              <div className="flex items-center gap-1">
                <label className="text-gray-600 font-semibold">組距 (一格寬):</label>
                <input
                  type="number"
                  step="any"
                  placeholder="Auto"
                  value={customBinWidth}
                  onChange={(e) => setCustomBinWidth(e.target.value)}
                  className="w-24 px-2 py-1 bg-white border border-gray-300 rounded text-sm font-mono focus:ring-1 focus:ring-blue-500"
                />
              </div>

              <div className="flex items-center gap-1">
                <label className="text-gray-600 font-semibold">X 下限 (Min):</label>
                <input
                  type="number"
                  step="any"
                  placeholder="Auto"
                  value={customXMin}
                  onChange={(e) => setCustomXMin(e.target.value)}
                  className="w-24 px-2 py-1 bg-white border border-gray-300 rounded text-sm font-mono focus:ring-1 focus:ring-blue-500"
                />
              </div>

              <div className="flex items-center gap-1">
                <label className="text-gray-600 font-semibold">X 上限 (Max):</label>
                <input
                  type="number"
                  step="any"
                  placeholder="Auto"
                  value={customXMax}
                  onChange={(e) => setCustomXMax(e.target.value)}
                  className="w-24 px-2 py-1 bg-white border border-gray-300 rounded text-sm font-mono focus:ring-1 focus:ring-blue-500"
                />
              </div>

              <div className="flex items-center gap-1">
                <label className="text-gray-600 font-semibold">X 刻度間隔:</label>
                <input
                  type="number"
                  step="any"
                  placeholder="Auto"
                  value={customXTickStep}
                  onChange={(e) => setCustomXTickStep(e.target.value)}
                  className="w-24 px-2 py-1 bg-white border border-gray-300 rounded text-sm font-mono focus:ring-1 focus:ring-blue-500"
                />
              </div>

              {(customBinWidth || customXMin || customXMax || customXTickStep) && (
                <button
                  type="button"
                  onClick={() => {
                    setCustomBinWidth("");
                    setCustomXMin("");
                    setCustomXMax("");
                    setCustomXTickStep("");
                  }}
                  className="flex items-center gap-1 px-2.5 py-1 text-sm text-rose-700 bg-rose-50 border border-rose-200 rounded hover:bg-rose-100 transition-colors cursor-pointer font-medium ml-auto"
                  title="重置所有自訂 X 軸與組距設定為自動"
                >
                  <RotateCcw size={13} />
                  重置為自動
                </button>
              )}
            </div>
          )}

          {/* Upper Legend */}
          {dimension === "date" && dateScatterData ? (
            <div className="flex flex-wrap items-center gap-x-4 gap-y-2 px-3 py-2 bg-gray-50 rounded border border-gray-200">
              {dateDotColorMode === "single" && (
                <div className="flex items-center gap-2 text-sm font-mono">
                  <span className="w-3 h-3 rounded-full bg-blue-500 border border-blue-700/30 shrink-0" />
                  <span className="font-semibold text-gray-800">單筆量測值</span>
                  <span className="text-gray-500 text-xs">
                    (共 {dateScatterData.rawPoints.length} 點)
                  </span>
                </div>
              )}
              {dateDotColorMode === "date" &&
                dateScatterData.columns.map((col) => (
                  <div key={col.dateKey} className="flex items-center gap-2 text-sm font-mono">
                    <span
                      className="w-3 h-3 rounded-full border border-black/20 shrink-0"
                      style={{ backgroundColor: col.color }}
                    />
                    <span className="font-semibold text-gray-800">{col.dateKey}</span>
                    <span className="text-gray-500 text-xs">(N={col.points.length})</span>
                  </div>
                ))}
              {dateDotColorMode === "config" &&
                dateScatterData.uniqueConfigs.map((cfg) => (
                  <div key={cfg} className="flex items-center gap-2 text-sm font-mono">
                    <span
                      className="w-3 h-3 rounded-full border border-black/20 shrink-0"
                      style={{ backgroundColor: dateScatterData.configColorMap.get(cfg) }}
                    />
                    <span className="font-semibold text-gray-800">{cfg}</span>
                  </div>
                ))}
              {dateDotColorMode === "box" &&
                dateScatterData.uniqueBoxes.map((box) => (
                  <div key={box} className="flex items-center gap-2 text-sm font-mono">
                    <span
                      className="w-3 h-3 rounded-full border border-black/20 shrink-0"
                      style={{ backgroundColor: dateScatterData.boxColorMap.get(box) }}
                    />
                    <span className="font-semibold text-gray-800">{box}</span>
                  </div>
                ))}
              {showDateMeanLine && (
                <div className="flex items-center gap-2 text-sm font-mono ml-auto bg-amber-50 border border-amber-200 px-2.5 py-0.5 rounded">
                  <span className="inline-flex items-center">
                    <span className="w-2.5 h-0.5 bg-amber-600 inline-block" />
                    <span className="w-2.5 h-2.5 bg-amber-500 border border-amber-800 rotate-45 inline-block -mx-0.5" />
                    <span className="w-2.5 h-0.5 bg-amber-600 inline-block" />
                  </span>
                  <span className="font-semibold text-amber-900">每日平均 (Mean)</span>
                  <span className="text-xs text-amber-700 font-sans">數值獨立列於圖表上方</span>
                </div>
              )}
            </div>
          ) : (
            <div className="flex flex-wrap items-center gap-x-4 gap-y-2 px-3 py-2 bg-gray-50 rounded border border-gray-200">
              {orderedSelectedGroups.map((gKey, idx) => {
                const color = GROUP_COLORS[idx % GROUP_COLORS.length];
                const cnt = (groupDataMap.get(gKey) || []).length;
                return (
                  <div key={gKey} className="flex items-center gap-2 text-sm font-mono">
                    <span
                      className="w-3.5 h-3.5 rounded-xs border border-gray-400 shrink-0"
                      style={{ backgroundColor: color }}
                    />
                    <span className="font-semibold text-gray-800">{gKey}</span>
                    <span className="text-gray-500 text-xs">(N={cnt})</span>
                  </div>
                );
              })}
            </div>
          )}

          {/* Chart Body: Date Scatter Plot OR Multi-Group Histogram */}
          {orderedSelectedGroups.length === 0 ? (
            <div className="py-16 text-center text-gray-400 text-sm">
              {dimension === "date"
                ? "請在上方勾選至少一個日期以進行比較。"
                : "請在上方勾選至少一個群組以進行比較。"}
            </div>
          ) : dimension === "date" && dateScatterData ? (
            dateScatterData.rawPoints.length === 0 ? (
              <div className="py-16 text-center text-gray-400 text-sm">
                當前選取之測項或日期無有效的量測數據點。
              </div>
            ) : (
              <div
                className="bg-[#ffffff] border border-gray-300 rounded p-3 overflow-x-auto"
                onMouseLeave={() => {
                  setHoveredDatePoint(null);
                  setHoveredDateMean(null);
                }}
              >
                <div className="relative inline-block min-w-full">
                  <svg
                    viewBox={`0 0 ${dateScatterData.svgWidth} ${dateScatterData.svgHeight}`}
                    className="w-full h-auto select-none block"
                    style={{
                      minWidth: `${Math.min(dateScatterData.svgWidth, 720)}px`,
                      maxHeight: "560px",
                    }}
                  >
                  {/* Top Title (matching user reference layout) */}
                  <text
                    x={dateScatterData.padLeft - 4}
                    y={22}
                    textAnchor="start"
                    fontSize="13"
                    fontWeight="bold"
                    fill="#111827"
                    fontFamily="sans-serif"
                  >
                    {activeHeader}
                  </text>

                  {/* Subtle horizontal gridlines & Y-axis ticks */}
                  {dateScatterData.yTicks.map((yVal, idx) => {
                    const py = dateScatterData.valToY(yVal);
                    if (
                      py < dateScatterData.padTop - 2 ||
                      py > dateScatterData.padTop + dateScatterData.plotH + 2
                    ) {
                      return null;
                    }
                    return (
                      <g key={`date-ygrid-${idx}`}>
                        <line
                          x1={dateScatterData.padLeft}
                          y1={py}
                          x2={dateScatterData.padLeft + dateScatterData.plotW}
                          y2={py}
                          stroke="#f1f5f9"
                          strokeWidth="1"
                        />
                        <text
                          x={dateScatterData.padLeft - 12}
                          y={py + 4.5}
                          textAnchor="end"
                          fontSize="13"
                          fill="#4b5563"
                          fontFamily="sans-serif"
                        >
                          {formatTickValue(yVal)}
                        </text>
                      </g>
                    );
                  })}

                  {/* L-shaped X & Y Axes (clean style matching reference image) */}
                  <line
                    x1={dateScatterData.padLeft}
                    y1={dateScatterData.padTop}
                    x2={dateScatterData.padLeft}
                    y2={dateScatterData.padTop + dateScatterData.plotH}
                    stroke="#6b7280"
                    strokeWidth="1.5"
                  />
                  <line
                    x1={dateScatterData.padLeft}
                    y1={dateScatterData.padTop + dateScatterData.plotH}
                    x2={dateScatterData.padLeft + dateScatterData.plotW}
                    y2={dateScatterData.padTop + dateScatterData.plotH}
                    stroke="#6b7280"
                    strokeWidth="1.5"
                  />

                  {/* Y-axis Title: Measure Value */}
                  <text
                    x={22}
                    y={dateScatterData.padTop + dateScatterData.plotH / 2}
                    textAnchor="middle"
                    fontSize="14"
                    fill="#4b5563"
                    fontFamily="sans-serif"
                    transform={`rotate(-90, 22, ${dateScatterData.padTop + dateScatterData.plotH / 2})`}
                  >
                    Measure Value
                  </text>

                  {/* X-axis Title: Date */}
                  <text
                    x={dateScatterData.padLeft + dateScatterData.plotW / 2}
                    y={dateScatterData.svgHeight - 14}
                    textAnchor="middle"
                    fontSize="14"
                    fill="#4b5563"
                    fontFamily="sans-serif"
                  >
                    Date
                  </text>

                  {/* Horizontal Spec Lines (LL / UL) */}
                  {showDateSpecLines && minSpec !== null && !isNaN(minSpec) && (() => {
                    const py = dateScatterData.valToY(minSpec);
                    if (
                      py >= dateScatterData.padTop &&
                      py <= dateScatterData.padTop + dateScatterData.plotH
                    ) {
                      return (
                        <g>
                          <line
                            x1={dateScatterData.padLeft}
                            y1={py}
                            x2={dateScatterData.padLeft + dateScatterData.plotW}
                            y2={py}
                            stroke="#ef4444"
                            strokeWidth="1.6"
                            strokeDasharray="6 4"
                          />
                          <text
                            x={dateScatterData.padLeft + dateScatterData.plotW - 4}
                            y={py - 5}
                            textAnchor="end"
                            fontSize="11"
                            fontWeight="bold"
                            fill="#ef4444"
                            fontFamily="monospace"
                          >
                            LL {minSpec}
                          </text>
                        </g>
                      );
                    }
                    return null;
                  })()}

                  {showDateSpecLines && maxSpec !== null && !isNaN(maxSpec) && (() => {
                    const py = dateScatterData.valToY(maxSpec);
                    if (
                      py >= dateScatterData.padTop &&
                      py <= dateScatterData.padTop + dateScatterData.plotH
                    ) {
                      return (
                        <g>
                          <line
                            x1={dateScatterData.padLeft}
                            y1={py}
                            x2={dateScatterData.padLeft + dateScatterData.plotW}
                            y2={py}
                            stroke="#f59e0b"
                            strokeWidth="1.6"
                            strokeDasharray="6 4"
                          />
                          <text
                            x={dateScatterData.padLeft + dateScatterData.plotW - 4}
                            y={py - 5}
                            textAnchor="end"
                            fontSize="11"
                            fontWeight="bold"
                            fill="#d97706"
                            fontFamily="monospace"
                          >
                            UL {maxSpec}
                          </text>
                        </g>
                      );
                    }
                    return null;
                  })()}

                  {/* Dedicated Top Daily Mean Summary Band (completely separated from dot plot area) */}
                  {showDateMeanLine && (() => {
                    const stripY = 34;
                    const stripH = 28;
                    const stripCenterY = stripY + stripH / 2;
                    return (
                      <g>
                        {/* Band container */}
                        <rect
                          x={dateScatterData.padLeft}
                          y={stripY}
                          width={dateScatterData.plotW}
                          height={stripH}
                          rx="4"
                          fill="#fffbeb"
                          stroke="#fde68a"
                          strokeWidth="1.2"
                        />
                        {/* Left row label */}
                        <g>
                          <polygon
                            points={`${dateScatterData.padLeft - 68},${stripCenterY - 4.5} ${dateScatterData.padLeft - 63.5},${stripCenterY} ${dateScatterData.padLeft - 68},${stripCenterY + 4.5} ${dateScatterData.padLeft - 72.5},${stripCenterY}`}
                            fill="#f59e0b"
                            stroke="#b45309"
                            strokeWidth="1"
                          />
                          <text
                            x={dateScatterData.padLeft - 10}
                            y={stripCenterY + 4}
                            textAnchor="end"
                            fontSize="12"
                            fontWeight="bold"
                            fill="#92400e"
                            fontFamily="sans-serif"
                          >
                            每日平均
                          </text>
                        </g>

                        {/* Per-date Mean values aligned directly above each date column */}
                        {dateScatterData.columns.map((col, idx) => {
                          const isHoveredMean = hoveredDateMean?.dateKey === col.dateKey;
                          const cellLeft = dateScatterData.padLeft + idx * dateScatterData.colW;
                          const hasMean = col.meanVal !== null && col.meanY !== null;

                          return (
                            <g
                              key={`mean-header-${col.dateKey}`}
                              className={hasMean ? "cursor-pointer" : undefined}
                              onMouseEnter={
                                hasMean
                                  ? () => {
                                      setHoveredDatePoint(null);
                                      setHoveredDateMean({
                                        dateKey: col.dateKey,
                                        dateLabel: col.dateLabel,
                                        meanVal: col.meanVal as number,
                                        minVal: col.minVal as number,
                                        maxVal: col.maxVal as number,
                                        count: col.points.length,
                                        svgX: col.cx,
                                        svgY: col.meanY as number,
                                        svgWidth: dateScatterData.svgWidth,
                                        svgHeight: dateScatterData.svgHeight,
                                      });
                                    }
                                  : undefined
                              }
                              onMouseLeave={hasMean ? () => setHoveredDateMean(null) : undefined}
                            >
                              {idx > 0 && (
                                <line
                                  x1={cellLeft}
                                  y1={stripY + 4}
                                  x2={cellLeft}
                                  y2={stripY + stripH - 4}
                                  stroke="#fde68a"
                                  strokeWidth="1"
                                />
                              )}
                              <rect
                                x={cellLeft + 2}
                                y={stripY + 2}
                                width={Math.max(dateScatterData.colW - 4, 20)}
                                height={stripH - 4}
                                rx="3"
                                fill={isHoveredMean ? "#fef3c7" : "transparent"}
                                stroke={isHoveredMean ? "#f59e0b" : "none"}
                                strokeWidth="1.2"
                              />
                              <text
                                x={col.cx}
                                y={stripCenterY + 4.5}
                                textAnchor="middle"
                                fontSize="12.5"
                                fontWeight="bold"
                                fill={hasMean ? (isHoveredMean ? "#78350f" : "#b45309") : "#9ca3af"}
                                fontFamily="monospace"
                              >
                                {hasMean ? (col.meanVal as number).toFixed(2) : "-"}
                              </text>
                            </g>
                          );
                        })}
                      </g>
                    );
                  })()}

                  {/* X-axis Date Labels & Individual Measurement Dots */}
                  {dateScatterData.columns.map((col) => {
                    const isMeanColHovered = hoveredDateMean?.dateKey === col.dateKey;
                    return (
                      <g key={`date-col-${col.dateKey}`}>
                        {/* Subtle vertical guide per date (highlighted when hovering that date's Mean) */}
                        <line
                          x1={col.cx}
                          y1={dateScatterData.padTop}
                          x2={col.cx}
                          y2={dateScatterData.padTop + dateScatterData.plotH}
                          stroke={isMeanColHovered ? "#f59e0b" : "#f8fafc"}
                          strokeWidth={isMeanColHovered ? "1.5" : "1"}
                          strokeDasharray={isMeanColHovered ? "4 3" : undefined}
                        />
                        {/* Date label on X-axis (e.g. 11/23, 11/24, 11/25) */}
                        <text
                          x={col.cx}
                          y={dateScatterData.padTop + dateScatterData.plotH + 26}
                          textAnchor="middle"
                          fontSize="14"
                          fontWeight={isMeanColHovered ? "bold" : "normal"}
                          fill={isMeanColHovered ? "#b45309" : "#4b5563"}
                          fontFamily="sans-serif"
                        >
                          {col.dateLabel}
                        </text>

                        {/* Scatter dots: every measurement is one dot */}
                        {col.points.map((pt) => {
                          const isHovered =
                            hoveredDatePoint &&
                            hoveredDatePoint.sn === pt.sn &&
                            hoveredDatePoint.timeStr === pt.timeStr &&
                            hoveredDatePoint.value === pt.value;
                          const isOutOfSpec =
                            showDateSpecLines &&
                            ((minSpec !== null && pt.value < minSpec) ||
                              (maxSpec !== null && pt.value > maxSpec));

                          return (
                            <circle
                              key={pt.id}
                              cx={pt.px}
                              cy={pt.py}
                              r={isHovered ? dateScatterData.dotRadius + 2 : dateScatterData.dotRadius}
                              fill={pt.color}
                              fillOpacity={isHovered ? 1 : 0.88}
                              stroke={isOutOfSpec ? "#dc2626" : "#ffffff"}
                              strokeWidth={isOutOfSpec ? 1.8 : 0.9}
                              className="cursor-pointer transition-all"
                              onMouseEnter={() => {
                                setHoveredDateMean(null);
                                setHoveredDatePoint({
                                  dateKey: pt.dateKey,
                                  dateLabel: pt.dateLabel,
                                  timeStr: pt.timeStr,
                                  sn: pt.sn,
                                  config: pt.config,
                                  box: pt.box,
                                  value: pt.value,
                                  svgX: pt.px,
                                  svgY: pt.py,
                                  svgWidth: dateScatterData.svgWidth,
                                  svgHeight: dateScatterData.svgHeight,
                                  color: pt.color,
                                });
                              }}
                              onMouseLeave={() => setHoveredDatePoint(null)}
                            >
                              <title>{`日期: ${pt.dateKey} (${pt.timeStr})\nSN: ${pt.sn}\n量測值: ${pt.value}\nConfig: ${pt.config} / BOX: ${pt.box}`}</title>
                            </circle>
                          );
                        })}
                      </g>
                    );
                  })}

                  {/* Daily Mean Trendline & Distinct Diamond Markers rendered ON TOP of dots (no floating numbers near dots) */}
                  {showDateMeanLine && (() => {
                    const validCols = dateScatterData.columns.filter(
                      (c) => c.meanY !== null && c.meanVal !== null
                    );
                    if (validCols.length === 0) return null;
                    const polyPoints = validCols
                      .map((c) => `${c.cx.toFixed(1)},${(c.meanY as number).toFixed(1)}`)
                      .join(" ");

                    return (
                      <g>
                        {/* White casing + amber dashed trendline connecting daily averages */}
                        {validCols.length > 1 && (
                          <>
                            <polyline
                              fill="none"
                              stroke="#ffffff"
                              strokeWidth="4.2"
                              strokeOpacity="0.9"
                              strokeLinecap="round"
                              strokeLinejoin="round"
                              points={polyPoints}
                              pointerEvents="none"
                            />
                            <polyline
                              fill="none"
                              stroke="#d97706"
                              strokeWidth="2.1"
                              strokeDasharray="6 3"
                              strokeLinecap="round"
                              strokeLinejoin="round"
                              points={polyPoints}
                              pointerEvents="none"
                            />
                          </>
                        )}

                        {/* Per-date horizontal mean bar + diamond marker (interactive hover) */}
                        {validCols.map((c) => {
                          const my = c.meanY as number;
                          const isHoveredMean = hoveredDateMean?.dateKey === c.dateKey;
                          const dSize = isHoveredMean ? 7 : 5.5;
                          const barHalf = isHoveredMean ? 16 : 13;

                          return (
                            <g
                              key={`mean-marker-${c.dateKey}`}
                              className="cursor-pointer"
                              onMouseEnter={() => {
                                setHoveredDatePoint(null);
                                setHoveredDateMean({
                                  dateKey: c.dateKey,
                                  dateLabel: c.dateLabel,
                                  meanVal: c.meanVal as number,
                                  minVal: c.minVal as number,
                                  maxVal: c.maxVal as number,
                                  count: c.points.length,
                                  svgX: c.cx,
                                  svgY: my,
                                  svgWidth: dateScatterData.svgWidth,
                                  svgHeight: dateScatterData.svgHeight,
                                });
                              }}
                              onMouseLeave={() => setHoveredDateMean(null)}
                            >
                              {/* Hover glow ring */}
                              {isHoveredMean && (
                                <circle
                                  cx={c.cx}
                                  cy={my}
                                  r={13}
                                  fill="#f59e0b"
                                  fillOpacity={0.22}
                                  stroke="#d97706"
                                  strokeWidth="1.5"
                                />
                              )}
                              {/* Horizontal mean bar with white casing */}
                              <line
                                x1={c.cx - barHalf}
                                y1={my}
                                x2={c.cx + barHalf}
                                y2={my}
                                stroke="#ffffff"
                                strokeWidth="4.6"
                                strokeLinecap="round"
                              />
                              <line
                                x1={c.cx - barHalf}
                                y1={my}
                                x2={c.cx + barHalf}
                                y2={my}
                                stroke="#b45309"
                                strokeWidth="2.4"
                                strokeLinecap="round"
                              />
                              {/* Diamond marker (visually distinct from circular scatter dots) */}
                              <polygon
                                points={`${c.cx},${my - dSize} ${c.cx + dSize},${my} ${c.cx},${my + dSize} ${c.cx - dSize},${my}`}
                                fill="#f59e0b"
                                stroke="#ffffff"
                                strokeWidth="1.6"
                              />
                              <polygon
                                points={`${c.cx},${my - dSize} ${c.cx + dSize},${my} ${c.cx},${my + dSize} ${c.cx - dSize},${my}`}
                                fill="none"
                                stroke="#92400e"
                                strokeWidth="0.9"
                              />
                              {/* Transparent hit area for easy hovering */}
                              <circle cx={c.cx} cy={my} r={11} fill="transparent" />
                            </g>
                          );
                        })}
                      </g>
                    );
                  })()}
                </svg>

                {/* Floating Interactive Tooltip for Daily Mean Marker / Top Mean Strip */}
                {hoveredDateMean && !hoveredDatePoint && (() => {
                  const rawLeftPct = (hoveredDateMean.svgX / hoveredDateMean.svgWidth) * 100;
                  const rawTopPct = (hoveredDateMean.svgY / hoveredDateMean.svgHeight) * 100;
                  const placeRight = rawLeftPct < 60;
                  const leftPct = placeRight
                    ? Math.min(rawLeftPct + 2.2, 74)
                    : Math.max(rawLeftPct - 2.2, 26);
                  const tx = placeRight ? "0%" : "-100%";
                  let topPct = rawTopPct;
                  let ty = "-50%";
                  if (rawTopPct < 24) {
                    topPct = Math.max(rawTopPct, 16);
                    ty = "0%";
                  } else if (rawTopPct > 76) {
                    topPct = Math.min(rawTopPct, 92);
                    ty = "-100%";
                  }

                  return (
                    <div
                      className="pointer-events-none absolute z-20 bg-slate-900/95 text-white text-xs rounded-md shadow-xl px-3 py-2 border border-amber-500/80 font-mono whitespace-nowrap"
                      style={{
                        left: `${leftPct}%`,
                        top: `${topPct}%`,
                        transform: `translate(${tx}, ${ty})`,
                      }}
                    >
                      <div className="flex items-center gap-1.5 font-bold text-amber-300 border-b border-slate-700 pb-1 mb-1">
                        <span className="w-2.5 h-2.5 bg-amber-400 rotate-45 inline-block shrink-0" />
                        <span>每日平均 (Mean)</span>
                        <span className="text-slate-300 font-normal ml-1">{hoveredDateMean.dateKey}</span>
                      </div>
                      <div className="space-y-0.5 text-[11px]">
                        <div className="flex items-baseline justify-between gap-4">
                          <span className="text-slate-300">Mean:</span>
                          <span className="font-extrabold text-amber-300 text-sm">
                            {hoveredDateMean.meanVal.toFixed(2)}
                          </span>
                        </div>
                        <div className="text-slate-300">
                          樣本數: <span className="text-white font-semibold">n = {hoveredDateMean.count}</span>
                        </div>
                        <div className="text-slate-300">
                          範圍:{" "}
                          <span className="text-white">
                            {hoveredDateMean.minVal.toFixed(2)} ~ {hoveredDateMean.maxVal.toFixed(2)}
                          </span>
                        </div>
                      </div>
                    </div>
                  );
                })()}

                {/* Floating Interactive Tooltip for Scatter Dot */}
                {hoveredDatePoint && (
                  <div
                    className="pointer-events-none absolute z-20 bg-slate-900/95 text-white text-xs rounded-md shadow-lg px-3 py-2 border border-slate-700 font-mono whitespace-nowrap"
                    style={{
                      left: `${Math.min(
                        Math.max((hoveredDatePoint.svgX / hoveredDatePoint.svgWidth) * 100, 12),
                        76
                      )}%`,
                      top: `${Math.max(
                        (hoveredDatePoint.svgY / hoveredDatePoint.svgHeight) * 100 - 4,
                        4
                      )}%`,
                      transform: "translate(-50%, -100%)",
                    }}
                  >
                    <div className="flex items-center gap-1.5 font-bold text-blue-300 border-b border-slate-700 pb-1 mb-1">
                      <span
                        className="w-2.5 h-2.5 rounded-full inline-block"
                        style={{ backgroundColor: hoveredDatePoint.color }}
                      />
                      <span>{hoveredDatePoint.dateKey}</span>
                      <span className="text-slate-400 font-normal">({hoveredDatePoint.dateLabel})</span>
                    </div>
                    <div className="space-y-0.5 text-[11px]">
                      <div>
                        量測值:{" "}
                        <span className="font-bold text-white text-xs">
                          {hoveredDatePoint.value}
                        </span>
                      </div>
                      {hoveredDatePoint.sn && <div>SN: {hoveredDatePoint.sn}</div>}
                      <div>時間: {hoveredDatePoint.timeStr}</div>
                      <div className="text-slate-300">
                        {hoveredDatePoint.config} / {hoveredDatePoint.box}
                      </div>
                    </div>
                  </div>
                )}
                </div>
              </div>
            )
          ) : histogramBins.bins.length === 0 ? (
            <div className="py-16 text-center text-gray-400 text-sm">
              當前選取之測項或群組無有效的數據點。
            </div>
          ) : (
            <div className="relative bg-[#ffffff] border border-gray-300 rounded p-2 overflow-x-auto">
              <svg
                viewBox="0 0 1280 400"
                className="w-full h-auto min-w-[720px] select-none"
                style={{ maxHeight: "520px" }}
              >
                {/* Chart Frame */}
                <rect x="50" y="30" width="1200" height="300" fill="#fafafa" stroke="#d1d5db" strokeWidth="1" />

                {/* Y-axis gridlines (exact integer alignment with bar heights) */}
                {histogramYTicks.map((yVal, i) => {
                  const py = 330 - (yVal / maxYCount) * 300;
                  return (
                    <g key={`ygrid-${i}`}>
                      <line x1="50" y1={py} x2="1250" y2={py} stroke="#e5e7eb" strokeWidth="1" />
                      <text x="42" y={py + 4} textAnchor="end" fontSize="11" fill="#6b7280" fontFamily="monospace">
                        {yVal}
                      </text>
                    </g>
                  );
                })}

                {/* Min Spec (LSL / LL) Line - Red Dashed Line (Matching Image 3) */}
                {minSpec !== null && !isNaN(minSpec) && (
                  <g>
                    {(() => {
                      const px =
                        50 +
                        ((minSpec - histogramBins.plotMinX) /
                          (histogramBins.plotMaxX - histogramBins.plotMinX)) *
                          1200;
                      if (px >= 50 && px <= 1250) {
                        return (
                          <>
                            <line
                              x1={px}
                              y1="20"
                              x2={px}
                              y2="330"
                              stroke="#ef4444"
                              strokeWidth="2"
                              strokeDasharray="6 4"
                            />
                            {/* Text label e.g. "LL 11.5" near top of line */}
                            <text
                              x={px - 6}
                              y="20"
                              textAnchor="end"
                              fontSize="12"
                              fontWeight="bold"
                              fill="#ef4444"
                              fontFamily="monospace"
                            >
                              LL {minSpec}
                            </text>
                          </>
                        );
                      }
                      return null;
                    })()}
                  </g>
                )}

                {/* Max Spec (USL / UL) Line - Orange Dashed Line (Matching Image 3) */}
                {maxSpec !== null && !isNaN(maxSpec) && (
                  <g>
                    {(() => {
                      const px =
                        50 +
                        ((maxSpec - histogramBins.plotMinX) /
                          (histogramBins.plotMaxX - histogramBins.plotMinX)) *
                          1200;
                      if (px >= 50 && px <= 1250) {
                        return (
                          <>
                            <line
                              x1={px}
                              y1="20"
                              x2={px}
                              y2="330"
                              stroke="#f59e0b"
                              strokeWidth="2"
                              strokeDasharray="6 4"
                            />
                            {/* Text label e.g. "UL 18" near top of line */}
                            <text
                              x={px - 6}
                              y="20"
                              textAnchor="end"
                              fontSize="12"
                              fontWeight="bold"
                              fill="#d97706"
                              fontFamily="monospace"
                            >
                              UL {maxSpec}
                            </text>
                          </>
                        );
                      }
                      return null;
                    })()}
                  </g>
                )}

                {/* Grouped Histogram Bars */}
                {histogramBins.bins.map((bin, bIdx) => {
                  const numGroups = orderedSelectedGroups.length;
                  const totalBinW = 1200 / histogramBins.bins.length;

                  if (barDisplayMode === "overlay") {
                    const binBarW = Math.max(totalBinW - 4, 3);
                    const xPx = 50 + bIdx * totalBinW + (totalBinW - binBarW) / 2;

                    // Sort groups descending by count so larger bars render underneath (first),
                    // ensuring smaller/overlapping bars sit on top with visible outlines and semi-transparent fills.
                    const sortedGroupsForBin = [...orderedSelectedGroups].sort((a, b) => {
                      const cntA = bin.counts[a] || 0;
                      const cntB = bin.counts[b] || 0;
                      return cntB - cntA;
                    });

                    return (
                      <g key={`bin-${bIdx}`}>
                        {sortedGroupsForBin.map((gKey, sortedIdx) => {
                          const gIdx = orderedSelectedGroups.indexOf(gKey);
                          const count = bin.counts[gKey] || 0;
                          if (count === 0) return null;

                          const barH = (count / maxYCount) * 300;
                          const color = GROUP_COLORS[gIdx % GROUP_COLORS.length];
                          const yPx = 330 - barH;

                          return (
                            <g key={`bar-${bIdx}-${gKey}`}>
                              <rect
                                x={xPx}
                                y={yPx}
                                width={binBarW}
                                height={barH}
                                fill={color}
                                fillOpacity={0.45}
                                stroke={color}
                                strokeWidth="1.8"
                                rx="1"
                                className="hover:fill-opacity-75 transition-opacity cursor-pointer"
                              >
                                <title>{`${gKey}\n數值範圍: [${bin.bMin.toFixed(2)} ~ ${bin.bMax.toFixed(2)}]\n區間中點: ${bin.label}\n一格組距: ${histogramBins.binWidth.toFixed(2)}\n筆數/次數: ${count}`}</title>
                              </rect>
                              {/* Display count label for top/unique counts */}
                              {sortedIdx === 0 && count > 0 && barH > 8 && (
                                <text
                                  x={xPx + binBarW / 2}
                                  y={yPx - 4}
                                  textAnchor="middle"
                                  fontSize="9"
                                  fontWeight="bold"
                                  fill={color}
                                  fontFamily="monospace"
                                >
                                  {count}
                                </text>
                              )}
                            </g>
                          );
                        })}
                      </g>
                    );
                  }

                  // Side-by-side mode fallback
                  const groupBarW = Math.max((totalBinW - 6) / numGroups, 2);

                  return (
                    <g key={`bin-${bIdx}`}>
                      {orderedSelectedGroups.map((gKey, gIdx) => {
                        const count = bin.counts[gKey] || 0;
                        const barH = (count / maxYCount) * 300;
                        const color = GROUP_COLORS[gIdx % GROUP_COLORS.length];
                        const xPx = 50 + bIdx * totalBinW + 3 + gIdx * groupBarW;
                        const yPx = 330 - barH;

                        return (
                          <g key={`bar-${bIdx}-${gIdx}`}>
                            <rect
                              x={xPx}
                              y={yPx}
                              width={Math.max(groupBarW - 1, 1)}
                              height={barH}
                              fill={color}
                              fillOpacity={0.8}
                              stroke={color}
                              strokeWidth="0.8"
                              rx="1"
                              className="hover:fill-opacity-100 transition-opacity"
                            >
                              <title>{`${gKey}\n數值範圍: [${bin.bMin.toFixed(2)} ~ ${bin.bMax.toFixed(2)}]\n區間中點: ${bin.label}\n一格組距: ${histogramBins.binWidth.toFixed(2)}\n筆數/次數: ${count}`}</title>
                            </rect>
                            {count > 0 && barH > 10 && (
                              <text
                                x={xPx + groupBarW / 2}
                                y={yPx - 3}
                                textAnchor="middle"
                                fontSize="9"
                                fontWeight="bold"
                                fill="#374151"
                                fontFamily="monospace"
                              >
                                {count}
                              </text>
                            )}
                          </g>
                        );
                      })}
                    </g>
                  );
                })}

                {/* X-axis Ticks & Labels (Supports Custom Tick Step & Auto Spacing) */}
                {(() => {
                  const parsedTickStep = parseFloat(customXTickStep);
                  if (!isNaN(parsedTickStep) && parsedTickStep > 0) {
                    const ticks: { val: number; px: number }[] = [];
                    const minX = histogramBins.plotMinX;
                    const maxX = histogramBins.plotMaxX;
                    const count = Math.min(100, Math.floor((maxX - minX) / parsedTickStep));

                    for (let i = 0; i <= count; i++) {
                      const v = minX + i * parsedTickStep;
                      if (v <= maxX + 0.0001) {
                        const px = 50 + ((v - minX) / (maxX - minX)) * 1200;
                        ticks.push({ val: v, px });
                      }
                    }

                    return ticks.map((t, idx) => (
                      <g key={`custom-xtick-${idx}`}>
                        <line x1={t.px} y1="330" x2={t.px} y2="335" stroke="#6b7280" strokeWidth="1" />
                        <text
                          x={t.px}
                          y="350"
                          textAnchor="middle"
                          fontSize="10"
                          fill="#4b5563"
                          fontFamily="monospace"
                          transform={`rotate(-25, ${t.px}, 350)`}
                        >
                          {Number(t.val.toFixed(2)).toString()}
                        </text>
                      </g>
                    ));
                  }

                  // Auto label filtering when bin count is high
                  const step = Math.max(1, Math.ceil(histogramBins.bins.length / 24));
                  return histogramBins.bins.map((bin, bIdx) => {
                    if (bIdx % step !== 0 && bIdx !== histogramBins.bins.length - 1) return null;
                    const totalBinW = 1200 / histogramBins.bins.length;
                    const px = 50 + bIdx * totalBinW + totalBinW / 2;

                    return (
                      <text
                        key={`xtick-${bIdx}`}
                        x={px}
                        y="350"
                        textAnchor="middle"
                        fontSize="10"
                        fill="#4b5563"
                        fontFamily="monospace"
                        transform={`rotate(-25, ${px}, 350)`}
                      >
                        {bin.label}
                      </text>
                    );
                  });
                })()}
              </svg>
            </div>
          )}

          {/* Group Summary Statistics Table */}
          <div className="border border-gray-300 rounded-lg overflow-hidden shadow-2xs mt-4">
            <div className="bg-gray-100 px-4 py-2 border-b border-gray-300 font-bold text-sm text-gray-800 tracking-wide flex items-center justify-between gap-2 flex-wrap">
              <div className="flex items-center gap-2 flex-wrap">
                <span className="uppercase">
                  {dimension === "date"
                    ? `各日期數據點比較統計摘要 (${sortedGroupStats.length} 天)`
                    : `數據點比較統計摘要 (${sortedGroupStats.length} 個群組)`}
                </span>
                {tableSort && (
                  <button
                    type="button"
                    onClick={() => setTableSort(null)}
                    className="inline-flex items-center gap-1 px-2 py-0.5 text-xs font-medium text-blue-700 bg-blue-50 border border-blue-300 rounded hover:bg-blue-100 transition-colors cursor-pointer"
                    title="點擊恢復預設群組順序"
                  >
                    <RotateCcw size={12} />
                    <span>恢復預設排序</span>
                  </button>
                )}
              </div>
              <span className="text-xs text-gray-500 font-normal">
                點擊任一欄位標題即可切換由低到高 / 由高到低排序
              </span>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-sm border-collapse">
                <thead>
                  <tr className="bg-gray-50 border-b border-gray-300 text-gray-700 text-xs font-bold whitespace-nowrap select-none">
                    {(
                      [
                        { key: "groupName", label: DIMENSION_LABELS[dimension], align: "left" },
                        { key: "cpk", label: "CPK", align: "center" },
                        { key: "n", label: "樣本數", align: "center" },
                        { key: "lowerLimit", label: "Lower limit", align: "center" },
                        { key: "upperLimit", label: "Upper limit", align: "center" },
                        { key: "failQty", label: "Fail Qty", align: "center" },
                        { key: "failRate", label: "Fail rate(%)", align: "center" },
                        { key: "min", label: "Min", align: "center" },
                        { key: "max", label: "Max", align: "center" },
                        { key: "mean", label: "Mean", align: "center" },
                        { key: "median", label: "Median", align: "center", tooltip: "中位數 (Median)" },
                        { key: "stdev", label: "STDEV", align: "center" },
                      ] as { key: SummarySortKey; label: string; align: "left" | "center"; tooltip?: string }[]
                    ).map((col, idx, arr) => {
                      const isActive = tableSort?.key === col.key;
                      const isLast = idx === arr.length - 1;
                      return (
                        <th
                          key={col.key}
                          onClick={() => handleToggleTableSort(col.key)}
                          title={
                            col.tooltip
                              ? `${col.tooltip} — 點擊切換由低到高 / 由高到低排序`
                              : `點擊依 ${col.label} 由低到高 / 由高到低排序`
                          }
                          className={`py-2 ${col.align === "left" ? "px-3 text-left" : "px-2.5 text-center"} ${
                            !isLast ? "border-r border-gray-300" : ""
                          } cursor-pointer transition-colors ${
                            isActive
                              ? "bg-blue-50/80 text-blue-800"
                              : "hover:bg-gray-100 hover:text-gray-900"
                          }`}
                        >
                          <span
                            className={`inline-flex items-center gap-1 ${
                              col.align === "left" ? "justify-start" : "justify-center"
                            }`}
                          >
                            <span>{col.label}</span>
                            {isActive ? (
                              tableSort.dir === "asc" ? (
                                <ArrowUp size={13} className="text-blue-600 shrink-0" />
                              ) : (
                                <ArrowDown size={13} className="text-blue-600 shrink-0" />
                              )
                            ) : (
                              <ArrowUpDown size={12} className="text-gray-400 shrink-0" />
                            )}
                          </span>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody className="divide-y divide-gray-200 font-mono text-sm">
                  {sortedGroupStats.map((stat) => {
                    const cpkText = stat.cpk !== null ? stat.cpk.toFixed(2) : "N/A";
                    const cpkBadgeClass =
                      stat.cpk === null
                        ? "bg-gray-100 text-gray-700"
                        : stat.cpk >= 1.67
                        ? "bg-emerald-100 text-emerald-800 font-bold"
                        : stat.cpk >= 1.33
                        ? "bg-green-100 text-green-800 font-bold"
                        : stat.cpk >= 1.0
                        ? "bg-amber-100 text-amber-800 font-bold"
                        : "bg-red-100 text-red-800 font-bold";

                    return (
                      <tr key={stat.groupName} className="hover:bg-blue-50/40 transition-colors whitespace-nowrap">
                        <td className="p-2 px-3 border-r border-gray-300 font-sans font-bold text-gray-800">
                          <div className="flex items-center gap-2">
                            <span
                              className="w-3.5 h-3.5 rounded-xs shrink-0 border border-gray-400"
                              style={{ backgroundColor: stat.color }}
                            />
                            <span>{stat.groupName}</span>
                          </div>
                        </td>
                        <td className="p-2 text-center border-r border-gray-300">
                          <span className={`px-2 py-0.5 rounded text-sm ${cpkBadgeClass}`}>
                            {cpkText}
                          </span>
                        </td>
                        <td className="p-2 text-center border-r border-gray-300 font-bold">
                          {stat.n}
                        </td>
                        <td className="p-2 text-center border-r border-gray-300 text-gray-700">
                          {stat.lowerLimit !== null ? stat.lowerLimit : "-"}
                        </td>
                        <td className="p-2 text-center border-r border-gray-300 text-gray-700">
                          {stat.upperLimit !== null ? stat.upperLimit : "-"}
                        </td>
                        <td
                          className={`p-2 text-center border-r border-gray-300 font-bold ${
                            stat.failQty > 0 ? "text-rose-700" : "text-gray-700"
                          }`}
                        >
                          {stat.failQty}
                        </td>
                        <td
                          className={`p-2 text-center border-r border-gray-300 font-bold ${
                            stat.failRate !== null && stat.failRate > 0
                              ? "text-rose-700"
                              : "text-emerald-700"
                          }`}
                        >
                          {stat.failRate !== null ? `${stat.failRate.toFixed(2)}%` : "-"}
                        </td>
                        <td className="p-2 text-center border-r border-gray-300 text-gray-700">
                          {stat.min !== null ? stat.min.toFixed(2) : "-"}
                        </td>
                        <td className="p-2 text-center border-r border-gray-300 text-gray-700">
                          {stat.max !== null ? stat.max.toFixed(2) : "-"}
                        </td>
                        <td className="p-2 text-center border-r border-gray-300 text-blue-900 font-bold">
                          {stat.mean !== null ? stat.mean.toFixed(2) : "-"}
                        </td>
                        <td className="p-2 text-center border-r border-gray-300 text-indigo-900 font-bold">
                          {stat.median !== null ? stat.median.toFixed(2) : "-"}
                        </td>
                        <td className="p-2 text-center text-gray-800">
                          {stat.stdev !== null ? stat.stdev.toFixed(3) : "-"}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
