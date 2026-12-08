import { useState, useMemo, useRef, ReactNode } from "react";
import { TableRow } from "../data";
import CpkHistogramCard from "./CpkHistogramCard";
import CpkSummaryTable from "./CpkSummaryTable";
import { Search, ChevronLeft, ChevronRight, BarChart3, Upload, FolderUp, Sparkles, Play, RefreshCw, Loader2, Presentation, X, Crown, Copy, Check, ChevronDown, ChevronUp, Calendar } from "lucide-react";
import { formatLteHeader, formatWifiHeader, getRowValue, parseTimeToMillis, extractDateOnly, isLteHeader, isWifiHeader, is5gHeader } from "../utils/formatters";
import { ItemRule } from "./LteSettingView";
import { exportCpkDataToPpt, CpkExportSectionData, isAllCategory } from "../utils/exportPpt";

export interface CpkCategoryConfig {
  id: string;
  label: string;
  tabKey: string;
}

interface CpkViewProps {
  title: string;
  categories: CpkCategoryConfig[];
  rows: TableRow[];
  yieldRows?: TableRow[];
  stationLabel?: string;
  isRowPassing?: (row: TableRow) => boolean;
  minRow: TableRow;
  maxRow: TableRow;
  getHeadersForTab: (tab: string) => string[];
  isMetaHeader?: (header: string) => boolean;
  onImportClick: () => void;
  onImportFolderClick?: () => void;
  onLoadDemoData?: () => void;
  dateRangeFilterNode?: ReactNode;
  itemRules?: ItemRule[];
  selectedGoldenSns?: string[];
  onToggleGoldenSn?: (sn: string) => void;
}

type YieldRunStatus = "PASS" | "FAIL" | "SCOF" | "COF";

interface YieldSummaryRow {
  dateKey?: string;
  dateLabel?: string;
  station: string;
  input: number;
  initialPass: number;
  retestPass: number;
  retestPassLteNoData: number;
  retestPassLteNoDataSns: string[];
  scof: number;
  cof: number;
  fail: number;
  rtrPct: number;
  fpyPct: number;
  failPct: number;
  tcrPct: number;
  stationBreakdown?: YieldSummaryRow[];
}

export default function CpkView({
  title,
  categories,
  rows,
  yieldRows,
  stationLabel = "CELL",
  isRowPassing,
  minRow,
  maxRow,
  getHeadersForTab,
  isMetaHeader,
  onImportClick,
  onImportFolderClick,
  onLoadDemoData,
  dateRangeFilterNode,
  itemRules,
  selectedGoldenSns = [],
  onToggleGoldenSn,
}: CpkViewProps) {
  const [selectedCategory, setSelectedCategory] = useState<string>(
    categories[0]?.label || "ALL"
  );
  const [searchTerm, setSearchTerm] = useState<string>("");
  const [viewMode, setViewMode] = useState<"list" | "focus">("list");
  const [focusedIndex, setFocusedIndex] = useState<number>(0);
  const [displayLimit, setDisplayLimit] = useState<number>(30);

  // CPK Generation Controls
  const [isCpkGenerated, setIsCpkGenerated] = useState<boolean>(true);
  const [isCalculating, setIsCalculating] = useState<boolean>(false);
  const [autoGenerate, setAutoGenerate] = useState<boolean>(true);
  const [showWithinCurve, setShowWithinCurve] = useState<boolean>(true);
  const [showOverallCurve, setShowOverallCurve] = useState<boolean>(true);
  const [isExportingPpt, setIsExportingPpt] = useState<boolean>(false);
  const [isYieldTableCollapsed, setIsYieldTableCollapsed] = useState<boolean>(true);
  const [showDailyBreakdown, setShowDailyBreakdown] = useState<boolean>(true);
  const [showStationBreakdown, setShowStationBreakdown] = useState<boolean>(false);
  const [failThreshold, setFailThreshold] = useState<2 | 3>(3);
  const [copiedYieldTable, setCopiedYieldTable] = useState<boolean>(false);
  const [exportProgress, setExportProgress] = useState<{
    current: number;
    total: number;
    message: string;
  } | null>(null);
  const abortControllerRef = useRef<AbortController | null>(null);

  const shouldRenderCpk = isCpkGenerated || autoGenerate;

  const handleGenerateCpk = () => {
    setIsCalculating(true);
    setTimeout(() => {
      setIsCpkGenerated(true);
      setIsCalculating(false);
    }, 30);
  };

  const handleToggleAuto = (checked: boolean) => {
    setAutoGenerate(checked);
    if (checked) {
      setIsCpkGenerated(true);
    }
  };

  const handleCancelExport = () => {
    if (abortControllerRef.current) {
      abortControllerRef.current.abort();
    }
    setIsExportingPpt(false);
    setExportProgress(null);
  };

  const handleExportPpt = async () => {
    if (exportCategoriesWithData.length === 0) {
      alert("當前視圖無可供匯出的 CPK 卡片。請確認已有測試資料。");
      return;
    }

    const controller = new AbortController();
    abortControllerRef.current = controller;
    try {
      const sections: CpkExportSectionData[] = exportCategoriesWithData.map((catGroup) => ({
        category: catGroup.label,
        items: catGroup.headers.map((header) => ({
          header,
          values: valuesByHeaderMap.get(header) || EMPTY_NUMS,
          minSpec: minSpecMap.has(header) ? minSpecMap.get(header)! : null,
          maxSpec: maxSpecMap.has(header) ? maxSpecMap.get(header)! : null,
          goldenValues: goldenValuesByHeaderMap.get(header) || EMPTY_GOLDEN,
          showWithinCurve,
          showOverallCurve,
        })),
      }));

      const totalCount = sections.reduce((acc, s) => acc + s.items.length, 0);
      setIsExportingPpt(true);
      setExportProgress({
        current: 0,
        total: totalCount,
        message: "正在準備極速繪製 CPK 簡報...",
      });

      await new Promise((resolve) => setTimeout(resolve, 20));
      if (controller.signal.aborted) return;

      await exportCpkDataToPpt(
        title,
        sections,
        (current, total, message) => {
          setExportProgress({ current, total, message });
        },
        controller.signal
      );
    } catch (err: any) {
      if (err?.message === "EXPORT_CANCELLED" || controller.signal.aborted) {
        return;
      }
      console.error("Export PPT error:", err);
      alert(err?.message || "匯出 PPT 失敗，請稍後再試。");
    } finally {
      setIsExportingPpt(false);
      setExportProgress(null);
      abortControllerRef.current = null;
    }
  };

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

  const dataOnly = useMemo(() => {
    return rows.filter(
      (r) =>
        r["SN"] &&
        r["SN"] !== "MIN" &&
        r["SN"] !== "MAX" &&
        !IGNORED_KEYS.includes(r["SN"])
    );
  }, [rows]);

  // Extract all unique candidate RF headers across categories once
  const uniqueCandidateHeaders = useMemo(() => {
    const seen = new Set<string>();
    const list: string[] = [];
    for (let c = 0; c < categories.length; c++) {
      const hdrs = getHeadersForTab(categories[c].tabKey);
      for (let i = 0; i < hdrs.length; i++) {
        const h = hdrs[i];
        if (!h || seen.has(h) || IGNORED_KEYS.includes(h) || checkIsMeta(h)) continue;
        seen.add(h);
        list.push(h);
      }
    }
    return list;
  }, [categories, getHeadersForTab, isMetaHeader]);

  // Identify LTE-specific RF headers (excluding WiFi/WLAN/BT) for detecting "LTE No Data -> Retest Pass"
  const lteRfHeaders = useMemo(() => {
    const seen = new Set<string>();
    const fromLteCategories: string[] = [];

    for (let c = 0; c < categories.length; c++) {
      const cat = categories[c];
      if (!cat || cat.id === "ALL") continue;
      const labelLower = `${cat.label} ${cat.tabKey}`.toLowerCase();
      if (/wifi|wlan|\bbt\b|bluetooth/i.test(labelLower)) continue;
      if (/lte|cell|5g|\bnr\b|ant\d/i.test(labelLower)) {
        const hdrs = getHeadersForTab(cat.tabKey);
        for (let i = 0; i < hdrs.length; i++) {
          const h = hdrs[i];
          if (!h || seen.has(h) || IGNORED_KEYS.includes(h) || checkIsMeta(h)) continue;
          if (isWifiHeader(h) || /wifi|wlan|\bbt\b/i.test(h)) continue;
          seen.add(h);
          fromLteCategories.push(h);
        }
      }
    }

    if (fromLteCategories.length > 0) {
      return fromLteCategories;
    }

    const fromHeaderNames: string[] = [];
    for (let i = 0; i < uniqueCandidateHeaders.length; i++) {
      const h = uniqueCandidateHeaders[i];
      if (isWifiHeader(h) || /wifi|wlan|\bbt\b/i.test(h)) continue;
      if (
        isLteHeader(h) ||
        is5gHeader(h) ||
        /^b\d+[a-z]?[_\-\s]/i.test(h.trim()) ||
        /\blte\b/i.test(h)
      ) {
        fromHeaderNames.push(h);
      }
    }
    return fromHeaderNames;
  }, [categories, getHeadersForTab, isMetaHeader, uniqueCandidateHeaders]);

  // Compute Yield Summary Table (Date, Station, Input, Intial pass, Retest pass, SCOF, COF, FAIL, RTR (%), FPY(%), FAIL(%), TCR(%))
  const { mainYieldRow, stationYieldRows, dailyYieldRows, dailyInputSum } = useMemo(() => {
    const sourceRaw = yieldRows && yieldRows.length > 0 ? yieldRows : dataOnly;
    const validRows = sourceRaw.filter(
      (r) =>
        r &&
        r["SN"] &&
        r["SN"] !== "MIN" &&
        r["SN"] !== "MAX" &&
        !IGNORED_KEYS.includes(r["SN"])
    );

    const isLteCellNoData = (row: TableRow, header: string): boolean => {
      const raw = getRowValue(row, header, itemRules);
      if (raw === undefined || raw === null) return true;
      const str = String(raw).trim();
      if (!str) return true;
      const upper = str.toUpperCase();
      return upper === "NO DATA" || upper === "NA" || upper === "N/A" || upper === "-";
    };

    // Active LTE headers that have data in at least one row (avoid false positives from unused rule columns)
    const activeDatasetLteHeaders = lteRfHeaders.filter((h) =>
      validRows.some((r) => !isLteCellNoData(r, h))
    );

    const hasRunLteNoData = (row: TableRow, targetHeaders: string[]): boolean => {
      if (targetHeaders.length === 0) return false;
      for (let i = 0; i < targetHeaders.length; i++) {
        if (isLteCellNoData(row, targetHeaders[i])) {
          return true;
        }
      }
      return false;
    };

    const extractStatus = (r: TableRow): YieldRunStatus => {
      let rawRes = "";
      if (r["Result"] !== undefined && r["Result"] !== null) {
        rawRes = String(r["Result"]).trim();
      } else {
        for (const k of Object.keys(r)) {
          if (k.trim().toLowerCase() === "result") {
            rawRes = String(r[k] || "").trim();
            break;
          }
        }
      }
      const cleanRes = rawRes
        .replace(/^(?:Overall[_\s]*|Test[_\s]*)?Result[:\s]*/i, "")
        .trim()
        .toUpperCase();

      const extraStatus = String(r["Status"] || r["Fail_Mode"] || r["Mode"] || "").trim().toUpperCase();

      const hasFailToken = (s: string) =>
        s.includes("FAIL") || /(?:^|[^A-Z])NG(?:$|[^A-Z])/.test(s) || s === "F";
      const hasPassToken = (s: string) =>
        s.includes("PASS") || /(?:^|[^A-Z])OK(?:$|[^A-Z])/.test(s) || s === "P";
      const isScofText = (s: string) => s.includes("SCOF");
      const isCofText = (s: string) =>
        !s.includes("SCOF") && /(?:^|[^A-Z])COF(?:$|[^A-Z]|PASS|FAIL|OK|NG)/.test(s);

      const classifyScofOrCof = (s: string, secondary?: string): YieldRunStatus | null => {
        const isScof = isScofText(s);
        const isCof = isCofText(s);
        if (!isScof && !isCof) return null;

        // SCOF FAIL / COF FAIL 必須算入 FAIL；唯有明確為 SCOF PASS / COF PASS 才算進 SCOF / COF
        if (hasFailToken(s)) return "FAIL";
        if (hasPassToken(s)) return isScof ? "SCOF" : "COF";
        if (secondary) {
          if (hasFailToken(secondary)) return "FAIL";
          if (hasPassToken(secondary)) return isScof ? "SCOF" : "COF";
        }
        return "FAIL";
      };

      const scofCofFromRes = classifyScofOrCof(cleanRes, extraStatus);
      if (scofCofFromRes) return scofCofFromRes;

      if (hasFailToken(cleanRes)) return "FAIL";
      if (hasPassToken(cleanRes)) {
        if (extraStatus && !hasFailToken(extraStatus)) {
          if (isScofText(extraStatus)) return "SCOF";
          if (isCofText(extraStatus)) return "COF";
        }
        return "PASS";
      }

      // Check secondary status/mode columns for SCOF/COF if Result was empty
      const scofCofFromExtra = classifyScofOrCof(extraStatus);
      if (scofCofFromExtra) return scofCofFromExtra;

      if (isRowPassing) {
        return isRowPassing(r) ? "PASS" : "FAIL";
      }
      return "PASS";
    };

    const extractStation = (r: TableRow): string => {
      let raw = "";
      if (r["Station"] !== undefined && r["Station"] !== null) {
        raw = String(r["Station"]).trim();
      } else {
        for (const k of Object.keys(r)) {
          if (k.trim().toLowerCase() === "station") {
            raw = String(r[k] || "").trim();
            break;
          }
        }
      }
      return raw.replace(/^Station_ID:(?:FATP-OTA-RF-)?(?:CELL_|WIFI_)?/i, "").trim();
    };

    const extractRowDateKey = (r: TableRow): string => {
      const candidates = ["Time", "time", "Date", "date", "Start_Time", "StartTime", "Test_Time"];
      let raw = "";
      for (const c of candidates) {
        const v = r[c];
        if (v !== undefined && v !== null && String(v).trim() !== "") {
          raw = String(v).trim();
          break;
        }
      }
      if (!raw) {
        for (const k of Object.keys(r)) {
          const lower = k.trim().toLowerCase();
          if (lower === "time" || lower === "date" || lower === "start_time" || lower === "test_time") {
            const v = r[k];
            if (v !== undefined && v !== null && String(v).trim() !== "") {
              raw = String(v).trim();
              break;
            }
          }
        }
      }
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

    const formatYieldDateLabel = (dateKey: string, sameYear: boolean): string => {
      const m = dateKey.match(/^(\d{4})-(\d{2})-(\d{2})$/);
      if (m) {
        return sameYear ? `${m[2]}/${m[3]}` : `${m[1]}/${m[2]}/${m[3]}`;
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
    };

    const calcSummary = (
      stationName: string,
      subset: TableRow[],
      dateKey?: string,
      dateLabel?: string
    ): YieldSummaryRow => {
      const bySn = new Map<string, { timeMs: number; idx: number; status: YieldRunStatus; row: TableRow }[]>();
      for (let i = 0; i < subset.length; i++) {
        const r = subset[i];
        const sn = String(r["SN"] || "").trim();
        if (!sn) continue;
        let list = bySn.get(sn);
        if (!list) {
          list = [];
          bySn.set(sn, list);
        }
        list.push({
          timeMs: parseTimeToMillis(r["Time"]),
          idx: i,
          status: extractStatus(r),
          row: r,
        });
      }

      let initialPass = 0;
      let retestPass = 0;
      let retestPassLteNoData = 0;
      const retestPassLteNoDataSns: string[] = [];
      let scof = 0;
      let cof = 0;
      let fail = 0;

      bySn.forEach((runs, sn) => {
        if (runs.length > 1) {
          runs.sort((a, b) => (a.timeMs !== b.timeMs ? a.timeMs - b.timeMs : a.idx - b.idx));
        }
        const firstStatus = runs[0].status;
        const lastStatus = runs[runs.length - 1].status;
        const failCount = runs.reduce((acc, r) => acc + (r.status === "FAIL" ? 1 : 0), 0);

        if (firstStatus === "PASS" && lastStatus === "PASS") {
          initialPass++;
        } else if (failCount >= failThreshold) {
          fail++;
        } else if (firstStatus !== "PASS" && lastStatus === "PASS") {
          retestPass++;
        } else if (lastStatus === "SCOF") {
          scof++;
        } else if (lastStatus === "COF") {
          cof++;
        } else {
          fail++;
        }

        // LTE 只要曾有無資料的測試數據，且最後有測試 PASS，皆計入「LTE無資料重測過」
        if (lteRfHeaders.length > 0 && lastStatus === "PASS" && runs.length > 1) {
          const passRow = runs[runs.length - 1].row;
          const passLteHeaders = lteRfHeaders.filter((h) => !isLteCellNoData(passRow, h));
          const targetLteHeaders =
            passLteHeaders.length > 0 ? passLteHeaders : activeDatasetLteHeaders;
          const priorRuns = runs.slice(0, -1);
          if (
            targetLteHeaders.length > 0 &&
            priorRuns.some((pr) => hasRunLteNoData(pr.row, targetLteHeaders))
          ) {
            retestPassLteNoData++;
            retestPassLteNoDataSns.push(sn);
          }
        }
      });

      const input = bySn.size;
      const rtrPct = input > 0 ? (retestPass / input) * 100 : 0;
      const fpyPct = input > 0 ? (initialPass / input) * 100 : 0;
      const failPct = input > 0 ? (fail / input) * 100 : 0;
      const tcrPct = input > 0 ? ((initialPass + retestPass) / input) * 100 : 0;

      return {
        dateKey,
        dateLabel,
        station: stationName,
        input,
        initialPass,
        retestPass,
        retestPassLteNoData,
        retestPassLteNoDataSns,
        scof,
        cof,
        fail,
        rtrPct,
        fpyPct,
        failPct,
        tcrPct,
      };
    };

    const buildStationBreakdown = (
      subset: TableRow[],
      dateKey?: string,
      dateLabel?: string
    ): YieldSummaryRow[] => {
      const byStationMap = new Map<string, TableRow[]>();
      for (let i = 0; i < subset.length; i++) {
        const stn = extractStation(subset[i]);
        if (!stn) continue;
        let arr = byStationMap.get(stn);
        if (!arr) {
          arr = [];
          byStationMap.set(stn, arr);
        }
        arr.push(subset[i]);
      }
      return Array.from(byStationMap.entries())
        .sort(([a], [b]) => a.localeCompare(b, undefined, { numeric: true }))
        .map(([stn, list]) => calcSummary(stn, list, dateKey, dateLabel));
    };

    const mainRow = calcSummary(stationLabel, validRows, "TOTAL", "總和");
    const perStationRows = buildStationBreakdown(validRows, "TOTAL", "總和");

    // Per-day breakdown sorted chronologically ascending
    const byDateMap = new Map<string, TableRow[]>();
    for (let i = 0; i < validRows.length; i++) {
      const dKey = extractRowDateKey(validRows[i]);
      let arr = byDateMap.get(dKey);
      if (!arr) {
        arr = [];
        byDateMap.set(dKey, arr);
      }
      arr.push(validRows[i]);
    }

    const sortedDateKeys = Array.from(byDateMap.keys()).sort((a, b) => {
      if (a === "(空白日期)") return 1;
      if (b === "(空白日期)") return -1;
      return a.localeCompare(b, undefined, { numeric: true });
    });

    const years = new Set<string>();
    sortedDateKeys.forEach((dk) => {
      const m = dk.match(/^(\d{4})-\d{2}-\d{2}$/);
      if (m) years.add(m[1]);
    });
    const sameYear = years.size <= 1;

    const perDateRows: YieldSummaryRow[] = sortedDateKeys.map((dKey) => {
      const list = byDateMap.get(dKey) || [];
      const dLabel = formatYieldDateLabel(dKey, sameYear);
      const summary = calcSummary(stationLabel, list, dKey, dLabel);
      summary.stationBreakdown = buildStationBreakdown(list, dKey, dLabel);
      return summary;
    });

    const sumDailyInput = perDateRows.reduce((acc, r) => acc + r.input, 0);

    return {
      mainYieldRow: mainRow,
      stationYieldRows: perStationRows,
      dailyYieldRows: perDateRows,
      dailyInputSum: sumDailyInput,
    };
  }, [yieldRows, dataOnly, stationLabel, isRowPassing, failThreshold, lteRfHeaders, itemRules]);

  const handleCopyYieldTable = () => {
    const headers = [
      "Date",
      "Station",
      "Input",
      "Intial pass",
      "Retest pass",
      "SCOF",
      "COF",
      "FAIL",
      "RTR (%)",
      "FPY(%)",
      "FAIL(%)",
      "TCR(%)",
    ];
    const rowsToCopy: YieldSummaryRow[] = [mainYieldRow];
    if (showStationBreakdown && stationYieldRows.length > 0) {
      rowsToCopy.push(...stationYieldRows);
    }
    if (showDailyBreakdown && dailyYieldRows.length > 0) {
      dailyYieldRows.forEach((dayRow) => {
        rowsToCopy.push(dayRow);
        if (showStationBreakdown && dayRow.stationBreakdown && dayRow.stationBreakdown.length > 0) {
          rowsToCopy.push(...dayRow.stationBreakdown);
        }
      });
    }
    const lines = [
      headers.join("\t"),
      ...rowsToCopy.map((r) =>
        [
          r.dateLabel || "總和",
          r.station,
          r.input,
          r.initialPass,
          r.retestPass,
          r.scof,
          r.cof,
          r.fail,
          `${r.rtrPct.toFixed(2)}%`,
          `${r.fpyPct.toFixed(2)}%`,
          `${r.failPct.toFixed(2)}%`,
          `${r.tcrPct.toFixed(2)}%`,
        ].join("\t")
      ),
    ];
    navigator.clipboard.writeText(lines.join("\n"));
    setCopiedYieldTable(true);
    setTimeout(() => setCopiedYieldTable(false), 2000);
  };

  // Map selected Golden SNs to their row data
  const goldenRowsMap = useMemo(() => {
    const map = new Map<string, TableRow>();
    if (!selectedGoldenSns || selectedGoldenSns.length === 0) return map;
    const set = new Set(selectedGoldenSns);
    dataOnly.forEach((r) => {
      const sn = r["SN"];
      if (sn && set.has(sn)) {
        map.set(sn, r);
      }
    });
    return map;
  }, [dataOnly, selectedGoldenSns]);

  const EMPTY_NUMS: number[] = useMemo(() => [], []);
  const EMPTY_GOLDEN: { sn: string; val: number }[] = useMemo(() => [], []);

  // Single-pass extraction of numeric values, specs, and golden values per header
  const { valuesByHeaderMap, minSpecMap, maxSpecMap, goldenValuesByHeaderMap } = useMemo(() => {
    const valsMap = new Map<string, number[]>();
    const minMap = new Map<string, number>();
    const maxMap = new Map<string, number>();
    const goldenMap = new Map<string, { sn: string; val: number }[]>();

    for (let i = 0; i < uniqueCandidateHeaders.length; i++) {
      const h = uniqueCandidateHeaders[i];
      valsMap.set(h, []);
      const lsl = parseFloat(getRowValue(minRow, h, itemRules));
      const usl = parseFloat(getRowValue(maxRow, h, itemRules));
      if (!isNaN(lsl)) minMap.set(h, lsl);
      if (!isNaN(usl)) maxMap.set(h, usl);
    }

    // Extract numeric measurements in one pass over dataOnly
    for (let r = 0; r < dataOnly.length; r++) {
      const row = dataOnly[r];
      for (let c = 0; c < uniqueCandidateHeaders.length; c++) {
        const h = uniqueCandidateHeaders[c];
        const val = getRowValue(row, h, itemRules);
        if (val !== undefined && val !== "") {
          const strVal = String(val).trim().toUpperCase();
          if (strVal !== "PASS" && strVal !== "FAIL" && strVal !== "RE" && strVal !== "NA" && strVal !== "N/A") {
            const num = parseFloat(strVal);
            if (!isNaN(num) && isFinite(num)) {
              valsMap.get(h)!.push(num);
            }
          }
        }
      }
    }

    // Extract golden sample values
    if (goldenRowsMap.size > 0) {
      for (let c = 0; c < uniqueCandidateHeaders.length; c++) {
        const h = uniqueCandidateHeaders[c];
        const list: { sn: string; val: number }[] = [];
        goldenRowsMap.forEach((row, sn) => {
          const strVal = getRowValue(row, h, itemRules);
          const num = parseFloat(strVal);
          if (!isNaN(num) && isFinite(num)) {
            list.push({ sn, val: num });
          }
        });
        if (list.length > 0) {
          goldenMap.set(h, list);
        }
      }
    }

    return {
      valuesByHeaderMap: valsMap,
      minSpecMap: minMap,
      maxSpecMap: maxMap,
      goldenValuesByHeaderMap: goldenMap,
    };
  }, [uniqueCandidateHeaders, dataOnly, minRow, maxRow, itemRules, goldenRowsMap]);

  // Extract titles for each category that actually have numeric values (O(1) lookup)
  const categoryHeadersMap = useMemo(() => {
    const map = new Map<string, string[]>();
    categories.forEach((cat) => {
      const headers = getHeadersForTab(cat.tabKey).filter((h) => {
        if (!h || IGNORED_KEYS.includes(h) || checkIsMeta(h)) return false;
        const vals = valuesByHeaderMap.get(h);
        return vals !== undefined && vals.length > 0;
      });
      map.set(cat.id, headers);
    });
    return map;
  }, [categories, getHeadersForTab, isMetaHeader, valuesByHeaderMap]);

  // Sub-categories for PPT export
  const exportCategoriesWithData = useMemo(() => {
    const subCats = categories.filter(
      (c) =>
        c.id !== "ALL" &&
        !isAllCategory(c.id) &&
        !isAllCategory(c.label)
    );

    const result: { id: string; label: string; headers: string[] }[] = [];
    const assignedHeaders = new Set<string>();

    subCats.forEach((cat) => {
      const hdrs = categoryHeadersMap.get(cat.id) || [];
      if (hdrs.length > 0) {
        result.push({
          id: cat.id,
          label: cat.label,
          headers: hdrs,
        });
        hdrs.forEach((h) => assignedHeaders.add(h));
      }
    });

    const allHeaders = categoryHeadersMap.get("ALL") || [];
    const unassigned = allHeaders.filter((h) => !assignedHeaders.has(h));
    if (unassigned.length > 0) {
      const cleanPrefix = title.replace(/\s*CPK/i, "").trim() || "RF";
      result.push({
        id: "EXTRA_ITEMS",
        label: `${cleanPrefix} 其他測項`,
        headers: unassigned,
      });
    }

    if (result.length === 0 && allHeaders.length > 0) {
      result.push({
        id: "GENERAL",
        label: title.replace(/\s*CPK/i, "").trim() || "RF",
        headers: allHeaders,
      });
    }

    return result;
  }, [categories, categoryHeadersMap, title]);

  // Group all items with their category
  const allItems = useMemo(() => {
    const list: { header: string; category: string }[] = [];
    categories.forEach((cat) => {
      const headers = categoryHeadersMap.get(cat.id) || [];
      headers.forEach((h) => {
        list.push({ header: h, category: cat.label });
      });
    });
    return list;
  }, [categories, categoryHeadersMap]);

  // Filter items by selectedCategory & searchTerm
  const filteredItems = useMemo(() => {
    return allItems.filter((item) => {
      if (item.category !== selectedCategory) {
        return false;
      }
      if (searchTerm.trim()) {
        const term = searchTerm.toLowerCase();
        const shortLte = formatLteHeader(item.header).toLowerCase();
        const shortWifi = formatWifiHeader(item.header).toLowerCase();
        if (
          !item.header.toLowerCase().includes(term) &&
          !shortLte.includes(term) &&
          !shortWifi.includes(term)
        ) {
          return false;
        }
      }
      return true;
    });
  }, [allItems, selectedCategory, searchTerm]);

  // Capability summary (computed for active selectedCategory using pre-cached values)
  const statsSummary = useMemo(() => {
    if (!shouldRenderCpk || dataOnly.length === 0) return null;
    const categoryItems = allItems.filter((item) => item.category === selectedCategory);
    let goodCount = 0;
    let warnCount = 0;
    let failCount = 0;
    let totalCpkSum = 0;
    let calculatedCount = 0;

    for (let idx = 0; idx < categoryItems.length; idx++) {
      const item = categoryItems[idx];
      const vals = valuesByHeaderMap.get(item.header);
      if (!vals || vals.length < 2) continue;
      let sum = 0;
      for (let i = 0; i < vals.length; i++) sum += vals[i];
      const mean = sum / vals.length;
      let mr = 0;
      for (let i = 1; i < vals.length; i++) mr += Math.abs(vals[i] - vals[i - 1]);
      const within = mr / (vals.length - 1) / 1.128;
      if (within <= 0) continue;

      let lsl = minSpecMap.get(item.header) ?? NaN;
      let usl = maxSpecMap.get(item.header) ?? NaN;
      if (!isNaN(lsl) && !isNaN(usl) && lsl > usl) {
        const t = lsl;
        lsl = usl;
        usl = t;
      }
      const cpu = !isNaN(usl) ? (usl - mean) / (3 * within) : null;
      const cpl = !isNaN(lsl) ? (mean - lsl) / (3 * within) : null;
      const cpk = cpu !== null && cpl !== null ? Math.min(cpu, cpl) : (cpu ?? cpl);
      if (cpk !== null && !isNaN(cpk)) {
        totalCpkSum += cpk;
        calculatedCount++;
        if (cpk >= 1.33) goodCount++;
        else if (cpk >= 1.0) warnCount++;
        else failCount++;
      }
    }

    return {
      total: categoryItems.length,
      evaluated: calculatedCount,
      goodCount,
      warnCount,
      failCount,
      avgCpk: calculatedCount > 0 ? (totalCpkSum / calculatedCount).toFixed(2) : "N/A",
    };
  }, [shouldRenderCpk, allItems, selectedCategory, dataOnly.length, valuesByHeaderMap, minSpecMap, maxSpecMap]);

  const activeFocusItem =
    filteredItems.length > 0
      ? filteredItems[Math.min(focusedIndex, filteredItems.length - 1)]
      : null;

  return (
    <div className="flex-1 flex flex-col bg-gray-100 min-h-0 overflow-hidden">
      {/* Top Filter & Navigation Bar */}
      <div className="bg-white border-b border-gray-200 px-4 py-3 flex flex-col gap-3 shadow-xs">
        <div className="flex flex-col lg:flex-row items-start lg:items-center justify-between gap-3">
          {/* Category Tabs */}
          <div className="flex items-center gap-1 bg-gray-100 p-1 rounded-lg border border-gray-200 overflow-x-auto max-w-full">
            {categories.map((cat) => {
              const count = categoryHeadersMap.get(cat.id)?.length || 0;
              return (
                <button
                  key={cat.id}
                  onClick={() => {
                    setSelectedCategory(cat.label);
                    setFocusedIndex(0);
                    setDisplayLimit(30);
                  }}
                  className={`px-3 py-1 text-xs font-semibold rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                    selectedCategory === cat.label
                      ? "bg-white text-blue-700 shadow-xs border border-gray-200"
                      : "text-gray-600 hover:text-gray-900"
                  }`}
                >
                  {cat.label} ({count})
                </button>
              );
            })}
          </div>

          {/* View Mode Switcher, Config Selector, Search & Controls */}
          <div className="flex items-center gap-2 flex-wrap w-full lg:w-auto">
            {dateRangeFilterNode}

            {/* Search Input */}
            <div className="relative flex-1 sm:w-52">
              <Search
                size={14}
                className="absolute left-2.5 top-1/2 -translate-y-1/2 text-gray-400"
              />
              <input
                type="text"
                placeholder="搜尋 Title (例如 B8, OFDM, 2412)..."
                value={searchTerm}
                onChange={(e) => {
                  setSearchTerm(e.target.value);
                  setFocusedIndex(0);
                  setDisplayLimit(30);
                }}
                className="w-full pl-8 pr-3 py-1.5 text-xs bg-gray-50 border border-gray-300 rounded focus:bg-white focus:outline-none focus:ring-1 focus:ring-blue-500"
              />
            </div>

            {/* View Mode Toggle */}
            <div className="flex items-center bg-gray-100 p-0.5 rounded border border-gray-200 text-xs">
              <button
                onClick={() => setViewMode("list")}
                className={`px-2.5 py-1 rounded font-medium transition-colors cursor-pointer ${
                  viewMode === "list"
                    ? "bg-white text-gray-900 shadow-xs font-semibold"
                    : "text-gray-600 hover:text-gray-900"
                }`}
              >
                全部展開
              </button>
              <button
                onClick={() => setViewMode("focus")}
                className={`px-2.5 py-1 rounded font-medium transition-colors cursor-pointer ${
                  viewMode === "focus"
                    ? "bg-white text-gray-900 shadow-xs font-semibold"
                    : "text-gray-600 hover:text-gray-900"
                }`}
              >
                單圖聚焦
              </button>
            </div>

            {/* CPK Buttons */}
            <div className="flex items-center gap-2 border-l border-gray-200 pl-2">
              <button
                onClick={handleGenerateCpk}
                disabled={isCalculating || dataOnly.length === 0}
                className={`flex items-center gap-1.5 px-3 py-1 text-xs font-bold rounded shadow-2xs border transition-all cursor-pointer ${
                  isCpkGenerated
                    ? "bg-emerald-50 text-emerald-700 border-emerald-300 hover:bg-emerald-100"
                    : "bg-blue-600 text-white border-blue-700 hover:bg-blue-700"
                } disabled:opacity-50 disabled:pointer-events-none`}
                title="點擊後開始計算並繪製所有項目的 CPK 直方圖與製程能力"
              >
                {isCalculating ? (
                  <>
                    <Loader2 size={14} className="animate-spin" />
                    <span>計算中...</span>
                  </>
                ) : isCpkGenerated ? (
                  <>
                    <RefreshCw size={14} />
                    <span>重新產生 CPK</span>
                  </>
                ) : (
                  <>
                    <Play size={14} className="fill-current" />
                    <span>產生 CPK</span>
                  </>
                )}
              </button>

              <button
                onClick={handleExportPpt}
                disabled={isExportingPpt || dataOnly.length === 0 || !shouldRenderCpk}
                className="flex items-center gap-1.5 px-3 py-1 text-xs font-bold text-white bg-orange-600 border border-orange-700 rounded shadow-2xs transition-all hover:bg-orange-700 cursor-pointer disabled:opacity-50 disabled:pointer-events-none"
                title="將所有 CPK 直方圖與製程能力分析圖表匯出為 PowerPoint (.pptx) 簡報"
              >
                {isExportingPpt ? (
                  <>
                    <Loader2 size={14} className="animate-spin" />
                    <span>匯出 PPT 中...</span>
                  </>
                ) : (
                  <>
                    <Presentation size={14} />
                    <span>匯出 PPT</span>
                  </>
                )}
              </button>

              <label className="flex items-center gap-1.5 text-xs text-gray-600 cursor-pointer select-none" title="勾選後，匯入或篩選資料時將自動即時繪製 CPK 圖表">
                <input
                  type="checkbox"
                  checked={autoGenerate}
                  onChange={(e) => handleToggleAuto(e.target.checked)}
                  className="rounded border-gray-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 cursor-pointer"
                />
                <span className="font-medium whitespace-nowrap">自動產生</span>
              </label>
            </div>

            {/* Curve Visibility Toggles */}
            <div className="flex items-center gap-2.5 border-l border-gray-200 pl-2">
              <label
                className={`flex items-center gap-1.5 text-xs px-2 py-1 rounded border cursor-pointer select-none transition-colors ${
                  showWithinCurve
                    ? "bg-red-50/70 border-red-300 text-red-900 font-semibold"
                    : "bg-gray-50 border-gray-200 text-gray-500 hover:bg-gray-100"
                }`}
                title="切換顯示或隱藏 Within 常態分佈曲線（紅色實線）"
              >
                <input
                  type="checkbox"
                  checked={showWithinCurve}
                  onChange={(e) => setShowWithinCurve(e.target.checked)}
                  className="rounded border-gray-300 text-red-600 focus:ring-red-500 w-3.5 h-3.5 cursor-pointer accent-red-600"
                />
                <span className="inline-block w-3.5 h-0.5 bg-[#d32f2f] rounded-full" />
                <span className="whitespace-nowrap">Within</span>
              </label>

              <label
                className={`flex items-center gap-1.5 text-xs px-2 py-1 rounded border cursor-pointer select-none transition-colors ${
                  showOverallCurve
                    ? "bg-gray-100 border-gray-400 text-gray-900 font-semibold"
                    : "bg-gray-50 border-gray-200 text-gray-500 hover:bg-gray-100"
                }`}
                title="切換顯示或隱藏 Overall 常態分佈曲線（黑色虛線）"
              >
                <input
                  type="checkbox"
                  checked={showOverallCurve}
                  onChange={(e) => setShowOverallCurve(e.target.checked)}
                  className="rounded border-gray-300 text-gray-800 focus:ring-gray-600 w-3.5 h-3.5 cursor-pointer accent-gray-800"
                />
                <span className="inline-block w-3.5 border-t-2 border-dashed border-[#222222]" />
                <span className="whitespace-nowrap">Overall</span>
              </label>
            </div>
          </div>
        </div>



        {/* Focus Mode Title Select Bar */}
        {viewMode === "focus" && filteredItems.length > 0 && (
          <div className="flex items-center justify-between gap-3 pt-2 border-t border-gray-100">
            <div className="flex items-center gap-2 flex-1">
              <span className="text-xs text-gray-500 font-medium whitespace-nowrap">
                選擇 Title:
              </span>
              <select
                value={focusedIndex}
                onChange={(e) => setFocusedIndex(Number(e.target.value))}
                className="text-xs border border-gray-300 rounded px-2 py-1 bg-white max-w-full truncate font-mono cursor-pointer"
              >
                {filteredItems.map((item, idx) => {
                  const short =
                    formatLteHeader(item.header) !== item.header
                      ? formatLteHeader(item.header)
                      : formatWifiHeader(item.header) !== item.header
                      ? formatWifiHeader(item.header)
                      : item.header;
                  const label = short !== item.header ? `${short} (${item.header})` : item.header;
                  return (
                    <option key={item.header} value={idx}>
                      [{item.category}] {label}
                    </option>
                  );
                })}
              </select>
            </div>

            <div className="flex items-center gap-1">
              <button
                disabled={focusedIndex <= 0}
                onClick={() => setFocusedIndex((prev) => Math.max(0, prev - 1))}
                className="p-1 rounded border border-gray-300 hover:bg-gray-100 disabled:opacity-30 disabled:pointer-events-none cursor-pointer"
                title="前一項"
              >
                <ChevronLeft size={16} />
              </button>
              <span className="text-xs text-gray-600 font-mono px-1">
                {focusedIndex + 1} / {filteredItems.length}
              </span>
              <button
                disabled={focusedIndex >= filteredItems.length - 1}
                onClick={() =>
                  setFocusedIndex((prev) => Math.min(filteredItems.length - 1, prev + 1))
                }
                className="p-1 rounded border border-gray-300 hover:bg-gray-100 disabled:opacity-30 disabled:pointer-events-none cursor-pointer"
                title="後一項"
              >
                <ChevronRight size={16} />
              </button>
            </div>
          </div>
        )}

        {/* Capability Stats Summary Strip */}
        {statsSummary && statsSummary.evaluated > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-3 text-xs bg-slate-50 border border-slate-200 rounded px-3 py-1.5 text-slate-700">
            <div className="flex flex-wrap items-center gap-3">
              <span className="font-semibold text-slate-800 flex items-center gap-1">
                <BarChart3 size={14} className="text-blue-600" />
                CPK 總覽評估 ({selectedCategory}):
              </span>
              <span>
                已分析項目: <strong>{statsSummary.evaluated}</strong> / {statsSummary.total}
              </span>
              <span>
                平均 Cpk: <strong>{statsSummary.avgCpk}</strong>
              </span>
              <span className="text-emerald-700 font-medium">
                ● 合格 (≥1.33): <strong>{statsSummary.goodCount}</strong>
              </span>
              <span className="text-amber-700 font-medium">
                ● 警戒 (1.0~1.33): <strong>{statsSummary.warnCount}</strong>
              </span>
              <span className="text-rose-700 font-medium">
                ● 不合格 (&lt;1.0): <strong>{statsSummary.failCount}</strong>
              </span>
            </div>

            {selectedGoldenSns && selectedGoldenSns.length > 0 && (
              <div className="flex items-center gap-1.5 bg-amber-50 border border-amber-300 text-amber-900 px-2.5 py-0.5 rounded font-medium text-xs shadow-2xs">
                <Crown size={13} className="text-amber-600 fill-amber-500" />
                <span>標記 Golden Sample ({selectedGoldenSns.length}台): <strong className="font-mono text-amber-950">{selectedGoldenSns.join(", ")}</strong></span>
                <span className="text-[10px] text-amber-700 bg-amber-100/80 px-1 py-0.2 rounded">圖表以橘虛線標示</span>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Main Content Area */}
      <div className="flex-1 p-4 overflow-y-auto min-h-0">
        {dataOnly.length > 0 && (
          <div className="max-w-6xl mx-auto mb-4 bg-white border border-gray-300 rounded-lg shadow-xs overflow-hidden">
            <div className="px-3 py-1.5 bg-gray-50 border-b border-gray-200 flex items-center justify-between gap-2 flex-wrap">
              <div className="flex items-center gap-2 text-xs">
                <span className="font-bold text-gray-800">DATA 良率與重測統計摘要</span>
                <span className="text-gray-500">
                  （依不重複 SN 與測試時間順序統計：Input = {mainYieldRow.input} 台）
                </span>
              </div>
              <div className="flex items-center gap-2">
                {!isYieldTableCollapsed && dailyYieldRows.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setShowDailyBreakdown((v) => !v)}
                    className={`flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium border rounded transition-colors cursor-pointer ${
                      showDailyBreakdown
                        ? "text-blue-700 bg-blue-50 border-blue-300 hover:bg-blue-100"
                        : "text-gray-700 bg-white border-gray-300 hover:bg-gray-100"
                    }`}
                  >
                    <Calendar size={12} />
                    <span>每日明細 ({dailyYieldRows.length} 天)</span>
                    {showDailyBreakdown ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
                  </button>
                )}
                {!isYieldTableCollapsed && stationYieldRows.length > 0 && (
                  <button
                    type="button"
                    onClick={() => setShowStationBreakdown((v) => !v)}
                    className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors cursor-pointer"
                  >
                    {showStationBreakdown ? <ChevronUp size={12} /> : <ChevronDown size={12} />}
                    <span>各 Station 明細 ({stationYieldRows.length})</span>
                  </button>
                )}
                <button
                  type="button"
                  onClick={handleCopyYieldTable}
                  className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors cursor-pointer"
                  title="複製為 Excel 表格格式"
                >
                  {copiedYieldTable ? (
                    <>
                      <Check size={12} className="text-emerald-600" />
                      <span className="text-emerald-700">已複製</span>
                    </>
                  ) : (
                    <>
                      <Copy size={12} />
                      <span>複製表格</span>
                    </>
                  )}
                </button>
                <button
                  type="button"
                  onClick={() => setIsYieldTableCollapsed((v) => !v)}
                  className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors cursor-pointer"
                >
                  {isYieldTableCollapsed ? <ChevronDown size={12} /> : <ChevronUp size={12} />}
                  <span>{isYieldTableCollapsed ? "展開表格" : "收合"}</span>
                </button>
              </div>
            </div>
            {!isYieldTableCollapsed && (
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-[#FCE4D6] text-gray-900 font-semibold text-left">
                    <th className="px-3 py-1.5 border-r border-b border-gray-300 whitespace-nowrap">
                      Date
                    </th>
                    <th className="px-3 py-1.5 border-r border-b border-gray-300 whitespace-nowrap">
                      Station
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="DATA 分頁中不重複 SN 總數 (Intial pass + Retest pass + SCOF + COF + FAIL)"
                    >
                      Input
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="第一次測試即 PASS 之不重複 SN 數"
                    >
                      Intial pass
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="初測 FAIL，後續重測為 PASS 之不重複 SN 數（下方另標註曾有 LTE 無資料測試數據且最終 PASS 之機台數）"
                    >
                      Retest pass
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="Result/Status 標記為 SCOF PASS 之不重複 SN 數（SCOF FAIL 計入 FAIL）"
                    >
                      SCOF
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="Result/Status 標記為 COF PASS 之不重複 SN 數（COF FAIL 計入 FAIL）"
                    >
                      COF
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title={`最終結果為 FAIL 或累計達 ${failThreshold} 次 FAIL 之不重複 SN 數（可切換第2次/第3次 FAIL）`}
                    >
                      <div className="inline-flex items-center justify-end gap-1">
                        <span>FAIL</span>
                        <select
                          value={failThreshold}
                          onChange={(e) => setFailThreshold(Number(e.target.value) as 2 | 3)}
                          className="text-[11px] font-semibold bg-white/90 text-gray-800 border border-amber-300 rounded px-1 py-0 leading-tight focus:outline-none focus:ring-1 focus:ring-blue-500 cursor-pointer"
                          title="選擇第幾次 FAIL 即計入 FAIL（預設：第3次 FAIL）"
                        >
                          <option value={3}>第3次</option>
                          <option value={2}>第2次</option>
                        </select>
                      </div>
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="RTR (%) = Retest pass / Input × 100%"
                    >
                      RTR (%)
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="FPY(%) = Intial pass / Input × 100%"
                    >
                      FPY(%)
                    </th>
                    <th
                      className="px-3 py-1.5 border-r border-b border-gray-300 text-right whitespace-nowrap"
                      title="FAIL(%) = FAIL / Input × 100%"
                    >
                      FAIL(%)
                    </th>
                    <th
                      className="px-3 py-1.5 border-b border-gray-300 text-right whitespace-nowrap"
                      title="TCR(%) = (Intial pass + Retest pass) / Input × 100%"
                    >
                      TCR(%)
                    </th>
                  </tr>
                </thead>
                <tbody className="font-mono text-gray-900">
                  {(() => {
                    const displayRows: { row: YieldSummaryRow; kind: "total" | "total_station" | "day" | "day_station" }[] = [
                      { row: mainYieldRow, kind: "total" },
                    ];
                    if (showStationBreakdown && stationYieldRows.length > 0) {
                      stationYieldRows.forEach((stRow) => {
                        displayRows.push({ row: stRow, kind: "total_station" });
                      });
                    }
                    if (showDailyBreakdown && dailyYieldRows.length > 0) {
                      dailyYieldRows.forEach((dayRow) => {
                        displayRows.push({ row: dayRow, kind: "day" });
                        if (showStationBreakdown && dayRow.stationBreakdown && dayRow.stationBreakdown.length > 0) {
                          dayRow.stationBreakdown.forEach((stRow) => {
                            displayRows.push({ row: stRow, kind: "day_station" });
                          });
                        }
                      });
                    }

                    return displayRows.map(({ row: yRow, kind }, rIdx) => {
                      const isTotal = kind === "total";
                      const isSubRow = kind === "total_station" || kind === "day_station";
                      const isSeparatorAfterTotal =
                        (isTotal && !(showStationBreakdown && stationYieldRows.length > 0) && showDailyBreakdown && dailyYieldRows.length > 0) ||
                        (kind === "total_station" &&
                          rIdx === stationYieldRows.length &&
                          showDailyBreakdown &&
                          dailyYieldRows.length > 0);

                      return (
                        <tr
                          key={`${kind}-${yRow.dateKey || "all"}-${yRow.station}-${rIdx}`}
                          className={
                            isTotal
                              ? "bg-amber-50/70 hover:bg-amber-50 font-bold"
                              : isSubRow
                              ? "bg-gray-50/80 hover:bg-blue-50/40"
                              : "bg-white hover:bg-blue-50/30"
                          }
                        >
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 whitespace-nowrap ${
                              isTotal
                                ? "font-sans text-gray-900 font-bold"
                                : isSubRow
                                ? "pl-6 font-sans text-gray-400 text-[11px]"
                                : "font-mono text-gray-800 font-semibold"
                            }`}
                            title={
                              isTotal
                                ? dailyInputSum !== yRow.input
                                  ? `全區間不重複 SN 總數（各日累計 Input = ${dailyInputSum} 台，含跨日重測機台）`
                                  : `全區間總和（共 ${dailyYieldRows.length} 天）`
                                : yRow.dateKey
                            }
                          >
                            {isTotal ? (
                              <span className="inline-flex items-center gap-1.5">
                                <span>總和</span>
                                {dailyYieldRows.length > 0 && (
                                  <span className="text-[10px] font-mono font-normal text-amber-800 bg-amber-100/80 px-1.5 py-0.2 rounded">
                                    {dailyYieldRows.length}天
                                  </span>
                                )}
                              </span>
                            ) : isSubRow ? (
                              "↳"
                            ) : (
                              yRow.dateLabel || yRow.dateKey || "-"
                            )}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 font-sans whitespace-nowrap ${
                              isSubRow
                                ? "pl-6 text-gray-600 font-medium"
                                : isTotal
                                ? "text-gray-900 font-bold"
                                : "text-gray-800 font-medium"
                            }`}
                          >
                            {yRow.station}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums ${
                              isTotal ? "font-bold text-gray-900" : "font-semibold"
                            }`}
                          >
                            {yRow.input}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums text-emerald-700`}
                          >
                            {yRow.initialPass}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums text-amber-700`}
                            title={
                              lteRfHeaders.length > 0
                                ? yRow.retestPassLteNoDataSns.length > 0
                                  ? `共 ${yRow.retestPassLteNoData} 台曾有 LTE 無資料測試數據且最後 PASS：\n${yRow.retestPassLteNoDataSns.join(", ")}`
                                  : "0 台曾有 LTE 無資料測試數據且最後 PASS"
                                : undefined
                            }
                          >
                            <div className="leading-tight">{yRow.retestPass}</div>
                            {lteRfHeaders.length > 0 && (
                              <div
                                className={`text-[10px] font-sans font-medium leading-tight mt-0.5 whitespace-nowrap ${
                                  yRow.retestPassLteNoData > 0 ? "text-sky-700" : "text-gray-400"
                                }`}
                              >
                                LTE無資料重測過: {yRow.retestPassLteNoData} 台
                              </div>
                            )}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums text-gray-700`}
                          >
                            {yRow.scof}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums text-gray-700`}
                          >
                            {yRow.cof}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums ${
                              yRow.fail > 0 ? "text-rose-700 font-bold" : "text-gray-700"
                            }`}
                          >
                            {yRow.fail}
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums`}
                          >
                            {yRow.rtrPct.toFixed(2)}%
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums text-blue-700`}
                          >
                            {yRow.fpyPct.toFixed(2)}%
                          </td>
                          <td
                            className={`px-3 py-1.5 border-r ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums ${
                              yRow.fail > 0 ? "text-rose-700 font-bold" : "text-gray-700"
                            }`}
                          >
                            {yRow.failPct.toFixed(2)}%
                          </td>
                          <td
                            className={`px-3 py-1.5 ${
                              isSeparatorAfterTotal ? "border-b-2 border-b-gray-400" : "border-b"
                            } border-gray-300 text-right tabular-nums text-emerald-700`}
                          >
                            {yRow.tcrPct.toFixed(2)}%
                          </td>
                        </tr>
                      );
                    });
                  })()}
                </tbody>
              </table>
            </div>
            )}
          </div>
        )}
        {dataOnly.length > 0 && filteredItems.length > 0 && (
          <CpkSummaryTable
            title={title}
            selectedCategory={selectedCategory}
            items={filteredItems}
            valuesByHeaderMap={valuesByHeaderMap}
            minSpecMap={minSpecMap}
            maxSpecMap={maxSpecMap}
            onSelectChannel={(header) => {
              const idx = filteredItems.findIndex((it) => it.header === header);
              if (idx !== -1) {
                setFocusedIndex(idx);
                setViewMode("focus");
                setIsCpkGenerated(true);
              }
            }}
          />
        )}
        {dataOnly.length === 0 ? (
          <div className="bg-white border border-dashed border-gray-300 rounded-xl p-10 text-center max-w-2xl mx-auto my-8 shadow-xs">
            <div className="w-14 h-14 mx-auto mb-4 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center">
              <BarChart3 size={28} />
            </div>
            <h3 className="text-lg font-bold text-gray-800 mb-2">尚未匯入測試資料</h3>
            <p className="text-sm text-gray-500 mb-6 max-w-md mx-auto leading-relaxed">
              <strong>{title}</strong> 分頁會針對{" "}
              {categories.map((c) => c.label).join("、")} 的每個 Title
              生成個別的 CPK 直方圖與製程能力分析圖表。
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
        ) : !shouldRenderCpk ? (
          <div className="bg-white border border-blue-200 rounded-xl p-8 text-center max-w-2xl mx-auto my-8 shadow-xs">
            <div className="w-14 h-14 mx-auto mb-4 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center">
              <BarChart3 size={28} />
            </div>
            <h3 className="text-lg font-bold text-gray-800 mb-2">已載入 {dataOnly.length} 筆測試數據</h3>
            <p className="text-sm text-gray-600 mb-6 max-w-md mx-auto leading-relaxed">
              為提升大量數據匯入與切換時的流暢度，系統暫未自動繪製 CPK 圖表。請點擊下方<strong>「產生 CPK」</strong>按鈕開始繪製與計算分析。
            </p>
            <div className="flex items-center justify-center gap-3">
              <button
                onClick={handleGenerateCpk}
                disabled={isCalculating}
                className="flex items-center gap-2 px-5 py-2.5 text-sm font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow transition-all cursor-pointer"
              >
                {isCalculating ? (
                  <>
                    <Loader2 size={18} className="animate-spin" />
                    <span>計算中...</span>
                  </>
                ) : (
                  <>
                    <Sparkles size={18} />
                    <span>產生 CPK 圖表分析</span>
                  </>
                )}
              </button>
            </div>
          </div>
        ) : filteredItems.length === 0 ? (
          <div className="bg-white border border-gray-200 rounded-lg p-8 text-center text-gray-500 text-sm">
            沒有符合「{searchTerm}」的測試項目。請嘗試搜尋其他關鍵字。
          </div>
        ) : viewMode === "focus" && activeFocusItem ? (
          <div id="cpk-export-container" className="max-w-5xl mx-auto">
            <CpkHistogramCard
              key={activeFocusItem.header}
              header={activeFocusItem.header}
              category={activeFocusItem.category}
              values={valuesByHeaderMap.get(activeFocusItem.header) || EMPTY_NUMS}
              goldenValues={goldenValuesByHeaderMap.get(activeFocusItem.header) || EMPTY_GOLDEN}
              minSpec={minSpecMap.get(activeFocusItem.header) ?? NaN}
              maxSpec={maxSpecMap.get(activeFocusItem.header) ?? NaN}
              showWithinCurve={showWithinCurve}
              showOverallCurve={showOverallCurve}
            />
          </div>
        ) : (
          <div id="cpk-export-container" className="flex flex-col gap-2 max-w-6xl mx-auto pb-6">
            {filteredItems.slice(0, displayLimit).map((item) => (
              <CpkHistogramCard
                key={item.header}
                header={item.header}
                category={item.category}
                values={valuesByHeaderMap.get(item.header) || EMPTY_NUMS}
                goldenValues={goldenValuesByHeaderMap.get(item.header) || EMPTY_GOLDEN}
                minSpec={minSpecMap.get(item.header) ?? NaN}
                maxSpec={maxSpecMap.get(item.header) ?? NaN}
                showWithinCurve={showWithinCurve}
                showOverallCurve={showOverallCurve}
              />
            ))}
            {filteredItems.length > displayLimit && (
              <div className="flex items-center justify-center gap-3 pt-4 pb-2">
                <button
                  onClick={() => setDisplayLimit((prev) => prev + 30)}
                  className="px-4 py-2 text-xs font-semibold text-blue-700 bg-blue-50 border border-blue-200 rounded-lg hover:bg-blue-100 transition-colors shadow-xs cursor-pointer"
                >
                  載入更多測項 (+30 項)
                </button>
                <button
                  onClick={() => setDisplayLimit(filteredItems.length)}
                  className="px-4 py-2 text-xs font-semibold text-gray-700 bg-white border border-gray-300 rounded-lg hover:bg-gray-50 transition-colors shadow-xs cursor-pointer"
                >
                  展開顯示全部 ({filteredItems.length} 項)
                </button>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Exporting Progress Modal Overlay */}
      {isExportingPpt && (
        <div className="fixed inset-0 z-50 bg-slate-900/80 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-xl shadow-2xl border border-gray-200 p-6 max-w-md w-full flex flex-col items-center text-center animate-in fade-in zoom-in-95 duration-150">
            <div className="w-12 h-12 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center mb-3">
              <Presentation size={24} className="animate-pulse" />
            </div>
            <h3 className="text-base font-bold text-gray-900 mb-1">正在匯出 PowerPoint 簡報</h3>
            <p className="text-xs text-gray-600 mb-4 font-mono truncate max-w-full px-2">
              {exportProgress?.message || "正在準備分組 CPK 圖表..."}
            </p>

            {/* Progress Bar */}
            <div className="w-full bg-gray-200 rounded-full h-2.5 mb-2 overflow-hidden">
              <div
                className="bg-blue-600 h-2.5 rounded-full transition-all duration-150"
                style={{
                  width: `${
                    exportProgress && exportProgress.total > 0
                      ? Math.min(100, Math.round((exportProgress.current / exportProgress.total) * 100))
                      : 5
                  }%`,
                }}
              />
            </div>
            <div className="flex justify-between w-full text-[11px] text-gray-500 font-mono mb-4">
              <span>
                進度: {exportProgress?.current || 0} / {exportProgress?.total || 0} 項
              </span>
              <span>
                {exportProgress && exportProgress.total > 0
                  ? Math.min(100, Math.round((exportProgress.current / exportProgress.total) * 100))
                  : 0}
                %
              </span>
            </div>

            {/* Cancel Button */}
            <div className="pt-3 border-t border-gray-100 w-full flex justify-center">
              <button
                type="button"
                onClick={handleCancelExport}
                className="flex items-center gap-1.5 px-4 py-1.5 text-xs font-semibold text-gray-700 bg-gray-100 hover:bg-red-50 hover:text-red-700 hover:border-red-300 border border-gray-300 rounded-lg shadow-2xs transition-all cursor-pointer"
                title="取消目前的 PowerPoint 匯出作業"
              >
                <X size={14} />
                <span>取消匯出</span>
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
