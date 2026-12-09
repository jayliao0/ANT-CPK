/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { memo, useState, useRef, useMemo, useEffect, useLayoutEffect, useTransition, useCallback, type ChangeEvent, type DragEvent } from "react";
import { limitRows, tableHeaders, TableRow } from "./data";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { Download, Upload, FolderUp, FileSpreadsheet, Settings, Trash2, Loader2, BarChart3, GitCompare, CheckCircle2, TrendingUp, Crown, FolderSync, ChevronDown, Check, SlidersHorizontal, RotateCcw, X } from "lucide-react";
import DateRangeFilter from "./components/DateRangeFilter";
import MultiSelectFilter from "./components/MultiSelectFilter";
import CpkView, { CpkCategoryConfig } from "./components/CpkView";
import ChartView from "./components/ChartView";
import CompareView from "./components/CompareView";
import GrrView from "./components/GrrView";
import GoldenView from "./components/GoldenView";
import KeepAliveTab from "./components/KeepAliveTab";
import LteSettingView, {
  LteFullConfig,
  loadLteFullConfig,
  saveLteFullConfig,
  parseTitleRange,
  sortMetadataHeaders,
  colToIdx,
  matchItemRule,
  sortItemRules,
  ItemRule,
  getMeasuredCol,
  SubTabConfig,
  defaultSubTabs,
  matchSingleRule,
} from "./components/LteSettingView";
import WifiSettingView, {
  WifiFullConfig,
  loadWifiFullConfig,
  saveWifiFullConfig,
  getWifiMeasuredCol,
  matchWifiItemRule,
  defaultWifiSubTabs,
} from "./components/WifiSettingView";
import {
  formatLteHeader,
  formatWifiHeader,
  findMatchingHeader,
  getRowValue,
  isLteHeader,
  isWifiHeader,
  sortLteHeadersByFrequency,
  sortWifiHeadersByFrequency,
  formatDateTime,
  extractDateOnly,
  filterLatestRowsBySN,
  parseTimeToMillis,
  is5gHeader,
  extractDutSn,
  extractTestResult,
  applyStripRule,
  clearHeaderKeyCache,
} from "./utils/formatters";
import { XlsxWorkerPool } from "./workers/xlsxPool";
import {
  defaultAutoFolderConfig,
  loadDirectoryHandle,
  getCachedDirectoryHandleSync,
  isDirectoryHandlesPreloaded,
  preloadDirectoryHandles,
  verifyDirectoryReadPermission,
  readExcelFilesFromDirectoryHandle,
  tryPickDirectoryHandle,
  getCachedFolderFiles,
  setCachedFolderFiles,
  clearDirectoryHandle,
  getFileFingerprint,
  isExcelOnlyFilename,
  isExcelOrCsvFilename,
  extractExcelFilesFromDataTransfer,
} from "./utils/folderSync";

const MemoChartView = memo(ChartView);
const MemoCpkView = memo(CpkView);
const MemoCompareView = memo(CompareView);
const MemoGrrView = memo(GrrView);
const MemoGoldenView = memo(GoldenView);

type TabType = "LTE DATA" | "LTE CHART" | "LTE CPK" | "LTE Setting";
type LteSubView = "LTE RAW DATA" | "LTE ANT0 TX" | "LTE ANT0 RX" | "LTE ANT1 TX";
type WifiSubView = "WIFI RAW DATA" | "WIFI TX" | "WIFI RX";
export type ThresholdOp = ">=" | ">" | "<=" | "<" | "=" | "between" | "not_between";

export default function App() {
  const [modePrefix, setModePrefix] = useState<string>(() => {
    return localStorage.getItem("rf_mode_prefix") || "LTE";
  });

  const [activeTab, setActiveTab] = useState<string>(() => {
    const p = localStorage.getItem("rf_mode_prefix") || "LTE";
    return `${p} DATA`;
  });
  const [isTabPending, startTabTransition] = useTransition();

  // LTE & WIFI Excel 儲存格座標設定
  const [lteConfig, setLteConfig] = useState<LteFullConfig>(loadLteFullConfig);
  const [wifiConfig, setWifiConfig] = useState<WifiFullConfig>(loadWifiFullConfig);

  const isWifiTab =
    activeTab.startsWith("WIFI") ||
    (modePrefix.toUpperCase().includes("WIFI") &&
      !activeTab.startsWith("LTE") &&
      !activeTab.includes("LTE"));

  const handleModePrefixChange = useCallback(
    (newPrefix: string) => {
      const clean = newPrefix.trim() || "LTE";
      setModePrefix((prev) => {
        if (activeTab.startsWith(prev)) {
          const suffix = activeTab.slice(prev.length);
          setActiveTab(`${clean}${suffix}`);
        }
        return clean;
      });
      localStorage.setItem("rf_mode_prefix", clean);
    },
    [activeTab]
  );

  const activeConfig = isWifiTab ? wifiConfig : lteConfig;

  const mainTabs = useMemo(() => {
    const activeCfg = isWifiTab ? wifiConfig : lteConfig;
    const showPrefix = activeCfg.useModePrefix !== false;
    const p = modePrefix.trim() || (isWifiTab ? "WIFI" : "LTE");

    const enabled = activeCfg.enabledTabs || {
      chart: false,
      cpk: false,
      compare: false,
      grr: false,
      golden: false,
    };

    const tabs: string[] = [];
    tabs.push(showPrefix ? `${p} DATA` : "DATA");

    if (enabled.chart === true) {
      tabs.push(showPrefix ? `${p} CHART` : "CHART");
    }
    if (enabled.cpk === true) {
      tabs.push(showPrefix ? `${p} CPK` : "CPK");
    }
    if (enabled.compare === true) {
      tabs.push(showPrefix ? `${p} Compare` : "Compare");
    }
    if (enabled.grr === true) {
      tabs.push(showPrefix ? `${p} Plot` : "Plot");
    }
    if (enabled.golden === true) {
      tabs.push(showPrefix ? `${p} Golden` : "Golden");
    }

    tabs.push("Setting");
    return tabs;
  }, [modePrefix, isWifiTab, wifiConfig, lteConfig]);

  useEffect(() => {
    if (!mainTabs.includes(activeTab)) {
      const dataTab = mainTabs.find((t) => t.endsWith("DATA") || t === "DATA") || mainTabs[0];
      if (dataTab) {
        setActiveTab(dataTab);
      }
    }
  }, [mainTabs, activeTab]);

  const [lteSubView, setLteSubView] = useState<LteSubView>("LTE RAW DATA");
  const [wifiSubView, setWifiSubView] = useState<WifiSubView>("WIFI RAW DATA");
  const [groupBySN, setGroupBySN] = useState<boolean>(false);
  const [sortByFreq, setSortByFreq] = useState<boolean>(true);

  const [lteThresholds, setLteThresholds] = useState<Record<string, string>>({
    "LTE ANT0 TX": "",
    "LTE ANT0 RX": "",
    "LTE ANT1 TX": "",
  });
  const [lteThresholdMaxs, setLteThresholdMaxs] = useState<Record<string, string>>({});
  const [lteThresholdOps, setLteThresholdOps] = useState<Record<string, ThresholdOp>>({
    "LTE ANT0 TX": ">=",
    "LTE ANT0 RX": "<=",
    "LTE ANT1 TX": ">=",
  });
  const [wifiThresholds, setWifiThresholds] = useState<Record<string, string>>({
    "WIFI TX": "",
    "WIFI RX": "",
  });
  const [wifiThresholdMaxs, setWifiThresholdMaxs] = useState<Record<string, string>>({});
  const [wifiThresholdOps, setWifiThresholdOps] = useState<Record<string, ThresholdOp>>({
    "WIFI TX": ">=",
    "WIFI RX": "<=",
  });
  const [lteStartDate, setLteStartDate] = useState<string>("");
  const [lteEndDate, setLteEndDate] = useState<string>("");
  const [wifiStartDate, setWifiStartDate] = useState<string>("");
  const [wifiEndDate, setWifiEndDate] = useState<string>("");
  const [lteSelectedConfigs, setLteSelectedConfigs] = useState<string[]>([]);
  const [lteSelectedStations, setLteSelectedStations] = useState<string[]>([]);
  const [lteSelectedModes, setLteSelectedModes] = useState<string[]>([]);
  const [lteSelectedPhases, setLteSelectedPhases] = useState<string[]>([]);
  const [wifiSelectedConfigs, setWifiSelectedConfigs] = useState<string[]>([]);
  const [wifiSelectedStations, setWifiSelectedStations] = useState<string[]>([]);
  const [wifiSelectedModes, setWifiSelectedModes] = useState<string[]>([]);
  const [wifiSelectedPhases, setWifiSelectedPhases] = useState<string[]>([]);
  const [lteLatestOnly, setLteLatestOnly] = useState<boolean>(true);
  const [wifiLatestOnly, setWifiLatestOnly] = useState<boolean>(true);
  const [passFailStatusFilter, setPassFailStatusFilter] = useState<"ALL" | "PASS" | "FAIL_1" | "WITHIN_2" | "WITHIN_3">("WITHIN_3");
  const [showThresholdBar, setShowThresholdBar] = useState<boolean>(true);

  // Selected Golden Sample SNs for CPK reference line drawing
  const [selectedGoldenSns, setSelectedGoldenSns] = useState<string[]>(() => {
    try {
      const saved = localStorage.getItem("rf_selected_golden_sns");
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  });

  const handleToggleGoldenSn = useCallback((sn: string) => {
    setSelectedGoldenSns((prev) => {
      const exists = prev.includes(sn);
      const updated = exists ? prev.filter((s) => s !== sn) : [...prev, sn];
      try {
        localStorage.setItem("rf_selected_golden_sns", JSON.stringify(updated));
      } catch (e) {
        console.error("Failed saving golden SNs", e);
      }
      return updated;
    });
  }, []);

  const handleClearGoldenSns = useCallback(() => {
    setSelectedGoldenSns([]);
    try {
      localStorage.removeItem("rf_selected_golden_sns");
    } catch (e) {}
  }, []);

  // 匯入加速與狀態指示
  const [isImporting, setIsImporting] = useState<boolean>(false);
  const [isScanningFolder, setIsScanningFolder] = useState<boolean>(false);
  const [scanStatusText, setScanStatusText] = useState<string>("");
  const [importNotice, setImportNotice] = useState<string>("");
  const [importNoticeActionSetting, setImportNoticeActionSetting] = useState<boolean>(false);
  const [importProgress, setImportProgress] = useState<{ current: number; total: number; fileName: string }>({
    current: 0,
    total: 0,
    fileName: "",
  });
  const isImportingRef = useRef<boolean>(false);
  const isScanningFolderRef = useRef<boolean>(false);
  const folderFallbackInputRef = useRef<HTMLInputElement>(null);
  const importedFileFingerprintsRef = useRef<{ lte: Set<string>; wifi: Set<string> }>({
    lte: new Set<string>(),
    wifi: new Set<string>(),
  });
  const importedRelativePathsRef = useRef<{ lte: Set<string>; wifi: Set<string> }>({
    lte: new Set<string>(),
    wifi: new Set<string>(),
  });

  // 頁面載入時預先從 IndexedDB 載入已授權的資料夾 Handle 到記憶體，避免點擊「自動讀取」時因非同步讀取遺失瀏覽器權限手勢
  useEffect(() => {
    preloadDirectoryHandles();
  }, []);
  const [selectedExportType, setSelectedExportType] = useState<"standard" | "fa">("standard");
  const [exportMenuOpen, setExportMenuOpen] = useState<boolean>(false);
  const exportMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!exportMenuOpen) return;
    const handleClickOutside = (ev: MouseEvent) => {
      if (exportMenuRef.current && !exportMenuRef.current.contains(ev.target as Node)) {
        setExportMenuOpen(false);
      }
    };
    const handleKeyDown = (ev: KeyboardEvent) => {
      if (ev.key === "Escape") setExportMenuOpen(false);
    };
    document.addEventListener("mousedown", handleClickOutside);
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("mousedown", handleClickOutside);
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [exportMenuOpen]);

  const lteMetaNames = useMemo(() => {
    return lteConfig.metadataFields
      .filter((f) => f.visible !== false)
      .map((f) => f.name);
  }, [lteConfig]);

  const wifiMetaNames = useMemo(() => {
    return wifiConfig.metadataFields
      .filter((f) => f.visible !== false)
      .map((f) => f.name);
  }, [wifiConfig]);

  const { metaLowerSet, metaPrefixList } = useMemo(() => {
    const lowerSet = new Set<string>([
      "sn",
      "time",
      "config",
      "mode",
      "phase",
      "station",
      "result",
      "chamber",
      "實測值",
      "get_product",
    ]);
    const prefixes: string[] = [];
    const addName = (name?: string) => {
      if (!name) return;
      const l = name.toLowerCase().trim();
      if (!l) return;
      lowerSet.add(l);
      prefixes.push(l);
    };
    lteConfig.metadataFields.forEach((f) => addName(f.name));
    wifiConfig.metadataFields.forEach((f) => addName(f.name));
    lteMetaNames.forEach((n) => addName(n));
    wifiMetaNames.forEach((n) => addName(n));
    return {
      metaLowerSet: lowerSet,
      metaPrefixList: Array.from(new Set(prefixes)),
    };
  }, [lteConfig.metadataFields, wifiConfig.metadataFields, lteMetaNames, wifiMetaNames]);

  const metaHeaderCache = useMemo(() => new Map<string, boolean>(), [metaLowerSet, metaPrefixList]);

  const isMetaHeader = useCallback(
    (header: string): boolean => {
      if (!header) return false;
      const cached = metaHeaderCache.get(header);
      if (cached !== undefined) return cached;

      const clean = header.trim();
      const lower = clean.toLowerCase();
      let result = false;

      if (
        metaLowerSet.has(lower) ||
        lower.includes("實測") ||
        lower.includes("measured") ||
        lower.startsWith("qspr_") ||
        /^(?:config|mode|phase|station|station_id|time|start_time|starttime|sn|dut_sn|dut_?sn|chamber|get_product|result|overall_result|test_result)[:\s_]/i.test(
          clean
        ) ||
        /^\d{8}$/.test(clean) ||
        /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(clean)
      ) {
        result = true;
      } else {
        for (let i = 0; i < metaPrefixList.length; i++) {
          const mn = metaPrefixList[i];
          if (
            lower.startsWith(mn + ":") ||
            lower.startsWith(mn + "_") ||
            lower.startsWith(mn + " ")
          ) {
            result = true;
            break;
          }
        }
      }

      metaHeaderCache.set(header, result);
      return result;
    },
    [metaHeaderCache, metaLowerSet, metaPrefixList]
  );

  const initialLteHeaders = useMemo(() => {
    // 依序參照 Setting 分頁橫欄順序 (排除純欄位定義的「實測值」)
    const filteredMeta = lteMetaNames.filter(
      (n) => n.trim() !== "實測值" && !n.includes("實測") && !n.toLowerCase().includes("measured")
    );
    const metaList = sortMetadataHeaders(
      filteredMeta,
      lteConfig.metadataFields.map((f) => f.name)
    );
    const ruleNames = lteConfig.itemRules
      .map((r) => r.displayName.trim())
      .filter((n) => n.length > 0);

    if (ruleNames.length > 0) {
      return [...metaList, ...ruleNames];
    }

    const rfList = tableHeaders.filter(
      (h) => h !== "SN" && h !== "Time" && !h.startsWith("QSPR_") && !metaList.includes(h)
    );
    return [...metaList, ...rfList];
  }, [lteMetaNames, lteConfig.metadataFields, lteConfig.itemRules]);

  const initialWifiHeaders = useMemo(() => {
    const filteredMeta = wifiMetaNames.filter(
      (n) => n.trim() !== "實測值" && !n.includes("實測") && !n.toLowerCase().includes("measured")
    );
    const metaList = sortMetadataHeaders(
      filteredMeta,
      wifiConfig.metadataFields.map((f) => f.name)
    );
    const ruleNames = wifiConfig.itemRules
      .map((r) => r.displayName.trim())
      .filter((n) => n.length > 0);

    if (ruleNames.length > 0) {
      return [...metaList, ...ruleNames];
    }

    const rfList = tableHeaders
      .filter((h) => !h.startsWith("QSPR_") && !metaList.includes(h))
      .filter((h) => isWifiHeader(h));
    return [...metaList, ...rfList];
  }, [wifiMetaNames, wifiConfig.metadataFields, wifiConfig.itemRules]);

  const [lteHeaders, setLteHeaders] = useState<string[]>(initialLteHeaders);
  const [wifiHeaders, setWifiHeaders] = useState<string[]>(initialWifiHeaders);

  const [lteRows, setLteRows] = useState<TableRow[]>(limitRows);
  const [wifiRows, setWifiRows] = useState<TableRow[]>(limitRows);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const directFolderInputRef = useRef<HTMLInputElement>(null);
  const dragCounterRef = useRef<number>(0);
  const [isDraggingFiles, setIsDraggingFiles] = useState<boolean>(false);

  const headers = isWifiTab ? wifiHeaders : lteHeaders;
  const setHeaders = isWifiTab ? setWifiHeaders : setLteHeaders;
  const rows = isWifiTab ? wifiRows : lteRows;
  const setRows = isWifiTab ? setWifiRows : setLteRows;

  const minRow = useMemo(() => rows.find((r) => r["SN"] === "MIN") || {}, [rows]);
  const maxRow = useMemo(() => rows.find((r) => r["SN"] === "MAX") || {}, [rows]);

  const currentSubTabs = useMemo(() => {
    const activeCfg = isWifiTab ? wifiConfig : lteConfig;
    const tabs = activeCfg.subTabs || (activeCfg as any).subViewTabs;
    return tabs && tabs.length > 0
      ? tabs
      : isWifiTab
      ? defaultWifiSubTabs
      : defaultSubTabs;
  }, [isWifiTab, wifiConfig, lteConfig]);

  const lteCpkCategories: CpkCategoryConfig[] = useMemo(() => {
    const showPrefix = lteConfig.useModePrefix !== false;
    const p = modePrefix.trim() || "LTE";

    const rawDataLabel = showPrefix ? `${p} RAW DATA` : "RAW DATA";
    const base: CpkCategoryConfig[] = [
      { id: "ALL", label: rawDataLabel, tabKey: showPrefix ? `${p} DATA` : "DATA" },
    ];

    currentSubTabs.forEach((st) => {
      let rawName = st.name.trim();
      let label = rawName;
      if (showPrefix && !rawName.toLowerCase().startsWith(p.toLowerCase())) {
        label = `${p} ${rawName}`;
      }
      base.push({ id: label, label: label, tabKey: label });
    });
    return base;
  }, [modePrefix, currentSubTabs, lteConfig.useModePrefix]);

  const wifiCpkCategories: CpkCategoryConfig[] = useMemo(() => {
    const showPrefix = wifiConfig.useModePrefix !== false;
    const p = modePrefix.trim() || "WIFI";

    const rawDataLabel = showPrefix ? `${p} RAW DATA` : "RAW DATA";
    const base: CpkCategoryConfig[] = [
      { id: "ALL", label: rawDataLabel, tabKey: showPrefix ? `${p} DATA` : "DATA" },
    ];

    currentSubTabs.forEach((st) => {
      let rawName = st.name.trim();
      let label = rawName;
      if (showPrefix && !rawName.toLowerCase().startsWith(p.toLowerCase())) {
        label = `${p} ${rawName}`;
      }
      base.push({ id: label, label: label, tabKey: label });
    });
    return base;
  }, [modePrefix, currentSubTabs, wifiConfig.useModePrefix]);

  // For data display and export on DATA tab, keep effectiveTab tied to the selected DATA sub-view
  // so switching main tabs (CHART/CPK/Compare/Plot/Golden) does not invalidate dataOnly/visibleHeaders memos.
  const effectiveTab = isWifiTab ? wifiSubView : lteSubView;

  const activeItemRules = useMemo(() => {
    return isWifiTab
      ? (wifiConfig.itemRules && wifiConfig.itemRules.length > 0 ? wifiConfig.itemRules : lteConfig.itemRules)
      : lteConfig.itemRules;
  }, [isWifiTab, wifiConfig.itemRules, lteConfig.itemRules]);

  // 當 LTE 設定改變時，即時更新 LTE 橫欄順序與測項欄位，並同步現有資料列中對應的規則顯示名稱數值與 MIN/MAX
  useEffect(() => {
    clearHeaderKeyCache();
    setLteHeaders((prev) => {
      const filteredMeta = lteMetaNames.filter(
        (n) => n.trim() !== "實測值" && !n.includes("實測") && !n.toLowerCase().includes("measured")
      );
      const orderedMeta = sortMetadataHeaders(
        filteredMeta,
        lteConfig.metadataFields.map((f) => f.name)
      );
      const ruleNames = lteConfig.itemRules
        .map((r) => r.displayName.trim())
        .filter((n) => n.length > 0);

      // 若有定義規則，橫欄嚴格依據規則顯示名稱呈現，不混入未符合規則的欄位
      if (ruleNames.length > 0) {
        return [...orderedMeta, ...ruleNames];
      }

      const remainingRf = prev.filter((h) => !isMetaHeader(h));
      return [...orderedMeta, ...remainingRf];
    });

    // 當 LTE 規則改變時，同步更新現有資料列中對應的規則顯示名稱數值與 MIN/MAX
    setLteRows((prev) => {
      if (!prev || prev.length === 0) return prev;
      return prev.map((row) => {
        if (row["SN"] === "MIN" || row["SN"] === "MAX") {
          const updatedLimit = { ...row };
          lteConfig.itemRules.forEach((r) => {
            if (r.displayName) {
              if (row["SN"] === "MIN" && r.min) updatedLimit[r.displayName] = r.min;
              if (row["SN"] === "MAX" && r.max) updatedLimit[r.displayName] = r.max;
            }
          });
          return updatedLimit;
        }
        if (IGNORED_KEYS.includes(row["SN"] || "")) return row;

        const updatedRow = { ...row };
        lteConfig.itemRules.forEach((r) => {
          if (!r.displayName) return;
          // 若目前顯示名稱無值，自動從該列中尋找符合規則的原始名稱數值
          if (updatedRow[r.displayName] === undefined || updatedRow[r.displayName] === "") {
            const val = getRowValue(updatedRow, r.displayName, lteConfig.itemRules);
            if (val) {
              updatedRow[r.displayName] = val;
            }
          }
        });
        return updatedRow;
      });
    });
  }, [lteMetaNames, lteConfig]);

  // 當 WIFI 設定改變時，即時更新 WIFI 橫欄順序與測項欄位，並同步現有資料列中對應的規則顯示名稱數值與 MIN/MAX
  useEffect(() => {
    clearHeaderKeyCache();
    setWifiHeaders((prev) => {
      const filteredMeta = wifiMetaNames.filter(
        (n) => n.trim() !== "實測值" && !n.includes("實測") && !n.toLowerCase().includes("measured")
      );
      const orderedMeta = sortMetadataHeaders(
        filteredMeta,
        wifiConfig.metadataFields.map((f) => f.name)
      );
      const ruleNames = wifiConfig.itemRules
        .map((r) => r.displayName.trim())
        .filter((n) => n.length > 0);

      // 若有定義規則，橫欄嚴格依據規則顯示名稱呈現，不混入未符合規則的欄位
      if (ruleNames.length > 0) {
        return [...orderedMeta, ...ruleNames];
      }

      const remainingRf = prev.filter((h) => !isMetaHeader(h));
      return [...orderedMeta, ...remainingRf];
    });

    setWifiRows((prev) => {
      if (!prev || prev.length === 0) return prev;
      return prev.map((row) => {
        if (row["SN"] === "MIN" || row["SN"] === "MAX") {
          const updatedLimit = { ...row };
          wifiConfig.itemRules.forEach((r) => {
            if (r.displayName) {
              if (row["SN"] === "MIN" && r.min) updatedLimit[r.displayName] = r.min;
              if (row["SN"] === "MAX" && r.max) updatedLimit[r.displayName] = r.max;
            }
          });
          return updatedLimit;
        }
        if (IGNORED_KEYS.includes(row["SN"] || "")) return row;

        const updatedRow = { ...row };
        wifiConfig.itemRules.forEach((r) => {
          if (!r.displayName) return;
          if (updatedRow[r.displayName] === undefined || updatedRow[r.displayName] === "") {
            const val = getRowValue(updatedRow, r.displayName, wifiConfig.itemRules);
            if (val) {
              updatedRow[r.displayName] = val;
            }
          }
        });
        return updatedRow;
      });
    });
  }, [wifiMetaNames, wifiConfig]);

  const IGNORED_KEYS = [
    "Average",
    "Measure_MIN",
    "Measure_MAX",
    "GAP (abs(Max-Min))",
    "GAP_SPEC",
    "GAP_SPEC(+/-)",
    "STDEV",
    "SPEC & ROWDATA",
    "Except",
  ];

  const dutRows = useMemo(() => {
    return rows.filter(
      (r) =>
        r["SN"] &&
        r["SN"] !== "MIN" &&
        r["SN"] !== "MAX" &&
        !IGNORED_KEYS.includes(r["SN"])
    );
  }, [rows]);

  const headersWithDataMap = useMemo(() => {
    const set = new Set<string>();
    if (dutRows.length === 0) return set;
    for (let i = 0; i < dutRows.length; i++) {
      const row = dutRows[i];
      const keys = Object.keys(row);
      for (let j = 0; j < keys.length; j++) {
        const k = keys[j];
        const val = row[k];
        if (val !== undefined && val !== null && String(val).trim() !== "") {
          set.add(k);
          const lower = k.trim().toLowerCase();
          set.add(lower);
          set.add(lower.replace(/[_\-\s]+/g, ""));
        }
      }
    }
    return set;
  }, [dutRows]);

  const matchColumnToSubTab = useCallback(
    (header: string, subTab: SubTabConfig, itemRules: ItemRule[]): boolean => {
      if (!subTab) return true;
      const nameUpper = (subTab.name || "").toUpperCase();
      if (nameUpper.includes("RAW DATA") || nameUpper === "ALL" || nameUpper === "RAW") {
        return true;
      }

      const cleanHeader = header.trim();
      const lowerHeader = cleanHeader.toLowerCase();

      const matchedRule = itemRules.find(
        (r) => r.displayName.trim().toLowerCase() === lowerHeader
      );

      const contextStr = matchedRule
        ? [
            matchedRule.displayName,
            matchedRule.rule1,
            matchedRule.rule2,
            matchedRule.rule3,
            matchedRule.rule4,
            matchedRule.rule5,
            matchedRule.rule6,
          ]
            .join(" ")
            .toLowerCase()
        : lowerHeader;

      // Inclusion rules
      const activeInclusions = Array.from(
        new Set(
          [
            subTab.rule1,
            subTab.rule2,
            subTab.rule3,
            subTab.include1,
            subTab.include2,
            subTab.include3,
          ]
            .map((r) => (r || "").trim())
            .filter((r) => r.length > 0)
        )
      );

      if (activeInclusions.length > 0) {
        const allMatched = activeInclusions.every((kw) =>
          matchSingleRule(cleanHeader, lowerHeader, contextStr, kw)
        );
        if (!allMatched) return false;
      }

      // Exclusion rules
      const activeExclusions = [
        subTab.exclude1,
        subTab.exclude2,
        subTab.exclude3,
        subTab.excludeRule,
        subTab.exclude,
      ]
        .map((r) => (r || "").trim())
        .filter((r) => r.length > 0);

      if (activeExclusions.length > 0) {
        for (const exStr of activeExclusions) {
          const excludes = exStr
            .split(/[,;\s]+/)
            .map((e) => e.trim())
            .filter(Boolean);

          for (const ex of excludes) {
            if (
              matchSingleRule(cleanHeader, lowerHeader, contextStr, ex) ||
              contextStr.includes(ex.toLowerCase()) ||
              lowerHeader.includes(ex.toLowerCase())
            ) {
              return false;
            }
          }
        }
      }

      return true;
    },
    []
  );

  const computeHeadersForTab = useCallback(
    (tab: string) => {
      const isWifiSubTab =
        tab.startsWith("WIFI") ||
        tab.endsWith("WIFI") ||
        tab.includes("WIFI") ||
        (isWifiTab && !tab.startsWith("LTE"));
      const currentConfig = isWifiSubTab ? wifiConfig : lteConfig;
      const currentMetaNames = isWifiSubTab ? wifiMetaNames : lteMetaNames;
      const currentHeaders = isWifiSubTab ? wifiHeaders : lteHeaders;

      // Combine current headers with all available headers from LTE and WiFi data sources
      const sourceHeaders = Array.from(
        new Set([...currentHeaders, ...lteHeaders, ...wifiHeaders])
      );

      // 橫欄 Title 順序嚴格參照 Setting 分頁的橫欄設定順序與顯示勾選
      const configuredVisibleMeta = Array.from(
        new Set(
          currentConfig.metadataFields
            .filter(
              (f) =>
                f.visible !== false &&
                f.name.trim() !== "" &&
                f.name.trim() !== "實測值" &&
                !f.name.includes("實測") &&
                !f.name.toLowerCase().includes("measured")
            )
            .map((f) => f.name.trim())
        )
      );

      const metaHeaders =
        currentConfig.metadataFields.length > 0
          ? configuredVisibleMeta
          : sortMetadataHeaders(
              sourceHeaders.filter((header) => isMetaHeader(header)),
              currentConfig.metadataFields.map((f) => f.name)
            );

      const currentRules = isWifiSubTab ? wifiConfig.itemRules : lteConfig.itemRules;
      const ruleDisplayMap = new Map<string, ItemRule>();
      for (let i = 0; i < currentRules.length; i++) {
        const r = currentRules[i];
        if (r.displayName) {
          ruleDisplayMap.set(r.displayName.trim().toLowerCase(), r);
        }
      }

      const cleanPrefix = modePrefix.trim() || (isWifiSubTab ? "WIFI" : "LTE");
      let cleanTab = tab.trim();
      if (cleanTab.toLowerCase().startsWith(cleanPrefix.toLowerCase())) {
        cleanTab = cleanTab.slice(cleanPrefix.length).trim();
      }

      const isRawDataTab =
        cleanTab.includes("RAW DATA") ||
        cleanTab === "DATA" ||
        !cleanTab ||
        cleanTab.toLowerCase() === cleanPrefix.toLowerCase();

      const subTabList =
        currentConfig.subTabs && currentConfig.subTabs.length > 0
          ? currentConfig.subTabs
          : currentConfig.subViewTabs && currentConfig.subViewTabs.length > 0
          ? currentConfig.subViewTabs
          : defaultSubTabs;

      let activeSubTab: SubTabConfig | undefined;
      if (!isRawDataTab) {
        const cleanTabLower = cleanTab.toLowerCase();
        const tabLower = tab.toLowerCase();
        activeSubTab = subTabList.find(
          (st) =>
            st.name.trim().toLowerCase() === cleanTabLower ||
            tabLower.includes(st.name.trim().toLowerCase())
        );

        if (!activeSubTab) {
          const otherConfig = currentConfig === lteConfig ? wifiConfig : lteConfig;
          const otherList = otherConfig.subTabs || otherConfig.subViewTabs || [];
          activeSubTab = otherList.find(
            (st) =>
              st.name.trim().toLowerCase() === cleanTabLower ||
              tabLower.includes(st.name.trim().toLowerCase())
          );
        }
      }

      let rfHeaders = sourceHeaders.filter((header) => {
        if (isMetaHeader(header)) return false;
        if (header === "Get_Product" || header.startsWith("QSPR_")) return false;

        const lowerH = header.trim().toLowerCase();
        const matchedRule = ruleDisplayMap.get(lowerH);
        const isUserRule = matchedRule !== undefined;

        // Standard RAW DATA tab restricts to defined ItemRules if present.
        if (isRawDataTab && currentRules.length > 0 && !isUserRule) {
          return false;
        }

        let matchesTab = true;
        if (!isRawDataTab) {
          if (activeSubTab) {
            matchesTab = matchColumnToSubTab(header, activeSubTab, currentRules);
          } else {
            const ruleContext = matchedRule
              ? [
                  matchedRule.displayName,
                  matchedRule.rule1,
                  matchedRule.rule2,
                  matchedRule.rule3,
                  matchedRule.rule4,
                  matchedRule.rule5,
                  matchedRule.rule6,
                ]
                  .join(" ")
                  .toLowerCase()
              : lowerH;

            const isTx = ruleContext.includes("tx");
            const isRx =
              ruleContext.includes("rx") ||
              ruleContext.includes("rssi") ||
              ruleContext.includes("per") ||
              ruleContext.includes("sens");
            const isAnt0 = ruleContext.includes("ant0");
            const isAnt1 = ruleContext.includes("ant1");

            if (tab.includes("ANT0 TX")) matchesTab = !isAnt1 && isTx;
            else if (tab.includes("ANT0 RX")) matchesTab = !isAnt1 && isRx;
            else if (tab.includes("ANT1 TX")) matchesTab = !isAnt0 && isTx;
            else if (tab.includes("ANT1 RX")) matchesTab = !isAnt0 && isRx;
            else if (tab.includes("TX")) matchesTab = isTx;
            else if (tab.includes("RX")) matchesTab = isRx;
            else matchesTab = false;
          }
        }

        if (!matchesTab) return false;

        // 快取式數據存在檢查，避免萬次重複掃描；若為使用者在 Setting 設定的規則欄位，即使尚無數據也保留欄位以顯示 No Data
        if (dutRows.length > 0 && !(isUserRule && currentRules.length > 0)) {
          const lower = header.trim().toLowerCase();
          const norm = lower.replace(/[_\-\s]+/g, "");
          const hasAnyData =
            headersWithDataMap.has(header) ||
            headersWithDataMap.has(lower) ||
            headersWithDataMap.has(norm);
          if (!hasAnyData) {
            return false;
          }
        }

        return true;
      });

      if (sortByFreq) {
        if (isWifiSubTab) {
          rfHeaders = sortWifiHeadersByFrequency(rfHeaders);
        } else {
          rfHeaders = sortLteHeadersByFrequency(rfHeaders);
        }
      }

      return [...metaHeaders, ...rfHeaders];
    },
    [
      wifiConfig,
      lteConfig,
      modePrefix,
      wifiMetaNames,
      lteMetaNames,
      wifiHeaders,
      lteHeaders,
      dutRows,
      headersWithDataMap,
      sortByFreq,
      matchColumnToSubTab,
      isWifiTab,
      isMetaHeader,
    ]
  );

  const headersByTabMap = useMemo(() => {
    const map = new Map<string, string[]>();
    if (isWifiTab) {
      const wifiP = wifiConfig.modePrefix || "WIFI";
      const wifiSubTabList =
        wifiConfig.subTabs && wifiConfig.subTabs.length > 0 ? wifiConfig.subTabs : defaultWifiSubTabs;
      const tabs = [
        `${wifiP} DATA`,
        `${wifiP} RAW DATA`,
        ...wifiSubTabList.map((st) => `${wifiP} ${st.name}`),
        "WIFI DATA",
        "WIFI RAW DATA",
        "WIFI TX",
        "WIFI RX",
      ];
      tabs.forEach((t) => {
        if (!map.has(t)) map.set(t, computeHeadersForTab(t));
      });
    } else {
      const lteP = lteConfig.modePrefix || "LTE";
      const lteSubTabList =
        lteConfig.subTabs && lteConfig.subTabs.length > 0 ? lteConfig.subTabs : defaultSubTabs;
      const tabs = [
        `${lteP} DATA`,
        `${lteP} RAW DATA`,
        ...lteSubTabList.map((st) => `${lteP} ${st.name}`),
      ];
      tabs.forEach((t) => {
        if (!map.has(t)) map.set(t, computeHeadersForTab(t));
      });
    }
    return map;
  }, [computeHeadersForTab, lteConfig, wifiConfig, isWifiTab]);

  const getHeadersForTab = useCallback(
    (tab: string) => {
      return headersByTabMap.get(tab) || computeHeadersForTab(tab);
    },
    [headersByTabMap, computeHeadersForTab]
  );

  const visibleHeaders = useMemo(
    () => getHeadersForTab(effectiveTab),
    [getHeadersForTab, effectiveTab]
  );

  const frozenEndIdx = useMemo(() => {
    const phaseIdx = visibleHeaders.findIndex(
      (h) => h.trim().toLowerCase() === "phase"
    );
    if (phaseIdx !== -1) {
      return phaseIdx;
    }
    const snIdx = visibleHeaders.findIndex((h) => h === "SN");
    if (snIdx !== -1) {
      return snIdx;
    }
    return visibleHeaders.findIndex((h) => h.trim().toLowerCase() === "time");
  }, [visibleHeaders]);

  const passesTabThreshold = useCallback(
    (
      row: any,
      tab: string,
      thresholdStr: string,
      op: ThresholdOp,
      tabHeaders: string[],
      rules: ItemRule[],
      thresholdMaxStr = ""
    ) => {
      const isRangeOp = op === "between" || op === "not_between";
      if (!thresholdStr || thresholdStr.trim() === "") return true;
      const parsedThreshold = parseFloat(thresholdStr);
      if (isNaN(parsedThreshold)) return true;

      let rangeLo = parsedThreshold;
      let rangeHi = parsedThreshold;
      if (isRangeOp) {
        if (!thresholdMaxStr || thresholdMaxStr.trim() === "") return true;
        const parsedMax = parseFloat(thresholdMaxStr);
        if (isNaN(parsedMax)) return true;
        rangeLo = Math.min(parsedThreshold, parsedMax);
        rangeHi = Math.max(parsedThreshold, parsedMax);
      }

      for (let i = 0; i < tabHeaders.length; i++) {
        const header = tabHeaders[i];
        if (isMetaHeader(header) || IGNORED_KEYS.includes(header)) continue;
        const val = getRowValue(row, header, rules);
        if (val !== undefined && val !== null && val !== "") {
          const strVal = String(val).trim().toUpperCase();
          if (strVal !== "PASS" && strVal !== "FAIL" && strVal !== "RE" && strVal !== "N/A" && strVal !== "NA") {
            const num = parseFloat(strVal);
            if (!isNaN(num)) {
              let pass = true;
              switch (op) {
                case ">":
                  pass = num > parsedThreshold;
                  break;
                case ">=":
                  pass = num >= parsedThreshold;
                  break;
                case "<":
                  pass = num < parsedThreshold;
                  break;
                case "<=":
                  pass = num <= parsedThreshold;
                  break;
                case "=":
                  pass = Math.abs(num - parsedThreshold) < 1e-4;
                  break;
                case "between":
                  pass = num >= rangeLo && num <= rangeHi;
                  break;
                case "not_between":
                  pass = num < rangeLo || num > rangeHi;
                  break;
                default:
                  pass = num >= parsedThreshold;
              }
              if (!pass) {
                return false;
              }
            }
          }
        }
      }
      return true;
    },
    [isMetaHeader, IGNORED_KEYS]
  );

  const getRowResult = useCallback((r: any): string => {
    if (!r) return "";
    let raw = "";
    if (r["Result"] !== undefined && r["Result"] !== null) {
      raw = String(r["Result"]).trim();
    } else {
      for (const k of Object.keys(r)) {
        if (k.trim().toLowerCase() === "result") {
          raw = String(r[k] || "").trim();
          break;
        }
      }
    }
    return raw.replace(/^(?:Overall[_\s]*|Test[_\s]*)?Result[:\s]*/i, "").trim();
  }, []);

  const isRowPassing = useCallback(
    (row: TableRow, checkHeaders: string[]) => {
      if (!row) return true;

      // 優先依據 DATA 分頁的 Result 欄位 (PASS / FAIL) 判定
      const resStr = getRowResult(row).toUpperCase();
      if (resStr) {
        if (resStr.includes("FAIL") || resStr === "NG" || resStr === "F") return false;
        if (resStr.includes("PASS") || resStr === "OK" || resStr === "P") return true;
      }

      // 若 Result 欄位為空白，才退回逐項檢查測項數值是否超規
      for (let i = 0; i < checkHeaders.length; i++) {
        const header = checkHeaders[i];
        if (isMetaHeader(header) || IGNORED_KEYS.includes(header)) continue;
        const cellVal = getRowValue(row, header, activeItemRules);
        if (cellVal !== undefined && cellVal !== null && cellVal !== "") {
          const strVal = String(cellVal).trim().toUpperCase();
          if (strVal === "FAIL" || strVal === "NG" || strVal === "NA" || strVal === "N/A") return false;
          const numVal = parseFloat(strVal);
          if (!isNaN(numVal)) {
            let minNum = parseFloat(getRowValue(minRow, header, activeItemRules));
            let maxNum = parseFloat(getRowValue(maxRow, header, activeItemRules));
            if (!isNaN(minNum) && !isNaN(maxNum) && minNum > maxNum) {
              const temp = minNum;
              minNum = maxNum;
              maxNum = temp;
            }
            if (!isNaN(minNum) && numVal < minNum) return false;
            if (!isNaN(maxNum) && numVal > maxNum) return false;
          }
        }
      }
      return true;
    },
    [getRowResult, isMetaHeader, IGNORED_KEYS, activeItemRules, minRow, maxRow]
  );

  const dataOnlyUnfiltered = useMemo(
    () =>
      rows.filter(
        (r) =>
          r["SN"] &&
          r["SN"] !== "MIN" &&
          r["SN"] !== "MAX" &&
          !IGNORED_KEYS.includes(r["SN"])
      ),
    [rows]
  );

  const getRowConfig = useCallback((r: any): string => {
    if (!r) return "";
    let raw = "";
    if (r["Config"] !== undefined && r["Config"] !== null) {
      raw = String(r["Config"]).trim();
    } else {
      for (const k of Object.keys(r)) {
        if (k.trim().toLowerCase() === "config") {
          raw = String(r[k] || "").trim();
          break;
        }
      }
    }
    return raw.replace(/^Config[:\s]*/i, "").trim();
  }, []);

  const getRowStation = useCallback((r: any): string => {
    if (!r) return "";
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
  }, []);

  const getRowMode = useCallback((r: any): string => {
    if (!r) return "";
    let raw = "";
    if (r["Mode"] !== undefined && r["Mode"] !== null) {
      raw = String(r["Mode"]).trim();
    } else {
      for (const k of Object.keys(r)) {
        if (k.trim().toLowerCase() === "mode") {
          raw = String(r[k] || "").trim();
          break;
        }
      }
    }
    return raw.replace(/^Mode[:\s]*/i, "").trim();
  }, []);

  const getRowPhase = useCallback((r: any): string => {
    if (!r) return "";
    let raw = "";
    if (r["Phase"] !== undefined && r["Phase"] !== null) {
      raw = String(r["Phase"]).trim();
    } else {
      const keys = Object.keys(r);
      const exactKey = keys.find((k) => k.trim().toLowerCase() === "phase");
      const fallbackKey = exactKey || keys.find((k) => k.trim().toLowerCase().includes("phase"));
      if (fallbackKey) {
        raw = String(r[fallbackKey] || "").trim();
      }
    }
    return raw.replace(/^Phase[:\s]*/i, "").trim();
  }, []);

  const currentStartDate = isWifiTab ? wifiStartDate : lteStartDate;
  const currentEndDate = isWifiTab ? wifiEndDate : lteEndDate;
  const currentSelectedConfigs = isWifiTab ? wifiSelectedConfigs : lteSelectedConfigs;
  const currentSelectedStations = isWifiTab ? wifiSelectedStations : lteSelectedStations;
  const currentSelectedModes = isWifiTab ? wifiSelectedModes : lteSelectedModes;
  const currentSelectedPhases = isWifiTab ? wifiSelectedPhases : lteSelectedPhases;

  const {
    availableDates,
    dateCounts,
    totalDutCount,
    availableConfigs,
    availableStations,
    availableModes,
    availablePhases,
    configCounts,
    stationCounts,
    modeCounts,
    phaseCounts,
  } = useMemo(() => {
    const counts: Record<string, number> = {};
    const configsSet = new Set<string>();
    const stationsSet = new Set<string>();
    const modesSet = new Set<string>();
    const phasesSet = new Set<string>();
    const cfgCounts: Record<string, number> = {};
    const stnCounts: Record<string, number> = {};
    const modCounts: Record<string, number> = {};
    const phsCounts: Record<string, number> = {};

    dataOnlyUnfiltered.forEach((r) => {
      const d = extractDateOnly(r["Time"]);
      if (d) {
        counts[d] = (counts[d] || 0) + 1;
      }
      const cfg = getRowConfig(r) || "(空白)";
      configsSet.add(cfg);
      cfgCounts[cfg] = (cfgCounts[cfg] || 0) + 1;

      const stn = getRowStation(r) || "(空白)";
      stationsSet.add(stn);
      stnCounts[stn] = (stnCounts[stn] || 0) + 1;

      const mod = getRowMode(r) || "(空白)";
      modesSet.add(mod);
      modCounts[mod] = (modCounts[mod] || 0) + 1;

      const phs = getRowPhase(r) || "(空白)";
      phasesSet.add(phs);
      phsCounts[phs] = (phsCounts[phs] || 0) + 1;
    });

    const dates = Object.keys(counts).sort();
    const configs = Array.from(configsSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    const stations = Array.from(stationsSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    const modes = Array.from(modesSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    const phases = Array.from(phasesSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

    return {
      availableDates: dates,
      dateCounts: counts,
      totalDutCount: dataOnlyUnfiltered.length,
      availableConfigs: configs,
      availableStations: stations,
      availableModes: modes,
      availablePhases: phases,
      configCounts: cfgCounts,
      stationCounts: stnCounts,
      modeCounts: modCounts,
      phaseCounts: phsCounts,
    };
  }, [dataOnlyUnfiltered, getRowConfig, getRowStation, getRowMode, getRowPhase]);

  const filteredBaseRows = useMemo(() => {
    const selectedConfigsSet =
      currentSelectedConfigs.length > 0
        ? new Set(currentSelectedConfigs.map((c) => c.trim().toLowerCase()))
        : null;
    const selectedStationsSet =
      currentSelectedStations.length > 0
        ? new Set(currentSelectedStations.map((s) => s.trim().toLowerCase()))
        : null;
    const selectedModesSet =
      currentSelectedModes.length > 0
        ? new Set(currentSelectedModes.map((m) => m.trim().toLowerCase()))
        : null;
    const selectedPhasesSet =
      currentSelectedPhases.length > 0
        ? new Set(currentSelectedPhases.map((p) => p.trim().toLowerCase()))
        : null;

    // Precompute active threshold checks once outside row loop
    const currentThresholds = isWifiTab ? wifiThresholds : lteThresholds;
    const currentThresholdMaxs = isWifiTab ? wifiThresholdMaxs : lteThresholdMaxs;
    const currentOps = isWifiTab ? wifiThresholdOps : lteThresholdOps;
    const p = modePrefix.trim() || (isWifiTab ? "WIFI" : "LTE");
    const activeThresholdChecks: {
      key: string;
      val: string;
      maxVal: string;
      op: ThresholdOp;
      tabHeaders: string[];
    }[] = [];

    for (const st of currentSubTabs) {
      const key = `${p} ${st.name}`;
      const thresholdVal =
        currentThresholds[key] ??
        (currentThresholds as any)[st.name] ??
        (isWifiTab ? (wifiThresholds as any)["WIFI " + st.name] : (lteThresholds as any)["LTE " + st.name]) ??
        "";
      const thresholdMaxVal =
        currentThresholdMaxs[key] ??
        (currentThresholdMaxs as any)[st.name] ??
        (isWifiTab ? (wifiThresholdMaxs as any)["WIFI " + st.name] : (lteThresholdMaxs as any)["LTE " + st.name]) ??
        "";
      const defaultOp: ThresholdOp = st.name.toUpperCase().includes("RX") ? "<=" : ">=";
      const op: ThresholdOp = currentOps[key] || (currentOps as any)[st.name] || defaultOp;
      const isRangeOp = op === "between" || op === "not_between";
      const hasVal = thresholdVal !== "" && thresholdVal !== undefined && thresholdVal !== null;
      const hasMaxVal = thresholdMaxVal !== "" && thresholdMaxVal !== undefined && thresholdMaxVal !== null;

      if (hasVal && (!isRangeOp || hasMaxVal)) {
        const h1 = getHeadersForTab(key);
        const tabHeaders = h1.length > 0 ? h1 : getHeadersForTab(st.name);
        activeThresholdChecks.push({
          key,
          val: String(thresholdVal),
          maxVal: String(thresholdMaxVal),
          op,
          tabHeaders,
        });
      }
    }

    const hasDateFilter = Boolean(currentStartDate || currentEndDate);

    return dataOnlyUnfiltered.filter((row) => {
      if (hasDateFilter) {
        const rowDate = extractDateOnly(row["Time"]);
        if (rowDate) {
          if (currentStartDate && rowDate < currentStartDate) return false;
          if (currentEndDate && rowDate > currentEndDate) return false;
        }
      }

      if (selectedConfigsSet) {
        const rowCfg = (getRowConfig(row) || "(空白)").toLowerCase().trim();
        if (!selectedConfigsSet.has(rowCfg)) return false;
      }

      if (selectedStationsSet) {
        const rowStn = (getRowStation(row) || "(空白)").toLowerCase().trim();
        if (!selectedStationsSet.has(rowStn)) return false;
      }

      if (selectedModesSet) {
        const rowMod = (getRowMode(row) || "(空白)").toLowerCase().trim();
        if (!selectedModesSet.has(rowMod)) return false;
      }

      if (selectedPhasesSet) {
        const rowPhs = (getRowPhase(row) || "(空白)").toLowerCase().trim();
        if (!selectedPhasesSet.has(rowPhs)) return false;
      }

      for (let i = 0; i < activeThresholdChecks.length; i++) {
        const chk = activeThresholdChecks[i];
        if (!passesTabThreshold(row, chk.key, chk.val, chk.op, chk.tabHeaders, activeItemRules, chk.maxVal)) {
          return false;
        }
      }

      return true;
    });
  }, [
    dataOnlyUnfiltered,
    currentStartDate,
    currentEndDate,
    currentSelectedConfigs,
    currentSelectedStations,
    currentSelectedModes,
    currentSelectedPhases,
    isWifiTab,
    currentSubTabs,
    modePrefix,
    lteThresholds,
    wifiThresholds,
    lteThresholdMaxs,
    wifiThresholdMaxs,
    lteThresholdOps,
    wifiThresholdOps,
    activeItemRules,
    getHeadersForTab,
    passesTabThreshold,
    getRowConfig,
    getRowStation,
    getRowMode,
    getRowPhase,
  ]);

  const withinLimitBaseRows = useMemo(() => {
    if (passFailStatusFilter !== "WITHIN_2" && passFailStatusFilter !== "WITHIN_3") {
      return filteredBaseRows;
    }

    const maxRuns = passFailStatusFilter === "WITHIN_2" ? 2 : 3;
    const rowsBySn = new Map<string, { row: TableRow; idx: number; timeVal: number }[]>();
    filteredBaseRows.forEach((row, idx) => {
      const sn = String(row["SN"] || "").trim();
      if (!sn) return;
      let list = rowsBySn.get(sn);
      if (!list) {
        list = [];
        rowsBySn.set(sn, list);
      }
      list.push({
        row,
        idx,
        timeVal: parseTimeToMillis(row["Time"]),
      });
    });

    const retainedSet = new Set<TableRow>();
    rowsBySn.forEach((list) => {
      if (list.length > maxRuns) {
        list.sort((a, b) => (a.timeVal !== b.timeVal ? a.timeVal - b.timeVal : a.idx - b.idx));
      }
      const limit = Math.min(maxRuns, list.length);
      for (let i = 0; i < limit; i++) {
        retainedSet.add(list[i].row);
      }
    });

    return filteredBaseRows.filter((row) => {
      const sn = String(row["SN"] || "").trim();
      return !sn || retainedSet.has(row);
    });
  }, [filteredBaseRows, passFailStatusFilter]);

  const dataOnly = useMemo(() => {
    let filtered =
      passFailStatusFilter === "WITHIN_2" || passFailStatusFilter === "WITHIN_3"
        ? withinLimitBaseRows
        : filteredBaseRows;

    // 1. 先進行「結果判定」篩選
    if (passFailStatusFilter === "FAIL_1") {
      const checkHeaders = getHeadersForTab(effectiveTab);
      const allRowsBySn = new Map<string, { row: TableRow; idx: number; timeVal: number }[]>();
      const failCountBySn = new Map<string, number>();

      filtered.forEach((row, idx) => {
        const sn = String(row["SN"] || "").trim();
        if (!sn) return;
        if (!allRowsBySn.has(sn)) {
          allRowsBySn.set(sn, []);
        }
        allRowsBySn.get(sn)!.push({
          row,
          idx,
          timeVal: parseTimeToMillis(row["Time"]),
        });
        const isPass = isRowPassing(row, checkHeaders);
        if (!isPass) {
          failCountBySn.set(sn, (failCountBySn.get(sn) || 0) + 1);
        }
      });

      const collected: TableRow[] = [];
      const entries = Array.from(allRowsBySn.entries()).filter(
        ([sn]) => (failCountBySn.get(sn) || 0) >= 1
      );
      entries.forEach(([, list]) => {
        list.sort((a, b) => (a.timeVal !== b.timeVal ? a.timeVal - b.timeVal : a.idx - b.idx));
        list.forEach((item) => collected.push(item.row));
      });
      filtered = collected;
    } else if (passFailStatusFilter === "PASS") {
      const checkHeaders = getHeadersForTab(effectiveTab);
      filtered = filtered.filter((row) => isRowPassing(row, checkHeaders));
    }

    // 2. 再進行「相同 SN 只取最新」
    const currentLatestOnly = isWifiTab ? wifiLatestOnly : lteLatestOnly;
    if (currentLatestOnly) {
      filtered = filterLatestRowsBySN(filtered);
    }

    const getRowTimeMs = (r: TableRow): number => {
      if (r["Time"] !== undefined && r["Time"] !== null && String(r["Time"]).trim() !== "") {
        return parseTimeToMillis(r["Time"]);
      }
      for (const k of Object.keys(r)) {
        const lk = k.trim().toLowerCase();
        if (lk === "time" || lk === "start_time" || lk === "test_time") {
          return parseTimeToMillis(r[k]);
        }
      }
      return 0;
    };

    const compareTimeAsc = (aTime: number, bTime: number): number => {
      const aHas = aTime > 0;
      const bHas = bTime > 0;
      if (aHas && bHas && aTime !== bTime) return aTime - bTime;
      if (aHas !== bHas) return aHas ? -1 : 1;
      return 0;
    };

    if (groupBySN) {
      const indexed = filtered.map((row, idx) => ({
        row,
        idx,
        sn: String(row["SN"] || "").trim(),
        timeVal: getRowTimeMs(row),
      }));
      indexed.sort((a, b) => {
        const snCmp = a.sn.localeCompare(b.sn);
        if (snCmp !== 0) return snCmp;
        const timeCmp = compareTimeAsc(a.timeVal, b.timeVal);
        if (timeCmp !== 0) return timeCmp;
        return a.idx - b.idx;
      });
      filtered = indexed.map((item) => item.row);
    } else {
      const indexed = filtered.map((row, idx) => ({
        row,
        idx,
        timeVal: getRowTimeMs(row),
      }));
      indexed.sort((a, b) => {
        const timeCmp = compareTimeAsc(a.timeVal, b.timeVal);
        if (timeCmp !== 0) return timeCmp;
        return a.idx - b.idx;
      });
      filtered = indexed.map((item) => item.row);
    }

    return filtered;
  }, [
    filteredBaseRows,
    withinLimitBaseRows,
    isWifiTab,
    wifiLatestOnly,
    lteLatestOnly,
    groupBySN,
    getHeadersForTab,
    passFailStatusFilter,
    isRowPassing,
    effectiveTab,
  ]);

  const renderDateFilterBadge = (start: string, end: string) => {
    if (!start && !end) return null;
    if (start && end && start === end) {
      return (
        <span className="text-blue-600 font-semibold ml-1">
          (已篩選單日: {start})
        </span>
      );
    }
    if (start && end) {
      return (
        <span className="text-blue-600 font-semibold ml-1">
          (已篩選區間: {start} ~ {end})
        </span>
      );
    }
    if (start) {
      return (
        <span className="text-blue-600 font-semibold ml-1">
          (已篩選: ≥ {start})
        </span>
      );
    }
    return (
      <span className="text-blue-600 font-semibold ml-1">
        (已篩選: ≤ {end})
      </span>
    );
  };

  const renderFilterBadges = (
    configs: string[],
    stations: string[],
    modes: string[],
    phases: string[] = []
  ) => {
    return (
      <>
        {configs.length > 0 && (
          <span className="text-indigo-600 font-semibold ml-1">
            (已篩選 Config: {configs.join(", ")})
          </span>
        )}
        {stations.length > 0 && (
          <span className="text-teal-600 font-semibold ml-1">
            (已篩選 Station: {stations.join(", ")})
          </span>
        )}
        {modes.length > 0 && (
          <span className="text-amber-600 font-semibold ml-1">
            (已篩選 Mode: {modes.join(", ")})
          </span>
        )}
        {phases.length > 0 && (
          <span className="text-purple-600 font-semibold ml-1">
            (已篩選 Phase: {phases.join(", ")})
          </span>
        )}
        {passFailStatusFilter === "PASS" && (
          <span className="text-emerald-700 font-semibold ml-1 bg-emerald-50 px-1.5 py-0.5 rounded border border-emerald-300">
            (已篩選: 僅 PASS 機台)
          </span>
        )}
        {passFailStatusFilter === "FAIL_1" && (
          <span className="text-amber-800 font-semibold ml-1 bg-amber-50 px-1.5 py-0.5 rounded border border-amber-400">
            (已篩選: 1次以上 Fail 機台，含 PASS/FAIL 全量測資料)
          </span>
        )}
        {passFailStatusFilter === "WITHIN_2" && (
          <span className="text-indigo-800 font-semibold ml-1 bg-indigo-50 px-1.5 py-0.5 rounded border border-indigo-400">
            (已篩選: 量測兩次內的機台，每台 SN 僅取從舊到新前2筆)
          </span>
        )}
        {passFailStatusFilter === "WITHIN_3" && (
          <span className="text-sky-800 font-semibold ml-1 bg-sky-50 px-1.5 py-0.5 rounded border border-sky-400">
            (已篩選: 量測三次內的機台，每台 SN 僅取從舊到新前3筆)
          </span>
        )}
      </>
    );
  };

  const renderThresholdBadges = () => {
    const currentThresholds = isWifiTab ? wifiThresholds : lteThresholds;
    const currentThresholdMaxs = isWifiTab ? wifiThresholdMaxs : lteThresholdMaxs;
    const currentOps = isWifiTab ? wifiThresholdOps : lteThresholdOps;
    const p = modePrefix.trim() || (isWifiTab ? "WIFI" : "LTE");

    const activeList: string[] = [];
    currentSubTabs.forEach((st) => {
      const key = `${p} ${st.name}`;
      const val =
        currentThresholds[key] ??
        (currentThresholds as any)[st.name] ??
        (isWifiTab ? (wifiThresholds as any)["WIFI " + st.name] : (lteThresholds as any)["LTE " + st.name]) ??
        "";
      const maxVal =
        currentThresholdMaxs[key] ??
        (currentThresholdMaxs as any)[st.name] ??
        (isWifiTab ? (wifiThresholdMaxs as any)["WIFI " + st.name] : (lteThresholdMaxs as any)["LTE " + st.name]) ??
        "";
      const defaultOp: ThresholdOp = st.name.toUpperCase().includes("RX") ? "<=" : ">=";
      const op: ThresholdOp = currentOps[key] || (currentOps as any)[st.name] || defaultOp;
      const isRangeOp = op === "between" || op === "not_between";
      const hasVal = val !== "" && val !== undefined && val !== null;
      const hasMaxVal = maxVal !== "" && maxVal !== undefined && maxVal !== null;

      if (hasVal && (!isRangeOp || hasMaxVal)) {
        if (op === "between") {
          activeList.push(`${st.name} 介於 ${val} ~ ${maxVal}`);
        } else if (op === "not_between") {
          activeList.push(`${st.name} 不介於 ${val} ~ ${maxVal}`);
        } else {
          activeList.push(`${st.name} ${op} ${val}`);
        }
      }
    });

    if (activeList.length === 0) return null;

    return (
      <span className="text-amber-700 font-semibold ml-1">
        (已篩選門檻: {activeList.join(", ")})
      </span>
    );
  };

  const {
    avgRow,
    measureMinRow,
    measureMaxRow,
    gapRow,
    gapSpecRow,
    stdevRow,
  } = useMemo(() => {
    const avgR: TableRow = { SN: "Average" };
    const minR: TableRow = { SN: "Measure_MIN" };
    const maxR: TableRow = { SN: "Measure_MAX" };
    const gapR: TableRow = { SN: "GAP (abs(Max-Min))" };
    const gapSpecR: TableRow = { SN: "GAP_SPEC(+/-)" };
    const stdevR: TableRow = { SN: "STDEV" };

    const currentRules = isWifiTab ? wifiConfig.itemRules : lteConfig.itemRules;

    const colNums: Record<string, number[]> = {};
    visibleHeaders.forEach((h) => {
      if (!isMetaHeader(h)) {
        colNums[h] = [];
      }
    });

    for (let i = 0; i < dataOnly.length; i++) {
      const row = dataOnly[i];
      for (let j = 0; j < visibleHeaders.length; j++) {
        const header = visibleHeaders[j];
        if (isMetaHeader(header)) continue;
        const val = getRowValue(row, header, currentRules);
        if (val !== undefined && val !== "") {
          const strVal = String(val).trim().toUpperCase();
          if (strVal !== "PASS" && strVal !== "FAIL" && strVal !== "RE" && strVal !== "NA" && strVal !== "N/A") {
            const num = parseFloat(strVal);
            if (!isNaN(num)) {
              colNums[header].push(num);
            }
          }
        }
      }
    }

    visibleHeaders.forEach((header) => {
      if (isMetaHeader(header)) return;

      let maxSpec = parseFloat(getRowValue(maxRow, header, currentRules));
      let minSpec = parseFloat(getRowValue(minRow, header, currentRules));
      if (!isNaN(maxSpec) && !isNaN(minSpec)) {
        const gapSpecVal = Math.abs(maxSpec - minSpec) / 2;
        gapSpecR[header] = Number.isInteger(gapSpecVal)
          ? gapSpecVal.toString()
          : Number(gapSpecVal.toFixed(2)).toString();
      } else {
        gapSpecR[header] = "";
      }

      const nums = colNums[header];
      if (!nums || nums.length === 0) return;

      const sum = nums.reduce((a, b) => a + b, 0);
      const avg = sum / nums.length;
      const min = Math.min(...nums);
      const max = Math.max(...nums);
      const gap = Math.abs(max - min);

      let stdev = 0;
      if (nums.length > 1) {
        const variance = nums.reduce((a, b) => a + Math.pow(b - avg, 2), 0) / (nums.length - 1);
        stdev = Math.sqrt(variance);
      }

      avgR[header] = Number.isInteger(avg) ? avg.toString() : avg.toFixed(2);
      minR[header] = Number.isInteger(min) ? min.toString() : min.toFixed(2);
      maxR[header] = Number.isInteger(max) ? max.toString() : max.toFixed(2);
      gapR[header] = Number.isInteger(gap) ? gap.toString() : gap.toFixed(2);
      stdevR[header] = Number.isInteger(stdev) ? stdev.toString() : stdev.toFixed(2);
    });

    return {
      avgRow: avgR,
      measureMinRow: minR,
      measureMaxRow: maxR,
      gapRow: gapR,
      gapSpecRow: gapSpecR,
      stdevRow: stdevR,
    };
  }, [dataOnly, visibleHeaders, maxRow, minRow, isWifiTab, lteConfig.itemRules, wifiConfig.itemRules]);

  const separatorRow: TableRow = useMemo(() => ({ SN: "SPEC & ROWDATA" }), []);
  const emptyRowsList: TableRow[] = useMemo(
    () =>
      Array.from({
        length: Math.max(0, 15 - dataOnly.length),
      }).map(() => ({})),
    [dataOnly.length]
  );

  const [tablePage, setTablePage] = useState<number>(1);
  const [tablePageSize, setTablePageSize] = useState<number>(0); // 0 = ALL

  const totalTablePages = useMemo(() => {
    if (tablePageSize <= 0 || dataOnly.length === 0) return 1;
    return Math.max(1, Math.ceil(dataOnly.length / tablePageSize));
  }, [dataOnly.length, tablePageSize]);

  const safeTablePage = Math.min(tablePage, totalTablePages);

  useEffect(() => {
    if (tablePage > totalTablePages) {
      setTablePage(totalTablePages);
    }
  }, [tablePage, totalTablePages]);

  const summaryRows = useMemo(
    () => [
      avgRow,
      measureMinRow,
      measureMaxRow,
      gapRow,
      gapSpecRow,
      stdevRow,
      separatorRow,
      maxRow,
      minRow,
    ],
    [avgRow, measureMinRow, measureMaxRow, gapRow, gapSpecRow, stdevRow, separatorRow, maxRow, minRow]
  );

  // Full rows (used for Excel export so all filtered rows are exported)
  const displayRows = useMemo(
    () => [...summaryRows, ...dataOnly, ...emptyRowsList],
    [summaryRows, dataOnly, emptyRowsList]
  );

  // Paginated rows for DOM table rendering (keeps summary/spec rows pinned at top)
  const pagedDataSlice = useMemo(() => {
    if (tablePageSize <= 0) {
      return { startIdx: 0, slice: dataOnly };
    }
    const startIdx = (safeTablePage - 1) * tablePageSize;
    return {
      startIdx,
      slice: dataOnly.slice(startIdx, startIdx + tablePageSize),
    };
  }, [dataOnly, safeTablePage, tablePageSize]);

  // Precompute numeric min/max limits per header once (eliminates per-cell getRowValue + parseFloat)
  const minMaxLimitsMap = useMemo(() => {
    const map = new Map<string, { minNum: number; maxNum: number }>();
    const currentRules = isWifiTab ? wifiConfig.itemRules : lteConfig.itemRules;
    for (let i = 0; i < visibleHeaders.length; i++) {
      const header = visibleHeaders[i];
      if (isMetaHeader(header)) continue;
      let minNum = parseFloat(getRowValue(minRow, header, currentRules));
      let maxNum = parseFloat(getRowValue(maxRow, header, currentRules));
      if (!isNaN(minNum) && !isNaN(maxNum) && minNum > maxNum) {
        const temp = minNum;
        minNum = maxNum;
        maxNum = temp;
      }
      map.set(header, { minNum, maxNum });
    }
    return map;
  }, [visibleHeaders, minRow, maxRow, isWifiTab, wifiConfig.itemRules, lteConfig.itemRules, isMetaHeader]);

  const userRuleDisplaySet = useMemo(() => {
    const s = new Set<string>();
    lteConfig.itemRules.forEach((r) => {
      if (r.displayName) s.add(r.displayName.trim().toLowerCase());
    });
    return s;
  }, [lteConfig.itemRules]);

  const handleExport = () => {
    const isLteSubTab =
      effectiveTab === "LTE ANT0 TX" ||
      effectiveTab === "LTE ANT0 RX" ||
      effectiveTab === "LTE ANT1 TX";
    const isWifiSubTab = effectiveTab === "WIFI TX" || effectiveTab === "WIFI RX";
    const exportHeaders = [
      "No.",
      ...visibleHeaders.map((h) => {
        if (isMetaHeader(h)) return h;
        const ruleList = effectiveTab.startsWith("WIFI") || activeTab === "WIFI DATA" ? wifiConfig.itemRules : lteConfig.itemRules;
        const isUserRuleTitle = ruleList.some(
          (r) => r.displayName.trim().toLowerCase() === h.trim().toLowerCase()
        );
        if (isUserRuleTitle) return h;
        return isLteSubTab
          ? formatLteHeader(h)
          : isWifiSubTab
          ? formatWifiHeader(h)
          : h;
      }),
    ];
    const validRows = displayRows.filter((r) => Object.keys(r).length > 0);
    const dataExportRows = validRows.map((row) => {
      const isData =
        row["SN"] &&
        row["SN"] !== "MIN" &&
        row["SN"] !== "MAX" &&
        !IGNORED_KEYS.includes(row["SN"]);
      const dataIndex = isData ? dataOnly.indexOf(row) : -1;
      const rowNum = isData && dataIndex >= 0 ? dataIndex + 1 : "";

      const currentRules = isWifiTab ? wifiConfig.itemRules : lteConfig.itemRules;
      const rowValues = visibleHeaders.map((h) => {
        if (row["SN"] === "SPEC & ROWDATA" && h !== "SN") return "";
        const val = getRowValue(row, h, currentRules);
        if (isData && h !== "SN" && !isMetaHeader(h) && (!val || String(val).trim() === "")) {
          return "No Data";
        }
        return val;
      });
      return [rowNum, ...rowValues];
    });

    const worksheet = XLSX.utils.aoa_to_sheet([exportHeaders, ...dataExportRows]);
    const workbook = XLSX.utils.book_new();
    const sheetName =
      activeTab === "LTE DATA"
        ? lteSubView
        : activeTab === "WIFI DATA"
        ? wifiSubView
        : activeTab;
    XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);
    XLSX.writeFile(workbook, `RF_Test_Results_${sheetName}.xlsx`);
  };

  const handleFaExport = async () => {
    const isLteSubTab =
      effectiveTab === "LTE ANT0 TX" ||
      effectiveTab === "LTE ANT0 RX" ||
      effectiveTab === "LTE ANT1 TX";
    const isWifiSubTab = effectiveTab === "WIFI TX" || effectiveTab === "WIFI RX";
    const currentRules = isWifiTab ? wifiConfig.itemRules : lteConfig.itemRules;
    const ruleList =
      effectiveTab.startsWith("WIFI") || activeTab === "WIFI DATA"
        ? wifiConfig.itemRules
        : lteConfig.itemRules;

    const faMetaCols: ("Time" | "Station" | "SN" | "Config" | "Phase")[] = [
      "Time",
      "Station",
      "SN",
      "Config",
      "Phase",
    ];
    const excludedFaCols = new Set([
      "box",
      "mode",
      "result",
      "overall_result",
      "test_result",
    ]);
    const rfCols = visibleHeaders.filter(
      (h) => !isMetaHeader(h) && !excludedFaCols.has(h.trim().toLowerCase())
    );
    const faBlankCols = [
      "Current",
      "Justification",
      "Failure position",
      "Failure mode",
      "FA Result",
      "CA",
      "Status",
      "DRI",
      "Bugnizer",
      "Close date",
    ];

    const getFaMetaVal = (
      r: TableRow,
      field: "Time" | "Station" | "SN" | "Config" | "Phase"
    ): string => {
      const keys = Object.keys(r);
      if (field === "Time") {
        const k = keys.find((key) => {
          const lk = key.trim().toLowerCase();
          return lk === "time" || lk === "start_time" || lk === "test_time";
        });
        return String((k ? r[k] : r["Time"]) ?? getRowValue(r, "Time", currentRules) ?? "").trim();
      }
      if (field === "Station") {
        const k = keys.find((key) => key.trim().toLowerCase() === "station");
        const direct = k ? String(r[k] ?? "").trim() : "";
        return direct || getRowStation(r);
      }
      if (field === "SN") {
        const k = keys.find((key) => {
          const lk = key.trim().toLowerCase();
          return lk === "sn" || lk === "dut_sn";
        });
        return String((k ? r[k] : r["SN"]) ?? getRowValue(r, "SN", currentRules) ?? "").trim();
      }
      if (field === "Config") {
        const k = keys.find((key) => key.trim().toLowerCase() === "config");
        const direct = k ? String(r[k] ?? "").trim() : "";
        return direct || getRowConfig(r);
      }
      const k = keys.find((key) => key.trim().toLowerCase() === "phase");
      const direct = k ? String(r[k] ?? "").trim() : "";
      return direct || getRowPhase(r);
    };

    const formatRfHeaderTitle = (h: string) => {
      const isUserRuleTitle = ruleList.some(
        (r) => r.displayName.trim().toLowerCase() === h.trim().toLowerCase()
      );
      if (isUserRuleTitle) return h;
      return isLteSubTab ? formatLteHeader(h) : isWifiSubTab ? formatWifiHeader(h) : h;
    };

    const exportHeaders = [
      "No.",
      ...faMetaCols,
      ...faBlankCols,
      ...rfCols.map(formatRfHeaderTitle),
    ];

    const toExcelVal = (raw: string): string | number => {
      const trimmed = raw.trim();
      if (!trimmed) return "";
      if (/^[-+]?\d+(?:\.\d+)?$/.test(trimmed)) {
        const num = Number(trimmed);
        if (!isNaN(num) && isFinite(num)) return num;
      }
      return trimmed;
    };

    const workbook = new ExcelJS.Workbook();
    const rawSheetName =
      activeTab === "LTE DATA" || activeTab === "DATA"
        ? lteSubView
        : activeTab === "WIFI DATA"
        ? wifiSubView
        : activeTab;
    const safeSheetName =
      rawSheetName.replace(/[\\/?*[\]:]/g, "_").slice(0, 31) || "FA_Data";
    const worksheet = workbook.addWorksheet(safeSheetName);

    // Track column max lengths for reasonable widths
    const colWidths = exportHeaders.map((h) => Math.max(h.length + 2, 10));
    colWidths[0] = 6; // No.

    // Row 1: Header row
    worksheet.addRow(exportHeaders);

    // Freeze header row and columns up to Phase
    const phaseExportIdx = exportHeaders.findIndex(
      (h) => h.trim().toLowerCase() === "phase"
    );
    const freezeSplitCol = phaseExportIdx !== -1 ? phaseExportIdx + 1 : 1;
    worksheet.views = [{ state: "frozen", xSplit: freezeSplitCol, ySplit: 1 }];

    // Row 2: MAX row, Row 3: MIN row ("MAX" / "MIN" placed in Time column)
    const labelColIndex = 1;

    const buildLimitRow = (label: "MAX" | "MIN", limitSource: TableRow) => {
      const rowArr: (string | number)[] = new Array(exportHeaders.length).fill("");
      rowArr[labelColIndex] = label;
      const rfStartIdx = 1 + faMetaCols.length + faBlankCols.length;
      rfCols.forEach((h, idx) => {
        const val = getRowValue(limitSource, h, currentRules);
        if (val !== undefined && val !== null && String(val).trim() !== "") {
          rowArr[rfStartIdx + idx] = toExcelVal(String(val));
        }
      });
      return rowArr;
    };

    worksheet.addRow(buildLimitRow("MAX", maxRow));
    worksheet.addRow(buildLimitRow("MIN", minRow));

    // Precompute min/max limits per RF column for red-text evaluation matching DATA tab
    const rfLimits = rfCols.map((h) => {
      let minNum = parseFloat(getRowValue(minRow, h, currentRules));
      let maxNum = parseFloat(getRowValue(maxRow, h, currentRules));
      if (!isNaN(minNum) && !isNaN(maxNum) && minNum > maxNum) {
        const tmp = minNum;
        minNum = maxNum;
        maxNum = tmp;
      }
      return { minNum, maxNum };
    });

    // Row 4+: DUT Data rows
    dataOnly.forEach((row, dataIdx) => {
      const rowValues: (string | number)[] = [];
      const redColIndices: number[] = [];
      const orangeColIndices: number[] = [];
      const noDataColIndices: number[] = [];

      // Col 0: No.
      rowValues.push(dataIdx + 1);

      // Fixed Metadata columns: Time, Station, SN, Config, Phase
      faMetaCols.forEach((mh, mIdx) => {
        const colPos = 1 + mIdx;
        const strVal = getFaMetaVal(row, mh);
        rowValues.push(strVal);
        if (strVal.length + 2 > colWidths[colPos]) {
          colWidths[colPos] = Math.min(strVal.length + 2, 28);
        }
      });

      // FA blank columns
      faBlankCols.forEach((_, fIdx) => {
        const colPos = 1 + faMetaCols.length + fIdx;
        rowValues.push("");
        colWidths[colPos] = Math.max(colWidths[colPos], 16);
      });

      // RF columns
      const rfStartIdx = 1 + faMetaCols.length + faBlankCols.length;
      rfCols.forEach((h, rIdx) => {
        const colPos = rfStartIdx + rIdx;
        const val = getRowValue(row, h, currentRules);
        const strVal = val !== undefined && val !== null ? String(val).trim() : "";

        if (!strVal) {
          rowValues.push("No Data");
          noDataColIndices.push(colPos);
          return;
        }

        rowValues.push(toExcelVal(strVal));

        const upperVal = strVal.toUpperCase();
        let isError = false;
        let isWarning = false;
        if (
          upperVal === "FAIL" ||
          upperVal === "NG" ||
          upperVal === "NA" ||
          upperVal === "N/A"
        ) {
          isError = true;
        } else {
          const numVal = parseFloat(strVal);
          if (!isNaN(numVal)) {
            const { minNum, maxNum } = rfLimits[rIdx];
            if (!isNaN(minNum) && numVal < minNum) {
              if (minNum - numVal <= 1 + 1e-9) isWarning = true;
              else isError = true;
            }
            if (!isNaN(maxNum) && numVal > maxNum) {
              if (numVal - maxNum <= 1 + 1e-9) isWarning = true;
              else isError = true;
            }
          }
        }

        if (isError) {
          redColIndices.push(colPos);
        } else if (isWarning) {
          orangeColIndices.push(colPos);
        }
      });

      const addedRow = worksheet.addRow(rowValues);
      redColIndices.forEach((colIdx) => {
        const cell = addedRow.getCell(colIdx + 1);
        cell.font = { color: { argb: "FFFF0000" }, bold: true };
      });
      orangeColIndices.forEach((colIdx) => {
        const cell = addedRow.getCell(colIdx + 1);
        cell.font = { color: { argb: "FFEA580C" }, bold: true };
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FFFFEDD5" },
        };
      });
      noDataColIndices.forEach((colIdx) => {
        const cell = addedRow.getCell(colIdx + 1);
        cell.font = { color: { argb: "FF9CA3AF" }, italic: true };
      });
    });

    worksheet.columns.forEach((col, i) => {
      col.width = Math.min(Math.max(colWidths[i] || 12, 8), 28);
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `FA_RF_Test_Results_${rawSheetName}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleClearData = () => {
    // 全部清空當前分頁的所有機台測試數據，保留規格行，並重置已自動讀取檔案紀錄
    const modeKey = isWifiTab ? "wifi" : "lte";
    importedFileFingerprintsRef.current[modeKey].clear();
    importedRelativePathsRef.current[modeKey].clear();
    setRows((prev) => {
      const maxRow = prev.find((r) => r["SN"] === "MAX") || { SN: "MAX" };
      const minRow = prev.find((r) => r["SN"] === "MIN") || { SN: "MIN" };
      return [maxRow, minRow];
    });
  };

  const importExcelFiles = useCallback(
    async (
      files: File[],
      options?: { sourceLabel?: string; folderName?: string; targetMode?: "lte" | "wifi" }
    ) => {
      if (!files || files.length === 0) return;
      const targetWifi = options?.targetMode ? options.targetMode === "wifi" : isWifiTab;
      const modeKey: "lte" | "wifi" = targetWifi ? "wifi" : "lte";

      isImportingRef.current = true;
      setIsImporting(true);
      setImportNoticeActionSetting(false);
      setImportProgress({ current: 0, total: files.length, fileName: files[0].name });

      const workerPool = new XlsxWorkerPool();

    try {
      const incomingLteRows: TableRow[] = [];
      const incomingDetectedHeadersSet = new Set<string>();
      const mergedMin: TableRow = {};
      const mergedMax: TableRow = {};

      const incomingWifiRows: TableRow[] = [];
      const incomingWifiDetectedHeadersSet = new Set<string>();
      const mergedWifiMin: TableRow = {};
      const mergedWifiMax: TableRow = {};
      let skippedFilesCount = 0;

      // 快取規則比對結果，避免幾百個檔案或數千列重複進行正則與字串比對
      const lteRuleMatchCache = new Map<string, ItemRule | null>();
      const wifiRuleMatchCache = new Map<string, ItemRule | null>();

      const activeCfg = isWifiTab ? wifiConfig : lteConfig;
      const preSortedRules = isWifiTab
        ? sortItemRules(wifiConfig.itemRules)
        : sortItemRules(lteConfig.itemRules);
      const searchColStr = activeCfg.dataRange?.itemSearchCol || "B";
      const searchColIdx = colToIdx(searchColStr) >= 0 ? colToIdx(searchColStr) : 1;
      const measuredColStr = isWifiTab ? getWifiMeasuredCol(wifiConfig) : getMeasuredCol(lteConfig);
      const measuredColIdx = colToIdx(measuredColStr);

      const snMeta = activeCfg.metadataFields.find(
        (f) => f.name.toLowerCase() === "sn" || f.name === "DUT_SN"
      );
      const resultMeta = activeCfg.metadataFields.find(
        (f) => f.name.trim().toLowerCase() === "result"
      );
      const measuredField = activeCfg.metadataFields.find(
        (f) => f.name.trim() === "實測值" || f.name.includes("實測")
      );
      const metaCoords: string[] = Array.from(
        new Set<string>(
          activeCfg.metadataFields
            .filter(
              (m) =>
                !(
                  ["time", "start_time", "test_time"].includes(m.name.trim().toLowerCase()) &&
                  m.timeSource === "fileCreated"
                )
            )
            .map((m) => (m.cell ? m.cell.trim().toUpperCase() : ""))
            .filter(Boolean)
        )
      );

      const extractNumFromCell = (cellVal: any): string => {
        if (cellVal === undefined || cellVal === null) return "";
        const str = String(cellVal).trim();
        if (!str) return "";
        if (/^N\/?A$/i.test(str)) return "NA";
        if (/^(?:PASS|FAIL|RE|min<=x<=|<=|>=|<|>|OK|NG|LIMIT|SPEC)$/i.test(str)) return "";
        if (str.includes("<=") || str.includes(">=") || /^min<=/i.test(str)) return "";
        const numMatch = str.match(/[-+]?\d+(?:\.\d+)?/);
        if (numMatch) {
          const parsed = parseFloat(numMatch[0]);
          if (!isNaN(parsed) && isFinite(parsed)) {
            return numMatch[0];
          }
        }
        return "";
      };

      const processFile = async (file: File) => {
        try {
          const buffer = await file.arrayBuffer();
          const { sheetNames, sheets, docCreatedMs } = await workerPool.parseBuffer(buffer, metaCoords);

          if (!sheetNames || sheetNames.length === 0) return;

          let bestSheetName = sheetNames[0];
          if (sheetNames.length > 1) {
            let maxRowsFound = -1;
            for (const s of sheetNames) {
              const sheetData = sheets[s];
              if (!sheetData) continue;
              const rowCount = sheetData.rowCount;
              const isMatchName = isWifiTab
                ? /wifi|wlan|2\.4g|5g|6g|rf|test|data|fatp|ota|result/i.test(s)
                : /lte|rf|test|data|fatp|ota|result/i.test(s);
              let score = rowCount * (isMatchName ? 3 : 1);

              const sampleRows = sheetData.rawData;
              const sampleLimit = Math.min(20, sampleRows.length);
              let matchCount = 0;
              for (let rIdx = 0; rIdx < sampleLimit; rIdx++) {
                const sr = sampleRows[rIdx];
                if (!sr || !Array.isArray(sr)) continue;
                const bVal = String(sr[1] || "").trim();
                const aVal = String(sr[0] || "").trim();
                if (isWifiTab) {
                  if (
                    (bVal && matchWifiItemRule(bVal, wifiConfig.itemRules)) ||
                    (aVal && matchWifiItemRule(aVal, wifiConfig.itemRules))
                  ) {
                    matchCount++;
                  }
                } else {
                  if (
                    (bVal && matchItemRule(bVal, lteConfig.itemRules)) ||
                    (aVal && matchItemRule(aVal, lteConfig.itemRules))
                  ) {
                    matchCount++;
                  }
                }
              }
              if (matchCount > 0) {
                score += matchCount * 1000;
              }

              if (score > maxRowsFound) {
                maxRowsFound = score;
                bestSheetName = s;
              }
            }
          }

          const bestSheet = sheets[bestSheetName];
          if (!bestSheet || bestSheet.rawData.length === 0) return;
          const rawData = bestSheet.rawData;

          const getCellVal = (coord: string): string => {
            if (!coord) return "";
            const cleanCoord = coord.trim().toUpperCase();
            return bestSheet.metaCells[cleanCoord] || "";
          };

          const newRow: TableRow = {};
          const fileMin: TableRow = {};
          const fileMax: TableRow = {};

          activeCfg.metadataFields.forEach((meta) => {
            const isMeasuredField =
              meta.name.trim() === "實測值" ||
              meta.name.includes("實測") ||
              meta.name.toLowerCase().includes("measured");
            if (isMeasuredField) return;

            const isTimeMeta = ["time", "start_time", "test_time"].includes(
              meta.name.trim().toLowerCase()
            );
            if (isTimeMeta && meta.timeSource === "fileCreated") {
              const effectiveMs =
                docCreatedMs && docCreatedMs > 946684800000 // >= 2000-01-01
                  ? docCreatedMs
                  : file.lastModified;
              newRow[meta.name] = effectiveMs ? formatDateTime(new Date(effectiveMs)) : "";
              return;
            }

            let val = meta.cell ? getCellVal(meta.cell) : "";
            if (meta.stripRule && val) {
              val = applyStripRule(val, meta.stripRule);
            }
            if (meta.name.toLowerCase() === "station") {
              val = val.replace(/^Station_ID:(?:FATP-OTA-RF-)?(?:CELL_|WIFI_)?/i, "").trim();
            }
            if (meta.name.toLowerCase() === "sn" || meta.name === "DUT_SN") {
              val = val.replace(/^(?:DUT_?SN[:\s]*|SN[:\s]*)/i, "").trim();
            }
            if (meta.name.toLowerCase() === "config") {
              val = val.replace(/^Config[:\s]*/i, "").trim();
            }
            if (meta.name.toLowerCase() === "phase") {
              val = val.replace(/^Phase[:\s]*/i, "").trim();
            }
            if (meta.name.toLowerCase() === "result") {
              val = val.replace(/^(?:Overall[_\s]*|Test[_\s]*)?Result[:\s]*/i, "").trim();
              const upper = val.toUpperCase();
              if (upper === "PASS" || upper === "OK") val = "PASS";
              else if (upper === "FAIL" || upper === "NG") val = "FAIL";
            }
            if (isTimeMeta && val) {
              val = formatDateTime(val);
            }
            newRow[meta.name] = val;
          });

          // Accurate DUT SN detection (prevent picking trivial "1.0" or "1")
          const rawSnCell = snMeta?.cell ? getCellVal(snMeta.cell) : "";
          const hasValidConfiguredSn =
            Boolean(newRow["SN"]) &&
            !/^(?:1\.0|1|0|2\.0|2|PASS|FAIL|OK|NG)$/i.test(rawSnCell.replace(/^(?:DUT_?SN[:\s]*|SN[:\s]*)/i, "").trim());
          if (!hasValidConfiguredSn) {
            let resolvedSn = extractDutSn(rawData, getCellVal, snMeta?.cell, file.name);
            if (snMeta?.stripRule && resolvedSn) {
              resolvedSn = applyStripRule(resolvedSn, snMeta.stripRule);
            }
            newRow["SN"] = resolvedSn || newRow["SN"] || file.name.replace(/\.[^/.]+$/, "");
          }

          // Smart Result detection if not explicitly read from configured cell
          const resultKey = resultMeta?.name || "Result";
          if (!newRow[resultKey]) {
            const detectedRes = extractTestResult(rawData, getCellVal, resultMeta?.cell);
            if (detectedRes) {
              newRow[resultKey] = detectedRes;
            }
          }

          let matchedItemsCount = 0;
          const currentItemRules = isWifiTab ? wifiConfig.itemRules : lteConfig.itemRules;
          const hasConfiguredRules = Boolean(currentItemRules && currentItemRules.length > 0);

          for (let r = 0; r < rawData.length; r++) {
            const row = rawData[r];
            if (!row || !Array.isArray(row)) continue;

            let targetColVal = row[searchColIdx] !== undefined ? String(row[searchColIdx] || "").trim() : "";
            let titleColIdx = searchColIdx;

            if (!targetColVal && searchColIdx !== 1 && row[1] !== undefined) {
              const bStr = String(row[1]).trim();
              if (bStr && !isMetaHeader(bStr)) {
                targetColVal = bStr;
                titleColIdx = 1;
              }
            }
            if (!targetColVal && searchColIdx !== 0 && row[0] !== undefined) {
              const aStr = String(row[0]).trim();
              if (aStr && !isMetaHeader(aStr)) {
                targetColVal = aStr;
                titleColIdx = 0;
              }
            }

            if (!targetColVal) continue;
            if (isMetaHeader(targetColVal)) continue;
            if (/^(?:item|test\s*item|test\s*name|index|no\.?|description|result|spec|limit|parameter|status|summary)$/i.test(targetColVal)) continue;

            let matchingRule: ItemRule | null | undefined = isWifiTab
              ? wifiRuleMatchCache.get(targetColVal)
              : lteRuleMatchCache.get(targetColVal);

            if (matchingRule === undefined) {
              matchingRule = isWifiTab
                ? matchWifiItemRule(targetColVal, wifiConfig.itemRules) || matchItemRule(targetColVal, wifiConfig.itemRules, preSortedRules)
                : matchItemRule(targetColVal, lteConfig.itemRules, preSortedRules) ||
                  (isWifiHeader(targetColVal) ? matchWifiItemRule(targetColVal, lteConfig.itemRules) : undefined);
              if (isWifiTab) {
                wifiRuleMatchCache.set(targetColVal, matchingRule || null);
              } else {
                lteRuleMatchCache.set(targetColVal, matchingRule || null);
              }
            }

            // 依據規則篩選：若有設定測項規則，未符合規則者直接略過，符合才匯入！
            if (hasConfiguredRules && !matchingRule) {
              continue;
            }

            let itemMin = matchingRule?.min || "";
            let itemMax = matchingRule?.max || "";
            if (!itemMin && row[6] !== undefined && row[6] !== null) {
              const gStr = String(row[6]).trim();
              if (/^[-+]?\d+(?:\.\d+)?$/.test(gStr)) itemMin = gStr;
            }
            if (!itemMax && row[7] !== undefined && row[7] !== null) {
              const hStr = String(row[7]).trim();
              if (/^[-+]?\d+(?:\.\d+)?$/.test(hStr)) itemMax = hStr;
            }

            let measuredVal = "";
            if (measuredColIdx >= 0 && measuredColIdx !== titleColIdx && row[measuredColIdx] !== undefined && row[measuredColIdx] !== null) {
              measuredVal = extractNumFromCell(row[measuredColIdx]);
            }
            if (!measuredVal && titleColIdx >= 0 && titleColIdx + 1 < row.length) {
              measuredVal = extractNumFromCell(row[titleColIdx + 1]);
            }
            if (!measuredVal && titleColIdx !== 3 && row[3] !== undefined) {
              measuredVal = extractNumFromCell(row[3]);
            }
            if (!measuredVal && titleColIdx !== 2 && row[2] !== undefined) {
              measuredVal = extractNumFromCell(row[2]);
            }
            if (!measuredVal && titleColIdx !== 4 && row[4] !== undefined) {
              measuredVal = extractNumFromCell(row[4]);
            }
            if (!measuredVal) {
              let naFallback = "";
              for (let c = 0; c < row.length; c++) {
                if (c === titleColIdx || c === 6 || c === 7) continue;
                if (c === 0 && row.length > 2) {
                  const p = parseFloat(String(row[0]).trim());
                  if (Number.isInteger(p) && p > 0 && p < 1000) continue;
                }
                const found = extractNumFromCell(row[c]);
                if (found === "NA") {
                  if (!naFallback) naFallback = "NA";
                  continue;
                }
                if (found) {
                  measuredVal = found;
                  break;
                }
              }
              if (!measuredVal && naFallback) {
                measuredVal = naFallback;
              }
            }

            // If neither matching rule nor valid measured number, skip row
            if (!matchingRule && !measuredVal) continue;

            const matchedTitleStr = targetColVal;
            const targetDisplay = matchingRule?.displayName
              ? matchingRule.displayName.trim()
              : (isWifiTab ? formatWifiHeader(matchedTitleStr) : formatLteHeader(matchedTitleStr)) || matchedTitleStr;

            if (!targetDisplay) continue;

            if (measuredField?.stripRule && measuredVal && measuredVal !== "NA") {
              measuredVal = measuredVal.replace(measuredField.stripRule.trim(), "").trim();
            }

            if (measuredVal !== "") {
              newRow[targetDisplay] = measuredVal;
              if (matchingRule?.displayName) newRow[matchingRule.displayName] = measuredVal;
              matchedItemsCount++;
            } else {
              if (newRow[targetDisplay] === undefined) newRow[targetDisplay] = "";
            }

            if (itemMin) {
              fileMin[targetDisplay] = itemMin;
            }
            if (itemMax) {
              fileMax[targetDisplay] = itemMax;
            }

            if (isWifiTab) {
              incomingWifiDetectedHeadersSet.add(targetDisplay);
            } else {
              incomingDetectedHeadersSet.add(targetDisplay);
            }
          }

          // 檔案層級篩選：若有設定規則且該檔案沒有任何符合規則的實測測項，則判定為不符合規則，不予匯入
          if (hasConfiguredRules && matchedItemsCount === 0) {
            skippedFilesCount++;
            return;
          }

          if (isWifiTab) {
            incomingWifiRows.push(newRow);
            Object.assign(mergedWifiMin, fileMin);
            Object.assign(mergedWifiMax, fileMax);
          } else {
            incomingLteRows.push(newRow);
            Object.assign(mergedMin, fileMin);
            Object.assign(mergedMax, fileMax);
          }
        } catch (fileErr) {
          console.error(`Error parsing file ${file.name}:`, fileErr);
        }
      };

      // 多執行緒 Web Worker Pool 併發解析 (Batch Size: 16)
      const BATCH_SIZE = 16;
      for (let i = 0; i < files.length; i += BATCH_SIZE) {
        const batch = files.slice(i, i + BATCH_SIZE);
        setImportProgress({
          current: Math.min(i + batch.length, files.length),
          total: files.length,
          fileName: batch[0].name,
        });

        await Promise.all(batch.map((f) => processFile(f)));

        if (i + BATCH_SIZE < files.length) {
          await new Promise((r) => setTimeout(r, 0));
        }
      }

      const incomingDetectedHeaders = Array.from(incomingDetectedHeadersSet);
      const incomingWifiDetectedHeaders = Array.from(incomingWifiDetectedHeadersSet);

      // 所有檔案解析完畢，執行單次批次 State 更新 (避免重複觸發 React 重繪)
      if (!isWifiTab && incomingLteRows.length > 0) {
        setHeaders((prev) => {
          const orderedMeta = sortMetadataHeaders(
            lteConfig.metadataFields
              .filter((f) => f.visible !== false)
              .map((f) => f.name.trim())
              .filter(
                (n) =>
                  n !== "" &&
                  n !== "實測值" &&
                  !n.includes("實測") &&
                  !n.toLowerCase().includes("measured")
              ),
            lteConfig.metadataFields.map((f) => f.name)
          );
          const ruleOrder = lteConfig.itemRules
            .map((r) => r.displayName.trim())
            .filter((n) => n.length > 0);

          if (ruleOrder.length > 0) {
            // 先依據規則篩選：橫欄嚴格以規則中設定的顯示名稱呈現，不混入未符合規則的欄位
            return [...orderedMeta, ...ruleOrder];
          }

          const isInitial = prev === initialLteHeaders;
          const updated: string[] = [...orderedMeta];
          incomingDetectedHeaders.forEach((h) => {
            if (!isMetaHeader(h) && !updated.includes(h)) updated.push(h);
          });

          const baseList = isInitial ? [] : prev.filter((h) => !isMetaHeader(h));
          baseList.forEach((h) => {
            if (!updated.includes(h)) updated.push(h);
          });
          return updated;
        });

        setRows((prevRows) => {
          const isInitialDemo =
            prevRows === limitRows ||
            prevRows.some((r) => r["SN"] === "D1234567890" || r["SN"] === "D1234567891");

          const prevDataOnly = isInitialDemo
            ? []
            : prevRows.filter(
                (r) =>
                  r["SN"] &&
                  r["SN"] !== "MIN" &&
                  r["SN"] !== "MAX" &&
                  !IGNORED_KEYS.includes(r["SN"])
              );

          const oldMin = isInitialDemo
            ? { SN: "MIN" }
            : prevRows.find((r) => r["SN"] === "MIN") || { SN: "MIN" };
          const oldMax = isInitialDemo
            ? { SN: "MAX" }
            : prevRows.find((r) => r["SN"] === "MAX") || { SN: "MAX" };

          const ruleDefaultsMin: TableRow = {};
          const ruleDefaultsMax: TableRow = {};
          lteConfig.itemRules.forEach((r) => {
            if (r.displayName) {
              if (r.min) ruleDefaultsMin[r.displayName] = r.min;
              if (r.max) ruleDefaultsMax[r.displayName] = r.max;
            }
          });

          const updatedMin: TableRow = { ...oldMin, ...ruleDefaultsMin, ...mergedMin, SN: "MIN" };
          const updatedMax: TableRow = { ...oldMax, ...ruleDefaultsMax, ...mergedMax, SN: "MAX" };

          lteConfig.metadataFields.forEach((f) => {
            if (f.name !== "SN") {
              updatedMin[f.name] = "";
              updatedMax[f.name] = "";
            }
          });

          const combinedRows = [...prevDataOnly, ...incomingLteRows].map((row, idx) => {
            let tVal = 0;
            if (row["Time"] !== undefined && row["Time"] !== null && String(row["Time"]).trim() !== "") {
              tVal = parseTimeToMillis(row["Time"]);
            } else {
              for (const k of Object.keys(row)) {
                const lk = k.trim().toLowerCase();
                if (lk === "time" || lk === "start_time" || lk === "test_time") {
                  tVal = parseTimeToMillis(row[k]);
                  break;
                }
              }
            }
            return { row, idx, tVal };
          });
          combinedRows.sort((a, b) => {
            const aHas = a.tVal > 0;
            const bHas = b.tVal > 0;
            if (aHas && bHas && a.tVal !== b.tVal) return a.tVal - b.tVal;
            if (aHas !== bHas) return aHas ? -1 : 1;
            return a.idx - b.idx;
          });

          return [updatedMax, updatedMin, ...combinedRows.map((x) => x.row)];
        });
      } else if (isWifiTab && incomingWifiRows.length > 0) {
        setHeaders((prev) => {
          const orderedMeta = sortMetadataHeaders(
            wifiConfig.metadataFields
              .filter((f) => f.visible !== false)
              .map((f) => f.name.trim())
              .filter(
                (n) =>
                  n !== "" &&
                  n !== "實測值" &&
                  !n.includes("實測") &&
                  !n.toLowerCase().includes("measured")
              ),
            wifiConfig.metadataFields.map((f) => f.name)
          );
          const ruleOrder = wifiConfig.itemRules
            .map((r) => r.displayName.trim())
            .filter((n) => n.length > 0);

          if (ruleOrder.length > 0) {
            // 先依據規則篩選：橫欄嚴格以規則中設定的顯示名稱呈現，不混入未符合規則的欄位
            return [...orderedMeta, ...ruleOrder];
          }

          const isInitial = prev === initialWifiHeaders;
          const updated: string[] = [...orderedMeta];
          incomingWifiDetectedHeaders.forEach((h) => {
            if (!isMetaHeader(h) && !updated.includes(h)) updated.push(h);
          });

          const baseList = isInitial ? [] : prev.filter((h) => !isMetaHeader(h));
          baseList.forEach((h) => {
            if (!updated.includes(h)) updated.push(h);
          });
          return updated;
        });

        setRows((prevRows) => {
          const isInitialDemo =
            prevRows === limitRows ||
            prevRows.some((r) => r["SN"] === "D1234567890" || r["SN"] === "D1234567891");

          const prevDataOnly = isInitialDemo
            ? []
            : prevRows.filter(
                (r) =>
                  r["SN"] &&
                  r["SN"] !== "MIN" &&
                  r["SN"] !== "MAX" &&
                  !IGNORED_KEYS.includes(r["SN"])
              );

          const oldMin = isInitialDemo
            ? { SN: "MIN" }
            : prevRows.find((r) => r["SN"] === "MIN") || { SN: "MIN" };
          const oldMax = isInitialDemo
            ? { SN: "MAX" }
            : prevRows.find((r) => r["SN"] === "MAX") || { SN: "MAX" };

          const ruleDefaultsMin: TableRow = {};
          const ruleDefaultsMax: TableRow = {};
          wifiConfig.itemRules.forEach((r) => {
            if (r.displayName) {
              if (r.min) ruleDefaultsMin[r.displayName] = r.min;
              if (r.max) ruleDefaultsMax[r.displayName] = r.max;
            }
          });

          const updatedMin: TableRow = { ...oldMin, ...ruleDefaultsMin, ...mergedWifiMin, SN: "MIN" };
          const updatedMax: TableRow = { ...oldMax, ...ruleDefaultsMax, ...mergedWifiMax, SN: "MAX" };

          wifiConfig.metadataFields.forEach((f) => {
            if (f.name !== "SN") {
              updatedMin[f.name] = "";
              updatedMax[f.name] = "";
            }
          });

          const combinedRows = [...prevDataOnly, ...incomingWifiRows].map((row, idx) => {
            let tVal = 0;
            if (row["Time"] !== undefined && row["Time"] !== null && String(row["Time"]).trim() !== "") {
              tVal = parseTimeToMillis(row["Time"]);
            } else {
              for (const k of Object.keys(row)) {
                const lk = k.trim().toLowerCase();
                if (lk === "time" || lk === "start_time" || lk === "test_time") {
                  tVal = parseTimeToMillis(row[k]);
                  break;
                }
              }
            }
            return { row, idx, tVal };
          });
          combinedRows.sort((a, b) => {
            const aHas = a.tVal > 0;
            const bHas = b.tVal > 0;
            if (aHas && bHas && a.tVal !== b.tVal) return a.tVal - b.tVal;
            if (aHas !== bHas) return aHas ? -1 : 1;
            return a.idx - b.idx;
          });

          return [updatedMax, updatedMin, ...combinedRows.map((x) => x.row)];
        });
      }

      // 提供明確的篩選匯入回饋訊息（僅在成功匯入數據時記錄檔案指紋，避免規則未設定前誤鎖檔案）
      const importedCount = targetWifi ? incomingWifiRows.length : incomingLteRows.length;
      const sourcePrefix = options?.sourceLabel
        ? `${options.sourceLabel}${options.folderName ? `「${options.folderName}」` : ""}完成`
        : "匯入成功";
      if (importedCount > 0) {
        files.forEach((f) => {
          importedFileFingerprintsRef.current[modeKey].add(getFileFingerprint(f));
          const relPath =
            (f as any)._folderRelativePath || (f as any).webkitRelativePath || f.name;
          if (relPath) {
            importedRelativePathsRef.current[modeKey].add(relPath);
          }
        });
        setImportNoticeActionSetting(false);
        setImportNotice(
          `${sourcePrefix}：已依據規則篩選，共匯入 ${importedCount} 筆符合條件之機台數據${
            skippedFilesCount > 0 ? `（已略過 ${skippedFilesCount} 個未符合規則之檔案）` : ""
          }`
        );
        setTimeout(() => setImportNotice(""), 6000);
      } else if (files.length > 0) {
        setImportNoticeActionSetting(true);
        setImportNotice(
          `${options?.sourceLabel ? `${options.sourceLabel}：` : ""}所選 ${files.length} 個檔案皆未包含符合設定規則的測項，未匯入任何數據。請確認 Setting 中的測項規則或標題範圍。`
        );
      }
    } finally {
      workerPool.terminate();
      isImportingRef.current = false;
      setIsImporting(false);
      setImportProgress({ current: 0, total: 0, fileName: "" });
      if (fileInputRef.current) {
        fileInputRef.current.value = "";
      }
    }
    },
    [
      isWifiTab,
      wifiConfig,
      lteConfig,
      initialLteHeaders,
      initialWifiHeaders,
      isMetaHeader,
      setHeaders,
      setRows,
    ]
  );

  const handleImport = async (e: ChangeEvent<HTMLInputElement>) => {
    const files = (e.target.files ? Array.from(e.target.files) : []) as File[];
    if (files.length === 0) return;
    await importExcelFiles(files);
  };

  // 直接選擇資料夾，一次讀取該資料夾（含所有子資料夾）內全部 Excel / CSV 檔案
  const handleDirectFolderImport = async (e: ChangeEvent<HTMLInputElement>) => {
    const fileList = (e.target.files ? Array.from(e.target.files) : []) as File[];
    if (e.target) e.target.value = "";
    if (fileList.length === 0) return;

    const firstRel = (fileList[0] as any).webkitRelativePath as string | undefined;
    const folderName = (firstRel && firstRel.split("/")[0]) || "已選取資料夾";

    const excelFiles = fileList
      .filter((f) => isExcelOrCsvFilename(f.name))
      .sort((a, b) => {
        const pa = ((a as any).webkitRelativePath as string) || a.name;
        const pb = ((b as any).webkitRelativePath as string) || b.name;
        return pa.localeCompare(pb, undefined, { numeric: true });
      });

    if (excelFiles.length === 0) {
      setImportNoticeActionSetting(false);
      setImportNotice(
        `資料夾「${folderName}」內找不到任何 Excel / CSV 檔案（共掃描 ${fileList.length} 個檔案）。`
      );
      setTimeout(() => setImportNotice(""), 6000);
      return;
    }

    await importExcelFiles(excelFiles, {
      sourceLabel: "匯入資料夾",
      folderName,
    });
  };

  // 支援直接拖曳整個資料夾或多個 Excel 檔案至視窗匯入
  const handleAppDragEnter = (e: DragEvent<HTMLDivElement>) => {
    if (!e.dataTransfer?.types?.includes("Files")) return;
    e.preventDefault();
    dragCounterRef.current += 1;
    setIsDraggingFiles(true);
  };

  const handleAppDragOver = (e: DragEvent<HTMLDivElement>) => {
    if (!e.dataTransfer?.types?.includes("Files")) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = "copy";
  };

  const handleAppDragLeave = (e: DragEvent<HTMLDivElement>) => {
    if (!e.dataTransfer?.types?.includes("Files")) return;
    e.preventDefault();
    dragCounterRef.current = Math.max(0, dragCounterRef.current - 1);
    if (dragCounterRef.current === 0) {
      setIsDraggingFiles(false);
    }
  };

  const handleAppDrop = async (e: DragEvent<HTMLDivElement>) => {
    if (!e.dataTransfer) return;
    e.preventDefault();
    dragCounterRef.current = 0;
    setIsDraggingFiles(false);

    if (isImportingRef.current) return;

    const { files, folderNames, totalScanned } = await extractExcelFilesFromDataTransfer(
      e.dataTransfer
    );

    if (files.length === 0) {
      if (totalScanned > 0 || folderNames.length > 0) {
        const label = folderNames.length > 0 ? `資料夾「${folderNames.join("、")}」` : "拖曳的項目";
        setImportNoticeActionSetting(false);
        setImportNotice(`${label}內找不到任何 Excel / CSV 檔案。`);
        setTimeout(() => setImportNotice(""), 6000);
      }
      return;
    }

    await importExcelFiles(files, {
      sourceLabel: folderNames.length > 0 ? "匯入資料夾" : undefined,
      folderName: folderNames.length > 0 ? folderNames.join("、") : undefined,
    });
  };

  const handleDataFallbackFolderChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const fileList = (e.target.files ? Array.from(e.target.files) : []) as File[];
    if (e.target) e.target.value = "";
    if (fileList.length === 0) return;

    const modeKey: "lte" | "wifi" = isWifiTab ? "wifi" : "lte";
    const autoCfg = activeConfig.autoFolder || defaultAutoFolderConfig;
    const firstRel = (fileList[0] as any).webkitRelativePath as string | undefined;
    const folderName =
      (firstRel && firstRel.split("/")[0]) || autoCfg.folderPath || "已選取資料夾";

    const allExcel = fileList.filter((f) => isExcelOrCsvFilename(f.name));
    setCachedFolderFiles(modeKey, folderName, allExcel);
    await clearDirectoryHandle(modeKey);

    if (isWifiTab) {
      const updatedWifi = {
        ...wifiConfig,
        autoFolder: {
          ...defaultAutoFolderConfig,
          ...(wifiConfig.autoFolder || {}),
          enabled: true,
          folderPath: folderName,
        },
      };
      setWifiConfig(updatedWifi);
      saveWifiFullConfig(updatedWifi);
    } else {
      const updatedLte = {
        ...lteConfig,
        autoFolder: {
          ...defaultAutoFolderConfig,
          ...(lteConfig.autoFolder || {}),
          enabled: true,
          folderPath: folderName,
        },
      };
      setLteConfig(updatedLte);
      saveLteFullConfig(updatedLte);
    }

    const excelOnly = autoCfg.includeCsv === false;
    const filteredBySub = (
      autoCfg.includeSubfolders !== false
        ? allExcel
        : allExcel.filter((f) => {
            const rel = (f as any).webkitRelativePath as string | undefined;
            if (!rel) return true;
            return rel.split("/").filter(Boolean).length <= 2;
          })
    ).filter((f) => (excelOnly ? isExcelOnlyFilename(f.name) : true));

    const skipDup = autoCfg.skipDuplicates !== false;
    const known = importedFileFingerprintsRef.current[modeKey];
    const filesToImport = skipDup
      ? filteredBySub.filter((f) => !known.has(getFileFingerprint(f)))
      : filteredBySub;

    if (filesToImport.length === 0) {
      setImportNoticeActionSetting(false);
      setImportNotice(
        filteredBySub.length === 0
          ? `資料夾「${folderName}」內找不到 ${excelOnly ? "Excel (.xlsx/.xls)" : "Excel / CSV"} 檔案。`
          : `資料夾「${folderName}」內共 ${filteredBySub.length} 個檔案，已全數匯入過（無新檔案）。如需重新匯入，請點擊「清空數據」或於 Setting 取消勾選「自動略過已匯入過的相同檔案」。`
      );
      setTimeout(() => setImportNotice(""), 6000);
      return;
    }

    await importExcelFiles(filesToImport, {
      sourceLabel: "自動讀取資料夾",
      folderName,
      targetMode: modeKey,
    });
  };

  const handleAutoReadFolder = useCallback(
    async (silent = false) => {
      if (isImportingRef.current || isScanningFolderRef.current) return;

      const modeKey: "lte" | "wifi" = isWifiTab ? "wifi" : "lte";
      const autoCfg = activeConfig.autoFolder || defaultAutoFolderConfig;

      if (!autoCfg.enabled) {
        if (!silent) {
          setImportNoticeActionSetting(true);
          setImportNotice(
            "尚未在 Setting 勾選「啟用自動讀取資料夾」，請先至 Setting 勾選並選擇資料夾路徑。"
          );
        }
        return;
      }

      const skipDup = autoCfg.skipDuplicates !== false;
      const includeSubs = autoCfg.includeSubfolders !== false;
      const excelOnly = autoCfg.includeCsv === false;
      const fileTypeLabel = excelOnly ? "Excel (.xlsx/.xls)" : "Excel / CSV";
      const known = importedFileFingerprintsRef.current[modeKey];
      const knownRelPaths = importedRelativePathsRef.current[modeKey];

      const stopScanning = () => {
        isScanningFolderRef.current = false;
        setIsScanningFolder(false);
        setScanStatusText("");
      };

      const formatProgressLabel = (info: {
        phase: "listing" | "reading";
        foundFiles: number;
        loadedFiles: number;
        skippedKnown: number;
      }) => {
        if (info.phase === "listing") {
          const totalFound = info.foundFiles + info.skippedKnown;
          return totalFound > 0 ? `掃描中 (${totalFound})` : "掃描目錄中...";
        }
        return `讀取中 (${info.loadedFiles}/${info.foundFiles})`;
      };

      try {
        // 1. 優先同步取得已預載的 FileSystemDirectoryHandle（保留瀏覽器點擊手勢以觸發授權視窗）
        let handle = getCachedDirectoryHandleSync(modeKey);
        if (!handle && !isDirectoryHandlesPreloaded()) {
          handle = await loadDirectoryHandle(modeKey);
        }

        if (handle) {
          const granted = await verifyDirectoryReadPermission(handle, !silent);
          if (granted) {
            if (!silent) {
              isScanningFolderRef.current = true;
              setIsScanningFolder(true);
              setScanStatusText("掃描中...");
              setImportNoticeActionSetting(false);
              setImportNotice(
                `正在高速掃描資料夾「${autoCfg.folderPath || handle.name}」${includeSubs ? "（含子資料夾）" : ""}...`
              );
            }

            const { files: folderFiles, skippedKnown } =
              await readExcelFilesFromDirectoryHandle(handle, {
                includeSubfolders: includeSubs,
                excelOnly,
                skipRelativePaths: skipDup ? knownRelPaths : undefined,
                onProgress: (info) => {
                  if (!silent) {
                    setScanStatusText(formatProgressLabel(info));
                  }
                },
              });
            stopScanning();

            const filesToImport = skipDup
              ? folderFiles.filter((f) => !known.has(getFileFingerprint(f)))
              : folderFiles;
            const totalMatched = folderFiles.length + skippedKnown;

            if (filesToImport.length === 0) {
              if (!silent) {
                if (totalMatched === 0) {
                  setImportNoticeActionSetting(!includeSubs);
                  setImportNotice(
                    includeSubs
                      ? `資料夾「${autoCfg.folderPath || handle.name}」（含子資料夾）內找不到任何 ${fileTypeLabel} 檔案。`
                      : `資料夾「${autoCfg.folderPath || handle.name}」最上層找不到 ${fileTypeLabel} 檔案。若檔案位於子資料夾內，請至 Setting 勾選「包含子資料夾」。`
                  );
                } else {
                  setImportNoticeActionSetting(false);
                  setImportNotice(
                    `資料夾「${autoCfg.folderPath || handle.name}」目前沒有新的檔案（共 ${totalMatched} 個皆已匯入過）。如需重新匯入，請點擊「清空數據」或於 Setting 取消勾選「自動略過已匯入過的相同檔案」。`
                  );
                  setTimeout(() => setImportNotice(""), 6500);
                }
              }
              return;
            }

            await importExcelFiles(filesToImport, {
              sourceLabel: "自動讀取資料夾",
              folderName: autoCfg.folderPath || handle.name,
              targetMode: modeKey,
            });
            return;
          }

          if (silent) return;

          setImportNoticeActionSetting(true);
          setImportNotice(
            `瀏覽器尚未取得資料夾「${autoCfg.folderPath || handle.name}」的讀取權限（重新整理頁面後需重新確認授權）。請再點一次「自動讀取」並點擊「檢視檔案」，或至 Setting 重新點選「選擇資料夾」。`
          );
          return;
        }

        // 2. 嘗試讀取備援快取的資料夾檔案 (iframe 或不支援 showDirectoryPicker 環境)
        const cached = getCachedFolderFiles(modeKey, includeSubs);
        if (cached && cached.files.length > 0) {
          const cachedMatched = excelOnly
            ? cached.files.filter((f) => isExcelOnlyFilename(f.name))
            : cached.files;
          const filesToImport = skipDup
            ? cachedMatched.filter((f) => !known.has(getFileFingerprint(f)))
            : cachedMatched;

          if (filesToImport.length > 0) {
            await importExcelFiles(filesToImport, {
              sourceLabel: "自動讀取資料夾",
              folderName: autoCfg.folderPath || cached.folderName,
              targetMode: modeKey,
            });
            return;
          }
          if (silent) return;
          setImportNoticeActionSetting(false);
          setImportNotice(
            `資料夾「${autoCfg.folderPath || cached.folderName}」目前沒有新的檔案（共 ${cachedMatched.length} 個皆已匯入過）。如需重新匯入，請點擊「清空數據」或於 Setting 取消勾選「自動略過已匯入過的相同檔案」。`
          );
          setTimeout(() => setImportNotice(""), 6500);
          return;
        }

        if (silent) return;

        // 3. 尚未綁定瀏覽器資料夾（例如僅手動輸入路徑文字、或剛匯入 Setting JSON）：立即開啟資料夾選擇視窗完成授權與匯入
        const pickRes = await tryPickDirectoryHandle(modeKey);
        if (pickRes.status === "handle") {
          if (isWifiTab) {
            const updatedWifi = {
              ...wifiConfig,
              autoFolder: {
                ...autoCfg,
                enabled: true,
                folderPath: pickRes.folderName,
              },
            };
            setWifiConfig(updatedWifi);
            saveWifiFullConfig(updatedWifi);
          } else {
            const updatedLte = {
              ...lteConfig,
              autoFolder: {
                ...autoCfg,
                enabled: true,
                folderPath: pickRes.folderName,
              },
            };
            setLteConfig(updatedLte);
            saveLteFullConfig(updatedLte);
          }

          isScanningFolderRef.current = true;
          setIsScanningFolder(true);
          setScanStatusText("掃描中...");
          setImportNoticeActionSetting(false);
          setImportNotice(
            `已綁定資料夾「${pickRes.folderName}」，正在高速掃描檔案${includeSubs ? "（含子資料夾）" : ""}...`
          );

          const { files: folderFiles, skippedKnown } =
            await readExcelFilesFromDirectoryHandle(pickRes.handle, {
              includeSubfolders: includeSubs,
              excelOnly,
              skipRelativePaths: skipDup ? knownRelPaths : undefined,
              onProgress: (info) => {
                setScanStatusText(formatProgressLabel(info));
              },
            });
          stopScanning();

          const filesToImport = skipDup
            ? folderFiles.filter((f) => !known.has(getFileFingerprint(f)))
            : folderFiles;
          const totalMatched = folderFiles.length + skippedKnown;

          if (filesToImport.length === 0) {
            setImportNoticeActionSetting(!includeSubs && totalMatched === 0);
            setImportNotice(
              totalMatched === 0
                ? `已綁定資料夾「${pickRes.folderName}」，但資料夾內找不到 ${fileTypeLabel} 檔案${!includeSubs ? "（若檔案在子資料夾中，請至 Setting 勾選「包含子資料夾」）" : ""}。`
                : `已綁定資料夾「${pickRes.folderName}」，共 ${totalMatched} 個檔案皆已匯入過（無新檔案）。`
            );
            return;
          }

          await importExcelFiles(filesToImport, {
            sourceLabel: "自動讀取資料夾",
            folderName: pickRes.folderName,
            targetMode: modeKey,
          });
        } else if (pickRes.status === "use_fallback") {
          setImportNoticeActionSetting(true);
          setImportNotice(
            "瀏覽器尚未綁定此資料夾的存取授權，請於彈出視窗選取資料夾，或使用「匯入資料夾」按鈕 / 前往 Setting 點擊「選擇資料夾」。"
          );
          folderFallbackInputRef.current?.click();
        }
      } catch (err: any) {
        stopScanning();
        console.error("Auto read folder failed:", err);
        if (!silent) {
          const errName = err?.name || "";
          const reason =
            errName === "NotFoundError"
              ? "原綁定的資料夾已移動、重新命名或網路磁碟已斷線"
              : errName === "NotAllowedError" || errName === "SecurityError"
              ? "瀏覽器拒絕資料夾存取權限"
              : err?.message || "讀取資料夾時發生錯誤";
          setImportNoticeActionSetting(true);
          setImportNotice(
            `自動讀取資料夾失敗：${reason}。請前往 Setting 重新點擊「選擇資料夾」綁定路徑。`
          );
        }
      } finally {
        stopScanning();
      }
    },
    [isWifiTab, activeConfig, wifiConfig, lteConfig, importExcelFiles]
  );

  // 若在 Setting 有設定定時自動掃描秒數，於背景定時檢查資料夾新檔
  useEffect(() => {
    const autoCfg = activeConfig.autoFolder;
    const pollSec = autoCfg?.enabled ? Number(autoCfg.autoPollSeconds || 0) : 0;
    if (!pollSec || pollSec <= 0) return;

    const timer = window.setInterval(() => {
      handleAutoReadFolder(true);
    }, pollSec * 1000);

    return () => window.clearInterval(timer);
  }, [
    activeConfig.autoFolder?.enabled,
    activeConfig.autoFolder?.autoPollSeconds,
    activeConfig.autoFolder?.includeSubfolders,
    activeConfig.autoFolder?.includeCsv,
    activeConfig.autoFolder?.excelOnly,
    activeConfig.autoFolder?.skipDuplicates,
    handleAutoReadFolder,
  ]);

  const tableHeaderRowRef = useRef<HTMLTableRowElement>(null);
  const [frozenLeftOffsets, setFrozenLeftOffsets] = useState<number[]>([]);

  const measureFrozenOffsets = useCallback(() => {
    const tr = tableHeaderRowRef.current;
    if (!tr || frozenEndIdx < 0) {
      setFrozenLeftOffsets((prev) => (prev.length === 0 ? prev : []));
      return;
    }
    const cells = tr.children;
    if (cells.length < frozenEndIdx + 2) return;
    if (tr.offsetParent === null || cells[0].getBoundingClientRect().width === 0) {
      return;
    }

    const nextOffsets: number[] = [];
    let accLeft = cells[0].getBoundingClientRect().width;
    for (let i = 0; i <= frozenEndIdx; i++) {
      nextOffsets.push(Math.round(accLeft * 100) / 100);
      accLeft += cells[i + 1].getBoundingClientRect().width;
    }

    setFrozenLeftOffsets((prev) => {
      if (
        prev.length === nextOffsets.length &&
        prev.every((v, idx) => Math.abs(v - nextOffsets[idx]) < 0.25)
      ) {
        return prev;
      }
      return nextOffsets;
    });
  }, [frozenEndIdx]);

  useLayoutEffect(() => {
    measureFrozenOffsets();
    const tr = tableHeaderRowRef.current;
    if (!tr || frozenEndIdx < 0 || typeof ResizeObserver === "undefined") return;

    const ro = new ResizeObserver(() => {
      measureFrozenOffsets();
    });
    ro.observe(tr);
    const limit = Math.min(tr.children.length, frozenEndIdx + 2);
    for (let i = 0; i < limit; i++) {
      ro.observe(tr.children[i]);
    }
    return () => ro.disconnect();
  }, [
    measureFrozenOffsets,
    visibleHeaders,
    effectiveTab,
    activeTab,
    tablePage,
    tablePageSize,
    dataOnly.length,
  ]);

  const currentRulesForRender = isWifiTab ? wifiConfig.itemRules : lteConfig.itemRules;

  const renderRow = (row: TableRow, index: number, dataIndex: number = -1) => {
    const isSeparator = row["SN"] === "SPEC & ROWDATA";
    const isStat = IGNORED_KEYS.includes(row["SN"] ?? "") && !isSeparator;
    const isLimitRow = row["SN"] === "MIN" || row["SN"] === "MAX";
    const isData = !isSeparator && !isStat && !isLimitRow && row["SN"];

    const rowNum = isData && dataIndex >= 0 ? dataIndex + 1 : "";

    let noCellStyle =
      "w-12 min-w-[48px] max-w-[48px] text-center text-xs font-semibold text-gray-600 bg-white group-hover:bg-blue-50 sticky left-0 z-10 border-r border-gray-300 shadow-[inset_-1px_0_0_0_#d1d5db]";
    if (isSeparator) {
      noCellStyle =
        "w-12 min-w-[48px] max-w-[48px] text-center font-bold bg-gray-300 sticky left-0 z-10 border-r border-gray-300 shadow-[inset_-1px_0_0_0_#d1d5db]";
    } else if (isStat) {
      noCellStyle =
        "w-12 min-w-[48px] max-w-[48px] text-center text-xs font-medium text-gray-400 bg-gray-50 group-hover:bg-blue-50 sticky left-0 z-10 border-r border-gray-300 shadow-[inset_-1px_0_0_0_#d1d5db]";
    } else if (isLimitRow) {
      noCellStyle =
        "w-12 min-w-[48px] max-w-[48px] text-center text-xs font-bold text-gray-500 bg-gray-100 group-hover:bg-blue-50 sticky left-0 z-10 border-r border-gray-300 shadow-[inset_-1px_0_0_0_#d1d5db]";
    }

    return (
      <tr
        key={index}
        className={`group border-b border-gray-300 transition-colors ${
          isSeparator ? "bg-gray-300" : "bg-white hover:bg-blue-50"
        }`}
      >
        {/* SN 欄左邊的列數數字欄位 */}
        <td
          className={`px-2 py-1 whitespace-nowrap h-7 cursor-cell select-none ${noCellStyle}`}
          title={isData ? `第 ${rowNum} 筆資料` : undefined}
        >
          {rowNum}
        </td>

        {visibleHeaders.map((header, colIndex) => {
          const isSn = header === "SN";
          const isTimeCol = header.trim().toLowerCase() === "time";
          const isMeta = isMetaHeader(header) && !isSn;
          const isFrozen = colIndex <= frozenEndIdx;
          const isLastFrozen = colIndex === frozenEndIdx;
          const frozenLeft = isFrozen ? frozenLeftOffsets[colIndex] : undefined;
          const frozenShadow = isLastFrozen
            ? "shadow-[inset_-1px_0_0_0_#9ca3af,2px_0_4px_-1px_rgba(0,0,0,0.15)]"
            : "shadow-[inset_-1px_0_0_0_#d1d5db]";
          const stickyClass = isFrozen ? `sticky z-10 ${frozenShadow}` : "";

          let cellStyle = isFrozen
            ? `text-center text-gray-800 bg-white group-hover:bg-blue-50 ${stickyClass}`
            : "text-center text-gray-800";
          if (isSeparator) {
            if (isSn) {
              cellStyle = `text-left text-gray-800 font-bold bg-gray-300 ${stickyClass}`;
            } else if (isTimeCol && isFrozen) {
              cellStyle = `w-[172px] min-w-[172px] max-w-[172px] overflow-hidden text-ellipsis text-center text-gray-800 font-bold bg-gray-300 ${stickyClass}`;
            } else if (isFrozen) {
              cellStyle = `text-center text-gray-800 font-bold bg-gray-300 ${stickyClass}`;
            } else {
              cellStyle = "text-left text-gray-800 font-bold bg-gray-300";
            }
          } else if (isSn) {
            let snBg = "bg-white group-hover:bg-blue-50";
            let snText = "text-gray-900 font-medium";
            if (isStat) {
              snBg = "bg-gray-50 group-hover:bg-blue-50";
              snText = "text-gray-800 font-semibold";
            } else if (isLimitRow) {
              snBg = "bg-gray-100 group-hover:bg-blue-50";
              snText = "text-gray-900 font-bold";
            } else if (!row[header]) {
              snBg = "bg-white group-hover:bg-blue-50";
              snText = "text-gray-400";
            }
            cellStyle = `text-left ${snText} ${snBg} ${stickyClass}`;
          } else if (isTimeCol && isFrozen) {
            let timeBg = "bg-gray-50 group-hover:bg-blue-50";
            if (isLimitRow) timeBg = "bg-gray-100 group-hover:bg-blue-50";
            cellStyle = `w-[172px] min-w-[172px] max-w-[172px] overflow-hidden text-ellipsis text-center text-gray-700 font-mono text-xs ${timeBg} ${stickyClass}`;
          } else if (isMeta) {
            if (isFrozen) {
              const metaBg = isLimitRow
                ? "bg-gray-100 group-hover:bg-blue-50"
                : "bg-gray-50 group-hover:bg-blue-50";
              cellStyle = `text-center text-gray-700 font-mono text-xs ${metaBg} ${stickyClass}`;
            } else {
              cellStyle = "text-center text-gray-700 font-mono text-xs bg-gray-50/40";
            }
          } else if (isStat) {
            cellStyle = `text-right text-gray-800 bg-white group-hover:bg-blue-50 ${stickyClass}`;
          } else if (isLimitRow) {
            cellStyle = `text-right text-gray-800 bg-white group-hover:bg-blue-50 ${stickyClass}`;
          }

          let isError = false;
          let isWarning = false;
          const isResultCol = header.trim().toLowerCase() === "result";
          const cellValue = isData
            ? isMeta
              ? isResultCol
                ? getRowResult(row) || row[header] || ""
                : row[header] || ""
              : getRowValue(row, header, currentRulesForRender)
            : isMeta
            ? ""
            : row[header] || getRowValue(row, header, currentRulesForRender);

          let isPassBadge = false;
          if (isData && isResultCol && cellValue) {
            const resUpper = String(cellValue).trim().toUpperCase();
            if (resUpper.includes("SCOF") || resUpper.includes("COF")) {
              isWarning = true;
            } else if (resUpper.includes("FAIL") || resUpper === "NG" || resUpper === "NA" || resUpper === "N/A") {
              isError = true;
            } else if (resUpper.includes("PASS") || resUpper === "OK") {
              isPassBadge = true;
            }
          } else if (
            isData &&
            !isSn &&
            !isMeta &&
            cellValue !== undefined &&
            cellValue !== ""
          ) {
            const strValue = String(cellValue).trim();
            const upperValue = strValue.toUpperCase();
            if (upperValue === "FAIL" || upperValue === "NG" || upperValue === "NA" || upperValue === "N/A") {
              isError = true;
            } else {
              const numValue = parseFloat(strValue);
              if (!isNaN(numValue)) {
                const limits = minMaxLimitsMap.get(header);
                if (limits) {
                  if (!isNaN(limits.minNum) && numValue < limits.minNum) {
                    if (limits.minNum - numValue <= 1 + 1e-9) isWarning = true;
                    else isError = true;
                  }
                  if (!isNaN(limits.maxNum) && numValue > limits.maxNum) {
                    if (numValue - limits.maxNum <= 1 + 1e-9) isWarning = true;
                    else isError = true;
                  }
                }
              }
            }
          }

          const isNoData =
            Boolean(isData) &&
            !isSn &&
            !isMeta &&
            (cellValue === undefined || cellValue === null || String(cellValue).trim() === "");

          return (
            <td
              key={colIndex}
              style={
                isFrozen && frozenLeft !== undefined
                  ? { left: `${frozenLeft}px` }
                  : undefined
              }
              className={`px-3 py-1 border-r border-gray-300 whitespace-nowrap text-sm h-7 cursor-cell ${
                isNoData
                  ? `text-center text-gray-400 italic ${isFrozen ? `bg-white group-hover:bg-blue-50 ${stickyClass}` : ""}`
                  : cellStyle
              } ${
                isError
                  ? "text-red-600! font-bold bg-red-50!"
                  : isWarning
                  ? "text-orange-600! font-bold bg-orange-100!"
                  : isPassBadge
                  ? isFrozen
                    ? "text-emerald-700! font-bold bg-emerald-50!"
                    : "text-emerald-700! font-bold bg-emerald-50/70!"
                  : ""
              }`}
            >
              {isSeparator && !isSn ? "" : isNoData ? "No Data" : cellValue || ""}
            </td>
          );
        })}
      </tr>
    );
  };

  const handleOpenImportFile = useCallback(() => {
    fileInputRef.current?.click();
  }, []);

  const handleOpenImportFolder = useCallback(() => {
    directFolderInputRef.current?.click();
  }, []);

  const handleIsRowPassingForCpk = useCallback(
    (row: TableRow) => isRowPassing(row, getHeadersForTab(effectiveTab)),
    [isRowPassing, getHeadersForTab, effectiveTab]
  );

  const sharedDateRangeFilter = useMemo(
    () => (
      <DateRangeFilter
        startDate={currentStartDate}
        endDate={currentEndDate}
        onStartDateChange={(s) => {
          setLteStartDate(s);
          setWifiStartDate(s);
        }}
        onEndDateChange={(e) => {
          setLteEndDate(e);
          setWifiEndDate(e);
        }}
        onRangeChange={(s, e) => {
          setLteStartDate(s);
          setWifiStartDate(s);
          setLteEndDate(e);
          setWifiEndDate(e);
        }}
        onClear={() => {
          setLteStartDate("");
          setWifiStartDate("");
          setLteEndDate("");
          setWifiEndDate("");
        }}
        availableDates={availableDates}
        dateCounts={dateCounts}
        totalCount={totalDutCount}
        filteredCount={dataOnly.length}
      />
    ),
    [
      currentStartDate,
      currentEndDate,
      availableDates,
      dateCounts,
      totalDutCount,
      dataOnly.length,
    ]
  );

  return (
    <div
      className="h-screen bg-gray-100 flex flex-col font-sans overflow-hidden relative"
      onDragEnter={handleAppDragEnter}
      onDragOver={handleAppDragOver}
      onDragLeave={handleAppDragLeave}
      onDrop={handleAppDrop}
    >
      {isDraggingFiles && (
        <div className="fixed inset-0 z-50 bg-blue-900/40 backdrop-blur-[2px] flex items-center justify-center pointer-events-none p-6">
          <div className="bg-white border-2 border-dashed border-blue-500 rounded-2xl shadow-2xl px-10 py-8 flex flex-col items-center gap-3 text-center">
            <div className="w-14 h-14 rounded-full bg-blue-50 text-blue-600 flex items-center justify-center">
              <FolderUp size={30} />
            </div>
            <div className="text-lg font-bold text-gray-900">
              放開即可直接匯入資料夾或 Excel 檔案
            </div>
            <div className="text-xs text-gray-500">
              會自動讀取資料夾內所有 Excel / CSV 檔案（含子資料夾）並依設定規則篩選匯入
            </div>
          </div>
        </div>
      )}
      {/* Header and Toolbar */}
      <div className="bg-white border-b border-gray-300 px-4 py-3 flex flex-col sm:flex-row items-center justify-between gap-4 shadow-sm z-20">
        <div className="flex items-center gap-3">
          <div className="bg-green-600 p-1.5 rounded text-white">
            <FileSpreadsheet size={20} />
          </div>
          <div>
            <h1 className="text-lg font-bold text-gray-800 leading-tight">RF Test Results Table</h1>
            <p className="text-gray-500 text-xs">Spreadsheet View</p>
          </div>
        </div>

        {/* Tabs: <PREFIX> DATA, <PREFIX> CHART, <PREFIX> CPK, <PREFIX> Compare, <PREFIX> Plot, <PREFIX> Golden, Setting */}
        <div className="flex bg-gray-100 p-1 rounded-md border border-gray-200 overflow-x-auto min-w-0">
          {mainTabs.map((tab) => {
            const isSetting = tab === "Setting" || tab.endsWith("Setting");
            const isChartOrCpk = tab.endsWith("CHART") || tab.endsWith("CPK");
            const isCompare = tab.endsWith("Compare") || tab === "Compare";
            const isGrr = tab.endsWith("Plot") || tab === "Plot" || tab.endsWith("GRR") || tab === "GRR";
            const isGolden = tab.endsWith("Golden") || tab === "Golden";
            const isSelected =
              activeTab === tab ||
              (isSetting && (activeTab === "Setting" || activeTab === "LTE Setting" || activeTab.endsWith("Setting"))) ||
              (isCompare && (activeTab.endsWith("Compare") || activeTab === "Compare")) ||
              (isGrr && (activeTab.endsWith("Plot") || activeTab === "Plot" || activeTab.endsWith("GRR") || activeTab === "GRR")) ||
              (isGolden && (activeTab.endsWith("Golden") || activeTab === "Golden"));

            return (
              <button
                key={tab}
                onClick={() => startTabTransition(() => setActiveTab(tab))}
                className={`px-3.5 py-1.5 text-sm font-semibold rounded-md transition-colors whitespace-nowrap flex-shrink-0 flex items-center gap-1.5 cursor-pointer ${
                  isSelected
                    ? "bg-white text-blue-600 shadow-sm border border-gray-200"
                    : "text-gray-600 hover:text-gray-900 hover:bg-gray-200"
                }`}
              >
                {isSetting && <Settings size={15} />}
                {isChartOrCpk && <BarChart3 size={15} />}
                {isCompare && <GitCompare size={15} />}
                {isGrr && <TrendingUp size={15} />}
                {isGolden && <Crown size={15} className="text-amber-500" />}
                {tab}
              </button>
            );
          })}
        </div>

        {/* Actions */}
        <div className="flex items-center gap-2">
          {activeTab !== "Setting" && activeTab !== "LTE Setting" && !activeTab.endsWith("Setting") && (
            <>
              <input
                type="file"
                multiple
                accept=".xlsx, .xls, .csv"
                className="hidden"
                ref={fileInputRef}
                onChange={handleImport}
              />
              <input
                type="file"
                multiple
                {...({ webkitdirectory: "", directory: "" } as any)}
                className="hidden"
                ref={directFolderInputRef}
                onChange={handleDirectFolderImport}
              />
              <input
                type="file"
                multiple
                {...({ webkitdirectory: "", directory: "" } as any)}
                className="hidden"
                ref={folderFallbackInputRef}
                onChange={handleDataFallbackFolderChange}
              />
              <div className="inline-flex items-stretch rounded shadow-xs overflow-hidden border border-gray-300 bg-white">
                <button
                  onClick={() => fileInputRef.current?.click()}
                  disabled={isImporting}
                  className={`flex items-center gap-2 px-3.5 py-1.5 text-sm font-medium transition-all ${
                    isImporting
                      ? "bg-blue-50 text-blue-700 cursor-wait"
                      : "text-gray-700 bg-white hover:bg-gray-50 cursor-pointer"
                  }`}
                  title={
                    isImporting
                      ? `正在快速解析檔案 (${importProgress.current}/${importProgress.total})：${importProgress.fileName}`
                      : "選取單一或多個 Excel / CSV 檔案，先依據設定規則篩選，符合才匯入"
                  }
                >
                  {isImporting ? (
                    <>
                      <Loader2 size={16} className="animate-spin text-blue-600" />
                      <span>
                        解析中 ({importProgress.current}/{importProgress.total})
                      </span>
                    </>
                  ) : (
                    <>
                      <Upload size={16} />
                      <span>Import Excel</span>
                      <span className="text-[11px] px-1.5 py-0.5 rounded bg-blue-100 text-blue-700 font-medium">
                        依規則篩選
                      </span>
                    </>
                  )}
                </button>
                <button
                  type="button"
                  onClick={() => directFolderInputRef.current?.click()}
                  disabled={isImporting}
                  className={`flex items-center gap-1.5 px-3 py-1.5 text-sm font-semibold border-l border-gray-300 transition-all ${
                    isImporting
                      ? "bg-gray-100 text-gray-400 cursor-wait"
                      : "bg-blue-50/70 text-blue-700 hover:bg-blue-100 cursor-pointer"
                  }`}
                  title="直接選取整個資料夾，自動讀取裡面所有 Excel / CSV 檔案（含子資料夾）"
                >
                  <FolderUp size={15} className="text-blue-600" />
                  <span>匯入資料夾</span>
                </button>
                <button
                  type="button"
                  onClick={() => handleAutoReadFolder(false)}
                  disabled={isImporting || isScanningFolder}
                  className={`flex items-center gap-1.5 px-3 py-1.5 text-sm font-semibold border-l border-gray-300 transition-all ${
                    isImporting || isScanningFolder
                      ? "bg-gray-100 text-gray-500 cursor-wait"
                      : activeConfig.autoFolder?.enabled
                      ? "bg-teal-50 text-teal-800 hover:bg-teal-100 cursor-pointer"
                      : "bg-gray-50 text-gray-600 hover:bg-gray-100 cursor-pointer"
                  }`}
                  title={
                    activeConfig.autoFolder?.enabled
                      ? `自動讀取資料夾：${activeConfig.autoFolder.folderPath || "尚未選取資料夾，點擊將引導選取"}`
                      : "自動讀取資料夾（請先於 Setting 勾選啟用並選擇資料夾路徑）"
                  }
                >
                  {isScanningFolder ? (
                    <>
                      <Loader2 size={15} className="animate-spin text-teal-600" />
                      <span>{scanStatusText || "掃描中..."}</span>
                    </>
                  ) : (
                    <>
                      <FolderSync
                        size={15}
                        className={
                          activeConfig.autoFolder?.enabled ? "text-teal-600" : "text-gray-400"
                        }
                      />
                      <span>自動讀取</span>
                      {activeConfig.autoFolder?.enabled && (
                        <span
                          className="w-2 h-2 rounded-full bg-emerald-500 shrink-0"
                          title="已於 Setting 啟用自動讀取資料夾"
                        />
                      )}
                    </>
                  )}
                </button>
              </div>
              <div className="relative inline-flex" ref={exportMenuRef}>
                <div
                  className={`inline-flex items-stretch rounded border shadow-xs overflow-hidden ${
                    selectedExportType === "fa"
                      ? "bg-indigo-600 border-indigo-700"
                      : "bg-green-600 border-green-700"
                  }`}
                >
                  <button
                    type="button"
                    onClick={() => {
                      if (selectedExportType === "fa") {
                        handleFaExport();
                      } else {
                        handleExport();
                      }
                    }}
                    className={`flex items-center gap-2 px-3.5 py-1.5 text-sm font-medium text-white transition-colors cursor-pointer ${
                      selectedExportType === "fa"
                        ? "hover:bg-indigo-700"
                        : "hover:bg-green-700"
                    }`}
                    title={
                      selectedExportType === "fa"
                        ? "匯出含 Current / Justification / Failure position / Failure mode / FA Result / CA / Status / DRI / Bugnizer / Close date 欄位與紅字異常標示之 FA 格式 Excel"
                        : "匯出標準測試數據 Excel 報表"
                    }
                  >
                    <Download size={16} />
                    <span>{selectedExportType === "fa" ? "FA Export Excel" : "Export Excel"}</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setExportMenuOpen((prev) => !prev)}
                    aria-haspopup="menu"
                    aria-expanded={exportMenuOpen}
                    className={`flex items-center justify-center px-2 py-1.5 text-white border-l transition-colors cursor-pointer ${
                      selectedExportType === "fa"
                        ? "border-indigo-500 hover:bg-indigo-700"
                        : "border-green-500 hover:bg-green-700"
                    }`}
                    title="選擇匯出檔案格式 (Export Excel / FA Export Excel)"
                  >
                    <ChevronDown
                      size={15}
                      className={`transition-transform duration-150 ${
                        exportMenuOpen ? "rotate-180" : ""
                      }`}
                    />
                  </button>
                </div>

                {exportMenuOpen && (
                  <div
                    role="menu"
                    className="absolute right-0 top-full mt-1.5 w-60 bg-white border border-gray-200 rounded-md shadow-lg py-1 z-50"
                  >
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setSelectedExportType("standard");
                        setExportMenuOpen(false);
                        handleExport();
                      }}
                      className={`w-full px-3 py-2 text-left flex items-start gap-2.5 hover:bg-green-50 transition-colors cursor-pointer ${
                        selectedExportType === "standard" ? "bg-green-50/70" : ""
                      }`}
                    >
                      <span className="mt-0.5 w-4 flex justify-center shrink-0">
                        {selectedExportType === "standard" ? (
                          <Check size={14} className="text-green-600" />
                        ) : (
                          <Download size={13} className="text-gray-400" />
                        )}
                      </span>
                      <div className="flex flex-col">
                        <span className="text-xs font-bold text-gray-800 flex items-center gap-1.5">
                          Export Excel
                          <span className="text-[10px] font-semibold px-1.5 py-0.2 rounded bg-green-100 text-green-700">
                            預設
                          </span>
                        </span>
                        <span className="text-[11px] text-gray-500">
                          標準測試數據總表格式 (.xlsx)
                        </span>
                      </div>
                    </button>

                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setSelectedExportType("fa");
                        setExportMenuOpen(false);
                        handleFaExport();
                      }}
                      className={`w-full px-3 py-2 text-left flex items-start gap-2.5 hover:bg-indigo-50 transition-colors cursor-pointer border-t border-gray-100 ${
                        selectedExportType === "fa" ? "bg-indigo-50/70" : ""
                      }`}
                    >
                      <span className="mt-0.5 w-4 flex justify-center shrink-0">
                        {selectedExportType === "fa" ? (
                          <Check size={14} className="text-indigo-600" />
                        ) : (
                          <Download size={13} className="text-gray-400" />
                        )}
                      </span>
                      <div className="flex flex-col">
                        <span className="text-xs font-bold text-gray-800">
                          FA Export Excel
                        </span>
                        <span className="text-[11px] text-gray-500">
                          含 FA 欄位與紅字異常標示 (.xlsx)
                        </span>
                      </div>
                    </button>
                  </div>
                )}
              </div>
              <button
                onClick={handleClearData}
                className="flex items-center gap-1.5 px-3 py-1.5 text-sm font-medium text-red-700 bg-white border border-red-300 rounded hover:bg-red-50 transition-colors shadow-xs cursor-pointer"
                title="清空目前分頁的所有機台測試數據"
              >
                <Trash2 size={16} />
                清空數據
              </button>
            </>
          )}
        </div>
      </div>

      {/* Main Content Area */}
      <div className="flex-1 p-2 sm:p-4 overflow-hidden flex flex-col min-h-0">
        {importNotice && (
          <div className="mb-2 px-3.5 py-2 bg-blue-50 border border-blue-200 text-blue-900 rounded-md text-xs sm:text-sm flex items-center justify-between shadow-xs flex-shrink-0">
            <div className="flex items-center gap-2 flex-wrap">
              <CheckCircle2 size={16} className="text-blue-600 flex-shrink-0" />
              <span className="font-medium">{importNotice}</span>
              {importNoticeActionSetting && (
                <button
                  type="button"
                  onClick={() => {
                    setImportNotice("");
                    setImportNoticeActionSetting(false);
                    startTabTransition(() => setActiveTab("Setting"));
                  }}
                  className="px-2.5 py-0.5 text-xs font-bold bg-blue-600 text-white rounded hover:bg-blue-700 transition-colors cursor-pointer"
                >
                  前往 Setting 設定
                </button>
              )}
            </div>
            <button
              onClick={() => {
                setImportNotice("");
                setImportNoticeActionSetting(false);
              }}
              className="text-blue-500 hover:text-blue-800 ml-4 font-bold text-base cursor-pointer leading-none"
              title="關閉提示"
            >
              ×
            </button>
          </div>
        )}
        <div className="flex-1 max-w-full mx-auto bg-white shadow-sm border border-gray-300 overflow-hidden flex flex-col w-full min-h-0">
          {(() => {
            const isSettingTab =
              activeTab === "Setting" || activeTab === "LTE Setting" || activeTab.endsWith("Setting");
            const isChartTab =
              !isSettingTab && activeTab.endsWith("CHART") && activeConfig.enabledTabs?.chart === true;
            const isCpkTab =
              !isSettingTab && activeTab.endsWith("CPK") && activeConfig.enabledTabs?.cpk === true;
            const isCompareTab =
              !isSettingTab &&
              (activeTab.endsWith("Compare") || activeTab === "Compare") &&
              activeConfig.enabledTabs?.compare === true;
            const isGrrTab =
              !isSettingTab &&
              (activeTab.endsWith("Plot") || activeTab === "Plot" || activeTab.endsWith("GRR") || activeTab === "GRR") &&
              activeConfig.enabledTabs?.grr === true;
            const isGoldenTab =
              !isSettingTab &&
              (activeTab.endsWith("Golden") || activeTab === "Golden") &&
              activeConfig.enabledTabs?.golden === true;
            const isDataTab =
              !isSettingTab && !isChartTab && !isCpkTab && !isCompareTab && !isGrrTab && !isGoldenTab;

            return (
              <>
                {/* Setting View (mounted only when active) */}
                {isSettingTab && (
                  <div className="flex-1 flex flex-col min-h-0 h-full">
                    {isWifiTab ? (
                      <WifiSettingView
                        config={wifiConfig}
                        onConfigChange={(newCfg) => {
                          setWifiConfig(newCfg);
                          saveWifiFullConfig(newCfg);
                        }}
                        onApplyAndReturnToData={() => setActiveTab(`${modePrefix || "WIFI"} DATA`)}
                        modePrefix={modePrefix}
                        onModePrefixChange={handleModePrefixChange}
                      />
                    ) : (
                      <LteSettingView
                        config={lteConfig}
                        onConfigChange={(newCfg) => {
                          setLteConfig(newCfg);
                          saveLteFullConfig(newCfg);
                        }}
                        onApplyAndReturnToData={() => setActiveTab(`${modePrefix || "LTE"} DATA`)}
                        modePrefix={modePrefix}
                        onModePrefixChange={handleModePrefixChange}
                      />
                    )}
                  </div>
                )}

                {/* CHART View (lazily mounted, kept alive when hidden, auto-refreshes if DATA changes) */}
                <KeepAliveTab active={isChartTab} enabled={activeConfig.enabledTabs?.chart === true}>
                  <MemoChartView
                    title={`${modePrefix || "LTE"} CHART`}
                    categories={isWifiTab ? wifiCpkCategories : lteCpkCategories}
                    rows={dataOnly}
                    minRow={minRow}
                    maxRow={maxRow}
                    getHeadersForTab={getHeadersForTab}
                    isMetaHeader={isMetaHeader}
                    onImportClick={handleOpenImportFile}
                    onImportFolderClick={handleOpenImportFolder}
                    itemRules={activeItemRules}
                    dateRangeFilterNode={sharedDateRangeFilter}
                  />
                </KeepAliveTab>

                {/* CPK View (lazily mounted, kept alive when hidden, auto-refreshes if DATA changes) */}
                <KeepAliveTab active={isCpkTab} enabled={activeConfig.enabledTabs?.cpk === true}>
                  <MemoCpkView
                    title={`${modePrefix || "LTE"} CPK`}
                    categories={isWifiTab ? wifiCpkCategories : lteCpkCategories}
                    rows={dataOnly}
                    yieldRows={
                      passFailStatusFilter === "WITHIN_2" || passFailStatusFilter === "WITHIN_3"
                        ? withinLimitBaseRows
                        : filteredBaseRows
                    }
                    stationLabel={
                      isWifiTab
                        ? "WIFI"
                        : modePrefix && modePrefix.trim().toUpperCase() !== "LTE"
                        ? modePrefix.trim()
                        : "CELL"
                    }
                    isRowPassing={handleIsRowPassingForCpk}
                    minRow={minRow}
                    maxRow={maxRow}
                    getHeadersForTab={getHeadersForTab}
                    isMetaHeader={isMetaHeader}
                    onImportClick={handleOpenImportFile}
                    onImportFolderClick={handleOpenImportFolder}
                    itemRules={activeItemRules}
                    selectedGoldenSns={selectedGoldenSns}
                    onToggleGoldenSn={handleToggleGoldenSn}
                    dateRangeFilterNode={sharedDateRangeFilter}
                  />
                </KeepAliveTab>

                {/* Compare View (lazily mounted, kept alive when hidden, auto-refreshes if DATA changes) */}
                <KeepAliveTab active={isCompareTab} enabled={activeConfig.enabledTabs?.compare === true}>
                  <MemoCompareView
                    title={`${modePrefix || "LTE"} Compare`}
                    categories={isWifiTab ? wifiCpkCategories : lteCpkCategories}
                    headers={isWifiTab ? wifiHeaders : headers}
                    rows={dataOnly}
                    minRow={minRow}
                    maxRow={maxRow}
                    getHeadersForTab={getHeadersForTab}
                    isMetaHeader={isMetaHeader}
                    onImportClick={handleOpenImportFile}
                    onLoadDemoData={undefined}
                    itemRules={activeItemRules}
                    modePrefix={modePrefix || (isWifiTab ? "WIFI" : "LTE")}
                    isWifiTab={isWifiTab}
                    dateRangeFilterNode={sharedDateRangeFilter}
                  />
                </KeepAliveTab>

                {/* Plot View (lazily mounted, kept alive when hidden, auto-refreshes if DATA changes) */}
                <KeepAliveTab active={isGrrTab} enabled={activeConfig.enabledTabs?.grr === true}>
                  <MemoGrrView
                    title={`${modePrefix || "LTE"} Plot`}
                    categories={isWifiTab ? wifiCpkCategories : lteCpkCategories}
                    rows={dataOnly}
                    minRow={minRow}
                    maxRow={maxRow}
                    getHeadersForTab={getHeadersForTab}
                    isMetaHeader={isMetaHeader}
                    onImportClick={handleOpenImportFile}
                    onImportFolderClick={handleOpenImportFolder}
                    itemRules={activeItemRules}
                    modePrefix={modePrefix || (isWifiTab ? "WIFI" : "LTE")}
                    isWifiTab={isWifiTab}
                    sortByFreq={sortByFreq}
                    dateRangeFilterNode={sharedDateRangeFilter}
                  />
                </KeepAliveTab>

                {/* Golden View (lazily mounted, kept alive when hidden, auto-refreshes if DATA changes) */}
                <KeepAliveTab active={isGoldenTab} enabled={activeConfig.enabledTabs?.golden === true}>
                  <MemoGoldenView
                    title={`${modePrefix || "LTE"} Golden 推薦分析`}
                    categories={isWifiTab ? wifiCpkCategories : lteCpkCategories}
                    headers={isWifiTab ? wifiHeaders : headers}
                    rows={dataOnly}
                    minRow={minRow}
                    maxRow={maxRow}
                    getHeadersForTab={getHeadersForTab}
                    isMetaHeader={isMetaHeader}
                    onImportClick={handleOpenImportFile}
                    onImportFolderClick={handleOpenImportFolder}
                    itemRules={activeItemRules}
                    modePrefix={modePrefix || (isWifiTab ? "WIFI" : "LTE")}
                    isWifiTab={isWifiTab}
                    selectedGoldenSns={selectedGoldenSns}
                    onToggleGoldenSn={handleToggleGoldenSn}
                    onClearGoldenSns={handleClearGoldenSns}
                    dateRangeFilterNode={sharedDateRangeFilter}
                  />
                </KeepAliveTab>

                {/* DATA View (kept alive when hidden so returning to DATA is instant) */}
                <KeepAliveTab active={isDataTab}>
                    {/* DATA Sub-View Selector Toolbar */}
                    {(() => {
                      const activeCfg = isWifiTab ? wifiConfig : lteConfig;
                      const showPrefix = activeCfg.useModePrefix !== false;
                      const p = (modePrefix || (isWifiTab ? "WIFI" : "LTE")).trim();
                      const prefixStr = showPrefix ? `${p} ` : "";
                      const currentThresholdsMap = isWifiTab ? wifiThresholds : lteThresholds;
                      const currentThresholdMaxsMap = isWifiTab ? wifiThresholdMaxs : lteThresholdMaxs;
                      const currentThresholdOpsMap = isWifiTab ? wifiThresholdOps : lteThresholdOps;
                      const activeThresholdCount = currentSubTabs.reduce((acc, st) => {
                        const key = `${p} ${st.name}`;
                        const val =
                          (currentThresholdsMap as any)[key] ??
                          (currentThresholdsMap as any)[st.name] ??
                          "";
                        const maxVal =
                          (currentThresholdMaxsMap as any)[key] ??
                          (currentThresholdMaxsMap as any)[st.name] ??
                          "";
                        const defaultOp: ThresholdOp = st.name.toUpperCase().includes("RX") ? "<=" : ">=";
                        const op: ThresholdOp =
                          (currentThresholdOpsMap as any)[key] ??
                          (currentThresholdOpsMap as any)[st.name] ??
                          defaultOp;
                        const isRangeOp = op === "between" || op === "not_between";
                        const isActive =
                          val !== "" &&
                          val !== undefined &&
                          val !== null &&
                          (!isRangeOp || (maxVal !== "" && maxVal !== undefined && maxVal !== null));
                        return acc + (isActive ? 1 : 0);
                      }, 0);

                      const hasActiveFilters =
                        Boolean(currentStartDate || currentEndDate) ||
                        currentSelectedConfigs.length > 0 ||
                        currentSelectedStations.length > 0 ||
                        currentSelectedModes.length > 0 ||
                        currentSelectedPhases.length > 0 ||
                        passFailStatusFilter !== "WITHIN_3" ||
                        activeThresholdCount > 0;

                      const clearAllThresholds = () => {
                        const resetMap: Record<string, string> = {};
                        currentSubTabs.forEach((st) => {
                          resetMap[`${p} ${st.name}`] = "";
                          resetMap[st.name] = "";
                        });
                        if (isWifiTab) {
                          setWifiThresholds((prev) => ({ ...prev, ...resetMap }));
                          setWifiThresholdMaxs((prev) => ({ ...prev, ...resetMap }));
                        } else {
                          setLteThresholds((prev) => ({ ...prev, ...resetMap }));
                          setLteThresholdMaxs((prev) => ({ ...prev, ...resetMap }));
                        }
                      };

                      const resetAllFilters = () => {
                        setLteStartDate("");
                        setWifiStartDate("");
                        setLteEndDate("");
                        setWifiEndDate("");
                        setLteSelectedConfigs([]);
                        setWifiSelectedConfigs([]);
                        setLteSelectedStations([]);
                        setWifiSelectedStations([]);
                        setLteSelectedModes([]);
                        setWifiSelectedModes([]);
                        setLteSelectedPhases([]);
                        setWifiSelectedPhases([]);
                        setPassFailStatusFilter("WITHIN_3");
                        clearAllThresholds();
                      };

                      return (
                        <div className="bg-white border-b border-slate-200 flex flex-col flex-shrink-0 divide-y divide-slate-200/80">
                          {/* Row 1: View Switcher + Display Options + Primary Quick Action */}
                          <div className="px-4 py-2 flex items-center justify-between gap-3 flex-wrap">
                            <div className="flex items-center gap-2.5 min-w-0 flex-wrap">
                              <span className="text-xs font-semibold text-slate-500 whitespace-nowrap shrink-0">
                                {showPrefix ? `${p} 視圖:` : "視圖切換:"}
                              </span>
                              <div className="inline-flex items-center bg-slate-100 p-0.5 rounded-lg border border-slate-200/90 overflow-x-auto max-w-full">
                                {(() => {
                                  const rawLabel = `${prefixStr}RAW DATA`;
                                  const subTabItems = [
                                    { value: rawLabel, label: rawLabel },
                                    ...currentSubTabs.map((st) => {
                                      const rawValue = `${prefixStr}${st.name}`;
                                      const alreadyPrefixed =
                                        showPrefix &&
                                        (st.name.trim().toLowerCase().startsWith(`${p.toLowerCase()} `) ||
                                          st.name.trim().toLowerCase().startsWith(`${p.toLowerCase()}_`));
                                      return {
                                        value: rawValue,
                                        label: alreadyPrefixed ? st.name.trim() : rawValue,
                                      };
                                    }),
                                  ];

                                  return subTabItems.map(({ value: subView, label }, idx) => {
                                    const activeSubView = isWifiTab ? wifiSubView : lteSubView;
                                    const isSelected =
                                      activeSubView === subView ||
                                      (idx === 0 && activeSubView.includes("RAW DATA")) ||
                                      activeSubView.trim().toLowerCase().endsWith(subView.trim().toLowerCase()) ||
                                      subView.trim().toLowerCase().endsWith(activeSubView.trim().toLowerCase());

                                    return (
                                      <button
                                        key={subView}
                                        type="button"
                                        onClick={() => {
                                          setLteSubView(subView as any);
                                          setWifiSubView(subView as any);
                                        }}
                                        className={`px-2.5 py-1 text-xs rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                                          isSelected
                                            ? "bg-white text-blue-700 font-semibold shadow-2xs ring-1 ring-slate-200/80"
                                            : "text-slate-600 font-medium hover:text-slate-900 hover:bg-slate-200/50"
                                        }`}
                                      >
                                        {label}
                                      </button>
                                    );
                                  });
                                })()}
                              </div>
                            </div>

                            <div className="flex items-center gap-2 flex-wrap shrink-0">
                              <label
                                className="h-7 px-2.5 rounded-md border border-slate-200 bg-slate-50/70 hover:bg-slate-100/80 flex items-center gap-1.5 cursor-pointer transition-colors"
                                title="依 SN 排序，相同 SN 的機台再依測試時間由舊到新（先到後）排列"
                              >
                                <input
                                  type="checkbox"
                                  checked={groupBySN}
                                  onChange={(e) => setGroupBySN(e.target.checked)}
                                  className="rounded border-slate-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 cursor-pointer"
                                />
                                <span className="text-xs font-medium text-slate-700 whitespace-nowrap">依 SN 排序</span>
                              </label>

                              <label className="h-7 px-2.5 rounded-md border border-slate-200 bg-slate-50/70 hover:bg-slate-100/80 flex items-center gap-1.5 cursor-pointer transition-colors">
                                <input
                                  type="checkbox"
                                  checked={sortByFreq}
                                  onChange={(e) => setSortByFreq(e.target.checked)}
                                  className="rounded border-slate-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 cursor-pointer"
                                />
                                <span className="text-xs font-medium text-slate-700 whitespace-nowrap">依頻率排序</span>
                              </label>

                              <label
                                className={`h-7 px-2.5 rounded-md border flex items-center gap-1.5 cursor-pointer transition-colors ${
                                  (isWifiTab ? wifiLatestOnly : lteLatestOnly)
                                    ? "bg-blue-50 border-blue-400 text-blue-700 font-semibold"
                                    : "bg-slate-50/70 border-slate-200 text-slate-700 hover:bg-slate-100/80 font-medium"
                                }`}
                                title="在結果判定篩選之後，若有多筆相同 SN 碼時，僅保留測試時間最新的一筆資料"
                              >
                                <input
                                  type="checkbox"
                                  checked={isWifiTab ? wifiLatestOnly : lteLatestOnly}
                                  onChange={(e) => {
                                    if (isWifiTab) setWifiLatestOnly(e.target.checked);
                                    else setLteLatestOnly(e.target.checked);
                                  }}
                                  className="rounded border-slate-300 text-blue-600 focus:ring-blue-500 w-3.5 h-3.5 cursor-pointer"
                                />
                                <span className="text-xs whitespace-nowrap">相同 SN 只取最新</span>
                              </label>
                            </div>
                          </div>

                          {/* Row 2: Structured Filter Bar (Status + Date Range + Multi-Select Filters + Threshold Toggle) */}
                          <div className="px-4 py-2 bg-slate-50/70 flex items-center justify-between gap-2.5 flex-wrap">
                            <div className="flex items-center gap-2 flex-wrap">
                              {/* Result Status */}
                              <div className="flex items-center gap-1.5">
                                <span className="text-xs font-medium text-slate-600 whitespace-nowrap">結果判定:</span>
                                <select
                                  value={passFailStatusFilter}
                                  onChange={(e) =>
                                    setPassFailStatusFilter(
                                      e.target.value as "ALL" | "PASS" | "FAIL_1" | "WITHIN_2" | "WITHIN_3"
                                    )
                                  }
                                  className={`h-7 px-2 text-xs font-medium rounded-md border transition-colors cursor-pointer focus:outline-none focus:ring-1 focus:ring-blue-500 ${
                                    passFailStatusFilter === "PASS"
                                      ? "bg-emerald-50 border-emerald-400 text-emerald-800 font-semibold"
                                      : passFailStatusFilter === "FAIL_1"
                                      ? "bg-amber-50 border-amber-400 text-amber-900 font-semibold"
                                      : passFailStatusFilter === "WITHIN_2"
                                      ? "bg-indigo-50 border-indigo-400 text-indigo-800 font-semibold"
                                      : passFailStatusFilter === "WITHIN_3"
                                      ? "bg-sky-50 border-sky-400 text-sky-800 font-semibold"
                                      : "bg-white border-slate-300 text-slate-700 hover:border-slate-400"
                                  }`}
                                  title="依據 DATA 分頁 Result 欄位或量測次數篩選：全部機台、僅 PASS 機台、1次以上 Fail 機台，或每台 SN 僅保留時間從舊到新前2筆/前3筆資料"
                                >
                                  <option value="ALL">全部機台 (ALL)</option>
                                  <option value="PASS">僅 PASS 機台</option>
                                  <option value="FAIL_1">1次以上 Fail 的機台</option>
                                  <option value="WITHIN_2">量測兩次內的機台</option>
                                  <option value="WITHIN_3">量測三次內的機台</option>
                                </select>
                              </div>

                              <div className="hidden lg:block h-4 w-px bg-slate-200 mx-0.5" />

                              {/* Date Range */}
                              <DateRangeFilter
                                startDate={currentStartDate}
                                endDate={currentEndDate}
                                onStartDateChange={(s) => {
                                  setLteStartDate(s);
                                  setWifiStartDate(s);
                                }}
                                onEndDateChange={(e) => {
                                  setLteEndDate(e);
                                  setWifiEndDate(e);
                                }}
                                onRangeChange={(s, e) => {
                                  setLteStartDate(s);
                                  setWifiStartDate(s);
                                  setLteEndDate(e);
                                  setWifiEndDate(e);
                                }}
                                onClear={() => {
                                  setLteStartDate("");
                                  setWifiStartDate("");
                                  setLteEndDate("");
                                  setWifiEndDate("");
                                }}
                                availableDates={availableDates}
                                dateCounts={dateCounts}
                                totalCount={totalDutCount}
                                filteredCount={dataOnly.length}
                                showLeftDivider={false}
                              />

                              <div className="hidden lg:block h-4 w-px bg-slate-200 mx-0.5" />

                              {/* Attribute Multi-Select Filters */}
                              <div className="flex items-center gap-1.5 flex-wrap">
                                <MultiSelectFilter
                                  label="Config"
                                  options={availableConfigs}
                                  selectedValues={currentSelectedConfigs}
                                  onChange={(vals) => {
                                    setLteSelectedConfigs(vals);
                                    setWifiSelectedConfigs(vals);
                                  }}
                                  counts={configCounts}
                                  colorTheme="indigo"
                                />

                                <MultiSelectFilter
                                  label="Station"
                                  options={availableStations}
                                  selectedValues={currentSelectedStations}
                                  onChange={(vals) => {
                                    setLteSelectedStations(vals);
                                    setWifiSelectedStations(vals);
                                  }}
                                  counts={stationCounts}
                                  colorTheme="teal"
                                />

                                {(() => {
                                  const modeMetaField = activeCfg.metadataFields.find(
                                    (f) => f.name.trim().toLowerCase() === "mode"
                                  );
                                  const isModeHiddenInSetting = modeMetaField?.visible === false;
                                  const hasModeData = availableModes.some((m) => m !== "(空白)");
                                  const shouldShowMode =
                                    !isModeHiddenInSetting && (hasModeData || currentSelectedModes.length > 0);
                                  if (!shouldShowMode) return null;
                                  return (
                                    <MultiSelectFilter
                                      label="Mode"
                                      options={availableModes}
                                      selectedValues={currentSelectedModes}
                                      onChange={(vals) => {
                                        setLteSelectedModes(vals);
                                        setWifiSelectedModes(vals);
                                      }}
                                      counts={modeCounts}
                                      colorTheme="amber"
                                    />
                                  );
                                })()}

                                <MultiSelectFilter
                                  label="Phase"
                                  options={availablePhases}
                                  selectedValues={currentSelectedPhases}
                                  onChange={(vals) => {
                                    setLteSelectedPhases(vals);
                                    setWifiSelectedPhases(vals);
                                  }}
                                  counts={phaseCounts}
                                  colorTheme="purple"
                                />
                              </div>
                            </div>

                            {currentSubTabs.length > 0 && (
                              <button
                                type="button"
                                onClick={() => setShowThresholdBar((prev) => !prev)}
                                className={`h-7 inline-flex items-center gap-1.5 px-2.5 rounded-md border text-xs font-medium transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                                  activeThresholdCount > 0
                                    ? "bg-amber-50 border-amber-400 text-amber-800 font-semibold"
                                    : showThresholdBar
                                    ? "bg-slate-200/70 border-slate-300 text-slate-800"
                                    : "bg-white border-slate-300 text-slate-600 hover:bg-slate-100"
                                }`}
                                title={showThresholdBar ? "收合門檻條件列" : "展開門檻條件列"}
                              >
                                <SlidersHorizontal size={12} className="shrink-0" />
                                <span>
                                  門檻篩選{activeThresholdCount > 0 ? ` (${activeThresholdCount})` : ""}
                                </span>
                                <ChevronDown
                                  size={13}
                                  className={`shrink-0 transition-transform duration-150 ${
                                    showThresholdBar ? "rotate-180" : ""
                                  }`}
                                />
                              </button>
                            )}
                          </div>

                          {/* Row 3: Collapsible Horizontal Threshold Strip */}
                          {showThresholdBar && currentSubTabs.length > 0 && (
                            <div className="px-4 py-1.5 bg-slate-50/40 flex items-center gap-2 flex-wrap">
                              <span className="text-xs font-medium text-slate-500 whitespace-nowrap shrink-0">
                                門檻條件:
                              </span>
                              {currentSubTabs.map((st) => {
                                const key = `${p} ${st.name}`;
                                const currentVal =
                                  (isWifiTab
                                    ? (wifiThresholds as any)[key] ?? (wifiThresholds as any)[st.name]
                                    : (lteThresholds as any)[key] ?? (lteThresholds as any)[st.name]) ?? "";
                                const currentMaxVal =
                                  (isWifiTab
                                    ? (wifiThresholdMaxs as any)[key] ?? (wifiThresholdMaxs as any)[st.name]
                                    : (lteThresholdMaxs as any)[key] ?? (lteThresholdMaxs as any)[st.name]) ?? "";
                                const defaultOp: ThresholdOp = st.name.toUpperCase().includes("RX") ? "<=" : ">=";
                                const currentOp: ThresholdOp =
                                  (isWifiTab
                                    ? (wifiThresholdOps as any)[key] ?? (wifiThresholdOps as any)[st.name]
                                    : (lteThresholdOps as any)[key] ?? (lteThresholdOps as any)[st.name]) ?? defaultOp;
                                const isRangeOp = currentOp === "between" || currentOp === "not_between";
                                const isFilled = currentVal !== "" || (isRangeOp && currentMaxVal !== "");

                                return (
                                  <div
                                    key={st.id}
                                    className={`h-7 inline-flex items-center rounded-md border overflow-hidden transition-colors ${
                                      isFilled
                                        ? "border-amber-400 bg-amber-50/60"
                                        : "border-slate-300 bg-white hover:border-slate-400"
                                    }`}
                                  >
                                    <span
                                      className={`px-2 text-xs font-medium whitespace-nowrap border-r h-full flex items-center ${
                                        isFilled
                                          ? "bg-amber-100/70 text-amber-900 border-amber-300"
                                          : "bg-slate-50 text-slate-600 border-slate-200"
                                      }`}
                                    >
                                      {st.name}
                                    </span>
                                    <select
                                      value={currentOp}
                                      onChange={(e) => {
                                        const newOp = e.target.value as ThresholdOp;
                                        if (isWifiTab) {
                                          setWifiThresholdOps((prev) => ({ ...prev, [key]: newOp, [st.name]: newOp }));
                                        } else {
                                          setLteThresholdOps((prev) => ({ ...prev, [key]: newOp, [st.name]: newOp }));
                                        }
                                      }}
                                      className="h-full px-1 text-xs font-semibold bg-transparent text-slate-700 border-r border-slate-200 focus:outline-none focus:bg-blue-50/50 cursor-pointer"
                                      title={`選擇 ${st.name} 比較條件：大於等於(≥)、大於(>)、小於等於(≤)、小於(<)、等於(=)、介於 或 不介於`}
                                    >
                                      <option value=">=">≥</option>
                                      <option value=">">&gt;</option>
                                      <option value="<=">≤</option>
                                      <option value="<">&lt;</option>
                                      <option value="=">=</option>
                                      <option value="between">介於</option>
                                      <option value="not_between">不介於</option>
                                    </select>
                                    {isRangeOp ? (
                                      <div className="inline-flex items-center h-full">
                                        <input
                                          type="number"
                                          step="any"
                                          placeholder="下限"
                                          value={currentVal}
                                          onChange={(e) => {
                                            const val = e.target.value;
                                            if (isWifiTab) {
                                              setWifiThresholds((prev) => ({ ...prev, [key]: val, [st.name]: val }));
                                            } else {
                                              setLteThresholds((prev) => ({ ...prev, [key]: val, [st.name]: val }));
                                            }
                                          }}
                                          className="w-14 h-full px-1.5 text-xs bg-transparent text-slate-800 tabular-nums focus:outline-none placeholder:text-slate-400"
                                          title={`過濾此機台所有資料，設定 ${st.name} ${currentOp === "between" ? "介於" : "不介於"} 範圍的下限值`}
                                        />
                                        <span className="text-xs text-slate-400 select-none px-0.5">~</span>
                                        <input
                                          type="number"
                                          step="any"
                                          placeholder="上限"
                                          value={currentMaxVal}
                                          onChange={(e) => {
                                            const val = e.target.value;
                                            if (isWifiTab) {
                                              setWifiThresholdMaxs((prev) => ({ ...prev, [key]: val, [st.name]: val }));
                                            } else {
                                              setLteThresholdMaxs((prev) => ({ ...prev, [key]: val, [st.name]: val }));
                                            }
                                          }}
                                          className="w-14 h-full px-1.5 text-xs bg-transparent text-slate-800 tabular-nums focus:outline-none placeholder:text-slate-400"
                                          title={`過濾此機台所有資料，設定 ${st.name} ${currentOp === "between" ? "介於" : "不介於"} 範圍的上限值`}
                                        />
                                      </div>
                                    ) : (
                                      <input
                                        type="number"
                                        step="any"
                                        placeholder="門檻值"
                                        value={currentVal}
                                        onChange={(e) => {
                                          const val = e.target.value;
                                          if (isWifiTab) {
                                            setWifiThresholds((prev) => ({ ...prev, [key]: val, [st.name]: val }));
                                          } else {
                                            setLteThresholds((prev) => ({ ...prev, [key]: val, [st.name]: val }));
                                          }
                                        }}
                                        className="w-16 h-full px-1.5 text-xs bg-transparent text-slate-800 tabular-nums focus:outline-none placeholder:text-slate-400"
                                        title={`過濾此機台所有資料，若 ${st.name} 測項未滿足「${currentOp} 門檻值」則排除`}
                                      />
                                    )}
                                    {isFilled && (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          if (isWifiTab) {
                                            setWifiThresholds((prev) => ({ ...prev, [key]: "", [st.name]: "" }));
                                            setWifiThresholdMaxs((prev) => ({ ...prev, [key]: "", [st.name]: "" }));
                                          } else {
                                            setLteThresholds((prev) => ({ ...prev, [key]: "", [st.name]: "" }));
                                            setLteThresholdMaxs((prev) => ({ ...prev, [key]: "", [st.name]: "" }));
                                          }
                                        }}
                                        className="h-full px-1 text-slate-400 hover:text-rose-600 transition-colors cursor-pointer flex items-center"
                                        title="清除此門檻"
                                      >
                                        <X size={12} />
                                      </button>
                                    )}
                                  </div>
                                );
                              })}

                              {activeThresholdCount > 0 && (
                                <button
                                  type="button"
                                  onClick={clearAllThresholds}
                                  className="text-xs text-slate-500 hover:text-rose-600 font-medium px-1.5 py-0.5 cursor-pointer whitespace-nowrap transition-colors"
                                >
                                  清除門檻
                                </button>
                              )}
                            </div>
                          )}

                          {/* Row 4: Clean Summary Metadata & Pagination */}
                          <div className="px-4 py-1.5 bg-white text-xs text-slate-500 flex items-center justify-between gap-3 flex-wrap">
                            <div className="flex items-center flex-wrap gap-x-2 gap-y-1 min-w-0 tabular-nums">
                              <span className="whitespace-nowrap">
                                顯示欄位 <strong className="text-slate-800 font-semibold">{visibleHeaders.length}</strong> 項
                              </span>
                              <span aria-hidden="true" className="text-slate-300">·</span>
                              <span className="whitespace-nowrap">
                                資料筆數 <strong className="text-slate-800 font-semibold">{dataOnly.length}</strong> 筆
                              </span>
                              {(isWifiTab ? wifiLatestOnly : lteLatestOnly) && (
                                <>
                                  <span aria-hidden="true" className="text-slate-300">·</span>
                                  <span className="text-blue-600 font-medium whitespace-nowrap">已篩選最新 SN</span>
                                </>
                              )}
                              {renderDateFilterBadge(isWifiTab ? wifiStartDate : lteStartDate, isWifiTab ? wifiEndDate : lteEndDate)}
                              {renderFilterBadges(
                                isWifiTab ? wifiSelectedConfigs : lteSelectedConfigs,
                                isWifiTab ? wifiSelectedStations : lteSelectedStations,
                                isWifiTab ? wifiSelectedModes : lteSelectedModes,
                                isWifiTab ? wifiSelectedPhases : lteSelectedPhases
                              )}
                              {renderThresholdBadges()}
                              {hasActiveFilters && (
                                <button
                                  type="button"
                                  onClick={resetAllFilters}
                                  className="ml-1 inline-flex items-center gap-1 text-xs font-medium text-slate-500 hover:text-rose-600 transition-colors cursor-pointer whitespace-nowrap"
                                  title="重設全部篩選與門檻條件"
                                >
                                  <RotateCcw size={11} />
                                  <span>重設篩選</span>
                                </button>
                              )}
                            </div>

                            {dataOnly.length > 50 && (
                              <div className="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-md px-2 py-0.5 shrink-0 tabular-nums">
                                <span className="text-slate-500 font-medium whitespace-nowrap">表格分頁:</span>
                                <select
                                  value={tablePageSize}
                                  onChange={(e) => {
                                    setTablePageSize(Number(e.target.value));
                                    setTablePage(1);
                                  }}
                                  className="text-xs font-semibold text-slate-800 bg-transparent focus:outline-none cursor-pointer"
                                  title="設定每頁顯示的資料筆數（匯出 Excel 仍會匯出全部資料）"
                                >
                                  <option value={50}>50 筆/頁</option>
                                  <option value={100}>100 筆/頁</option>
                                  <option value={200}>200 筆/頁</option>
                                  <option value={500}>500 筆/頁</option>
                                  <option value={0}>全部顯示 ({dataOnly.length})</option>
                                </select>
                                {tablePageSize > 0 && totalTablePages > 1 && (
                                  <>
                                    <button
                                      type="button"
                                      disabled={safeTablePage <= 1}
                                      onClick={() => setTablePage((p) => Math.max(1, p - 1))}
                                      className="px-1.5 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100 disabled:opacity-40 cursor-pointer"
                                    >
                                      ‹
                                    </button>
                                    <span className="font-mono text-slate-700">
                                      {safeTablePage}/{totalTablePages}
                                    </span>
                                    <button
                                      type="button"
                                      disabled={safeTablePage >= totalTablePages}
                                      onClick={() => setTablePage((p) => Math.min(totalTablePages, p + 1))}
                                      className="px-1.5 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100 disabled:opacity-40 cursor-pointer"
                                    >
                                      ›
                                    </button>
                                  </>
                                )}
                              </div>
                            )}
                          </div>
                        </div>
                      );
                    })()}

              <div className="overflow-auto flex-1 relative bg-gray-50">
                <table className="w-full border-collapse min-w-max">
                  <thead className="sticky top-0 z-20">
                    <tr ref={tableHeaderRowRef} className="bg-gray-100 border-b-2 border-gray-400 shadow-sm">
                      {/* SN 欄左邊的列數數字表頭 */}
                      <th
                        className="w-12 min-w-[48px] max-w-[48px] px-2 py-1.5 text-center text-xs font-bold text-gray-700 border-r border-gray-300 whitespace-nowrap sticky left-0 z-30 bg-gray-100 shadow-[inset_-1px_0_0_0_#d1d5db]"
                        title="列數數字 / 序號 (No.)"
                      >
                        No.
                      </th>
                      {visibleHeaders.map((header, i) => {
                        const isLteSubTab =
                          effectiveTab === "LTE ANT0 TX" ||
                          effectiveTab === "LTE ANT0 RX" ||
                          effectiveTab === "LTE ANT1 TX";
                        const isUserRule = userRuleDisplaySet.has(header.trim().toLowerCase());
                        const displayTitle =
                          isMetaHeader(header) || isUserRule
                            ? header
                            : isLteSubTab
                            ? formatLteHeader(header)
                            : header;
                        const isTimeCol = header.trim().toLowerCase() === "time";
                        const isFrozen = i <= frozenEndIdx;
                        const isLastFrozen = i === frozenEndIdx;
                        const frozenLeft = isFrozen ? frozenLeftOffsets[i] : undefined;
                        const frozenShadow = isLastFrozen
                          ? "shadow-[inset_-1px_0_0_0_#9ca3af,2px_0_4px_-1px_rgba(0,0,0,0.15)]"
                          : "shadow-[inset_-1px_0_0_0_#d1d5db]";
                        const stickyHeaderClass = isFrozen
                          ? `${
                              isTimeCol ? "w-[172px] min-w-[172px] max-w-[172px] " : ""
                            }sticky z-30 bg-gray-100 ${frozenShadow}`
                          : "";
                        return (
                          <th
                            key={i}
                            style={
                              isFrozen && frozenLeft !== undefined
                                ? { left: `${frozenLeft}px` }
                                : undefined
                            }
                            className={`px-3 py-1.5 text-center text-xs font-bold text-gray-700 border-r border-gray-300 whitespace-nowrap cursor-pointer hover:bg-gray-200 ${stickyHeaderClass}`}
                            title={isUserRule ? `設定顯示名稱: ${header}` : displayTitle !== header ? `原始名稱: ${header}` : undefined}
                          >
                            {displayTitle}
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody>
                    {summaryRows.map((row, idx) => renderRow(row, idx, -1))}
                    {pagedDataSlice.slice.map((row, idx) =>
                      renderRow(row, summaryRows.length + idx, pagedDataSlice.startIdx + idx)
                    )}
                    {(tablePageSize <= 0 || safeTablePage === totalTablePages) &&
                      emptyRowsList.map((row, idx) =>
                        renderRow(row, summaryRows.length + pagedDataSlice.slice.length + idx, -1)
                      )}
                  </tbody>
                </table>
              </div>
                </KeepAliveTab>
              </>
            );
          })()}
          </div>
        </div>
      </div>
    );
  }
