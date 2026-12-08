/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import html2canvas from "html2canvas-pro";
import { TableRow, tableHeaders } from "../data";
import { ItemRule } from "./LteSettingView";
import { getRowValue, formatDateTime } from "../utils/formatters";
import {
  Award,
  Crown,
  Star,
  ShieldCheck,
  Download,
  FileSpreadsheet,
  BarChart3,
  CheckCircle2,
  AlertTriangle,
  Sparkles,
  Search,
  Filter,
  Layers,
  ArrowUpDown,
  Zap,
  Info,
  Copy,
  Check,
  RefreshCw,
  Wifi,
  Radio,
  Navigation,
  Bluetooth,
  CheckSquare,
  Square,
  FolderUp,
} from "lucide-react";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  Legend,
  ResponsiveContainer,
  ReferenceLine,
} from "recharts";

export interface GoldenViewProps {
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
  onImportFolderClick?: () => void;
  dateRangeFilterNode?: React.ReactNode;
  selectedGoldenSns?: string[];
  onToggleGoldenSn?: (sn: string) => void;
  onClearGoldenSns?: () => void;
}

export type TechDomain = "ALL" | "CELLULAR" | "WIFI" | "GPS" | "BT";

export function getHeaderDomain(header: string): "CELLULAR" | "WIFI" | "GPS" | "BT" {
  if (!header) return "CELLULAR";
  const h = header.toUpperCase();
  if (h.includes("WIFI") || h.includes("802.11") || h.includes("WLAN") || h.includes("MCS") || h.includes("DSSS") || h.includes("OFDM")) {
    return "WIFI";
  }
  if (h.includes("GPS") || h.includes("GNSS") || h.includes("CNO") || h.includes("FREQ_ERR") || h.includes("SATELLITE")) {
    return "GPS";
  }
  if (h.includes("BT_") || h.includes("BLUETOOTH") || h.includes("BDR") || h.includes("EDR") || h.includes("BLE") || h.includes("1DH5") || h.includes("2DH5") || h.includes("3DH5")) {
    return "BT";
  }
  return "CELLULAR";
}

export interface GoldenCandidate {
  sn: string;
  score: number; // 0 - 100
  passRate: number; // 0 - 100 %
  totalItems: number;
  passItems: number;
  failItems: number;
  avgCenteringDelta: number; // dB or raw metric deviation from median
  specMarginScore: number; // 0 - 100
  lowestMarginItem: {
    name: string;
    value: number;
    min: number;
    max: number;
    marginPct: number;
    domain: string;
  } | null;
  station: string;
  config: string;
  mode: string;
  time: string;
  retestCount: number;
  domainCounts: {
    cellular: number;
    wifi: number;
    gps: number;
    bt: number;
  };
  itemDetails: Record<
    string,
    {
      val: number;
      median: number;
      min: number;
      max: number;
      delta: number;
      zScore: number;
      marginPct: number;
      isPass: boolean;
      domain: string;
    }
  >;
}

export default function GoldenView({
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
  onImportFolderClick,
  dateRangeFilterNode,
  selectedGoldenSns = [],
  onToggleGoldenSn,
  onClearGoldenSns,
}: GoldenViewProps) {
  const containerRef = useRef<HTMLDivElement>(null);
  const [selectedTechDomain, setSelectedTechDomain] = useState<TechDomain>("ALL");
  const [selectedSubTab, setSelectedSubTab] = useState<string>("ALL");
  const [selectedConfig, setSelectedConfig] = useState<string>("ALL");
  const [selectedStation, setSelectedStation] = useState<string>("ALL");
  const [searchSn, setSearchSn] = useState<string>("");
  const [activeGoldenSn, setActiveGoldenSn] = useState<string | null>(null);
  const [copiedSn, setCopiedSn] = useState<string | null>(null);
  const [minPassRateFilter, setMinPassRateFilter] = useState<number>(100);
  const [isExportingImage, setIsExportingImage] = useState<boolean>(false);

  // Filter out non-DUT metadata rows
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
    const lower = h.toLowerCase().trim();
    if (
      lower === "sn" ||
      lower === "time" ||
      lower === "config" ||
      lower === "mode" ||
      lower === "station" ||
      lower === "station_id" ||
      lower === "chamber" ||
      lower === "實測值" ||
      lower === "get_product" ||
      lower.includes("measured")
    ) {
      return true;
    }
    if (
      /^(?:config|mode|station|station_id|time|start_time|starttime|sn|dut_sn|chamber|get_product)[:\s_]/i.test(
        h.trim()
      )
    ) {
      return true;
    }
    return false;
  };

  // Collect ALL raw data headers from rows, props, and tableHeaders
  const allRawHeaders = useMemo(() => {
    const set = new Set<string>();

    // 1. Add headers from props & tableHeaders
    (headers || []).forEach((h) => {
      if (h && !isMeta(h)) set.add(h);
    });
    (tableHeaders || []).forEach((h) => {
      if (h && !isMeta(h)) set.add(h);
    });

    // 2. Add ALL keys present in raw data rows
    dutRows.forEach((r) => {
      Object.keys(r || {}).forEach((k) => {
        if (k && !isMeta(k)) set.add(k);
      });
    });

    return Array.from(set);
  }, [headers, dutRows]);

  // Determine active RF test headers based on selected TechDomain and SubTab
  const activeRfHeaders = useMemo(() => {
    let list = allRawHeaders;

    if (selectedSubTab !== "ALL" && getHeadersForTab) {
      const subTabHeaders = getHeadersForTab(selectedSubTab);
      if (subTabHeaders && subTabHeaders.length > 0) {
        const subSet = new Set(subTabHeaders.filter((h) => !isMeta(h)));
        list = list.filter((h) => subSet.has(h));
      }
    }

    if (selectedTechDomain !== "ALL") {
      list = list.filter((h) => getHeaderDomain(h) === selectedTechDomain);
    }

    return list;
  }, [allRawHeaders, selectedTechDomain, selectedSubTab, getHeadersForTab]);

  // Domain counts across all raw headers
  const techDomainBreakdown = useMemo(() => {
    let cellular = 0;
    let wifi = 0;
    let gps = 0;
    let bt = 0;

    allRawHeaders.forEach((h) => {
      const dom = getHeaderDomain(h);
      if (dom === "CELLULAR") cellular++;
      else if (dom === "WIFI") wifi++;
      else if (dom === "GPS") gps++;
      else if (dom === "BT") bt++;
    });

    return { cellular, wifi, gps, bt, total: allRawHeaders.length };
  }, [allRawHeaders]);

  // Extract available configs & stations
  const availableConfigs = useMemo(() => {
    const set = new Set<string>();
    dutRows.forEach((r) => {
      const cfg = r["Config"] || r["config"] || "";
      if (cfg) set.add(cfg);
    });
    return Array.from(set).sort();
  }, [dutRows]);

  const availableStations = useMemo(() => {
    const set = new Set<string>();
    dutRows.forEach((r) => {
      const st = r["Station"] || r["station"] || r["Station_ID"] || "";
      if (st) set.add(st);
    });
    return Array.from(set).sort();
  }, [dutRows]);

  // Filter rows based on Config & Station
  const filteredDutRows = useMemo(() => {
    return dutRows.filter((r) => {
      if (selectedConfig !== "ALL") {
        const cfg = r["Config"] || r["config"] || "";
        if (cfg !== selectedConfig) return false;
      }
      if (selectedStation !== "ALL") {
        const st = r["Station"] || r["station"] || r["Station_ID"] || "";
        if (st !== selectedStation) return false;
      }
      if (searchSn.trim()) {
        const sn = (r["SN"] || "").toLowerCase();
        if (!sn.includes(searchSn.toLowerCase().trim())) return false;
      }
      return true;
    });
  }, [dutRows, selectedConfig, selectedStation, searchSn]);

  // Calculate stats per parameter (median, mean, stdDev, minLimit, maxLimit)
  const itemStats = useMemo(() => {
    const stats: Record<
      string,
      {
        median: number;
        mean: number;
        stdDev: number;
        minSpec: number;
        maxSpec: number;
        values: number[];
      }
    > = {};

    activeRfHeaders.forEach((header) => {
      const vals: number[] = [];
      filteredDutRows.forEach((r) => {
        const str = getRowValue(r, header, itemRules);
        const num = parseFloat(str);
        if (!isNaN(num)) vals.push(num);
      });

      if (vals.length === 0) return;

      vals.sort((a, b) => a - b);
      const median =
        vals.length % 2 === 0
          ? (vals[vals.length / 2 - 1] + vals[vals.length / 2]) / 2
          : vals[Math.floor(vals.length / 2)];

      const sum = vals.reduce((a, b) => a + b, 0);
      const mean = sum / vals.length;
      const variance =
        vals.reduce((a, b) => a + Math.pow(b - mean, 2), 0) / (vals.length || 1);
      const stdDev = Math.sqrt(variance);

      let minSpec = parseFloat(getRowValue(minRow, header, itemRules));
      let maxSpec = parseFloat(getRowValue(maxRow, header, itemRules));

      if (!isNaN(minSpec) && !isNaN(maxSpec) && minSpec > maxSpec) {
        const t = minSpec;
        minSpec = maxSpec;
        maxSpec = t;
      }

      stats[header] = {
        median,
        mean,
        stdDev: stdDev || 0.001,
        minSpec: isNaN(minSpec) ? -Infinity : minSpec,
        maxSpec: isNaN(maxSpec) ? Infinity : maxSpec,
        values: vals,
      };
    });

    return stats;
  }, [activeRfHeaders, filteredDutRows, minRow, maxRow, itemRules]);

  // Group filtered rows by unique SN to evaluate Golden Candidate metrics
  const goldenCandidates = useMemo(() => {
    const snGroupMap = new Map<string, TableRow[]>();
    filteredDutRows.forEach((r) => {
      const sn = r["SN"] || "UNKNOWN";
      if (!snGroupMap.has(sn)) snGroupMap.set(sn, []);
      snGroupMap.get(sn)!.push(r);
    });

    const candidates: GoldenCandidate[] = [];

    snGroupMap.forEach((rowsList, sn) => {
      const latestRow = rowsList[rowsList.length - 1];
      const station = latestRow["Station"] || latestRow["station"] || "-";
      const config = latestRow["Config"] || latestRow["config"] || "-";
      const mode = latestRow["Mode"] || latestRow["mode"] || "-";
      const rawTime = latestRow["Time"] || latestRow["time"] || "";
      const time = rawTime ? formatDateTime(rawTime) : "-";

      let totalItems = 0;
      let passItems = 0;
      let failItems = 0;
      let sumNormDelta = 0;
      let sumMarginScore = 0;
      const itemDetails: GoldenCandidate["itemDetails"] = {};

      let lowestMarginItem: GoldenCandidate["lowestMarginItem"] = null;
      let minMarginPctFound = Infinity;

      const domainCounts = { cellular: 0, wifi: 0, gps: 0, bt: 0 };

      activeRfHeaders.forEach((header) => {
        const strVal = String(getRowValue(latestRow, header, itemRules) || "").trim();
        const upperStr = strVal.toUpperCase();
        const stat = itemStats[header];

        if (upperStr === "NA" || upperStr === "N/A" || upperStr === "FAIL" || upperStr === "NG") {
          totalItems++;
          failItems++;
          const domain = getHeaderDomain(header);
          if (domain === "CELLULAR") domainCounts.cellular++;
          else if (domain === "WIFI") domainCounts.wifi++;
          else if (domain === "GPS") domainCounts.gps++;
          else if (domain === "BT") domainCounts.bt++;

          minMarginPctFound = 0;
          lowestMarginItem = {
            name: header,
            value: NaN,
            min: stat ? stat.minSpec : -Infinity,
            max: stat ? stat.maxSpec : Infinity,
            marginPct: 0,
            domain,
          };
          sumNormDelta += 1;
          return;
        }

        if (!stat) return;

        const val = parseFloat(strVal);
        if (isNaN(val)) return;

        totalItems++;

        const domain = getHeaderDomain(header);
        if (domain === "CELLULAR") domainCounts.cellular++;
        else if (domain === "WIFI") domainCounts.wifi++;
        else if (domain === "GPS") domainCounts.gps++;
        else if (domain === "BT") domainCounts.bt++;

        // Pass check
        let isPass = true;
        if (val < stat.minSpec || val > stat.maxSpec) {
          isPass = false;
        }

        if (isPass) passItems++;
        else failItems++;

        // Centering Delta (distance to median)
        const delta = Math.abs(val - stat.median);

        // Spec Range Margin
        let marginPct = 100;
        if (isFinite(stat.minSpec) && isFinite(stat.maxSpec)) {
          const specSpan = stat.maxSpec - stat.minSpec;
          if (specSpan > 0) {
            const distMin = val - stat.minSpec;
            const distMax = stat.maxSpec - val;
            const minEdgeDist = Math.min(distMin, distMax);
            marginPct = Math.max(0, (minEdgeDist / (specSpan / 2)) * 100);
          }
        } else if (isFinite(stat.minSpec)) {
          marginPct = val > stat.minSpec ? Math.min(100, ((val - stat.minSpec) / 2) * 100) : 0;
        } else if (isFinite(stat.maxSpec)) {
          marginPct = val < stat.maxSpec ? Math.min(100, ((stat.maxSpec - val) / 2) * 100) : 0;
        }

        if (marginPct < minMarginPctFound) {
          minMarginPctFound = marginPct;
          lowestMarginItem = {
            name: header,
            value: val,
            min: stat.minSpec,
            max: stat.maxSpec,
            marginPct: Math.round(marginPct * 10) / 10,
            domain,
          };
        }

        sumNormDelta += Math.min(1, delta / (stat.stdDev * 3 || 1));
        sumMarginScore += marginPct;

        itemDetails[header] = {
          val,
          median: stat.median,
          min: stat.minSpec,
          max: stat.maxSpec,
          delta,
          zScore: delta / (stat.stdDev || 1),
          marginPct,
          isPass,
          domain,
        };
      });

      if (totalItems === 0) return;

      const passRate = (passItems / totalItems) * 100;

      // Score components
      const passScore = passRate;
      const avgNormDelta = sumNormDelta / totalItems;
      const centeringScore = Math.max(0, (1 - avgNormDelta) * 100);
      const specMarginScore = sumMarginScore / totalItems;
      const retestCount = rowsList.length;
      const consistencyScore = Math.min(100, 80 + retestCount * 5);

      // Combined Golden Index (0 - 100)
      let score =
        passScore * 0.35 +
        centeringScore * 0.35 +
        specMarginScore * 0.20 +
        consistencyScore * 0.10;

      // Heavy penalty for any failed item
      if (failItems > 0) {
        score = score * Math.pow(0.5, failItems);
      }

      candidates.push({
        sn,
        score: Math.round(score * 10) / 10,
        passRate: Math.round(passRate * 10) / 10,
        totalItems,
        passItems,
        failItems,
        avgCenteringDelta: Math.round((sumNormDelta / totalItems) * 100) / 100,
        specMarginScore: Math.round(specMarginScore * 10) / 10,
        lowestMarginItem,
        station,
        config,
        mode,
        time,
        retestCount,
        domainCounts,
        itemDetails,
      });
    });

    return candidates
      .filter((c) => c.passRate >= minPassRateFilter)
      .sort((a, b) => b.score - a.score);
  }, [filteredDutRows, activeRfHeaders, itemStats, itemRules, minPassRateFilter]);

  // Set default selected active golden candidate to rank #1
  const selectedCandidate = useMemo(() => {
    if (activeGoldenSn) {
      const found = goldenCandidates.find((c) => c.sn === activeGoldenSn);
      if (found) return found;
    }
    return goldenCandidates[0] || null;
  }, [goldenCandidates, activeGoldenSn]);

  // Copy SN helper
  const handleCopySn = (sn: string) => {
    navigator.clipboard.writeText(sn);
    setCopiedSn(sn);
    setTimeout(() => setCopiedSn(null), 2000);
  };

  // Export Golden Analysis Report to Excel
  const handleExportExcel = () => {
    if (goldenCandidates.length === 0) return;

    const summarySheetData = [
      ["Golden 全 RAW DATA 樣品推薦分析報告 - " + (title || "RF Test")],
      ["匯出時間", new Date().toLocaleString()],
      ["分析領域", selectedTechDomain === "ALL" ? "全 RAW DATA (Cellular + Wi-Fi + GPS + BT)" : selectedTechDomain],
      ["分析總機台數", filteredDutRows.length],
      ["評估總測項數", activeRfHeaders.length],
      [],
      [
        "排名",
        "SN",
        "Golden 綜合得分",
        "測試合格率 (%)",
        "通過測項數",
        "失敗測項數",
        "平均中位數偏離",
        "規格餘裕分數",
        "最逼近極限測項",
        "最逼近極限領域",
        "最逼近極限餘裕 (%)",
        "Station",
        "Config",
        "Mode",
        "測試時間",
      ],
      ...goldenCandidates.map((c, idx) => [
        idx + 1,
        c.sn,
        c.score,
        `${c.passRate}%`,
        c.passItems,
        c.failItems,
        c.avgCenteringDelta,
        c.specMarginScore,
        c.lowestMarginItem?.name || "-",
        c.lowestMarginItem?.domain || "-",
        c.lowestMarginItem ? `${c.lowestMarginItem.marginPct}%` : "-",
        c.station,
        c.config,
        c.mode,
        c.time,
      ]),
    ];

    const wb = XLSX.utils.book_new();
    const wsSummary = XLSX.utils.aoa_to_sheet(summarySheetData);
    XLSX.utils.book_append_sheet(wb, wsSummary, "Golden 推薦排行榜");

    if (selectedCandidate) {
      const detailRows = [
        [`首選 Golden 樣品詳細測項分析: ${selectedCandidate.sn}`],
        ["測項名稱", "科技類別", "樣品量測值", "全體中位數", "偏差 (Delta)", "MIN 規格", "MAX 規格", "規格餘裕 (%)", "判定"],
        ...activeRfHeaders.map((h) => {
          const detail = selectedCandidate.itemDetails[h];
          if (!detail) return [h, getHeaderDomain(h), "N/A", "-", "-", "-", "-", "-", "-"];
          return [
            h,
            detail.domain,
            detail.val,
            detail.median,
            Math.round(detail.delta * 1000) / 1000,
            isFinite(detail.min) ? detail.min : "-",
            isFinite(detail.max) ? detail.max : "-",
            `${Math.round(detail.marginPct * 10) / 10}%`,
            detail.isPass ? "PASS" : "FAIL",
          ];
        }),
      ];
      const wsDetail = XLSX.utils.aoa_to_sheet(detailRows);
      XLSX.utils.book_append_sheet(wb, wsDetail, "Golden 測項特徵明細");
    }

    XLSX.writeFile(wb, `Golden_Sample_Recommendation_AllRawData_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // Export Image Snapshot
  const handleExportImage = async () => {
    if (!containerRef.current) return;
    try {
      setIsExportingImage(true);
      const canvas = await html2canvas(containerRef.current, {
        scale: 2,
        useCORS: true,
        backgroundColor: "#f9fafb",
      });
      const link = document.createElement("a");
      link.download = `Golden_Recommendation_Dashboard_AllRawData.png`;
      link.href = canvas.toDataURL("image/png");
      link.click();
    } catch (err) {
      console.error("Export image error:", err);
    } finally {
      setIsExportingImage(false);
    }
  };

  // Prepare chart comparison data for selected candidate
  const chartData = useMemo(() => {
    if (!selectedCandidate) return [];
    return activeRfHeaders.slice(0, 18).map((h) => {
      const detail = selectedCandidate.itemDetails[h];
      const nameShort = h.length > 22 ? h.slice(0, 20) + "..." : h;
      if (!detail) {
        return {
          name: nameShort,
          fullName: h,
          GoldenValue: 0,
          MedianValue: 0,
          domain: getHeaderDomain(h),
        };
      }
      return {
        name: nameShort,
        fullName: h,
        GoldenValue: Math.round(detail.val * 100) / 100,
        MedianValue: Math.round(detail.median * 100) / 100,
        domain: detail.domain,
        MinSpec: isFinite(detail.min) ? detail.min : undefined,
        MaxSpec: isFinite(detail.max) ? detail.max : undefined,
      };
    });
  }, [selectedCandidate, activeRfHeaders]);

  return (
    <div ref={containerRef} className="flex-1 flex flex-col min-h-0 bg-gray-50 overflow-y-auto">
      {/* Header Banner */}
      <div className="bg-white border-b border-gray-200 px-6 py-4 shadow-2xs">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <div className="bg-amber-500 text-white p-2.5 rounded-xl shadow-xs">
              <Crown size={24} />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h2 className="text-xl font-bold text-gray-900 tracking-tight">
                  Golden 樣品全 RAW DATA 推薦分析
                </h2>
                <span className="px-2.5 py-0.5 rounded-full text-xs font-semibold bg-amber-100 text-amber-800 border border-amber-200 flex items-center gap-1">
                  <Sparkles size={12} /> 多維度 Raw Data 多晶片分析
                </span>
              </div>
              <p className="text-xs text-gray-500 mt-1">
                綜合評估 Raw Data 中 Cellular (LTE/5G)、Wi-Fi、GPS/GNSS 與 Bluetooth 藍牙之全頻段中位數貼近度與規格極限餘裕。
              </p>
            </div>
          </div>

          {/* Action Toolbar */}
          <div className="flex items-center gap-2 flex-wrap">
            {dateRangeFilterNode}
            <button
              onClick={handleExportExcel}
              disabled={goldenCandidates.length === 0}
              className="flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-emerald-600 rounded-lg hover:bg-emerald-700 disabled:opacity-50 transition-colors shadow-xs cursor-pointer"
            >
              <FileSpreadsheet size={15} />
              匯出 Golden 報告 (.xlsx)
            </button>
            <button
              onClick={handleExportImage}
              disabled={isExportingImage || goldenCandidates.length === 0}
              className="flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-gray-700 bg-white border border-gray-300 rounded-lg hover:bg-gray-50 disabled:opacity-50 transition-colors shadow-xs cursor-pointer"
            >
              <Download size={15} />
              {isExportingImage ? "匯出圖表中..." : "下載視覺分析圖"}
            </button>
          </div>
        </div>

        {/* Filter Controls Bar */}
        <div className="mt-4 pt-3 border-t border-gray-100 flex flex-wrap items-center justify-between gap-3 text-xs">
          <div className="flex flex-wrap items-center gap-3">
            {/* Technology Domain Filter */}
            <div className="flex items-center gap-1.5 bg-amber-50/70 p-1 border border-amber-200 rounded-lg">
              <span className="font-bold text-amber-900 px-1.5 flex items-center gap-1">
                <Filter size={13} /> 科技領域:
              </span>
              {(
                [
                  { id: "ALL", label: `全 RAW DATA (${techDomainBreakdown.total})` },
                  { id: "CELLULAR", label: `Cellular/5G (${techDomainBreakdown.cellular})` },
                  { id: "WIFI", label: `Wi-Fi (${techDomainBreakdown.wifi})` },
                  { id: "GPS", label: `GPS (${techDomainBreakdown.gps})` },
                  { id: "BT", label: `Bluetooth (${techDomainBreakdown.bt})` },
                ] as const
              ).map((item) => (
                <button
                  key={item.id}
                  onClick={() => setSelectedTechDomain(item.id)}
                  className={`px-2.5 py-1 rounded text-xs font-bold transition-all cursor-pointer ${
                    selectedTechDomain === item.id
                      ? "bg-amber-500 text-white shadow-2xs"
                      : "text-gray-600 hover:text-gray-900 hover:bg-amber-100/50"
                  }`}
                >
                  {item.label}
                </button>
              ))}
            </div>

            {/* Config Selector */}
            <div className="flex items-center gap-1.5">
              <span className="font-semibold text-gray-600">Config:</span>
              <select
                value={selectedConfig}
                onChange={(e) => setSelectedConfig(e.target.value)}
                className="bg-white border border-gray-300 rounded-md px-2.5 py-1 text-xs font-medium text-gray-800 focus:outline-none focus:ring-2 focus:ring-amber-500"
              >
                <option value="ALL">全部 Config ({availableConfigs.length})</option>
                {availableConfigs.map((cfg) => (
                  <option key={cfg} value={cfg}>
                    {cfg}
                  </option>
                ))}
              </select>
            </div>

            {/* Station Selector */}
            <div className="flex items-center gap-1.5">
              <span className="font-semibold text-gray-600">Station:</span>
              <select
                value={selectedStation}
                onChange={(e) => setSelectedStation(e.target.value)}
                className="bg-white border border-gray-300 rounded-md px-2.5 py-1 text-xs font-medium text-gray-800 focus:outline-none focus:ring-2 focus:ring-amber-500"
              >
                <option value="ALL">全部測站 ({availableStations.length})</option>
                {availableStations.map((st) => (
                  <option key={st} value={st}>
                    {st}
                  </option>
                ))}
              </select>
            </div>

            {/* Pass Filter */}
            <div className="flex items-center gap-1.5">
              <span className="font-semibold text-gray-600">測試狀態:</span>
              <select
                value={minPassRateFilter}
                onChange={(e) => setMinPassRateFilter(Number(e.target.value))}
                className="bg-white border border-gray-300 rounded-md px-2.5 py-1 text-xs font-medium text-gray-800 focus:outline-none focus:ring-2 focus:ring-amber-500"
              >
                <option value={100}>僅顯示 100% Pass 機台</option>
                <option value={80}>Pass 率 ≥ 80%</option>
                <option value={0}>顯示全部機台 (包含 FAIL)</option>
              </select>
            </div>

            {/* Search SN */}
            <div className="relative">
              <input
                type="text"
                placeholder="搜尋 SN 碼..."
                value={searchSn}
                onChange={(e) => setSearchSn(e.target.value)}
                className="bg-white border border-gray-300 rounded-md pl-7 pr-2.5 py-1 text-xs text-gray-800 placeholder-gray-400 focus:outline-none focus:ring-2 focus:ring-amber-500 w-36"
              />
              <Search size={13} className="absolute left-2 top-2 text-gray-400" />
            </div>

            {selectedGoldenSns.length > 0 && (
              <div className="flex items-center gap-1.5 bg-amber-100/90 border border-amber-300 text-amber-950 px-2.5 py-1 rounded-md text-xs font-bold shadow-2xs">
                <Crown size={14} className="text-amber-600 fill-amber-500" />
                <span>已打勾 Golden ({selectedGoldenSns.length}台): <strong className="font-mono text-amber-900">{selectedGoldenSns.join(", ")}</strong></span>
                {onClearGoldenSns && (
                  <button
                    onClick={onClearGoldenSns}
                    className="text-amber-800 hover:text-red-700 underline text-[11px] ml-1 cursor-pointer font-normal"
                  >
                    清除標記
                  </button>
                )}
              </div>
            )}
          </div>

          <div className="text-gray-500 text-xs flex items-center gap-2">
            <span>有效比對機台數: <strong className="text-gray-800">{goldenCandidates.length}</strong> 台</span>
            <span>·</span>
            <span>評估測項數: <strong className="text-amber-700 font-bold">{activeRfHeaders.length}</strong> 項</span>
          </div>
        </div>
      </div>

      {/* Main Content Dashboard Grid */}
      <div className="p-6 space-y-6">
        {goldenCandidates.length === 0 ? (
          <div className="bg-white rounded-xl border border-gray-200 p-12 text-center shadow-xs">
            <AlertTriangle size={48} className="mx-auto text-amber-500 mb-3 opacity-80" />
            <h3 className="text-lg font-bold text-gray-800">未找到符合條件的 Golden 樣品</h3>
            <p className="text-sm text-gray-500 max-w-md mx-auto mt-1">
              請檢查 DATA 分頁是否有載入測試數據，或嘗試切換科技領域或調整 Config/Station 篩選條件。
            </p>
            <div className="mt-4 flex items-center justify-center gap-2.5 flex-wrap">
              {onImportClick && (
                <button
                  onClick={onImportClick}
                  className="inline-flex items-center gap-2 px-4 py-2 bg-amber-600 text-white rounded-lg text-sm font-semibold hover:bg-amber-700 transition-colors cursor-pointer"
                >
                  <Crown size={16} /> 匯入 Excel 測試資料
                </button>
              )}
              {onImportFolderClick && (
                <button
                  onClick={onImportFolderClick}
                  className="inline-flex items-center gap-2 px-4 py-2 bg-indigo-600 text-white rounded-lg text-sm font-semibold hover:bg-indigo-700 transition-colors cursor-pointer"
                >
                  <FolderUp size={16} /> 匯入資料夾 (全部 Excel)
                </button>
              )}
            </div>
          </div>
        ) : (
          <>
            {/* Top Key Metrics Banner Cards */}
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              {/* #1 Top Golden Candidate Card */}
              <div className="bg-gradient-to-br from-amber-500 to-amber-600 rounded-xl p-4 text-white shadow-md relative overflow-hidden flex flex-col justify-between">
                <div className="absolute right-[-10px] bottom-[-10px] opacity-15 pointer-events-none">
                  <Crown size={110} />
                </div>
                <div>
                  <div className="flex items-center justify-between text-amber-100 text-xs font-semibold uppercase tracking-wider mb-1">
                    <span>🏆 全 Raw Data 首選 Golden 樣品</span>
                    <span className="bg-white/20 px-2 py-0.5 rounded text-[10px]">Rank #1</span>
                  </div>
                  <div className="text-2xl font-black tracking-tight flex items-center gap-2">
                    {goldenCandidates[0].sn}
                  </div>
                  <div className="text-xs text-amber-100/90 mt-1 flex items-center gap-2">
                    <span>Station: {goldenCandidates[0].station}</span>
                    <span>·</span>
                    <span>Config: {goldenCandidates[0].config}</span>
                  </div>
                </div>

                <div className="mt-4 pt-3 border-t border-amber-400/40 flex items-center justify-between">
                  <div>
                    <span className="text-[11px] text-amber-100 block">Golden 綜合指標</span>
                    <span className="text-xl font-bold">{goldenCandidates[0].score} <span className="text-xs font-normal">/ 100</span></span>
                  </div>
                  <div className="text-right">
                    <span className="text-[11px] text-amber-100 block">全測項合格率</span>
                    <span className="text-sm font-bold bg-white/20 px-2 py-0.5 rounded">100% PASS</span>
                  </div>
                </div>
              </div>

              {/* Technologies Included Card */}
              <div className="bg-white rounded-xl border border-gray-200 p-4 shadow-2xs flex flex-col justify-between">
                <div>
                  <div className="flex items-center justify-between text-gray-500 text-xs font-semibold uppercase tracking-wider mb-1">
                    <span className="flex items-center gap-1 text-gray-700 font-bold">
                      <Layers size={14} className="text-amber-500" /> RAW DATA 分析領域範疇
                    </span>
                  </div>
                  <div className="grid grid-cols-2 gap-1.5 mt-2 text-xs font-medium">
                    <span className="flex items-center gap-1 text-gray-700 bg-gray-50 px-2 py-1 rounded">
                      <Radio size={12} className="text-blue-500" /> Cellular: {goldenCandidates[0].domainCounts.cellular}項
                    </span>
                    <span className="flex items-center gap-1 text-gray-700 bg-gray-50 px-2 py-1 rounded">
                      <Wifi size={12} className="text-emerald-500" /> Wi-Fi: {goldenCandidates[0].domainCounts.wifi}項
                    </span>
                    <span className="flex items-center gap-1 text-gray-700 bg-gray-50 px-2 py-1 rounded">
                      <Navigation size={12} className="text-amber-500" /> GPS: {goldenCandidates[0].domainCounts.gps}項
                    </span>
                    <span className="flex items-center gap-1 text-gray-700 bg-gray-50 px-2 py-1 rounded">
                      <Bluetooth size={12} className="text-indigo-500" /> BT: {goldenCandidates[0].domainCounts.bt}項
                    </span>
                  </div>
                </div>
                <div className="mt-2 text-[11px] text-gray-500 bg-amber-50/60 border border-amber-100 p-1.5 rounded text-center font-medium">
                  全介面與多模通訊晶片綜合點檢
                </div>
              </div>

              {/* Median Centering Metric Card */}
              <div className="bg-white rounded-xl border border-gray-200 p-4 shadow-2xs flex flex-col justify-between">
                <div>
                  <div className="flex items-center justify-between text-gray-500 text-xs font-semibold uppercase tracking-wider mb-1">
                    <span className="flex items-center gap-1 text-blue-700 font-bold">
                      <BarChart3 size={14} /> 全大數據中位數離差
                    </span>
                  </div>
                  <div className="text-2xl font-bold text-gray-900 mt-1">
                    ±{goldenCandidates[0].avgCenteringDelta}
                    <span className="text-xs font-normal text-gray-500 ml-1">z-delta</span>
                  </div>
                  <p className="text-xs text-gray-500 mt-1">
                    全領域測項數值貼近數據總體中位數，代表性極佳。
                  </p>
                </div>
                <div className="mt-3 text-[11px] text-emerald-700 bg-emerald-50 px-2.5 py-1 rounded-lg font-medium flex items-center gap-1">
                  <ShieldCheck size={13} /> 完美符合 3-Sigma 中心趨勢
                </div>
              </div>

              {/* Spec Margin Uniformity Card */}
              <div className="bg-white rounded-xl border border-gray-200 p-4 shadow-2xs flex flex-col justify-between">
                <div>
                  <div className="flex items-center justify-between text-gray-500 text-xs font-semibold uppercase tracking-wider mb-1">
                    <span className="flex items-center gap-1 text-emerald-700 font-bold">
                      <Zap size={14} /> 規格餘裕度 (Margin Index)
                    </span>
                  </div>
                  <div className="text-2xl font-bold text-gray-900 mt-1">
                    {goldenCandidates[0].specMarginScore}%
                  </div>
                  <p className="text-xs text-gray-500 mt-1 truncate" title={goldenCandidates[0].lowestMarginItem?.name}>
                    最逼近極限: <strong className="text-gray-800">{goldenCandidates[0].lowestMarginItem?.name.slice(0, 16) || "-"}...</strong>
                  </p>
                </div>
                <div className="mt-3 text-[11px] text-gray-600 bg-gray-50 px-2.5 py-1 rounded-lg font-medium flex items-center justify-between">
                  <span>極限餘裕: {goldenCandidates[0].lowestMarginItem?.marginPct}%</span>
                  <span className="text-[10px] font-bold uppercase text-amber-700 bg-amber-100 px-1.5 py-0.2 rounded">
                    {goldenCandidates[0].lowestMarginItem?.domain}
                  </span>
                </div>
              </div>
            </div>

            {/* Split View: Ranking Table (Left) + Fingerprint Analysis Chart (Right) */}
            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
              {/* Golden Ranking Table (7 cols) */}
              <div className="lg:col-span-7 bg-white rounded-xl border border-gray-200 shadow-2xs overflow-hidden flex flex-col">
                <div className="px-5 py-4 border-b border-gray-200 bg-gray-50/70 flex items-center justify-between">
                  <div className="flex items-center gap-2">
                    <Award size={18} className="text-amber-500" />
                    <h3 className="font-bold text-gray-900 text-sm">
                      Golden 黃金樣品推薦排行榜 (All Raw Data Ranking)
                    </h3>
                  </div>
                  <span className="text-xs text-gray-500">點擊機台查看跨科技特徵指紋</span>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left text-xs border-collapse">
                    <thead>
                      <tr className="bg-gray-100 text-gray-600 uppercase tracking-wider border-b border-gray-200 font-semibold">
                        <th className="py-2.5 px-3 w-12 text-center">名次</th>
                        <th className="py-2.5 px-3">DUT SN</th>
                        <th className="py-2.5 px-3 text-center">Golden 得分</th>
                        <th className="py-2.5 px-3 text-center">標記 CPK</th>
                        <th className="py-2.5 px-3 text-center">合格率</th>
                        <th className="py-2.5 px-3">各領域項數 (Cell/WiFi/GPS/BT)</th>
                        <th className="py-2.5 px-3 text-center">貼近度 / 餘裕</th>
                        <th className="py-2.5 px-3 text-right">操作</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-gray-200">
                      {goldenCandidates.map((c, index) => {
                        const isSelected = selectedCandidate?.sn === c.sn;
                        const isGoldenMarked = selectedGoldenSns.includes(c.sn);
                        return (
                          <tr
                            key={c.sn}
                            onClick={() => setActiveGoldenSn(c.sn)}
                            className={`cursor-pointer transition-colors ${
                              isGoldenMarked
                                ? "bg-amber-50/90 border-l-4 border-l-amber-500 font-medium"
                                : isSelected
                                ? "bg-blue-50/60 border-l-4 border-l-blue-400"
                                : "hover:bg-gray-50"
                            }`}
                          >
                            <td className="py-3 px-3 text-center font-bold">
                              {index === 0 && (
                                <span className="inline-flex items-center justify-center w-6 h-6 rounded-full bg-amber-500 text-white text-xs shadow-xs">
                                  1
                                </span>
                              )}
                              {index === 1 && (
                                <span className="inline-flex items-center justify-center w-6 h-6 rounded-full bg-slate-300 text-slate-800 text-xs font-bold">
                                  2
                                </span>
                              )}
                              {index === 2 && (
                                <span className="inline-flex items-center justify-center w-6 h-6 rounded-full bg-amber-700/70 text-white text-xs">
                                  3
                                </span>
                              )}
                              {index > 2 && <span className="text-gray-500 font-mono">#{index + 1}</span>}
                            </td>
                            <td className="py-3 px-3">
                              <div className="font-bold text-gray-900 font-mono flex items-center gap-1.5">
                                {c.sn}
                                {index === 0 && (
                                  <Crown size={14} className="text-amber-500 fill-amber-400" />
                                )}
                              </div>
                              <div className="text-[10px] text-gray-400 font-sans mt-0.5">
                                {c.station} · {c.config}
                              </div>
                            </td>
                            <td className="py-3 px-3 text-center">
                              <div className="inline-flex flex-col items-center">
                                <span
                                  className={`px-2 py-0.5 rounded-full font-bold text-xs ${
                                    c.score >= 90
                                      ? "bg-emerald-100 text-emerald-800"
                                      : c.score >= 80
                                      ? "bg-amber-100 text-amber-800"
                                      : "bg-gray-100 text-gray-800"
                                  }`}
                                >
                                  {c.score} 分
                                </span>
                                <div className="w-16 bg-gray-200 h-1.5 rounded-full mt-1 overflow-hidden">
                                  <div
                                    className={`h-full rounded-full ${
                                      c.score >= 90
                                        ? "bg-emerald-500"
                                        : c.score >= 80
                                        ? "bg-amber-500"
                                        : "bg-gray-400"
                                    }`}
                                    style={{ width: `${c.score}%` }}
                                  />
                                </div>
                              </div>
                            </td>
                            <td className="py-3 px-3 text-center" onClick={(e) => e.stopPropagation()}>
                              <button
                                type="button"
                                onClick={() => onToggleGoldenSn && onToggleGoldenSn(c.sn)}
                                className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs font-bold transition-all cursor-pointer border shadow-2xs ${
                                  isGoldenMarked
                                    ? "bg-amber-500 text-white border-amber-600 shadow-xs"
                                    : "bg-white text-gray-700 border-gray-300 hover:bg-amber-50 hover:text-amber-800"
                                }`}
                                title={
                                  isGoldenMarked
                                    ? "已打勾標記：將在 CPK 圖表中繪製橘色標示虛線。點擊可取消標記。"
                                    : "點擊打勾標記此台機台為 Golden Sample，並將其數據在 CPK 直方圖中以橘色虛線標示"
                                }
                              >
                                {isGoldenMarked ? (
                                  <>
                                    <CheckSquare size={14} className="text-white fill-amber-600" />
                                    <span>已標記</span>
                                  </>
                                ) : (
                                  <>
                                    <Square size={14} className="text-gray-400" />
                                    <span>標記 CPK</span>
                                  </>
                                )}
                              </button>
                            </td>
                            <td className="py-3 px-3 text-center">
                              <span className="font-bold text-emerald-700 bg-emerald-50 px-2 py-0.5 rounded border border-emerald-200 text-[11px]">
                                {c.passRate}%
                              </span>
                            </td>
                            <td className="py-3 px-3 text-xs text-gray-600">
                              <div className="flex items-center gap-1 text-[11px] font-mono">
                                <span title="Cellular/5G">{c.domainCounts.cellular}</span> /
                                <span title="Wi-Fi" className="text-emerald-700 font-bold">{c.domainCounts.wifi}</span> /
                                <span title="GPS" className="text-amber-700">{c.domainCounts.gps}</span> /
                                <span title="Bluetooth" className="text-indigo-700">{c.domainCounts.bt}</span>
                              </div>
                            </td>
                            <td className="py-3 px-3 text-center text-xs">
                              <div className="text-emerald-700 font-medium">
                                餘裕 {c.specMarginScore}%
                              </div>
                              <div className="text-[10px] text-gray-400">
                                △z: ±{c.avgCenteringDelta}
                              </div>
                            </td>
                            <td className="py-3 px-3 text-right">
                              <button
                                onClick={(e) => {
                                  e.stopPropagation();
                                  handleCopySn(c.sn);
                                }}
                                className="p-1.5 text-gray-400 hover:text-gray-700 hover:bg-gray-200 rounded transition-colors"
                                title="複製 SN 碼"
                              >
                                {copiedSn === c.sn ? <Check size={14} className="text-emerald-600" /> : <Copy size={14} />}
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Selected Golden Sample Fingerprint Chart & Breakdown (5 cols) */}
              <div className="lg:col-span-5 bg-white rounded-xl border border-gray-200 shadow-2xs p-5 flex flex-col justify-between">
                <div>
                  <div className="flex items-center justify-between pb-3 border-b border-gray-200">
                    <div>
                      <div className="text-xs text-amber-600 font-bold uppercase tracking-wider flex items-center gap-1">
                        <Sparkles size={13} /> 黃金樣品 Raw Data 跨領域特徵比對
                      </div>
                      <h4 className="text-base font-bold text-gray-900 mt-0.5 font-mono">
                        {selectedCandidate?.sn || "請選擇機台"}
                      </h4>
                    </div>
                    {selectedCandidate && (
                      <span className="bg-amber-100 text-amber-900 px-3 py-1 rounded-full text-xs font-bold border border-amber-300 shadow-2xs">
                        Golden 得分: {selectedCandidate.score}
                      </span>
                    )}
                  </div>

                  {/* Chart View */}
                  {selectedCandidate ? (
                    <div className="mt-4">
                      <div className="text-xs font-semibold text-gray-700 mb-2 flex items-center justify-between">
                        <span>主測項 (Golden Value vs Median Value)</span>
                        <span className="text-[10px] text-gray-400 font-normal">單位: dBm / dB</span>
                      </div>
                      <div className="h-64 w-full">
                        <ResponsiveContainer width="100%" height="100%">
                          <BarChart data={chartData} margin={{ top: 10, right: 10, left: -20, bottom: 40 }}>
                            <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f3f4f6" />
                            <XAxis
                              dataKey="name"
                              tick={{ fontSize: 9, fill: "#6b7280" }}
                              interval={0}
                              angle={-35}
                              textAnchor="end"
                            />
                            <YAxis tick={{ fontSize: 10, fill: "#6b7280" }} />
                            <Tooltip
                              contentStyle={{
                                backgroundColor: "#ffffff",
                                borderColor: "#e5e7eb",
                                borderRadius: "8px",
                                fontSize: "12px",
                                boxShadow: "0 4px 6px -1px rgba(0, 0, 0, 0.1)",
                              }}
                            />
                            <Legend wrapperStyle={{ fontSize: "11px", paddingTop: "10px" }} />
                            <Bar dataKey="GoldenValue" name="Golden Unit Value" fill="#f59e0b" radius={[4, 4, 0, 0]} />
                            <Bar dataKey="MedianValue" name="Population Median" fill="#94a3b8" radius={[4, 4, 0, 0]} />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>

                      {/* Diagnostic Evaluation Summary */}
                      <div className="mt-4 bg-amber-50/70 border border-amber-200/80 rounded-lg p-3 text-xs text-amber-950 space-y-1.5">
                        <div className="font-bold flex items-center gap-1.5 text-amber-900">
                          <Crown size={14} className="text-amber-600" />
                          全 Raw Data 推薦說明 (Analytical Narrative):
                        </div>
                        <p className="leading-relaxed text-gray-700">
                          機台 <strong className="font-mono text-gray-900">{selectedCandidate.sn}</strong> 涵蓋了 Raw Data 中的
                          <strong className="text-blue-700"> Cellular ({selectedCandidate.domainCounts.cellular}項)</strong>、
                          <strong className="text-emerald-700"> Wi-Fi ({selectedCandidate.domainCounts.wifi}項)</strong>、
                          <strong className="text-amber-700"> GPS ({selectedCandidate.domainCounts.gps}項)</strong> 與
                          <strong className="text-indigo-700"> BT ({selectedCandidate.domainCounts.bt}項)</strong> 全數測試數據。
                          全領域測項離差 z-delta 僅 <span className="font-bold text-amber-900">±{selectedCandidate.avgCenteringDelta}</span>，
                          極致平衡，適合用作跨介面終端測試標準 Golden Standard。
                        </p>
                      </div>
                    </div>
                  ) : (
                    <div className="text-center py-12 text-gray-400 text-xs">
                      請在左側排行榜點選欲檢視特徵的機台
                    </div>
                  )}
                </div>

                {selectedCandidate && (
                  <div className="mt-4 pt-3 border-t border-gray-100 flex items-center justify-between text-xs text-gray-500">
                    <span>測站: <strong className="text-gray-800">{selectedCandidate.station}</strong></span>
                    <span>通過項: <strong className="text-emerald-700">{selectedCandidate.passItems} / {selectedCandidate.totalItems}</strong></span>
                  </div>
                )}
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
}
