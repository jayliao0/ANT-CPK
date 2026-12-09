/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useMemo, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  Save,
  RotateCcw,
  Plus,
  Trash2,
  Upload,
  Download,
  CheckCircle2,
  FileSpreadsheet,
  Check,
  Table as TableIcon,
  HelpCircle,
  Search,
  SlidersHorizontal,
  BarChart3,
  GitCompare,
  TrendingUp,
  Crown,
  ArrowUp,
  ArrowDown,
  GripVertical,
  FolderOpen,
  FolderSync,
  X,
} from "lucide-react";
import { applyStripRule, formatDateTime } from "../utils/formatters";
import {
  AutoFolderConfig,
  defaultAutoFolderConfig,
  tryPickDirectoryHandle,
  loadDirectoryHandle,
  clearDirectoryHandle,
  setCachedFolderFiles,
  getCachedFolderFiles,
  clearCachedFolderFiles,
  isExcelOrCsvFilename,
} from "../utils/folderSync";
export type { AutoFolderConfig };

export interface EnabledTabsConfig {
  chart?: boolean;
  cpk?: boolean;
  compare?: boolean;
  grr?: boolean;
  golden?: boolean;
}

export interface MetadataFieldRule {
  id: string;
  name: string; // 橫欄名稱, e.g. "SN", "Time", "Station", "Mode", "Config", "實測值"
  cell: string; // 儲存格座標或欄位, e.g. "D4", "E1", "D1", "C1", "B2", "D"
  stripRule: string; // 規則(去除), e.g. "", "Start_Time:", "Station_ID:FATP-OTA-RF-CELL_", "Mode:", "Config:"
  visible?: boolean; // 是否在 DATA 分頁顯示 (預設 true)
  timeSource?: "cell" | "fileCreated"; // Time 欄位時間來源: 儲存格座標 或 文件建立時間
}

export interface DataRangeConfig {
  titleRange?: string; // 舊版相容
  maxCol?: string; // 舊版相容
  minCol?: string; // 舊版相容
  measuredCol?: string; // 舊版相容
  itemSearchCol?: string; // 測項規則搜尋欄位, e.g. "B"
}

export interface ItemRule {
  id: string;
  originalName?: string; // 原始名稱 (選填相容)
  displayName: string; // 顯示名稱
  max: string; // MAX
  min: string; // MIN
  rule1: string; // 規則1(包含)
  rule2: string; // 規則2
  rule3: string; // 規則3
  rule4: string; // 規則4
  rule5?: string; // 規則5
  rule6?: string; // 規則6
  exclude?: string; // 排除關鍵字 (多個可用逗號或空白分隔)
}

export interface SubTabConfig {
  id: string;
  name: string; // 子分頁名稱, e.g. "ANT0 TX"
  rule1?: string;
  rule2?: string;
  rule3?: string;
  excludeRule?: string;
  exclude1?: string;
  exclude2?: string;
  exclude3?: string;
  // Aliases for compatibility with SubViewTabRule
  include1?: string;
  include2?: string;
  include3?: string;
  exclude?: string;
}

export type SubViewTabRule = SubTabConfig;

export const defaultSubTabs: SubTabConfig[] = [
  { id: "sub_1", name: "ANT0 TX", rule1: "ANT0", rule2: "TX", rule3: "", excludeRule: "ANT1", exclude1: "ANT1", exclude2: "", exclude3: "", include1: "ANT0", include2: "TX", include3: "", exclude: "ANT1" },
  { id: "sub_2", name: "ANT0 RX", rule1: "ANT0", rule2: "RX", rule3: "", excludeRule: "ANT1", exclude1: "ANT1", exclude2: "", exclude3: "", include1: "ANT0", include2: "RX", include3: "", exclude: "ANT1" },
  { id: "sub_3", name: "ANT1 TX", rule1: "ANT1", rule2: "TX", rule3: "", excludeRule: "ANT0", exclude1: "ANT0", exclude2: "", exclude3: "", include1: "ANT1", include2: "TX", include3: "", exclude: "ANT0" },
];

export interface ModePrefixRule {
  id: string;
  mode: string;
  prefix: string;
  active?: boolean;
  description?: string;
}

export interface LteFullConfig {
  metadataFields: MetadataFieldRule[];
  modePrefix?: string; // 模式/分頁前綴 (Mode Prefix), e.g. "WIFI", "LTE"
  useModePrefix?: boolean; // 是否啟用分頁前綴 (預設 true)
  enabledTabs?: EnabledTabsConfig; // 功能分頁開關設定 (CHART, CPK, Compare, GRR)
  subViewTabs?: SubViewTabRule[]; // 自訂子分頁篩選規則
  subTabs?: SubTabConfig[]; // 相容 subTabs
  modePrefixRules?: ModePrefixRule[]; // 相容舊版
  currentMode?: string;
  currentPrefix?: string;
  dataRange?: DataRangeConfig;
  itemRules: ItemRule[];
  autoFolder?: AutoFolderConfig;
}

export const defaultLteFullConfig: LteFullConfig = {
  metadataFields: [
    { id: "2", name: "Time", cell: "E1", stripRule: "Start_Time:" },
    { id: "1", name: "SN", cell: "D4", stripRule: "" },
    { id: "3", name: "Station", cell: "D1", stripRule: "Station_ID:FATP-OTA-RF-CELL_" },
    { id: "5", name: "Config", cell: "B2", stripRule: "Config:" },
    { id: "6", name: "Result", cell: "", stripRule: "Result:" },
    { id: "4", name: "Mode", cell: "C1", stripRule: "Mode:" },
  ],
  modePrefix: "LTE",
  useModePrefix: true,
  enabledTabs: {
    chart: false,
    cpk: false,
    compare: false,
    grr: false,
    golden: false,
  },
  subViewTabs: defaultSubTabs,
  subTabs: defaultSubTabs,
  currentMode: "LTE",
  currentPrefix: "LTE",
  dataRange: {
    titleRange: "B13到B500",
    maxCol: "G",
    minCol: "F",
    measuredCol: "D",
    itemSearchCol: "B",
  },
  autoFolder: { ...defaultAutoFolderConfig },
  itemRules: [
    {
      id: "r1",
      originalName: "",
      displayName: "B8_LCH_Tx_ANT0",
      max: "24.5",
      min: "21.5",
      rule1: "ANT0",
      rule2: "Tx",
      rule3: "B8",
      rule4: "",
      rule5: "",
      rule6: "",
    },
    {
      id: "r2",
      originalName: "",
      displayName: "B8_MCH_Tx_ANT0",
      max: "24.5",
      min: "21.5",
      rule1: "ANT0",
      rule2: "Tx",
      rule3: "B8",
      rule4: "",
      rule5: "",
      rule6: "",
    },
  ],
};

export const LTE_FULL_CONFIG_STORAGE_KEY = "rf_lte_full_custom_config_v2";

export function getMeasuredCol(config: LteFullConfig): string {
  if (!config) return "D";
  if (config.dataRange?.measuredCol) {
    const clean = config.dataRange.measuredCol.trim();
    const match = clean.match(/^[A-Za-z]+/);
    return match ? match[0].toUpperCase() : clean.toUpperCase();
  }
  if (config.metadataFields) {
    const field = config.metadataFields.find(
      (f) =>
        f.name.trim() === "實測值" ||
        f.name.includes("實測") ||
        f.name.toLowerCase().includes("measured")
    );
    if (field && field.cell) {
      const clean = field.cell.trim();
      const match = clean.match(/^[A-Za-z]+/);
      return match ? match[0].toUpperCase() : clean.toUpperCase();
    }
  }
  return "D";
}

export function loadLteFullConfig(): LteFullConfig {
  try {
    const raw = localStorage.getItem(LTE_FULL_CONFIG_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      let meta: MetadataFieldRule[] = Array.isArray(parsed.metadataFields)
        ? parsed.metadataFields
        : defaultLteFullConfig.metadataFields;

      meta = meta.filter(
        (f) =>
          !f.name.includes("測項規則搜尋欄位") &&
          !f.name.toLowerCase().includes("itemsearchcol") &&
          f.name.trim() !== "實測值" &&
          !f.name.includes("實測") &&
          !f.name.toLowerCase().includes("measured")
      );

      if (
        meta.length > 0 &&
        !meta.some((f) => f.name.trim().toLowerCase() === "result") &&
        !localStorage.getItem("rf_lte_result_migrated_v1")
      ) {
        meta = [...meta, { id: "default_result", name: "Result", cell: "", stripRule: "Result:" }];
        localStorage.setItem("rf_lte_result_migrated_v1", "1");
      } else if (meta.some((f) => f.name.trim().toLowerCase() === "result")) {
        localStorage.setItem("rf_lte_result_migrated_v1", "1");
      }

      const modePrefix =
        parsed.modePrefix ||
        parsed.currentPrefix ||
        (Array.isArray(parsed.modePrefixRules) && parsed.modePrefixRules.find((m: any) => m.active)?.prefix) ||
        defaultLteFullConfig.modePrefix ||
        "LTE";

      const rawTabs =
        Array.isArray(parsed.subTabs) && parsed.subTabs.length > 0
          ? parsed.subTabs
          : Array.isArray(parsed.subViewTabs) && parsed.subViewTabs.length > 0
          ? parsed.subViewTabs
          : defaultSubTabs;

      const normalizedTabs: SubTabConfig[] = rawTabs.map((t: any, idx: number) => {
        const ex1 = t.exclude1 ?? t.exclude ?? t.excludeRule ?? "";
        const ex2 = t.exclude2 ?? "";
        const ex3 = t.exclude3 ?? "";
        return {
          id: t.id || `tab_${idx + 1}`,
          name: t.name || "",
          rule1: t.rule1 ?? t.include1 ?? "",
          rule2: t.rule2 ?? t.include2 ?? "",
          rule3: t.rule3 ?? t.include3 ?? "",
          excludeRule: [ex1, ex2, ex3].filter(Boolean).join(", "),
          exclude1: ex1,
          exclude2: ex2,
          exclude3: ex3,
          include1: t.include1 ?? t.rule1 ?? "",
          include2: t.include2 ?? t.rule2 ?? "",
          include3: t.include3 ?? t.rule3 ?? "",
          exclude: ex1,
        };
      });

      const enabledTabs: EnabledTabsConfig = {
        chart: parsed.enabledTabs?.chart === true,
        cpk: parsed.enabledTabs?.cpk === true,
        compare: parsed.enabledTabs?.compare === true,
        grr: parsed.enabledTabs?.grr === true,
        golden: parsed.enabledTabs?.golden === true,
      };

      return {
        metadataFields: meta,
        modePrefix,
        useModePrefix: parsed.useModePrefix !== false,
        enabledTabs,
        subViewTabs: normalizedTabs,
        subTabs: normalizedTabs,
        modePrefixRules: parsed.modePrefixRules,
        currentMode: modePrefix,
        currentPrefix: modePrefix,
        dataRange: { ...defaultLteFullConfig.dataRange, ...(parsed.dataRange || {}) },
        itemRules: Array.isArray(parsed.itemRules) ? parsed.itemRules : defaultLteFullConfig.itemRules,
        autoFolder: {
          ...defaultAutoFolderConfig,
          ...(parsed.autoFolder || {}),
        },
      };
    }
  } catch (e) {
    console.error("Failed to load LTE config from localStorage", e);
  }
  return {
    ...defaultLteFullConfig,
    autoFolder: { ...defaultAutoFolderConfig },
    metadataFields: defaultLteFullConfig.metadataFields.filter(
      (f) =>
        !f.name.includes("測項規則搜尋欄位") &&
        !f.name.toLowerCase().includes("itemsearchcol")
    ),
  };
}

export function saveLteFullConfig(cfg: LteFullConfig) {
  try {
    localStorage.setItem(LTE_FULL_CONFIG_STORAGE_KEY, JSON.stringify(cfg));
  } catch (e) {
    console.error("Failed to save LTE config to localStorage", e);
  }
}

export function colToIdx(colStr: string): number {
  const clean = (colStr || "").trim().toUpperCase();
  if (!clean) return 0;
  let idx = 0;
  for (let i = 0; i < clean.length; i++) {
    const code = clean.charCodeAt(i);
    if (code >= 65 && code <= 90) {
      idx = idx * 26 + (code - 64);
    }
  }
  return Math.max(0, idx - 1);
}

export function isPlaceholderRule(r: string): boolean {
  if (!r) return true;
  const clean = r.replace(/\u00A0/g, " ").trim().toLowerCase();
  return (
    !clean ||
    /^規則\s*\d+$/i.test(clean) ||
    /^rule\s*\d+$/i.test(clean) ||
    /^排除關鍵字/i.test(clean) ||
    /^例如/i.test(clean)
  );
}

export function parseExcludeKeywords(excludeStr?: string): string[] {
  if (!excludeStr) return [];
  return excludeStr
    .replace(/\u00A0/g, " ")
    .split(/[,;\s]+/)
    .map((k) => k.trim())
    .filter((k) => k.length > 0 && !isPlaceholderRule(k));
}

export function sortItemRules(rules: ItemRule[]): ItemRule[] {
  return [...rules].sort((a, b) => {
    const aActive = [a.rule1, a.rule2, a.rule3, a.rule4, a.rule5, a.rule6]
      .filter((r) => (r || "").trim().length > 0 && !isPlaceholderRule(r)).length;
    const bActive = [b.rule1, b.rule2, b.rule3, b.rule4, b.rule5, b.rule6]
      .filter((r) => (r || "").trim().length > 0 && !isPlaceholderRule(r)).length;
    return bActive - aActive;
  });
}

/**
 * 比對單一規則條件是否符合測項標題
 * 嚴格區分 4G LTE (B頻段) 與 5G NR (n頻段)，確保不會互相混淆 (例如 B1 絕對不會配對到 n1，反之亦然)
 * 同時具備嚴格數字邊界，避免 B1 誤配 B10/B11/B12，ANT1 誤配 ANT10 等問題
 */
export function matchSingleRule(
  cleanTitle: string,
  lowerTitle: string,
  normalizedTitle: string,
  r: string
): boolean {
  const cleanR = (r || "").replace(/\u00A0/g, " ").trim();
  if (!cleanR) return true;
  const lowerR = cleanR.toLowerCase();
  const normR = lowerR.replace(/[_\-\s]+/g, "");
  if (!normR) return true;

  // 1. LTE 頻段比對 (例如 B1, b1, LTE B1, LTE_B1, Band B1, LTE1)
  // 規則明確為 LTE (B) 頻段時，絕不可匹配 5G NR (n) 頻段！
  const lteBandMatch = cleanR.match(/^(?:(?:lte|band)[_\-\s]*)?b(\d+)$/i) || cleanR.match(/^lte[_\-\s]*(\d+)$/i);
  if (lteBandMatch) {
    const num = lteBandMatch[1];
    // 若標題中此頻段明確帶有 5G NR 標識 (如 n1, nr1, 5g1, nr_n1, [nr])，則 LTE 規則判定不符合
    const hasNrPrefix =
      new RegExp(`(?:^|[^a-z0-9])(?:(?:nr|5g)[_\\-\\s]*)?n${num}(?![0-9])`, "i").test(lowerTitle) ||
      new RegExp(`(?:^|[^a-z0-9])(?:nr|5g)[_\\-\\s]*${num}(?![0-9])`, "i").test(lowerTitle) ||
      /(?:\[nr\]|\[5g\]|^5g_|^nr_)/i.test(cleanTitle);

    const bMatch = new RegExp(`(?:^|[^a-z0-9])(?:lte[_\\-\\s]*)?b${num}(?![0-9])`, "i").test(lowerTitle);
    if (hasNrPrefix && !bMatch) {
      return false;
    }

    if (bMatch) return true;

    // 或符合 "band <num>" 但前提是沒有 NR 標識
    if (!hasNrPrefix && new RegExp(`(?:^|[^a-z0-9])band[_\\-\\s]*${num}(?![0-9])`, "i").test(lowerTitle)) {
      return true;
    }
    return false;
  }

  // 2. 5G NR 頻段比對 (例如 n1, N1, NR n1, NR_n1, 5G n1, n77, n78)
  // 規則明確為 NR (n) 頻段時，絕不可匹配 LTE (B) 頻段！
  const nrBandMatch = cleanR.match(/^(?:(?:nr|5g)[_\-\s]*)?n(\d+)$/i) || cleanR.match(/^(?:nr|5g)[_\-\s]*(\d+)$/i);
  if (nrBandMatch) {
    const num = nrBandMatch[1];
    // 必須符合 n<num> 或 nr<num> 且數字後方不可再有其他數字 (避免 n1 匹配到 n12...)
    const nMatch =
      new RegExp(`(?:^|[^a-z0-9])(?:(?:nr|5g)[_\\-\\s]*)?n${num}(?![0-9])`, "i").test(lowerTitle) ||
      new RegExp(`(?:^|[^a-z0-9])(?:nr|5g)[_\\-\\s]*${num}(?![0-9])`, "i").test(lowerTitle);
    return nMatch;
  }

  // 3. 通用 Band <num> 比對 (例如 Band 1)
  const genericBandMatch = cleanR.match(/^band[_\-\s]*(\d+)$/i);
  if (genericBandMatch) {
    const num = genericBandMatch[1];
    const isNrTitle = /(?:\[nr\]|\[5g\]|^5g_|^nr_)/i.test(cleanTitle) || new RegExp(`(?:^|[^a-z0-9])n${num}(?![0-9])`, "i").test(lowerTitle);
    if (isNrTitle) {
      return false;
    }
    return (
      new RegExp(`(?:^|[^a-z0-9])b${num}(?![0-9])`, "i").test(lowerTitle) ||
      new RegExp(`(?:^|[^a-z0-9])band[_\\-\\s]*${num}(?![0-9])`, "i").test(lowerTitle)
    );
  }

  // 4. 天線格式比對 (ANT0, ANT1, ANT 0, ANT_0, Antenna 0, TX_ANT0, RX_ANT0)
  // 具備嚴格數字邊界，避免 ANT1 匹配到 ANT10，同時支援可選的方向前綴 (TX_ANT0 / RX_ANT0)
  const antMatch = cleanR.match(/^(?:(?:tx|rx)[_\-\s]*)?(?:ant|antenna)[_\-\s]*(\d+)$/i);
  if (antMatch) {
    const antNum = antMatch[1];
    const hasAntNum = new RegExp(`(?:^|[^a-z0-9])(?:(?:tx|rx)[_\\-\\s]*)?(?:ant|antenna)[_\\-\\s]*${antNum}(?![0-9])`, "i").test(lowerTitle);
    if (!hasAntNum) return false;

    // 若規則有指定 tx/rx 前綴 (例如 TX_ANT0)，則標題也必須符合該方向且不可為對立方向
    if (/^tx/i.test(cleanR)) {
      const hasRx = /(?:^|[^a-z0-9])rx(?![0-9a-z])/i.test(lowerTitle) || /(?:^|[_\-\s])rx(?:[_\-\s]|$)/i.test(lowerTitle);
      const hasTx = /(?:^|[^a-z0-9])tx(?![0-9a-z])/i.test(lowerTitle) || /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle);
      if (hasRx && !hasTx) return false;
      return hasTx;
    }
    if (/^rx/i.test(cleanR)) {
      const hasTx = /(?:^|[^a-z0-9])tx(?![0-9a-z])/i.test(lowerTitle) || /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle);
      const hasRx = /(?:^|[^a-z0-9])rx(?![0-9a-z])/i.test(lowerTitle) || /(?:^|[_\-\s])rx(?:[_\-\s]|$)/i.test(lowerTitle);
      if (hasTx && !hasRx) return false;
      return hasRx;
    }
    return true;
  }

  // 5. 頻道 (LCH / MCH / HCH 與 L / M / H) 比對
  const isLchRule = /^(?:lch|low|bottom)$/i.test(normR) || normR === "l";
  if (isLchRule) {
    return (
      /(?:^|[^a-z0-9])lch(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[^a-z0-9])low(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[_\-\s(\[])l(?:[_\-\s)\]]|$)/i.test(lowerTitle)
    );
  }

  const isMchRule = /^(?:mch|mid|middle|center)$/i.test(normR) || normR === "m";
  if (isMchRule) {
    return (
      /(?:^|[^a-z0-9])mch(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[^a-z0-9])mid(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[^a-z0-9])middle(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[_\-\s(\[])m(?:[_\-\s)\]]|$)/i.test(lowerTitle)
    );
  }

  const isHchRule = /^(?:hch|high|top)$/i.test(normR) || normR === "h";
  if (isHchRule) {
    return (
      /(?:^|[^a-z0-9])hch(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[^a-z0-9])high(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[_\-\s(\[])h(?:[_\-\s)\]]|$)/i.test(lowerTitle)
    );
  }

  // 6. 傳輸方向 TX (發射) 比對 (TX, Tx, TXPWR, Transmit)
  // 嚴格排除 RX / Rx_Power 等接收測項，絕不能將 RX 誤判為 TX！
  const isTxRule = /^(?:tx|txpwr|transmit)$/i.test(normR);
  if (isTxRule) {
    const hasRx =
      /(?:^|[^a-z0-9])rx(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[_\-\s])rx(?:[_\-\s]|$)/i.test(lowerTitle) ||
      /(?:^|[_\-\s])(?:sens|sensitivity|receive|rssi)(?:[_\-\s]|$)/i.test(lowerTitle);

    const hasTx =
      /(?:^|[^a-z0-9])tx(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle) ||
      /(?:^|[_\-\s])txpwr(?:[_\-\s]|$)/i.test(lowerTitle) ||
      /(?:^|[_\-\s])transmit(?:[_\-\s]|$)/i.test(lowerTitle);

    if (hasRx && !hasTx) {
      return false;
    }
    return hasTx;
  }

  // 6.1 傳輸方向 RX (接收) 比對 (RX, Rx, Sens, Sensitivity, Receive, RSSI)
  // 嚴格排除 TX / Tx_Max_power 等發射測項，絕不能將 TX 誤判為 RX！
  const isRxRule = /^(?:rx|sens|sensitivity|receive|rssi)$/i.test(normR);
  if (isRxRule) {
    const hasTx =
      /(?:^|[^a-z0-9])tx(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle) ||
      /(?:^|[_\-\s])txpwr(?:[_\-\s]|$)/i.test(lowerTitle) ||
      /(?:^|[_\-\s])transmit(?:[_\-\s]|$)/i.test(lowerTitle);

    const hasRx =
      /(?:^|[^a-z0-9])rx(?![0-9a-z])/i.test(lowerTitle) ||
      /(?:^|[_\-\s])rx(?:[_\-\s]|$)/i.test(lowerTitle) ||
      /(?:^|[_\-\s])(?:sens|sensitivity|receive|rssi)(?:[_\-\s]|$)/i.test(lowerTitle);

    if (hasTx && !hasRx) {
      return false;
    }
    return hasRx;
  }

  // 6.2 獨立功率 (Power) 規則比對 (僅當使用者規則明確填寫 power / pwr 時)
  const isPowerRule = /^(?:power|pwr)$/i.test(normR);
  if (isPowerRule) {
    return (
      /(?:^|[_\-\s])power(?:[_\-\s]|$)/i.test(lowerTitle) ||
      /(?:^|[_\-\s])pwr(?:[_\-\s]|$)/i.test(lowerTitle)
    );
  }

  // 7. 若規則字尾包含數字 (例如 BW10, RB12)，檢查數字邊界以避免誤判
  const endsWithDigit = normR.match(/^([a-z]+)(\d+)$/);
  if (endsWithDigit) {
    const prefix = endsWithDigit[1];
    const digits = endsWithDigit[2];
    return new RegExp(`(?:^|[^a-z0-9])${prefix}[_\\-\\s]*${digits}(?![0-9])`, "i").test(lowerTitle);
  }

  // 8. 一般字串包含比對
  return lowerTitle.includes(lowerR) || normalizedTitle.includes(normR);
}

export function matchItemRule(
  rawTitle: string,
  rules: ItemRule[],
  preSortedRules?: ItemRule[]
): ItemRule | undefined {
  if (!rawTitle || !rules || rules.length === 0) return undefined;
  const cleanTitle = rawTitle.replace(/\u00A0/g, " ").trim();
  const lowerTitle = cleanTitle.toLowerCase();
  const normalizedTitle = lowerTitle.replace(/[_\-\s]+/g, "");

  // 優先比對條件較多、更具體的規則 (例如同時符合 4 個條件 > 3 個條件 > 2 個條件)
  const sortedRules = preSortedRules || sortItemRules(rules);

  for (const itemRule of sortedRules) {
    const activeRules = [
      itemRule.rule1,
      itemRule.rule2,
      itemRule.rule3,
      itemRule.rule4,
      itemRule.rule5,
      itemRule.rule6,
    ]
      .map((r) => (r || "").replace(/\u00A0/g, " ").trim())
      .filter((r) => r.length > 0 && !isPlaceholderRule(r));

    const activeExcludes = parseExcludeKeywords(itemRule.exclude);
    const isExcluded =
      activeExcludes.length > 0 &&
      activeExcludes.some((ex) =>
        matchSingleRule(cleanTitle, lowerTitle, normalizedTitle, ex)
      );
    if (isExcluded) {
      continue;
    }

    // 0. 僅當未設定任何包含規則 (規則1~6皆空) 時，才允許直接以顯示名稱或原始名稱完全相等命中
    if (activeRules.length === 0) {
      if (
        itemRule.displayName &&
        (itemRule.displayName.trim().toLowerCase() === lowerTitle ||
          (normalizedTitle.length > 0 &&
            itemRule.displayName.trim().toLowerCase().replace(/[_\-\s]+/g, "") === normalizedTitle))
      ) {
        return itemRule;
      }

      if (
        itemRule.originalName &&
        (itemRule.originalName.trim().toLowerCase() === lowerTitle ||
          (normalizedTitle.length > 0 &&
            itemRule.originalName.trim().toLowerCase().replace(/[_\-\s]+/g, "") === normalizedTitle))
      ) {
        return itemRule;
      }
    }

    if (activeRules.length > 0) {
      const allMatched = activeRules.every((r) =>
        matchSingleRule(cleanTitle, lowerTitle, normalizedTitle, r)
      );
      if (allMatched) {
        // 額外嚴格一致性防護（避免規則設定過於寬鬆時產生反向衝突）：
        // 1. 方向 (TX vs RX) 一致性防護：
        // 若 displayName 明確帶有 TX (且無 RX)，而標題為明確 RX (且無 TX)，絕不匹配！
        const dispLower = (itemRule.displayName || "").toLowerCase();
        const dispHasTx = /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(dispLower);
        const dispHasRx = /(?:^|[_\-\s])rx(?:[_\-\s]|$)/i.test(dispLower);
        const titleHasTx =
          /(?:^|[^a-z0-9])tx(?![0-9a-z])/i.test(lowerTitle) ||
          /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle);
        const titleHasRx =
          /(?:^|[^a-z0-9])rx(?![0-9a-z])/i.test(lowerTitle) ||
          /(?:^|[_\-\s])rx(?:[_\-\s]|$)/i.test(lowerTitle) ||
          /(?:^|[_\-\s])(?:sens|sensitivity|receive|rssi)(?:[_\-\s]|$)/i.test(lowerTitle);

        if (dispHasTx && !dispHasRx && titleHasRx && !titleHasTx) {
          continue;
        }
        if (dispHasRx && !dispHasTx && titleHasTx && !titleHasRx) {
          continue;
        }

        // 2. 天線編號一致性防護：
        // 若 displayName 明確帶有 ANT0，而標題帶有 ANT1 (或反之)，絕不匹配！
        const dispAntMatch = dispLower.match(/(?:ant|antenna)[_\-\s]*(\d+)(?![0-9])/i);
        const titleAntMatch = lowerTitle.match(/(?:ant|antenna)[_\-\s]*(\d+)(?![0-9])/i);
        if (dispAntMatch && titleAntMatch && dispAntMatch[1] !== titleAntMatch[1]) {
          continue;
        }

        // 3. 頻道 (L / M / H) 一致性防護：
        const dispChMatch = dispLower.match(/(?:^|[_\-\s])([lmh])(?:ch)?(?:[_\-\s]|$)/i);
        const titleChMatch = lowerTitle.match(/(?:^|[_\-\s])([lmh])(?:ch)?(?:[_\-\s]|$)/i);
        if (
          dispChMatch &&
          titleChMatch &&
          dispChMatch[1].toLowerCase() !== titleChMatch[1].toLowerCase()
        ) {
          continue;
        }

        return itemRule;
      }
    }
  }

  return undefined;
}

export function parseTitleRange(str: string): {
  col: string;
  colIdx: number;
  startRow: number;
  endRow: number;
} {
  const clean = (str || "").trim().replace(/\s+/g, "");
  const match = clean.match(/^([A-Za-z]+)(\d+)(?:到|:|至|-|~)([A-Za-z]+)?(\d+)$/i);
  if (match) {
    const col = match[1].toUpperCase();
    const start = parseInt(match[2], 10);
    const end = parseInt(match[4], 10);
    const colIdx = colToIdx(col);
    return {
      col,
      colIdx,
      startRow: Math.min(start, end),
      endRow: Math.max(start, end),
    };
  }
  const matchRowOnly = clean.match(/^(\d+)(?:到|:|至|-|~)(\d+)$/);
  if (matchRowOnly) {
    const start = parseInt(matchRowOnly[1], 10);
    const end = parseInt(matchRowOnly[2], 10);
    return {
      col: "B",
      colIdx: 1,
      startRow: Math.min(start, end),
      endRow: Math.max(start, end),
    };
  }
  return { col: "B", colIdx: 1, startRow: 13, endRow: 255 };
}

export function sortMetadataHeaders(fieldNames: string[], preferredOrder?: string[]): string[] {
  const fallbackOrder = ["Time", "SN", "Station", "Config", "Result", "Mode"];
  const priorityOrder =
    preferredOrder && preferredOrder.length > 0
      ? [...preferredOrder, ...fallbackOrder]
      : fallbackOrder;
  const result: string[] = [];
  const remaining = [...fieldNames];

  for (const p of priorityOrder) {
    const cleanP = (p || "").trim().toLowerCase();
    if (!cleanP) continue;
    const idx = remaining.findIndex((n) => n.trim().toLowerCase() === cleanP);
    if (idx !== -1) {
      const [item] = remaining.splice(idx, 1);
      if (!result.includes(item)) {
        result.push(item);
      }
    }
  }

  // Append remaining custom metadata fields
  for (const rem of remaining) {
    if (!result.includes(rem)) {
      result.push(rem);
    }
  }

  return result;
}

export interface LteSettingViewProps {
  config: LteFullConfig;
  onConfigChange: (newConfig: LteFullConfig) => void;
  onApplyAndReturnToData: () => void;
  modePrefix?: string;
  onModePrefixChange?: (prefix: string) => void;
}

export default function LteSettingView({
  config,
  onConfigChange,
  onApplyAndReturnToData,
  modePrefix,
  onModePrefixChange,
}: LteSettingViewProps) {
  const [localConfig, setLocalConfig] = useState<LteFullConfig>(config);
  const [successMsg, setSuccessMsg] = useState<string>("");
  const [ruleSearchQuery, setRuleSearchQuery] = useState<string>("");
  const [dragMetaIdx, setDragMetaIdx] = useState<number | null>(null);
  const [dragOverMetaIdx, setDragOverMetaIdx] = useState<number | null>(null);

  useEffect(() => {
    setLocalConfig(config);
  }, [config]);

  const updateConfig = (newConfig: LteFullConfig, notify = true) => {
    setLocalConfig(newConfig);
    saveLteFullConfig(newConfig);
    if (notify) {
      onConfigChange(newConfig);
    }
  };

  const filteredItemRules = useMemo(() => {
    if (!ruleSearchQuery.trim()) {
      return localConfig.itemRules.map((rule, idx) => ({ rule, realIndex: idx }));
    }
    const q = ruleSearchQuery.toLowerCase().trim();
    return localConfig.itemRules
      .map((rule, idx) => ({ rule, realIndex: idx }))
      .filter(({ rule }) => {
        const searchStr = [
          rule.displayName,
          rule.originalName,
          rule.max,
          rule.min,
          rule.rule1,
          rule.rule2,
          rule.rule3,
          rule.rule4,
          rule.rule5,
          rule.rule6,
          rule.exclude,
        ]
          .filter(Boolean)
          .join(" ")
          .toLowerCase();
        return searchStr.includes(q);
      });
  }, [localConfig.itemRules, ruleSearchQuery]);
  const [testResult, setTestResult] = useState<{
    fileName: string;
    extractedMetadata: Record<string, string>;
    itemsExtractedCount: number;
    sampleItems: { name: string; val: string; min: string; max: string }[];
  } | null>(null);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const testFileInputRef = useRef<HTMLInputElement>(null);
  const itemRulesFileInputRef = useRef<HTMLInputElement>(null);
  const fallbackFolderInputRef = useRef<HTMLInputElement>(null);

  const [boundHandleName, setBoundHandleName] = useState<string>("");
  const [cachedFolderInfo, setCachedFolderInfo] = useState<{ folderName: string; count: number } | null>(null);

  const refreshFolderBindingStatus = async (includeSubs?: boolean) => {
    const handle = await loadDirectoryHandle("lte");
    if (handle) {
      setBoundHandleName(handle.name || "已選取資料夾");
    } else {
      setBoundHandleName("");
    }
    const cached = getCachedFolderFiles(
      "lte",
      includeSubs ?? (localConfig.autoFolder?.includeSubfolders !== false)
    );
    if (cached) {
      setCachedFolderInfo({ folderName: cached.folderName, count: cached.files.length });
    } else {
      setCachedFolderInfo(null);
    }
  };

  useEffect(() => {
    refreshFolderBindingStatus(localConfig.autoFolder?.includeSubfolders !== false);
  }, [localConfig.autoFolder?.includeSubfolders]);

  const handleAutoFolderChange = (patch: Partial<AutoFolderConfig>) => {
    const current: AutoFolderConfig = {
      ...defaultAutoFolderConfig,
      ...(localConfig.autoFolder || {}),
    };
    const updatedAuto: AutoFolderConfig = { ...current, ...patch };
    updateConfig({ ...localConfig, autoFolder: updatedAuto });
  };

  const handlePickAutoFolder = async () => {
    const res = await tryPickDirectoryHandle("lte");
    if (res.status === "handle") {
      setBoundHandleName(res.folderName);
      setCachedFolderInfo(null);
      handleAutoFolderChange({
        enabled: true,
        folderPath: res.folderName,
      });
      setSuccessMsg(`已選擇並授權資料夾「${res.folderName}」，可前往 DATA 分頁點擊「自動讀取」！`);
      setTimeout(() => setSuccessMsg(""), 4000);
    } else if (res.status === "use_fallback") {
      fallbackFolderInputRef.current?.click();
    }
  };

  const handleFallbackFolderInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const fileList = (e.target.files ? Array.from(e.target.files) : []) as File[];
    if (fileList.length === 0) return;

    const firstRel = (fileList[0] as any).webkitRelativePath as string | undefined;
    const folderName =
      (firstRel && firstRel.split("/")[0]) ||
      localConfig.autoFolder?.folderPath ||
      "已選取資料夾";

    const excelFiles = fileList.filter((f) => isExcelOrCsvFilename(f.name));
    setCachedFolderFiles("lte", folderName, excelFiles);
    clearDirectoryHandle("lte");
    setBoundHandleName("");
    setCachedFolderInfo({ folderName, count: excelFiles.length });

    handleAutoFolderChange({
      enabled: true,
      folderPath: folderName,
    });
    setSuccessMsg(
      `已選取資料夾「${folderName}」（偵測到 ${excelFiles.length} 個 Excel/CSV 檔案），可於 DATA 分頁點擊「自動讀取」！`
    );
    setTimeout(() => setSuccessMsg(""), 4500);
    if (e.target) e.target.value = "";
  };

  const handleClearAutoFolder = async () => {
    await clearDirectoryHandle("lte");
    clearCachedFolderFiles("lte");
    setBoundHandleName("");
    setCachedFolderInfo(null);
    handleAutoFolderChange({
      folderPath: "",
    });
  };

  const handleMetadataChange = (index: number, key: keyof MetadataFieldRule, val: any) => {
    const updated = [...localConfig.metadataFields];
    updated[index] = { ...updated[index], [key]: val };
    const newConfig = { ...localConfig, metadataFields: updated };
    updateConfig(newConfig);
  };

  const handleAddMetadataRow = () => {
    const newConfig = {
      ...localConfig,
      metadataFields: [
        ...localConfig.metadataFields,
        {
          id: Date.now().toString(),
          name: "New_Field",
          cell: "A1",
          stripRule: "",
        },
      ],
    };
    updateConfig(newConfig);
  };

  const handleDeleteMetadataRow = (index: number) => {
    const newConfig = {
      ...localConfig,
      metadataFields: localConfig.metadataFields.filter((_, i) => i !== index),
    };
    updateConfig(newConfig);
  };

  const handleMoveMetadataRow = (fromIndex: number, toIndex: number) => {
    if (
      fromIndex === toIndex ||
      fromIndex < 0 ||
      toIndex < 0 ||
      fromIndex >= localConfig.metadataFields.length ||
      toIndex >= localConfig.metadataFields.length
    ) {
      return;
    }
    const updated = [...localConfig.metadataFields];
    const [moved] = updated.splice(fromIndex, 1);
    updated.splice(toIndex, 0, moved);
    updateConfig({ ...localConfig, metadataFields: updated });
  };

  const handleDataRangeChange = (key: keyof DataRangeConfig, val: string) => {
    const newConfig = {
      ...localConfig,
      dataRange: { ...localConfig.dataRange, [key]: val },
    };
    updateConfig(newConfig);
  };

  const handleMeasuredColChange = (val: string) => {
    const cleanVal = val.toUpperCase().trim();
    const newConfig = {
      ...localConfig,
      dataRange: { ...localConfig.dataRange, measuredCol: cleanVal || "D" },
    };
    updateConfig(newConfig);
  };

  const handleToggleTab = (tabKey: keyof EnabledTabsConfig, enabled: boolean) => {
    const currentEnabled = localConfig.enabledTabs || {
      chart: false,
      cpk: false,
      compare: false,
      grr: false,
      golden: false,
    };
    const newConfig: LteFullConfig = {
      ...localConfig,
      enabledTabs: {
        ...currentEnabled,
        [tabKey]: enabled,
      },
    };
    updateConfig(newConfig);
  };

  const handleToggleUseModePrefix = (enabled: boolean) => {
    const newConfig: LteFullConfig = {
      ...localConfig,
      useModePrefix: enabled,
    };
    updateConfig(newConfig);
  };

  const handleModePrefixChange = (val: string) => {
    const cleanVal = val.toUpperCase().trim();
    const newConfig: LteFullConfig = {
      ...localConfig,
      modePrefix: cleanVal,
      currentPrefix: cleanVal,
      currentMode: cleanVal,
    };
    updateConfig(newConfig);
    if (onModePrefixChange) {
      onModePrefixChange(cleanVal);
    }
  };

  const handleSelectTemplate = (tmpl: string) => {
    const cleanVal = tmpl.toUpperCase().trim();
    const newConfig: LteFullConfig = {
      ...localConfig,
      modePrefix: cleanVal,
      currentPrefix: cleanVal,
      currentMode: cleanVal,
    };
    updateConfig(newConfig);
    if (onModePrefixChange) {
      onModePrefixChange(cleanVal);
    }
  };

  const handleAddSubViewTab = () => {
    const currentList = localConfig.subViewTabs || localConfig.subTabs || [];
    const newTab: SubTabConfig = {
      id: `tab_${Date.now()}`,
      name: `NEW_TAB_${currentList.length + 1}`,
      rule1: "",
      rule2: "",
      rule3: "",
      excludeRule: "",
      exclude1: "",
      exclude2: "",
      exclude3: "",
      include1: "",
      include2: "",
      include3: "",
      exclude: "",
    };
    const updated = [...currentList, newTab];
    const newConfig: LteFullConfig = {
      ...localConfig,
      subViewTabs: updated,
      subTabs: updated,
    };
    updateConfig(newConfig);
  };

  const handleSubViewTabChange = (index: number, key: keyof SubTabConfig, val: string) => {
    const currentList = [...(localConfig.subViewTabs || localConfig.subTabs || [])];
    const item = { ...currentList[index], [key]: val };
    if (key === "include1") item.rule1 = val;
    if (key === "rule1") item.include1 = val;
    if (key === "include2") item.rule2 = val;
    if (key === "rule2") item.include2 = val;
    if (key === "include3") item.rule3 = val;
    if (key === "rule3") item.include3 = val;
    if (key === "exclude1") {
      item.exclude = val;
      item.excludeRule = [val, item.exclude2 || "", item.exclude3 || ""].filter(Boolean).join(", ");
    }
    if (key === "exclude2" || key === "exclude3") {
      item.excludeRule = [item.exclude1 || item.exclude || "", item.exclude2 || "", item.exclude3 || ""].filter(Boolean).join(", ");
    }
    if (key === "exclude") {
      item.exclude1 = val;
      item.excludeRule = [val, item.exclude2 || "", item.exclude3 || ""].filter(Boolean).join(", ");
    }
    if (key === "excludeRule") {
      item.exclude1 = val;
      item.exclude = val;
    }
    currentList[index] = item;
    const newConfig: LteFullConfig = {
      ...localConfig,
      subViewTabs: currentList,
      subTabs: currentList,
    };
    updateConfig(newConfig);
  };

  const handleDeleteSubViewTab = (index: number) => {
    const currentList = localConfig.subViewTabs || localConfig.subTabs || [];
    const updated = currentList.filter((_, i) => i !== index);
    const newConfig: LteFullConfig = {
      ...localConfig,
      subViewTabs: updated,
      subTabs: updated,
    };
    updateConfig(newConfig);
  };

  const handleItemRuleChange = (index: number, key: keyof ItemRule, val: string) => {
    const updated = [...localConfig.itemRules];
    updated[index] = { ...updated[index], [key]: val };
    const newConfig = { ...localConfig, itemRules: updated };
    updateConfig(newConfig);
  };

  const handleAddItemRule = () => {
    const newConfig = {
      ...localConfig,
      itemRules: [
        ...localConfig.itemRules,
        {
          id: Date.now().toString(),
          originalName: "",
          displayName: "",
          max: "",
          min: "",
          rule1: "",
          rule2: "",
          rule3: "",
          rule4: "",
          rule5: "",
          rule6: "",
          exclude: "",
        },
      ],
    };
    updateConfig(newConfig);
  };

  const handleDeleteItemRule = (index: number) => {
    const newConfig = {
      ...localConfig,
      itemRules: localConfig.itemRules.filter((_, i) => i !== index),
    };
    updateConfig(newConfig);
  };

  const handleSave = () => {
    updateConfig(localConfig);
    setSuccessMsg("LTE 讀取設定已儲存！匯入 Excel 時將先依據此規則篩選，符合才匯入。");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  const handleReset = () => {
    updateConfig(defaultLteFullConfig);
    setSuccessMsg("已還原為標準設定 (包含模式與分頁前贅、橫欄座標與測項規則)！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  // 匯出設定成 Excel
  // 匯出設定成 Excel
  const handleExportConfigExcel = () => {
    const currentSubTabs = localConfig.subViewTabs || localConfig.subTabs || [];
    const modePrefixRulesToExport =
      localConfig.modePrefixRules && localConfig.modePrefixRules.length > 0
        ? localConfig.modePrefixRules
        : [
            {
              id: "mp_default",
              mode: localConfig.modePrefix || "LTE",
              prefix: localConfig.modePrefix || "LTE",
              active: true,
              description: "模式/分頁前綴",
            },
          ];

    const topRows = [
      ["橫欄名稱", "儲存格座標", "規則(去除)", "時間來源"],
      ...localConfig.metadataFields.map((f) => [
        f.name,
        f.cell,
        f.stripRule,
        f.timeSource === "fileCreated" ? "文件建立時間" : "",
      ]),
      [],
      ["模式/分頁前綴", "前綴值", "啟用", "描述"],
      ...modePrefixRulesToExport.map((m) => [
        m.mode,
        m.prefix,
        m.active ? "YES" : "NO",
        m.description || "",
      ]),
      [],
      ["子分頁名稱", "規則1(包含)", "規則2(包含)", "規則3(包含)", "排除關鍵字 1", "排除關鍵字 2", "排除關鍵字 3"],
      ...currentSubTabs.map((t) => [
        t.name,
        t.rule1 || t.include1 || "",
        t.rule2 || t.include2 || "",
        t.rule3 || t.include3 || "",
        t.exclude1 || t.exclude || t.excludeRule || "",
        t.exclude2 || "",
        t.exclude3 || "",
      ]),
      [],
      ["顯示名稱", "MIN", "MAX", "規則1(包含)", "規則2", "規則3", "規則4", "規則5", "規則6", "排除關鍵字"],
      ...localConfig.itemRules.map((r) => [
        r.displayName,
        r.min,
        r.max,
        r.rule1,
        r.rule2,
        r.rule3,
        r.rule4 || "",
        r.rule5 || "",
        r.rule6 || "",
        r.exclude || "",
      ]),
    ];

    const ws = XLSX.utils.aoa_to_sheet(topRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "LTE_Setting");
    XLSX.writeFile(wb, "LTE_Setting_Config.xlsx");
  };

  // 匯入設定檔 Excel
  const handleImportConfigExcel = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, {
          type: "binary",
          cellFormula: false,
          cellHTML: false,
          cellStyles: false,
        });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const data = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });

        const newMeta: MetadataFieldRule[] = [];
        const newModePrefix: ModePrefixRule[] = [];
        const newSubTabs: SubTabConfig[] = [];
        const newItemRules: ItemRule[] = [];

        let currentSection: "meta" | "range" | "modePrefix" | "subTabs" | "items" = "meta";
        let isLegacyItemsFormat = false;

        for (let r = 0; r < data.length; r++) {
          const row = data[r];
          if (!row || row.length === 0) continue;
          const col0 = String(row[0] || "").trim();

          if (col0 === "橫欄名稱") {
            currentSection = "meta";
            continue;
          }
          if (
            col0 === "模式" ||
            col0 === "模式名稱" ||
            col0 === "模式/分頁前綴" ||
            col0.includes("分頁前")
          ) {
            currentSection = "modePrefix";
            continue;
          }
          if (col0 === "子分頁名稱" || col0 === "子分頁篩選規則" || col0.includes("子分頁")) {
            currentSection = "subTabs";
            continue;
          }
          if (col0 === "橫欄匯入數據") {
            currentSection = "range";
            continue;
          }
          if (col0 === "顯示名稱") {
            currentSection = "items";
            isLegacyItemsFormat = false;
            continue;
          }
          if (col0 === "原始名稱") {
            currentSection = "items";
            isLegacyItemsFormat = true;
            continue;
          }

          if (currentSection === "meta" && col0) {
            if (col0 === "實測值" || col0.includes("實測")) {
              continue;
            }
            const tsRaw = String(row[3] || "").trim().toLowerCase();
            newMeta.push({
              id: (r + 1).toString(),
              name: col0,
              cell: String(row[1] || "").trim().toUpperCase(),
              stripRule: String(row[2] || "").trim(),
              ...(tsRaw === "filecreated" || tsRaw.includes("建立時間")
                ? { timeSource: "fileCreated" as const }
                : {}),
            });
          } else if (currentSection === "modePrefix" && col0) {
            const modeVal = col0;
            const prefixVal = String(row[1] || col0).trim();
            const isActive =
              String(row[2] || "").trim().toUpperCase() === "YES" ||
              String(row[2] || "").trim() === "是" ||
              newModePrefix.length === 0;
            const desc = String(row[3] || "").trim();
            newModePrefix.push({
              id: `mp_${r}`,
              mode: modeVal,
              prefix: prefixVal,
              active: isActive,
              description: desc,
            });
          } else if (currentSection === "subTabs" && col0) {
            const tabName = col0;
            const r1 = String(row[1] || "").trim();
            const r2 = String(row[2] || "").trim();
            const r3 = String(row[3] || "").trim();
            const ex1 = String(row[4] || "").trim();
            const ex2 = String(row[5] || "").trim();
            const ex3 = String(row[6] || "").trim();
            const combinedExclude = [ex1, ex2, ex3].filter(Boolean).join(", ");
            newSubTabs.push({
              id: `tab_${r}`,
              name: tabName,
              rule1: r1,
              rule2: r2,
              rule3: r3,
              excludeRule: combinedExclude,
              exclude1: ex1,
              exclude2: ex2,
              exclude3: ex3,
              include1: r1,
              include2: r2,
              include3: r3,
              exclude: ex1,
            });
          } else if (currentSection === "range") {
            // 舊版相容
          } else if (currentSection === "items" && col0) {
            if (isLegacyItemsFormat) {
              newItemRules.push({
                id: (r + 1).toString(),
                originalName: col0,
                displayName: String(row[1] || "").trim(),
                min: String(row[2] || "").trim(),
                max: String(row[3] || "").trim(),
                rule1: String(row[4] || "").trim(),
                rule2: String(row[5] || "").trim(),
                rule3: String(row[6] || "").trim(),
                rule4: String(row[7] || "").trim(),
                rule5: String(row[8] || "").trim(),
                rule6: String(row[9] || "").trim(),
                exclude: String(row[10] || "").trim(),
              });
            } else {
              newItemRules.push({
                id: (r + 1).toString(),
                originalName: "",
                displayName: col0,
                min: String(row[1] || "").trim(),
                max: String(row[2] || "").trim(),
                rule1: String(row[3] || "").trim(),
                rule2: String(row[4] || "").trim(),
                rule3: String(row[5] || "").trim(),
                rule4: String(row[6] || "").trim(),
                rule5: String(row[7] || "").trim(),
                rule6: String(row[8] || "").trim(),
                exclude: String(row[9] || "").trim(),
              });
            }
          }
        }

        if (newMeta.length > 0 || newModePrefix.length > 0 || newSubTabs.length > 0 || newItemRules.length > 0) {
          const activeMp = newModePrefix.find((m) => m.active) || newModePrefix[0];
          const importedPrefix = activeMp ? (activeMp.prefix || activeMp.mode) : (localConfig.modePrefix || "LTE");
          const updated: LteFullConfig = {
            metadataFields: newMeta.length > 0 ? newMeta : localConfig.metadataFields,
            modePrefixRules: newModePrefix.length > 0 ? newModePrefix : localConfig.modePrefixRules,
            modePrefix: importedPrefix,
            currentMode: activeMp ? activeMp.mode : localConfig.currentMode,
            currentPrefix: importedPrefix,
            subViewTabs: newSubTabs.length > 0 ? newSubTabs : localConfig.subViewTabs,
            subTabs: newSubTabs.length > 0 ? newSubTabs : localConfig.subTabs,
            itemRules: newItemRules.length > 0 ? newItemRules : localConfig.itemRules,
            autoFolder: localConfig.autoFolder,
          };
          setLocalConfig(updated);
          saveLteFullConfig(updated);
          onConfigChange(updated);
          if (onModePrefixChange) {
            onModePrefixChange(importedPrefix);
          }
          setSuccessMsg("已成功從 Excel 匯入設定表格 (包含模式與分頁前綴及子分頁規則)！");
          setTimeout(() => setSuccessMsg(""), 3500);
        }
      } catch (err: any) {
        alert("設定檔匯入失敗: " + (err.message || String(err)));
      }
    };
    reader.readAsBinaryString(file as Blob);
  };

  // 匯出第 3 區塊「測項規則與名稱對照」成 Excel
  const handleExportItemRulesExcel = () => {
    const headerRow = [
      "顯示名稱",
      "MIN",
      "MAX",
      "規則1(包含)",
      "規則2",
      "規則3",
      "規則4",
      "規則5",
      "規則6",
      "排除關鍵字",
    ];
    const dataRows = localConfig.itemRules.map((r) => [
      r.displayName,
      r.min,
      r.max,
      r.rule1,
      r.rule2,
      r.rule3,
      r.rule4 || "",
      r.rule5 || "",
      r.rule6 || "",
      r.exclude || "",
    ]);

    const ws = XLSX.utils.aoa_to_sheet([headerRow, ...dataRows]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Item_Rules");
    XLSX.writeFile(wb, "LTE_Item_Rules.xlsx");
  };

  // 從 Excel 匯入並新增/合併「測項規則與名稱對照」
  const handleImportItemRulesExcel = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: "binary" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rawData = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });

        if (!rawData || rawData.length === 0) {
          alert("上傳之檔案無資料！");
          return;
        }

        let startRowIdx = 0;
        const colMap = {
          displayName: 0,
          max: 1,
          min: 2,
          rule1: 3,
          rule2: 4,
          rule3: 5,
          rule4: 6,
          rule5: 7,
          rule6: 8,
          exclude: 9,
          originalName: -1,
        };

        // 自動辨識標題列
        for (let r = 0; r < Math.min(5, rawData.length); r++) {
          const row = rawData[r];
          if (!row) continue;
          const rowStr = row.map((c) => String(c || "").trim()).join(",");
          if (
            rowStr.includes("顯示名稱") ||
            rowStr.includes("原始名稱") ||
            rowStr.includes("Display") ||
            rowStr.includes("測項")
          ) {
            startRowIdx = r + 1;
            row.forEach((cellVal: any, cIdx: number) => {
              const text = String(cellVal || "").trim().toLowerCase();
              if (text.includes("顯示名稱") || text.includes("display")) colMap.displayName = cIdx;
              else if (text.includes("原始名稱") || text.includes("original")) colMap.originalName = cIdx;
              else if (text === "max" || text.includes("上限")) colMap.max = cIdx;
              else if (text === "min" || text.includes("下限")) colMap.min = cIdx;
              else if (text.includes("規則1") || text.includes("rule1")) colMap.rule1 = cIdx;
              else if (text.includes("規則2") || text.includes("rule2")) colMap.rule2 = cIdx;
              else if (text.includes("規則3") || text.includes("rule3")) colMap.rule3 = cIdx;
              else if (text.includes("規則4") || text.includes("rule4")) colMap.rule4 = cIdx;
              else if (text.includes("規則5") || text.includes("rule5")) colMap.rule5 = cIdx;
              else if (text.includes("規則6") || text.includes("rule6")) colMap.rule6 = cIdx;
              else if (text.includes("排除") || text.includes("exclude")) colMap.exclude = cIdx;
            });
            break;
          }
        }

        const importedRules: ItemRule[] = [];
        for (let r = startRowIdx; r < rawData.length; r++) {
          const row = rawData[r];
          if (!row || row.length === 0) continue;
          let disp = String(
            row[colMap.displayName] !== undefined ? row[colMap.displayName] : ""
          ).trim();
          if (!disp && colMap.originalName >= 0 && row[colMap.originalName] !== undefined) {
            disp = String(row[colMap.originalName]).trim();
          }
          const r1 = String(row[colMap.rule1] !== undefined ? row[colMap.rule1] : "").trim();
          const r2 = String(row[colMap.rule2] !== undefined ? row[colMap.rule2] : "").trim();
          const r3 = String(row[colMap.rule3] !== undefined ? row[colMap.rule3] : "").trim();
          const r4 = String(row[colMap.rule4] !== undefined ? row[colMap.rule4] : "").trim();
          const r5 = String(row[colMap.rule5] !== undefined ? row[colMap.rule5] : "").trim();
          const r6 = String(row[colMap.rule6] !== undefined ? row[colMap.rule6] : "").trim();
          const ex = String(row[colMap.exclude] !== undefined ? row[colMap.exclude] : "").trim();

          if (!disp && !r1 && !r2 && !r3 && !r4 && !r5 && !r6 && !ex) continue;

          importedRules.push({
            id: `rule_${Date.now()}_${r}`,
            originalName: "",
            displayName: disp,
            max: String(row[colMap.max] !== undefined ? row[colMap.max] : "").trim(),
            min: String(row[colMap.min] !== undefined ? row[colMap.min] : "").trim(),
            rule1: r1,
            rule2: r2,
            rule3: r3,
            rule4: r4,
            rule5: r5,
            rule6: r6,
            exclude: ex,
          });
        }

        if (importedRules.length === 0) {
          alert("未在檔案中解析到有效的測項規則！請確認檔案欄位包含「顯示名稱」或「規則」。");
          return;
        }

        // 智慧合併：同顯示名稱或相同規則更新，不同則新增
        const existingMap = new Map<string, ItemRule>();
        localConfig.itemRules.forEach((rule) => {
          const key = (rule.displayName || `${rule.rule1}_${rule.rule2}_${rule.rule3}_${rule.rule4}_${rule.rule5 || ""}_${rule.rule6 || ""}`).toLowerCase();
          existingMap.set(key, rule);
        });

        importedRules.forEach((newRule) => {
          const key = (newRule.displayName || `${newRule.rule1}_${newRule.rule2}_${newRule.rule3}_${newRule.rule4}_${newRule.rule5 || ""}_${newRule.rule6 || ""}`).toLowerCase();
          if (existingMap.has(key)) {
            const old = existingMap.get(key)!;
            existingMap.set(key, { ...old, ...newRule, id: old.id });
          } else {
            existingMap.set(key, newRule);
          }
        });

        const merged = Array.from(existingMap.values());
        const updated = { ...localConfig, itemRules: merged };
        updateConfig(updated);

        setSuccessMsg(`成功匯入 ${importedRules.length} 筆測項規則並完成合併！`);
        setTimeout(() => setSuccessMsg(""), 3500);
      } catch (err: any) {
        alert("匯入測項規則失敗: " + (err.message || String(err)));
      } finally {
        if (e.target) e.target.value = "";
      }
    };
    reader.readAsBinaryString(file as Blob);
  };

  // 全部清空所有測項規則
  const handleClearItemRules = () => {
    const updated = { ...localConfig, itemRules: [] };
    updateConfig(updated);
    setSuccessMsg("已全部清空所有測項規則 (目前規則數：0 筆)！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  // 全部清空所有橫欄設定
  const handleClearMetadata = () => {
    const updated = { ...localConfig, metadataFields: [] };
    updateConfig(updated);
    setSuccessMsg("已清空所有橫欄名稱設定！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  // 全部清空所有設定 (橫欄、模式前贅與測項規則)
  const handleClearAllConfig = () => {
    const updated: LteFullConfig = {
      metadataFields: [],
      modePrefixRules: [],
      itemRules: [],
    };
    updateConfig(updated);
    setSuccessMsg("已全部清空所有設定（包含基本橫欄、模式與分頁前贅、測項規則）！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  // 即時測試上傳機台 Excel 檔案並以設定解析
  const handleTestUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: "binary" });
        const ws = wb.Sheets[wb.SheetNames[0]];

        const getCellVal = (coord: string): string => {
          if (!coord || !ws[coord.toUpperCase()]) return "";
          const c = ws[coord.toUpperCase()];
          return c.v !== undefined && c.v !== null ? String(c.v).trim() : "";
        };

        const extractedMetadata: Record<string, string> = {};
        localConfig.metadataFields.forEach((f) => {
          if (f.name.trim() === "實測值" || f.name.includes("實測")) return;
          const isTimeMeta = ["time", "start_time", "test_time"].includes(f.name.trim().toLowerCase());
          if (isTimeMeta && f.timeSource === "fileCreated") {
            const createdDate = wb.Props?.CreatedDate || wb.Props?.ModifiedDate;
            const docDate =
              createdDate instanceof Date && !isNaN(createdDate.getTime()) && createdDate.getFullYear() > 1999
                ? createdDate
                : file.lastModified
                ? new Date(file.lastModified)
                : undefined;
            extractedMetadata[f.name] = docDate ? formatDateTime(docDate) : "(未取得)";
            return;
          }
          let val = getCellVal(f.cell);
          if (f.stripRule && val) {
            val = applyStripRule(val, f.stripRule);
          }
          extractedMetadata[f.name] = val || "(未取得)";
        });

        // 讀取實測值欄位 (例如 D 欄)
        const measuredColStr = getMeasuredCol(localConfig);
        const measuredColIdx = colToIdx(measuredColStr);

        const rawData = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
        const sampleItems: { name: string; val: string; min: string; max: string }[] = [];
        let itemsExtractedCount = 0;

        for (let r = 0; r < rawData.length; r++) {
          const row = rawData[r];
          if (!row) continue;

          for (let c = 0; c < row.length; c++) {
            const cellVal = String(row[c] || "").trim();
            if (!cellVal) continue;

            const matchingRule = matchItemRule(cellVal, localConfig.itemRules);
            if (matchingRule) {
              itemsExtractedCount++;
              if (sampleItems.length < 10) {
                const dispName = matchingRule.displayName || cellVal;
                const itemMinVal = matchingRule.min || "";
                const itemMaxVal = matchingRule.max || "";

                let sampleVal = "";
                if (measuredColIdx >= 0 && row[measuredColIdx] !== undefined && row[measuredColIdx] !== null) {
                  const s = String(row[measuredColIdx]).trim();
                  const m = s.match(/[-+]?\d+(?:\.\d+)?/);
                  sampleVal = m ? m[0] : s;
                }
                if (!sampleVal && c + 1 < row.length) {
                  const adj = String(row[c + 1] || "").trim();
                  const m = adj.match(/[-+]?\d+(?:\.\d+)?/);
                  if (m) sampleVal = m[0];
                }

                sampleItems.push({
                  name: `${cellVal} -> [${dispName}]`,
                  val: sampleVal,
                  min: itemMinVal,
                  max: itemMaxVal,
                });
              }
              break;
            }
          }
        }

        setTestResult({
          fileName: file.name,
          extractedMetadata,
          itemsExtractedCount,
          sampleItems,
        });
      } catch (err: any) {
        alert("測試解析失敗: " + (err.message || String(err)));
      }
    };
    reader.readAsBinaryString(file as Blob);
  };

  return (
    <div className="flex-1 flex flex-col bg-gray-50 overflow-y-auto p-3 sm:p-6 min-h-0">
      <div className="max-w-5xl w-full mx-auto space-y-4 sm:space-y-6">
        {/* Top Control Bar */}
        <div className="bg-white border border-gray-300 rounded-md p-4 shadow-xs flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-gray-900 flex items-center gap-2">
              <TableIcon size={20} className="text-blue-600" />
              LTE SETTING (橫式多台總表讀取規則設定)
            </h2>
            <p className="text-gray-500 text-xs mt-0.5">
              設定匯入產線測試報告時，各欄位名稱、儲存格座標與去除規則。
            </p>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={handleReset}
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs"
              title="還原為圖片所示的預設座標設定"
            >
              <RotateCcw size={14} />
              還原圖片範本
            </button>
            <button
              onClick={handleExportConfigExcel}
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs"
              title="匯出設定表成 Excel"
            >
              <Download size={14} />
              匯出設定表
            </button>
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              ref={fileInputRef}
              className="hidden"
              onChange={handleImportConfigExcel}
            />
            <button
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs"
              title="可匯入類似圖片的設定 Excel 檔案"
            >
              <Upload size={14} />
              匯入設定檔
            </button>
            <button
              onClick={handleClearAllConfig}
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-red-700 bg-white border border-red-300 rounded hover:bg-red-50 transition-colors shadow-2xs cursor-pointer"
              title="全部清空所有橫欄設定、範圍座標與測項規則"
            >
              <Trash2 size={14} />
              全部清空設定
            </button>
            <button
              onClick={handleSave}
              className="flex items-center gap-1 px-3.5 py-1.5 text-xs font-bold text-white bg-blue-600 border border-blue-700 rounded hover:bg-blue-700 transition-colors shadow-xs"
            >
              <Save size={14} />
              儲存設定
            </button>
            <button
              onClick={() => {
                handleSave();
                onApplyAndReturnToData();
              }}
              className="flex items-center gap-1 px-3.5 py-1.5 text-xs font-bold text-white bg-green-600 border border-green-700 rounded hover:bg-green-700 transition-colors shadow-xs"
            >
              <Check size={14} />
              儲存並回 {localConfig.currentPrefix || "LTE"} DATA
            </button>
          </div>
        </div>

        {/* Success Banner */}
        {successMsg && (
          <div className="bg-emerald-50 border border-emerald-300 text-emerald-800 px-4 py-2.5 rounded text-xs sm:text-sm flex items-center gap-2 shadow-2xs">
            <CheckCircle2 size={16} className="text-emerald-600 shrink-0" />
            <span>{successMsg}</span>
          </div>
        )}

        {/* SECTION: 頂端功能分頁顯示開關 (是否開啟 CHART / CPK / Compare / GRR 分頁) */}
        <div className="bg-white border border-gray-300 rounded-md shadow-xs overflow-hidden">
          <div className="bg-gray-100 px-4 py-2.5 border-b border-gray-300 flex items-center justify-between">
            <div>
              <span className="text-xs font-bold text-gray-700 uppercase tracking-wide flex items-center gap-2">
                <SlidersHorizontal size={15} className="text-blue-600" />
                頂端功能分頁顯示設定 (Tab Visibility)
              </span>
              <p className="text-[11px] text-gray-500 mt-0.5">
                可勾選控制是否要在頂端導覽列開啟 CHART、CPK、Compare、Plot 等分析分頁。
              </p>
            </div>
          </div>

          <div className="p-4 bg-white">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
              {/* CHART Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.chart === true
                  ? "bg-blue-50/60 border-blue-300 text-blue-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.chart === true}
                  onChange={(e) => handleToggleTab("chart", e.target.checked)}
                  className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer accent-blue-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <BarChart3 size={15} className={localConfig.enabledTabs?.chart === true ? "text-blue-600" : "text-gray-400"} />
                    CHART 分頁
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">圖表折線分析</span>
                </div>
              </label>

              {/* CPK Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.cpk === true
                  ? "bg-blue-50/60 border-blue-300 text-blue-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.cpk === true}
                  onChange={(e) => handleToggleTab("cpk", e.target.checked)}
                  className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer accent-blue-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <BarChart3 size={15} className={localConfig.enabledTabs?.cpk === true ? "text-blue-600" : "text-gray-400"} />
                    CPK 分頁
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">製程能力與直方圖</span>
                </div>
              </label>

              {/* Compare Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.compare === true
                  ? "bg-blue-50/60 border-blue-300 text-blue-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.compare === true}
                  onChange={(e) => handleToggleTab("compare", e.target.checked)}
                  className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer accent-blue-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <GitCompare size={15} className={localConfig.enabledTabs?.compare === true ? "text-blue-600" : "text-gray-400"} />
                    Compare 分頁
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">多檔案數據比對</span>
                </div>
              </label>

              {/* Plot Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.grr === true
                  ? "bg-blue-50/60 border-blue-300 text-blue-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.grr === true}
                  onChange={(e) => handleToggleTab("grr", e.target.checked)}
                  className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer accent-blue-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <TrendingUp size={15} className={localConfig.enabledTabs?.grr === true ? "text-blue-600" : "text-gray-400"} />
                    Plot 分頁
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">量測重複性分析</span>
                </div>
              </label>

              {/* Golden Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.golden === true
                  ? "bg-amber-50/60 border-amber-300 text-amber-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.golden === true}
                  onChange={(e) => handleToggleTab("golden", e.target.checked)}
                  className="w-4 h-4 text-amber-600 rounded border-gray-300 focus:ring-amber-500 cursor-pointer accent-amber-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <Crown size={15} className={localConfig.enabledTabs?.golden === true ? "text-amber-600" : "text-gray-400"} />
                    Golden 推薦分析
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">黃金樣品中位數與餘裕評估</span>
                </div>
              </label>
            </div>
          </div>
        </div>

        {/* SECTION: 自動讀取資料夾設定 (Auto Folder Import) */}
        <div className="bg-white border border-gray-300 rounded-md shadow-xs overflow-hidden">
          <div className="bg-gray-100 px-4 py-2.5 border-b border-gray-300 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <span className="text-xs font-bold text-gray-700 uppercase tracking-wide flex items-center gap-2">
                <FolderSync size={15} className="text-blue-600" />
                自動讀取資料夾設定 (Auto Folder Import)
              </span>
              <p className="text-[11px] text-gray-500 mt-0.5">
                勾選啟用並選擇資料夾路徑後，即可在 DATA 分頁 Import Excel 旁點擊「自動讀取」按鈕一鍵批次匯入該資料夾內的 Excel / CSV 報表。
              </p>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              {boundHandleName ? (
                <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200">
                  <CheckCircle2 size={12} />
                  已授權資料夾：{boundHandleName}
                </span>
              ) : cachedFolderInfo ? (
                <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-semibold bg-blue-50 text-blue-700 border border-blue-200">
                  <CheckCircle2 size={12} />
                  已暫存資料夾：{cachedFolderInfo.folderName}（{cachedFolderInfo.count} 個檔案）
                </span>
              ) : localConfig.autoFolder?.folderPath?.trim() ? (
                <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-semibold bg-amber-50 text-amber-800 border border-amber-300">
                  僅填寫文字路徑，請點「選擇資料夾」授權存取
                </span>
              ) : (
                <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-medium bg-gray-100 text-gray-500 border border-gray-200">
                  尚未綁定瀏覽器資料夾
                </span>
              )}
            </div>
          </div>

          <div className="p-4 bg-white space-y-3">
            <input
              type="file"
              ref={fallbackFolderInputRef}
              multiple
              {...({ webkitdirectory: "", directory: "" } as any)}
              className="hidden"
              onChange={handleFallbackFolderInputChange}
            />

            <div className="flex flex-col md:flex-row md:items-center gap-3">
              {/* 勾選啟用 */}
              <label
                className={`flex items-center gap-2.5 px-3 py-2 rounded-lg border cursor-pointer select-none shrink-0 transition-all ${
                  localConfig.autoFolder?.enabled
                    ? "bg-blue-50/70 border-blue-300 text-blue-950 font-semibold shadow-2xs"
                    : "bg-gray-50 border-gray-200 text-gray-600 hover:bg-gray-100"
                }`}
              >
                <input
                  type="checkbox"
                  checked={Boolean(localConfig.autoFolder?.enabled)}
                  onChange={(e) => handleAutoFolderChange({ enabled: e.target.checked })}
                  className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer accent-blue-600"
                />
                <span className="text-xs sm:text-sm font-bold whitespace-nowrap">
                  啟用自動讀取資料夾
                </span>
              </label>

              {/* 路徑顯示與選擇 */}
              <div className="flex-1 flex items-center gap-2">
                <span className="text-xs font-bold text-gray-700 whitespace-nowrap">資料夾路徑:</span>
                <div className="relative flex-1 flex items-center">
                  <input
                    type="text"
                    value={localConfig.autoFolder?.folderPath || ""}
                    onChange={(e) => handleAutoFolderChange({ folderPath: e.target.value })}
                    placeholder="請點擊右側「選擇資料夾」選取測試報表資料夾..."
                    className="w-full px-3 py-1.5 pr-7 text-xs font-mono border border-gray-300 rounded-md bg-white text-gray-800 focus:outline-none focus:ring-1 focus:ring-blue-500"
                  />
                  {localConfig.autoFolder?.folderPath && (
                    <button
                      type="button"
                      onClick={handleClearAutoFolder}
                      className="absolute right-2 text-gray-400 hover:text-red-500 cursor-pointer"
                      title="清除資料夾路徑"
                    >
                      <X size={13} />
                    </button>
                  )}
                </div>
                <button
                  type="button"
                  onClick={handlePickAutoFolder}
                  className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-blue-700 bg-blue-50 border border-blue-300 rounded-md hover:bg-blue-100 transition-colors shadow-2xs cursor-pointer whitespace-nowrap"
                >
                  <FolderOpen size={14} />
                  選擇資料夾
                </button>
              </div>
            </div>

            {/* 細項選項 */}
            <div className="flex flex-wrap items-center gap-4 pt-1 text-xs text-gray-600 border-t border-gray-100">
              <label className="flex items-center gap-1.5 cursor-pointer select-none pt-2">
                <input
                  type="checkbox"
                  checked={localConfig.autoFolder?.includeSubfolders !== false}
                  onChange={(e) => handleAutoFolderChange({ includeSubfolders: e.target.checked })}
                  className="w-3.5 h-3.5 text-blue-600 rounded border-gray-300 accent-blue-600 cursor-pointer"
                />
                <span>包含子資料夾</span>
              </label>

              <label
                className="flex items-center gap-1.5 cursor-pointer select-none pt-2"
                title="勾選時會同時讀取 .xlsx / .xls / .csv 檔（略過其他非表格檔案）；取消勾選則僅讀取 .xlsx / .xls"
              >
                <input
                  type="checkbox"
                  checked={localConfig.autoFolder?.includeCsv !== false}
                  onChange={(e) =>
                    handleAutoFolderChange({
                      includeCsv: e.target.checked,
                      excelOnly: !e.target.checked,
                    })
                  }
                  className="w-3.5 h-3.5 text-blue-600 rounded border-gray-300 accent-blue-600 cursor-pointer"
                />
                <span>包含 CSV 檔（Excel + CSV）</span>
              </label>

              <label className="flex items-center gap-1.5 cursor-pointer select-none pt-2">
                <input
                  type="checkbox"
                  checked={localConfig.autoFolder?.skipDuplicates !== false}
                  onChange={(e) => handleAutoFolderChange({ skipDuplicates: e.target.checked })}
                  className="w-3.5 h-3.5 text-blue-600 rounded border-gray-300 accent-blue-600 cursor-pointer"
                />
                <span>自動略過已匯入過的相同檔案</span>
              </label>

              <div className="flex items-center gap-1.5 pt-2">
                <span className="font-medium text-gray-600">自動掃描頻率:</span>
                <select
                  value={localConfig.autoFolder?.autoPollSeconds ?? 0}
                  onChange={(e) =>
                    handleAutoFolderChange({ autoPollSeconds: Number(e.target.value) || 0 })
                  }
                  className="px-2 py-1 text-xs font-medium border border-gray-300 rounded bg-white text-gray-800 focus:outline-none focus:ring-1 focus:ring-blue-500 cursor-pointer"
                >
                  <option value={0}>手動點擊 DATA「自動讀取」</option>
                  <option value={10}>每 10 秒自動檢查新檔</option>
                  <option value={30}>每 30 秒自動檢查新檔</option>
                  <option value={60}>每 60 秒自動檢查新檔</option>
                </select>
              </div>
            </div>
          </div>
        </div>

        {/* SECTION 1: 橫欄名稱 / 儲存格座標 / 規則(去除) - 包含基本欄位與實測值欄位 */}
        <div className="bg-white border border-gray-300 rounded-md shadow-xs overflow-hidden">
          <div className="bg-gray-100 px-4 py-2 border-b border-gray-300 flex items-center justify-between">
            <div>
              <span className="text-xs font-bold text-gray-700 uppercase tracking-wide">
                1. 橫欄名稱與儲存格座標設定
              </span>
              <p className="text-[11px] text-gray-500 mt-0.5">
                設定各橫欄讀取座標 (如 SN 座標填 D4，Time 填 E1)。規則可填去除字串 (如 Config:)、去除前幾位 (如 7 或 去除前7碼)，或只取區間位碼 (如 1-10、3~12 或 只取3到12碼)。可用上/下箭頭或拖曳調整順序，DATA 分頁橫欄順序將即時同步。
              </p>
            </div>
            <div className="flex items-center gap-2">
              <button
                onClick={handleAddMetadataRow}
                className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded hover:bg-blue-100 transition-colors"
              >
                <Plus size={13} />
                新增橫欄
              </button>
              {localConfig.metadataFields.length > 0 && (
                <button
                  onClick={handleClearMetadata}
                  className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-red-600 bg-red-50 border border-red-200 rounded hover:bg-red-100 transition-colors"
                  title="全部清空所有橫欄名稱設定"
                >
                  <Trash2 size={13} />
                  清空橫欄
                </button>
              )}
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-xs border-collapse">
              <thead>
                <tr className="bg-gray-50 border-b border-gray-300 text-gray-800 font-bold">
                  <th className="py-2 px-2 text-center border-r border-gray-300 w-12">順序</th>
                  <th className="py-2 px-2 text-center border-r border-gray-300 w-14">顯示</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-44">橫欄名稱</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-40">儲存格座標</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300">規則(去除/位碼)</th>
                  <th className="py-2 px-2 text-center w-28">操作</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-200 font-mono">
                {localConfig.metadataFields.map((field, idx) => {
                  const isChecked = field.visible !== false;
                  const isDragging = dragMetaIdx === idx;
                  const isDragOver = dragOverMetaIdx === idx && dragMetaIdx !== idx;
                  const isTimeField = ["time", "start_time", "test_time"].includes(
                    field.name.trim().toLowerCase()
                  );
                  const useFileCreatedTime = isTimeField && field.timeSource === "fileCreated";
                  return (
                    <tr
                      key={field.id}
                      onDragOver={(e) => {
                        if (dragMetaIdx === null) return;
                        e.preventDefault();
                        setDragOverMetaIdx(idx);
                      }}
                      onDrop={(e) => {
                        if (dragMetaIdx === null) return;
                        e.preventDefault();
                        handleMoveMetadataRow(dragMetaIdx, idx);
                        setDragMetaIdx(null);
                        setDragOverMetaIdx(null);
                      }}
                      className={`hover:bg-blue-50/40 transition-colors ${
                        isDragging ? "opacity-50 bg-blue-50" : ""
                      } ${isDragOver ? "border-t-2 border-t-blue-500 bg-blue-50/60" : ""}`}
                    >
                      <td className="p-1.5 px-2 text-center border-r border-gray-300 bg-gray-50/50">
                        <div
                          draggable
                          onDragStart={(e) => {
                            setDragMetaIdx(idx);
                            e.dataTransfer.effectAllowed = "move";
                          }}
                          onDragEnd={() => {
                            setDragMetaIdx(null);
                            setDragOverMetaIdx(null);
                          }}
                          className="inline-flex items-center justify-center gap-0.5 text-gray-400 hover:text-gray-700 cursor-grab active:cursor-grabbing select-none"
                          title="按住拖曳調整橫欄順序"
                        >
                          <GripVertical size={13} />
                          <span className="text-[11px] font-semibold text-gray-500">{idx + 1}</span>
                        </div>
                      </td>
                      <td className="p-1.5 px-2 text-center border-r border-gray-300 bg-gray-50/50">
                        <input
                          type="checkbox"
                          checked={isChecked}
                          onChange={(e) => handleMetadataChange(idx, "visible", e.target.checked)}
                          className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 cursor-pointer accent-blue-600"
                          title={isChecked ? "已勾選：會在 DATA 分頁顯示此橫欄" : "未勾選：隱藏不顯示"}
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300 font-sans font-bold text-gray-800">
                        <input
                          type="text"
                          value={field.name}
                          onChange={(e) => handleMetadataChange(idx, "name", e.target.value)}
                          className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent font-bold"
                          placeholder="例如: SN 或 Time"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        {isTimeField ? (
                          <div className="flex flex-col gap-1">
                            <select
                              value={useFileCreatedTime ? "fileCreated" : "cell"}
                              onChange={(e) =>
                                handleMetadataChange(
                                  idx,
                                  "timeSource",
                                  e.target.value as "cell" | "fileCreated"
                                )
                              }
                              className={`w-full px-1.5 py-1 text-[11px] font-sans font-semibold rounded border cursor-pointer focus:outline-none focus:ring-1 focus:ring-blue-500 ${
                                useFileCreatedTime
                                  ? "bg-amber-50 border-amber-400 text-amber-900"
                                  : "bg-gray-50 border-gray-300 text-gray-700"
                              }`}
                              title="選擇 Time 時間來源：依儲存格座標讀取，或根據文件的建立時間顯示"
                            >
                              <option value="cell">依儲存格座標</option>
                              <option value="fileCreated">根據文件的建立時間顯示</option>
                            </select>
                            {!useFileCreatedTime && (
                              <input
                                type="text"
                                value={field.cell}
                                onChange={(e) =>
                                  handleMetadataChange(idx, "cell", e.target.value.toUpperCase())
                                }
                                className="w-full px-2 py-1 text-xs font-mono font-bold text-blue-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                                placeholder="例如: E1 (座標)"
                              />
                            )}
                          </div>
                        ) : (
                          <input
                            type="text"
                            value={field.cell}
                            onChange={(e) =>
                              handleMetadataChange(idx, "cell", e.target.value.toUpperCase())
                            }
                            className="w-full px-2 py-1 text-xs font-mono font-bold text-blue-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                            placeholder="例如: D4 (座標)"
                          />
                        )}
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={useFileCreatedTime ? "" : field.stripRule}
                          disabled={useFileCreatedTime}
                          onChange={(e) => handleMetadataChange(idx, "stripRule", e.target.value)}
                          className={`w-full px-2 py-1 text-xs font-mono border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 ${
                            useFileCreatedTime
                              ? "bg-gray-100 text-gray-400 cursor-not-allowed"
                              : "bg-transparent text-gray-700"
                          }`}
                          placeholder={
                            useFileCreatedTime
                              ? "依文件建立時間自動格式化 (YYYY-MM-DD HH:mm)"
                              : "例如: 7 (去前7碼)、1-10 (取1~10碼) 或 Config:"
                          }
                          title="可輸入數字 (如 7 或 去除前7碼) 切除前幾位字元、輸入區間 (如 1-10、3~12 或 只取3到12碼) 只取指定位碼，或輸入要去的前置字串 (如 Config:)"
                        />
                      </td>
                      <td className="p-1.5 px-2 text-center">
                        <div className="inline-flex items-center justify-center gap-1">
                          <button
                            type="button"
                            onClick={() => handleMoveMetadataRow(idx, idx - 1)}
                            disabled={idx === 0}
                            className="p-1 text-gray-500 hover:text-blue-600 disabled:text-gray-300 disabled:cursor-not-allowed rounded hover:bg-gray-100 transition-colors cursor-pointer"
                            title="上移一層 (往前排)"
                          >
                            <ArrowUp size={13} />
                          </button>
                          <button
                            type="button"
                            onClick={() => handleMoveMetadataRow(idx, idx + 1)}
                            disabled={idx === localConfig.metadataFields.length - 1}
                            className="p-1 text-gray-500 hover:text-blue-600 disabled:text-gray-300 disabled:cursor-not-allowed rounded hover:bg-gray-100 transition-colors cursor-pointer"
                            title="下移一層 (往後排)"
                          >
                            <ArrowDown size={13} />
                          </button>
                          <button
                            type="button"
                            onClick={() => handleDeleteMetadataRow(idx)}
                            className="p-1 text-gray-400 hover:text-red-600 rounded hover:bg-gray-100 transition-colors cursor-pointer"
                            title="刪除此橫欄"
                          >
                            <Trash2 size={14} />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>

        {/* SECTION 2: 分頁與子視圖設定 (模式名稱與自訂子分頁篩選規則) */}
        <div className="bg-white border border-gray-300 rounded-md shadow-xs overflow-hidden">
          <div className="bg-white px-4 py-3 border-b border-gray-200 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div>
              <div className="text-xs sm:text-sm font-bold text-gray-800">
                2. 分頁與子視圖設定 (模式名稱與自訂子分頁篩選規則)
              </div>
              <p className="text-[11px] text-gray-500 mt-0.5">
                RAW DATA 分頁將完整呈現未過濾原始數據。您可在此新增/命名其他子分頁，並設定規則由 RAW DATA 篩選所需測項。
              </p>
            </div>
            <div>
              <button
                type="button"
                onClick={handleAddSubViewTab}
                className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-blue-600 bg-blue-50/60 border border-blue-400 rounded-md hover:bg-blue-100 transition-colors shadow-2xs cursor-pointer whitespace-nowrap"
              >
                <span className="text-base font-bold leading-none">+</span>
                新增子分頁
              </button>
            </div>
          </div>

          <div className="p-4 space-y-3.5 bg-white">
            {/* 模式/分頁前綴 (Mode Prefix) */}
            <div className="border border-gray-200 rounded-lg p-3 bg-white flex flex-col sm:flex-row sm:items-center gap-3 shadow-2xs">
              <label className="flex items-center gap-2 cursor-pointer select-none shrink-0">
                <input
                  type="checkbox"
                  checked={localConfig.useModePrefix !== false}
                  onChange={(e) => handleToggleUseModePrefix(e.target.checked)}
                  className="w-4 h-4 text-blue-600 rounded border-gray-300 focus:ring-blue-500 accent-blue-600 cursor-pointer"
                />
                <span className="text-xs font-bold text-gray-800 leading-tight">
                  啟用模式/分頁前綴 (Mode Prefix):
                </span>
              </label>
              <div className="w-36 sm:w-40">
                <input
                  type="text"
                  disabled={localConfig.useModePrefix === false}
                  value={localConfig.modePrefix || "LTE"}
                  onChange={(e) => handleModePrefixChange(e.target.value)}
                  className={`w-full px-3 py-1.5 text-xs font-bold border rounded focus:ring-1 uppercase shadow-2xs ${
                    localConfig.useModePrefix === false
                      ? "bg-gray-100 text-gray-400 border-gray-300 cursor-not-allowed"
                      : "bg-white text-blue-600 border-blue-400 focus:bg-white focus:ring-blue-500"
                  }`}
                  placeholder="例如: LTE"
                />
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                <span className="text-xs text-gray-500 font-medium">常用範本:</span>
                {["wwan", "LTE", "WIFI", "5G", "RF"].map((tmpl) => {
                  const isSelected =
                    localConfig.useModePrefix !== false &&
                    (localConfig.modePrefix || "LTE").toUpperCase() === tmpl.toUpperCase();
                  return (
                    <button
                      key={tmpl}
                      type="button"
                      disabled={localConfig.useModePrefix === false}
                      onClick={() => handleSelectTemplate(tmpl)}
                      className={`px-3 py-1 text-xs font-semibold rounded border transition-colors cursor-pointer ${
                        localConfig.useModePrefix === false
                          ? "bg-gray-100 text-gray-400 border-gray-200 cursor-not-allowed"
                          : isSelected
                          ? "bg-blue-600 text-white border-blue-600 shadow-xs"
                          : "bg-white text-gray-700 border-gray-300 hover:bg-gray-100 shadow-2xs"
                      }`}
                    >
                      {tmpl}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* 表格 */}
            <div className="border border-gray-200 rounded-lg overflow-hidden shadow-2xs">
              <div className="overflow-x-auto">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="bg-gray-50/80 border-b border-gray-200 text-gray-800 font-bold text-left">
                      <th className="py-2.5 px-3 w-40 sm:w-48">子分頁名稱</th>
                      <th className="py-2.5 px-3 w-28 sm:w-32">包含關鍵字 1</th>
                      <th className="py-2.5 px-3 w-28 sm:w-32">包含關鍵字 2</th>
                      <th className="py-2.5 px-3 w-28 sm:w-32">包含關鍵字 3</th>
                      <th className="py-2.5 px-3 w-28 sm:w-32">排除關鍵字 1</th>
                      <th className="py-2.5 px-3 w-28 sm:w-32">排除關鍵字 2</th>
                      <th className="py-2.5 px-3 w-28 sm:w-32">排除關鍵字 3</th>
                      <th className="py-2.5 px-2 text-center w-14">操作</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-gray-200 font-mono">
                    {/* 固定 RAW DATA 列 */}
                    <tr className="bg-white">
                      <td className="py-2.5 px-3">
                        <div className="flex items-center gap-2">
                          <span className="font-bold text-blue-700 font-mono">
                            {localConfig.useModePrefix !== false
                              ? `${localConfig.modePrefix || "LTE"} RAW DATA`
                              : "RAW DATA"}
                          </span>
                          <span className="bg-blue-100 text-blue-700 text-[10px] font-bold px-2 py-0.5 rounded-full border border-blue-200 whitespace-nowrap font-sans">
                            RAW (全量數據)
                          </span>
                        </div>
                      </td>
                      <td colSpan={6} className="py-2.5 px-3 text-gray-400 italic text-[11px] font-sans">
                        RAW DATA 分頁維持不變：自動包含全量未過濾的原始測項欄位。
                      </td>
                      <td className="py-2.5 px-2 text-center text-gray-400 font-semibold text-xs font-sans">
                        固定
                      </td>
                    </tr>

                    {/* 自訂子分頁列表 */}
                    {(localConfig.subViewTabs || []).map((tab, idx) => (
                      <tr key={tab.id || idx} className="bg-white hover:bg-blue-50/30 transition-colors">
                        <td className="p-1.5 px-3">
                          <div className="flex items-center gap-1.5">
                            {localConfig.useModePrefix !== false && (
                              <span className="text-[11px] font-bold text-gray-400 bg-gray-100 border border-gray-200 px-1.5 py-1 rounded select-none shrink-0 font-mono">
                                {localConfig.modePrefix || "LTE"}
                              </span>
                            )}
                            <input
                              type="text"
                              value={tab.name}
                              onChange={(e) => handleSubViewTabChange(idx, "name", e.target.value)}
                              placeholder="子分頁名稱"
                              className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 font-bold text-blue-700 bg-transparent"
                            />
                          </div>
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.include1 ?? tab.rule1 ?? ""}
                            onChange={(e) => handleSubViewTabChange(idx, "include1", e.target.value)}
                            placeholder="例如: ANT0"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 text-gray-800 placeholder-gray-400 bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.include2 ?? tab.rule2 ?? ""}
                            onChange={(e) => handleSubViewTabChange(idx, "include2", e.target.value)}
                            placeholder="例如: TX"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 text-gray-800 placeholder-gray-400 bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.include3 ?? tab.rule3 ?? ""}
                            onChange={(e) => handleSubViewTabChange(idx, "include3", e.target.value)}
                            placeholder="選填，例如: B1"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 text-gray-800 placeholder-gray-400 bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.exclude1 ?? tab.exclude ?? ""}
                            onChange={(e) => handleSubViewTabChange(idx, "exclude1", e.target.value)}
                            placeholder="例如: ANT1"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 text-red-600 font-bold placeholder:text-gray-400 placeholder:font-normal bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.exclude2 ?? ""}
                            onChange={(e) => handleSubViewTabChange(idx, "exclude2", e.target.value)}
                            placeholder="選填，例如: B1"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 text-red-600 font-bold placeholder:text-gray-400 placeholder:font-normal bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.exclude3 ?? ""}
                            onChange={(e) => handleSubViewTabChange(idx, "exclude3", e.target.value)}
                            placeholder="選填，例如: TX"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 text-red-600 font-bold placeholder:text-gray-400 placeholder:font-normal bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-2 text-center">
                          <button
                            type="button"
                            onClick={() => handleDeleteSubViewTab(idx)}
                            className="p-1 text-gray-400 hover:text-red-600 rounded hover:bg-gray-100 transition-colors cursor-pointer"
                            title="刪除此子分頁"
                          >
                            <Trash2 size={14} />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* 子分頁按鈕即時預覽 (Sub-View Selector Preview) */}
            <div className="border border-gray-200 rounded-lg p-3 bg-white shadow-2xs">
              <div className="text-xs font-bold text-gray-700 mb-2 font-sans">
                子分頁按鈕即時預覽 (Sub-View Selector Preview):
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                <button
                  type="button"
                  className="border border-blue-500 text-blue-600 bg-white font-mono text-xs px-3 py-1 rounded shadow-2xs font-bold hover:bg-blue-50"
                >
                  {localConfig.useModePrefix !== false
                    ? `${localConfig.modePrefix || "LTE"} RAW DATA`
                    : "RAW DATA"}
                </button>
                {(localConfig.subViewTabs || []).map((tab, idx) => (
                  <button
                    key={tab.id || idx}
                    type="button"
                    className="border border-gray-300 text-gray-700 bg-white font-mono text-xs px-3 py-1 rounded shadow-2xs hover:bg-gray-50"
                  >
                    {localConfig.useModePrefix !== false
                      ? `${localConfig.modePrefix || "LTE"} ${tab.name || `TAB_${idx + 1}`}`
                      : tab.name || `TAB_${idx + 1}`}
                  </button>
                ))}
              </div>
            </div>
          </div>
        </div>

        {/* SECTION 3: 測項規則與名稱對照 */}
        <div className="bg-white border border-gray-300 rounded-md shadow-xs overflow-hidden">
          <div className="bg-gray-100 px-4 py-2 border-b border-gray-300 flex flex-col lg:flex-row lg:items-center justify-between gap-2">
            <div className="flex items-center gap-2.5 flex-wrap">
              <span className="text-xs font-bold text-gray-700 uppercase tracking-wide">
                3. 測項規則與名稱對照
              </span>
              <span className="text-[11px] text-gray-500 bg-white px-2 py-0.5 rounded border border-gray-200 font-mono whitespace-nowrap">
                共 {localConfig.itemRules.length} 筆
              </span>

              {/* 測項規則搜尋欄位選項 (合併於 Section 2 標題列) */}
              <div className="flex items-center gap-1 bg-white px-2 py-1 rounded border border-blue-300 shadow-2xs">
                <span className="text-xs font-bold text-gray-700 whitespace-nowrap">EXCEL 測項規則搜尋欄位：</span>
                <input
                  type="text"
                  value={localConfig.dataRange?.itemSearchCol || "B"}
                  onChange={(e) => handleDataRangeChange("itemSearchCol", e.target.value.toUpperCase())}
                  className="w-10 px-1 py-0.5 text-xs font-mono font-bold text-center text-blue-700 bg-blue-50 border border-blue-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 uppercase"
                  maxLength={3}
                  title="匯入 EXCEL 報表時，系統僅搜尋此指定欄位 (預設 B 欄)"
                  placeholder="B"
                />
                <span className="text-xs font-bold text-gray-600">欄</span>
              </div>

              {/* EXCEL 實測值搜尋欄位 (合併於 Section 2 標題列) */}
              <div className="flex items-center gap-1 bg-white px-2 py-1 rounded border border-emerald-300 shadow-2xs">
                <span className="text-xs font-bold text-gray-700 whitespace-nowrap">EXCEL 實測值搜尋欄位：</span>
                <input
                  type="text"
                  value={getMeasuredCol(localConfig)}
                  onChange={(e) => handleMeasuredColChange(e.target.value.toUpperCase())}
                  className="w-10 px-1 py-0.5 text-xs font-mono font-bold text-center text-emerald-700 bg-emerald-50 border border-emerald-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 uppercase"
                  maxLength={3}
                  title="匯入 EXCEL 報表時，自動由此指定欄位讀取實測數值 (預設 D 欄)"
                  placeholder="D"
                />
                <span className="text-xs font-bold text-gray-600">欄</span>
              </div>

              {/* 關鍵字搜尋列 */}
              <div className="relative flex items-center">
                <Search size={13} className="absolute left-2.5 text-gray-400 pointer-events-none" />
                <input
                  type="text"
                  value={ruleSearchQuery}
                  onChange={(e) => setRuleSearchQuery(e.target.value)}
                  placeholder="搜尋規則 / 顯示名稱..."
                  className="pl-8 pr-7 py-1 text-xs border border-gray-300 rounded-md bg-white focus:outline-none focus:ring-1 focus:ring-blue-500 w-36 sm:w-44 text-gray-800 placeholder-gray-400 font-sans shadow-2xs"
                />
                {ruleSearchQuery && (
                  <button
                    onClick={() => setRuleSearchQuery("")}
                    className="absolute right-2 text-gray-400 hover:text-gray-600 text-xs font-bold cursor-pointer"
                    title="清除搜尋"
                  >
                    ×
                  </button>
                )}
              </div>
            </div>

            <div className="flex items-center gap-1.5 flex-wrap">
              <button
                onClick={handleAddItemRule}
                className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-50 transition-colors shadow-2xs cursor-pointer"
              >
                <Plus size={13} />
                新增測項規則
              </button>
              {localConfig.itemRules.length > 0 && (
                <button
                  onClick={handleClearItemRules}
                  className="flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-red-700 bg-red-50 border border-red-300 rounded hover:bg-red-100 transition-colors shadow-2xs cursor-pointer"
                  title="全部清空所有測項規則"
                >
                  <Trash2 size={13} />
                  全部清空
                </button>
              )}
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-xs border-collapse">
              <thead>
                <tr className="bg-gray-50 border-b border-gray-300 text-gray-800 font-bold font-sans">
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[180px]">顯示名稱</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-20">MIN</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-20">MAX</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-28">規則1(包含)</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-28">規則2</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-28">規則3</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-28">規則4</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-28">規則5</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-28">規則6</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 w-32 text-rose-700">排除關鍵字</th>
                  <th className="py-2 px-2 text-center w-12">操作</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-200 font-mono">
                {localConfig.itemRules.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="p-4 text-center text-gray-400 font-sans">
                      尚未新增自訂測項更名規則 (預設將直接使用 B13 到 B255 的名稱，並套用 F 欄與 G 欄的 MIN/MAX)。
                    </td>
                  </tr>
                ) : filteredItemRules.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="p-4 text-center text-gray-500 font-sans space-y-1">
                      <div>未找到符合「{ruleSearchQuery}」條件的測項規則</div>
                      <button
                        onClick={() => setRuleSearchQuery("")}
                        className="text-xs text-blue-600 hover:underline font-semibold cursor-pointer"
                      >
                        清除搜尋關鍵字
                      </button>
                    </td>
                  </tr>
                ) : (
                  filteredItemRules.map(({ rule, realIndex }) => (
                    <tr key={rule.id || realIndex} className="hover:bg-blue-50/40 transition-colors">
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.displayName}
                          onChange={(e) => handleItemRuleChange(realIndex, "displayName", e.target.value)}
                          placeholder="自訂顯示名稱 (例如: B1_LCH_TX_ANT0)"
                          className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent text-blue-700 font-bold"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.min}
                          onChange={(e) => handleItemRuleChange(realIndex, "min", e.target.value)}
                          placeholder="MIN"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent text-center"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.max}
                          onChange={(e) => handleItemRuleChange(realIndex, "max", e.target.value)}
                          placeholder="MAX"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent text-center"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule1}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule1", e.target.value)}
                          placeholder="例如: B1"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule2}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule2", e.target.value)}
                          placeholder="例如: LCH"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule3}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule3", e.target.value)}
                          placeholder="例如: TX"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule4 || ""}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule4", e.target.value)}
                          placeholder="例如: ANT0"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule5 || ""}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule5", e.target.value)}
                          placeholder="規則5"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule6 || ""}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule6", e.target.value)}
                          placeholder="規則6"
                          className="w-full px-1.5 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                        />
                      </td>
                      <td className="p-1 px-2 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.exclude || ""}
                          onChange={(e) => handleItemRuleChange(realIndex, "exclude", e.target.value)}
                          placeholder="例如: LOSS, CAL"
                          title="若原始測項名稱包含此關鍵字則排除不匹配（多個關鍵字可用逗號或空白分隔）"
                          className="w-full px-1.5 py-1 text-xs border border-rose-200 rounded focus:bg-white focus:ring-1 focus:ring-rose-500 bg-rose-50/30 text-rose-800 placeholder-rose-300"
                        />
                      </td>
                      <td className="p-1 px-2 text-center">
                        <button
                          onClick={() => handleDeleteItemRule(realIndex)}
                          className="p-1 text-gray-400 hover:text-red-600 rounded hover:bg-gray-100 transition-colors cursor-pointer"
                          title="刪除此規則"
                        >
                          <Trash2 size={13} />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* SECTION 4: 實測驗證上傳 Excel 檔案 */}
        <div className="bg-white border border-gray-300 rounded-md p-4 shadow-xs">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 mb-3">
            <div>
              <h3 className="text-xs sm:text-sm font-bold text-gray-900 flex items-center gap-1.5">
                <FileSpreadsheet size={16} className="text-emerald-600" />
                實測驗證：上傳機台 Excel 即時測試自動讀取
              </h3>
              <p className="text-xs text-gray-500 mt-0.5">
                可上傳一份真實機台產出的 Excel 報告，驗證當前設定是否能正確提取 D4、E1、D1、C1、B2 及 B13~B255 數據。
              </p>
            </div>
            <div>
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                ref={testFileInputRef}
                className="hidden"
                onChange={handleTestUpload}
              />
              <button
                onClick={() => testFileInputRef.current?.click()}
                className="flex items-center gap-1 px-3 py-1.5 text-xs font-bold text-white bg-emerald-600 hover:bg-emerald-700 rounded transition-colors shadow-2xs cursor-pointer"
              >
                <Upload size={14} />
                選取機台檔案測試
              </button>
            </div>
          </div>

          {testResult && (
            <div className="bg-emerald-50/70 border border-emerald-200 rounded p-3 text-xs space-y-2 mt-2">
              <div className="font-bold text-emerald-900 flex items-center gap-1.5">
                <CheckCircle2 size={15} className="text-emerald-600" />
                解析成功：{testResult.fileName} (成功讀取 {testResult.itemsExtractedCount} 個測項數據)
              </div>
              <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 font-mono">
                {Object.entries(testResult.extractedMetadata).map(([k, v]) => (
                  <div key={k} className="bg-white p-2 rounded border border-emerald-200">
                    <span className="text-[11px] text-gray-500 font-sans block">{k}:</span>
                    <span className="font-bold text-emerald-800 break-all">{v}</span>
                  </div>
                ))}
              </div>

              {testResult.sampleItems.length > 0 && (
                <div className="bg-white p-2 rounded border border-emerald-200 mt-2">
                  <span className="text-[11px] font-sans text-gray-500 font-bold block mb-1">
                    抽樣前 5 項測項數據 (名稱 | 實測值 | MIN | MAX):
                  </span>
                  <div className="space-y-1 font-mono text-[11px]">
                    {testResult.sampleItems.map((item, i) => (
                      <div key={i} className="flex items-center justify-between border-b border-gray-100 py-0.5">
                        <span className="text-gray-800 truncate mr-2">{item.name}</span>
                        <span className="text-blue-700 font-bold mr-2">Val: {item.val || "-"}</span>
                        <span className="text-gray-500 mr-2">Min: {item.min || "-"}</span>
                        <span className="text-gray-500">Max: {item.max || "-"}</span>
                      </div>
                    ))}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
