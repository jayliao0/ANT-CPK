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
  Check,
  Wifi,
  FileSpreadsheet,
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
import {
  MetadataFieldRule,
  DataRangeConfig,
  ItemRule,
  SubTabConfig,
  ModePrefixRule,
  defaultSubTabs,
  colToIdx,
  matchItemRule,
  EnabledTabsConfig,
  isPlaceholderRule,
  parseExcludeKeywords,
  AutoFolderConfig,
} from "./LteSettingView";
import { applyStripRule } from "../utils/formatters";
import {
  defaultAutoFolderConfig,
  tryPickDirectoryHandle,
  loadDirectoryHandle,
  clearDirectoryHandle,
  setCachedFolderFiles,
  getCachedFolderFiles,
  clearCachedFolderFiles,
  isExcelOrCsvFilename,
} from "../utils/folderSync";

export interface WifiFullConfig {
  metadataFields: MetadataFieldRule[];
  modePrefix?: string;
  useModePrefix?: boolean;
  enabledTabs?: EnabledTabsConfig;
  modePrefixRules?: ModePrefixRule[];
  currentMode?: string;
  currentPrefix?: string;
  dataRange?: DataRangeConfig;
  itemRules: ItemRule[];
  subTabs?: SubTabConfig[];
  autoFolder?: AutoFolderConfig;
}

export const defaultWifiSubTabs: SubTabConfig[] = [
  { id: "sub_w1", name: "ANT0 TX", rule1: "ANT0", rule2: "TX", rule3: "", excludeRule: "ANT1", exclude1: "ANT1", exclude2: "", exclude3: "", include1: "ANT0", include2: "TX", include3: "", exclude: "ANT1" },
  { id: "sub_w2", name: "ANT0 RX", rule1: "ANT0", rule2: "RX", rule3: "", excludeRule: "ANT1", exclude1: "ANT1", exclude2: "", exclude3: "", include1: "ANT0", include2: "RX", include3: "", exclude: "ANT1" },
  { id: "sub_w3", name: "ANT1 TX", rule1: "ANT1", rule2: "TX", rule3: "", excludeRule: "ANT0", exclude1: "ANT0", exclude2: "", exclude3: "", include1: "ANT1", include2: "TX", include3: "", exclude: "ANT0" },
  { id: "sub_w4", name: "ANT1 RX", rule1: "ANT1", rule2: "RX", rule3: "", excludeRule: "ANT0", exclude1: "ANT0", exclude2: "", exclude3: "", include1: "ANT1", include2: "RX", include3: "", exclude: "ANT0" },
];

export const defaultWifiFullConfig: WifiFullConfig = {
  metadataFields: [
    { id: "2", name: "Time", cell: "E1", stripRule: "Start_Time:" },
    { id: "1", name: "SN", cell: "", stripRule: "DUT_SN:" },
    { id: "3", name: "Station", cell: "D1", stripRule: "Station_ID:FATP-OTA-RF-" },
    { id: "5", name: "Config", cell: "B2", stripRule: "Config:" },
    { id: "6", name: "Result", cell: "", stripRule: "Result:" },
    { id: "4", name: "Mode", cell: "C1", stripRule: "Mode:" },
  ],
  modePrefix: "WIFI",
  useModePrefix: true,
  enabledTabs: {
    chart: false,
    cpk: false,
    compare: false,
    grr: false,
    golden: false,
  },
  currentPrefix: "WIFI",
  currentMode: "WIFI",
  modePrefixRules: [
    { id: "w_mp_1", mode: "WIFI", prefix: "WIFI", active: true, description: "WiFi 模式與分頁前綴" },
  ],
  dataRange: {
    itemSearchCol: "B",
    measuredCol: "D",
  },
  autoFolder: { ...defaultAutoFolderConfig },
  itemRules: [],
  subTabs: defaultWifiSubTabs,
};

export const WIFI_FULL_CONFIG_STORAGE_KEY = "rf_wifi_full_custom_config_v2";

export function getWifiMeasuredCol(config: WifiFullConfig): string {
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

export function loadWifiFullConfig(): WifiFullConfig {
  try {
    const raw = localStorage.getItem(WIFI_FULL_CONFIG_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      let meta: MetadataFieldRule[] = Array.isArray(parsed.metadataFields)
        ? parsed.metadataFields
        : defaultWifiFullConfig.metadataFields;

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
        !localStorage.getItem("rf_wifi_result_migrated_v1")
      ) {
        meta = [...meta, { id: "default_result", name: "Result", cell: "", stripRule: "Result:" }];
        localStorage.setItem("rf_wifi_result_migrated_v1", "1");
      } else if (meta.some((f) => f.name.trim().toLowerCase() === "result")) {
        localStorage.setItem("rf_wifi_result_migrated_v1", "1");
      }

      // Clean up legacy D4 cell for SN which incorrectly extracts "1.0"
      meta = meta.map((f) => {
        if (f.name.toLowerCase() === "sn" && (f.cell === "D4" || !f.cell)) {
          return { ...f, cell: "", stripRule: f.stripRule || "DUT_SN:" };
        }
        if (f.name.toLowerCase() === "station" && f.stripRule === "Station_ID:FATP-OTA-RF-CELL_") {
          return { ...f, stripRule: "Station_ID:FATP-OTA-RF-" };
        }
        return f;
      });

      let itemRules: ItemRule[] = Array.isArray(parsed.itemRules)
        ? parsed.itemRules
        : defaultWifiFullConfig.itemRules;

      // Purge legacy 3 dummy rules that forced wrong columns and caused empty data
      if (
        itemRules.length === 3 &&
        itemRules.some((r) => r.id === "w1" || r.displayName === "2.4G_11b_1M_Tx_ANT0")
      ) {
        itemRules = [];
      }

      const rawSubTabs =
        Array.isArray(parsed.subTabs) && parsed.subTabs.length > 0
          ? parsed.subTabs
          : defaultWifiSubTabs;

      const subTabs: SubTabConfig[] = rawSubTabs.map((t: any, idx: number) => {
        const ex1 = t.exclude1 ?? t.exclude ?? t.excludeRule ?? "";
        const ex2 = t.exclude2 ?? "";
        const ex3 = t.exclude3 ?? "";
        return {
          id: t.id || `sub_w_${idx + 1}`,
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

      const modePrefix =
        parsed.modePrefix ||
        parsed.currentPrefix ||
        (Array.isArray(parsed.modePrefixRules) && parsed.modePrefixRules.find((m: any) => m.active)?.prefix) ||
        defaultWifiFullConfig.modePrefix ||
        "WIFI";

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
        modePrefixRules: parsed.modePrefixRules || defaultWifiFullConfig.modePrefixRules,
        currentMode: modePrefix,
        currentPrefix: modePrefix,
        dataRange: { itemSearchCol: "B", ...(parsed.dataRange || {}) },
        itemRules,
        subTabs,
        autoFolder: {
          ...defaultAutoFolderConfig,
          ...(parsed.autoFolder || {}),
        },
      };
    }
  } catch (e) {
    console.error("Failed to load WiFi config from localStorage", e);
  }
  return {
    ...defaultWifiFullConfig,
    autoFolder: { ...defaultAutoFolderConfig },
    metadataFields: defaultWifiFullConfig.metadataFields.filter(
      (f) =>
        !f.name.includes("測項規則搜尋欄位") &&
        !f.name.toLowerCase().includes("itemsearchcol")
    ),
    subTabs: defaultWifiSubTabs,
  };
}

export function saveWifiFullConfig(cfg: WifiFullConfig) {
  try {
    localStorage.setItem(WIFI_FULL_CONFIG_STORAGE_KEY, JSON.stringify(cfg));
  } catch (e) {
    console.error("Failed to save WiFi config to localStorage", e);
  }
}

export function matchSingleWifiRule(
  lowerTitle: string,
  normTitle: string,
  ruleToken: string
): boolean {
  if (!ruleToken) return true;
  const rawR = ruleToken.replace(/\u00A0/g, " ").trim();
  const lowerR = rawR.toLowerCase();
  const normR = lowerR.replace(/[_\-\s\(\)\[\]]+/g, "");
  if (!normR) return true;

  // 1. TX 比對 (tx, txpwr, wifitx, txpower, power)
  if (/^(?:tx|txpwr|wifitx|txpower|power)$/i.test(normR)) {
    const hasTx =
      /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle) ||
      normTitle.includes("tx") ||
      normTitle.includes("wifitx");
    const hasRx =
      /(?:^|[_\-\s])rx(?:[_\-\s]|$)/i.test(lowerTitle) ||
      normTitle.includes("rx") ||
      normTitle.includes("wifirx");
    if (hasRx && !hasTx) return false;
    return hasTx;
  }

  // 2. RX 比對 (rx, sens, sensitivity, rssi, per, wifirx)
  if (/^(?:rx|sens|sensitivity|rssi|per|wifirx)$/i.test(normR)) {
    const hasTx =
      /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle) ||
      normTitle.includes("tx") ||
      normTitle.includes("wifitx");
    const hasRx =
      /(?:^|[_\-\s])(?:rx|sens|sensitivity|rssi|per)(?:[_\-\s]|$)/i.test(lowerTitle) ||
      normTitle.includes("rx") ||
      normTitle.includes("per") ||
      normTitle.includes("rssi") ||
      normTitle.includes("sens");
    if (hasTx && !hasRx) return false;
    return hasRx;
  }

  // 3. 天線比對 (ANT0, ANT1, ANT2, ANT3)
  const antM = normR.match(/^ant(\d+)$/i);
  if (antM) {
    const antNum = antM[1];
    return (
      new RegExp(`(?:^|[_\-\\s])ant${antNum}(?:[_\-\\s]|$)`, "i").test(lowerTitle) ||
      normTitle.includes(`ant${antNum}`)
    );
  }

  // 4. WiFi 頻段比對 (2.4G, 5G, 6G)
  if (/^(?:2\.?4g|2\.?4ghz|2g)$/i.test(normR)) {
    return (
      lowerTitle.includes("2.4g") ||
      lowerTitle.includes("2.4ghz") ||
      normTitle.includes("2.4g") ||
      normTitle.includes("24g") ||
      /\b24(?:12|17|22|27|32|37|42|47|52|57|62|67|72|84)\b/i.test(lowerTitle) ||
      /[_\-\s]24(?:12|17|22|27|32|37|42|47|52|57|62|67|72|84)[_\-\s]/i.test(lowerTitle) ||
      /24(?:12|17|22|27|32|37|42|47|52|57|62|67|72|84)/.test(normTitle)
    );
  }

  if (/^(?:5g|5ghz)$/i.test(normR)) {
    return (
      lowerTitle.includes("5g") ||
      lowerTitle.includes("5ghz") ||
      normTitle.includes("5g") ||
      /\b5(?:180|200|220|240|260|280|300|320|500|520|540|560|580|600|620|640|660|680|700|720|745|765|785|805|825)\b/i.test(
        lowerTitle
      ) ||
      /[_\-\s]5(?:180|200|220|240|260|280|300|320|500|520|540|560|580|600|620|640|660|680|700|720|745|765|785|805|825)[_\-\s]/i.test(
        lowerTitle
      ) ||
      /5(?:180|200|220|240|260|280|300|320|500|520|540|560|580|600|620|640|660|680|700|720|745|765|785|805|825)/.test(
        normTitle
      )
    );
  }

  if (/^(?:6g|6ghz)$/i.test(normR)) {
    return (
      lowerTitle.includes("6g") ||
      lowerTitle.includes("6ghz") ||
      normTitle.includes("6g") ||
      /\b(?:5955|6\d{3}|70\d{2}|7115)\b/i.test(lowerTitle) ||
      /[_\-\s](?:5955|6\d{3}|70\d{2}|7115)[_\-\s]/i.test(lowerTitle) ||
      /(?:5955|6\d{3}|70\d{2}|7115)/.test(normTitle)
    );
  }

  // 5. WiFi 協定/調變比對
  if (/^(?:11b|b)$/i.test(normR)) {
    return (
      lowerTitle.includes("11b") ||
      normTitle.includes("11b") ||
      normTitle.includes("cck") ||
      normTitle.includes("dsss") ||
      /(?:^|[_\-\s])(?:1m|2m|5\.5m|11m)(?:[_\-\s]|$)/i.test(lowerTitle)
    );
  }

  if (/^(?:11g|g)$/i.test(normR)) {
    return (
      lowerTitle.includes("11g") ||
      normTitle.includes("11g") ||
      normTitle.includes("ofdm") ||
      /(?:^|[_\-\s])(?:6m|9m|12m|18m|24m|36m|48m|54m)(?:[_\-\s]|$)/i.test(lowerTitle)
    );
  }

  if (/^(?:11a|a)$/i.test(normR)) {
    return (
      lowerTitle.includes("11a") ||
      normTitle.includes("11a") ||
      /(?:^|[_\-\s])(?:6m|9m|12m|18m|24m|36m|48m|54m)(?:[_\-\s]|$)/i.test(lowerTitle)
    );
  }

  if (/^(?:11n|n|ht20|ht40)$/i.test(normR)) {
    return (
      lowerTitle.includes("11n") ||
      normTitle.includes("11n") ||
      normTitle.includes("ht20") ||
      normTitle.includes("ht40") ||
      /(?:^|[_\-\s])mcs[0-7](?:[_\-\s]|$)/i.test(lowerTitle) ||
      normTitle.includes("mcs0") ||
      normTitle.includes("mcs7")
    );
  }

  if (/^(?:11ac|ac|vht20|vht40|vht80|vht160)$/i.test(normR)) {
    return (
      lowerTitle.includes("11ac") ||
      normTitle.includes("11ac") ||
      normTitle.includes("vht") ||
      /(?:^|[_\-\s])mcs[8-9](?:[_\-\s]|$)/i.test(lowerTitle)
    );
  }

  if (/^(?:11ax|ax|he20|he40|he80|he160)$/i.test(normR)) {
    return (
      lowerTitle.includes("11ax") ||
      normTitle.includes("11ax") ||
      normTitle.includes("he20") ||
      normTitle.includes("he40") ||
      normTitle.includes("he80") ||
      normTitle.includes("he160") ||
      normTitle.includes("mcs10") ||
      normTitle.includes("mcs11")
    );
  }

  // 6. 一般文字比對 (包含子字串)
  return lowerTitle.includes(lowerR) || normTitle.includes(normR);
}

export function matchWifiItemRule(
  rawTitle: string,
  rules: ItemRule[]
): ItemRule | undefined {
  if (!rawTitle || !rules || rules.length === 0) return undefined;
  const cleanTitle = rawTitle.replace(/\u00A0/g, " ").trim();
  if (!cleanTitle) return undefined;

  const lowerTitle = cleanTitle.toLowerCase();
  const strippedTitle = lowerTitle.replace(/^\[?\d+[\]\.\:\s_-]+/, ""); // 去除測項前贅詞如 "[1] " 或 "1. "
  const normTitle = lowerTitle.replace(/[_\-\s\(\)\[\]]+/g, "");
  const normStripped = strippedTitle.replace(/[_\-\s\(\)\[\]]+/g, "");

  const getActiveRules = (rule: ItemRule) =>
    [rule.rule1, rule.rule2, rule.rule3, rule.rule4, rule.rule5, rule.rule6]
      .map((r) => (r || "").replace(/\u00A0/g, " ").trim())
      .filter((r) => r.length > 0 && !isPlaceholderRule(r));

  const isExcludedByRule = (rule: ItemRule) => {
    const excludes = parseExcludeKeywords(rule.exclude);
    return (
      excludes.length > 0 &&
      excludes.some((ex) => matchSingleWifiRule(lowerTitle, normTitle, ex))
    );
  };

  // 1. 先依據 規則 1~6 進行條件比對 (規則較多者優先比對；有設定規則者必須完全包含所有條件)
  const rulesWithConditions = rules
    .map((rule) => ({ rule, activeRules: getActiveRules(rule) }))
    .filter((entry) => entry.activeRules.length > 0)
    .sort((a, b) => b.activeRules.length - a.activeRules.length);

  for (const { rule, activeRules } of rulesWithConditions) {
    if (isExcludedByRule(rule)) continue;

    const allMatched = activeRules.every((r) => {
      return matchSingleWifiRule(lowerTitle, normTitle, r);
    });

    if (allMatched) {
      // 額外嚴格一致性防護
      const dispLower = (rule.displayName || "").toLowerCase();
      const dispHasTx = /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(dispLower);
      const dispHasRx = /(?:^|[_\-\s])(?:rx|sens|rssi)(?:[_\-\s]|$)/i.test(dispLower);
      const titleHasTx = /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle);
      const titleHasRx = /(?:^|[_\-\s])(?:rx|sens|rssi|per)(?:[_\-\s]|$)/i.test(lowerTitle);

      if (dispHasTx && !dispHasRx && titleHasRx && !titleHasTx) continue;
      if (dispHasRx && !dispHasTx && titleHasTx && !titleHasRx) continue;

      const dispAnt = dispLower.match(/ant(\d+)/i);
      const titleAnt = lowerTitle.match(/ant(\d+)/i);
      if (dispAnt && titleAnt && dispAnt[1] !== titleAnt[1]) continue;

      return rule;
    }
  }

  // 2. 僅對未設定 規則 1~6 的規則，進行 displayName / originalName 完全或包含比對
  const rulesWithoutConditions = rules.filter((rule) => rule && getActiveRules(rule).length === 0);

  for (const rule of rulesWithoutConditions) {
    if (isExcludedByRule(rule)) continue;

    const disp = (rule.displayName || "").trim();
    const orig = (rule.originalName || "").trim();

    if (disp) {
      const dispLower = disp.toLowerCase();
      const dispNorm = dispLower.replace(/[_\-\s\(\)\[\]]+/g, "");
      if (
        lowerTitle === dispLower ||
        strippedTitle === dispLower ||
        normTitle === dispNorm ||
        normStripped === dispNorm
      ) {
        return rule;
      }
    }
    if (orig) {
      const origLower = orig.toLowerCase();
      const origNorm = origLower.replace(/[_\-\s\(\)\[\]]+/g, "");
      if (
        lowerTitle === origLower ||
        strippedTitle === origLower ||
        normTitle === origNorm ||
        normStripped === origNorm
      ) {
        return rule;
      }
    }
  }

  const sortedByDisp = [...rulesWithoutConditions].sort((a, b) => {
    const aLen = Math.max((a.displayName || "").length, (a.originalName || "").length);
    const bLen = Math.max((b.displayName || "").length, (b.originalName || "").length);
    return bLen - aLen;
  });

  for (const rule of sortedByDisp) {
    if (isExcludedByRule(rule)) continue;

    const targets = [rule.displayName, rule.originalName]
      .filter((t): t is string => !!t && t.trim().length >= 3)
      .map((t) => t.trim());

    for (const target of targets) {
      const tLower = target.toLowerCase();
      const tNorm = tLower.replace(/[_\-\s\(\)\[\]]+/g, "");

      // 方向保護：若 target 明確為 TX，而標題明確為 RX (且無 TX)，不比對；反之亦然
      const tHasTx = /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(tLower);
      const tHasRx = /(?:^|[_\-\s])(?:rx|sens|rssi)(?:[_\-\s]|$)/i.test(tLower);
      const titleHasTx = /(?:^|[_\-\s])tx(?:[_\-\s]|$)/i.test(lowerTitle);
      const titleHasRx = /(?:^|[_\-\s])(?:rx|sens|rssi|per)(?:[_\-\s]|$)/i.test(lowerTitle);

      if (tHasTx && !tHasRx && titleHasRx && !titleHasTx) continue;
      if (tHasRx && !tHasTx && titleHasTx && !titleHasRx) continue;

      // 天線保護
      const tAnt = tLower.match(/ant(\d+)/i);
      const titleAnt = lowerTitle.match(/ant(\d+)/i);
      if (tAnt && titleAnt && tAnt[1] !== titleAnt[1]) continue;

      // 前綴
      if (
        lowerTitle.startsWith(tLower) ||
        strippedTitle.startsWith(tLower) ||
        normTitle.startsWith(tNorm) ||
        normStripped.startsWith(tNorm)
      ) {
        return rule;
      }

      // 包含
      if (
        lowerTitle.includes(tLower) ||
        strippedTitle.includes(tLower) ||
        normTitle.includes(tNorm) ||
        normStripped.includes(tNorm)
      ) {
        return rule;
      }
    }
  }

  return undefined;
}

interface WifiSettingViewProps {
  config: WifiFullConfig;
  onConfigChange: (newConfig: WifiFullConfig) => void;
  onApplyAndReturnToData: () => void;
  modePrefix?: string;
  onModePrefixChange?: (prefix: string) => void;
}

export default function WifiSettingView({
  config,
  onConfigChange,
  onApplyAndReturnToData,
  modePrefix,
  onModePrefixChange,
}: WifiSettingViewProps) {
  const [localConfig, setLocalConfig] = useState<WifiFullConfig>(config);
  const [successMsg, setSuccessMsg] = useState<string>("");
  const [ruleSearchQuery, setRuleSearchQuery] = useState<string>("");
  const [dragMetaIdx, setDragMetaIdx] = useState<number | null>(null);
  const [dragOverMetaIdx, setDragOverMetaIdx] = useState<number | null>(null);

  useEffect(() => {
    setLocalConfig(config);
  }, [config]);

  const handleToggleUseModePrefix = (enabled: boolean) => {
    const newConfig: WifiFullConfig = {
      ...localConfig,
      useModePrefix: enabled,
    };
    setLocalConfig(newConfig);
    saveWifiFullConfig(newConfig);
    onConfigChange(newConfig);
  };

  const handleModePrefixChange = (val: string) => {
    const cleanVal = val.toUpperCase().trim();
    const newConfig: WifiFullConfig = {
      ...localConfig,
      modePrefix: cleanVal,
      currentPrefix: cleanVal,
      currentMode: cleanVal,
    };
    setLocalConfig(newConfig);
    saveWifiFullConfig(newConfig);
    onConfigChange(newConfig);
    if (onModePrefixChange) {
      onModePrefixChange(cleanVal);
    }
  };

  const handleSelectTemplate = (tmpl: string) => {
    const cleanVal = tmpl.toUpperCase().trim();
    const newConfig: WifiFullConfig = {
      ...localConfig,
      modePrefix: cleanVal,
      currentPrefix: cleanVal,
      currentMode: cleanVal,
    };
    setLocalConfig(newConfig);
    saveWifiFullConfig(newConfig);
    onConfigChange(newConfig);
    if (onModePrefixChange) {
      onModePrefixChange(cleanVal);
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

  const fileInputRef = useRef<HTMLInputElement>(null);
  const itemRulesFileInputRef = useRef<HTMLInputElement>(null);
  const fallbackFolderInputRef = useRef<HTMLInputElement>(null);

  const [boundHandleName, setBoundHandleName] = useState<string>("");
  const [cachedFolderInfo, setCachedFolderInfo] = useState<{ folderName: string; count: number } | null>(null);

  useEffect(() => {
    (async () => {
      const handle = await loadDirectoryHandle("wifi");
      if (handle) {
        setBoundHandleName(handle.name || "已選取資料夾");
      } else {
        setBoundHandleName("");
      }
      const cached = getCachedFolderFiles("wifi", localConfig.autoFolder?.includeSubfolders !== false);
      if (cached) {
        setCachedFolderInfo({ folderName: cached.folderName, count: cached.files.length });
      } else {
        setCachedFolderInfo(null);
      }
    })();
  }, [localConfig.autoFolder?.includeSubfolders]);

  const handleAutoFolderChange = (patch: Partial<AutoFolderConfig>) => {
    setLocalConfig((prev) => {
      const current: AutoFolderConfig = {
        ...defaultAutoFolderConfig,
        ...(prev.autoFolder || {}),
      };
      const updatedAuto: AutoFolderConfig = { ...current, ...patch };
      const newConfig: WifiFullConfig = { ...prev, autoFolder: updatedAuto };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handlePickAutoFolder = async () => {
    const res = await tryPickDirectoryHandle("wifi");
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
    setCachedFolderFiles("wifi", folderName, excelFiles);
    clearDirectoryHandle("wifi");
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
    await clearDirectoryHandle("wifi");
    clearCachedFolderFiles("wifi");
    setBoundHandleName("");
    setCachedFolderInfo(null);
    handleAutoFolderChange({
      folderPath: "",
    });
  };

  const handleToggleTab = (tabKey: keyof EnabledTabsConfig, enabled: boolean) => {
    setLocalConfig((prev) => {
      const currentEnabled = prev.enabledTabs || {
        chart: false,
        cpk: false,
        compare: false,
        grr: false,
        golden: false,
      };
      const newConfig: WifiFullConfig = {
        ...prev,
        enabledTabs: {
          ...currentEnabled,
          [tabKey]: enabled,
        },
      };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleMetadataChange = (index: number, key: keyof MetadataFieldRule, val: any) => {
    setLocalConfig((prev) => {
      const updated = [...prev.metadataFields];
      updated[index] = { ...updated[index], [key]: val };
      const newConfig = { ...prev, metadataFields: updated };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleAddMetadataRow = () => {
    setLocalConfig((prev) => {
      const newConfig = {
        ...prev,
        metadataFields: [
          ...prev.metadataFields,
          {
            id: Date.now().toString(),
            name: "New_Field",
            cell: "A1",
            stripRule: "",
          },
        ],
      };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleDeleteMetadataRow = (index: number) => {
    setLocalConfig((prev) => {
      const newConfig = {
        ...prev,
        metadataFields: prev.metadataFields.filter((_, i) => i !== index),
      };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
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
    const newConfig = { ...localConfig, metadataFields: updated };
    setLocalConfig(newConfig);
    saveWifiFullConfig(newConfig);
    onConfigChange(newConfig);
  };

  const handleDataRangeChange = (key: keyof DataRangeConfig, val: string) => {
    setLocalConfig((prev) => {
      const newConfig = {
        ...prev,
        dataRange: { ...prev.dataRange, [key]: val },
      };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleMeasuredColChange = (val: string) => {
    const cleanVal = val.toUpperCase().trim();
    setLocalConfig((prev) => {
      const newConfig = {
        ...prev,
        dataRange: { ...prev.dataRange, measuredCol: cleanVal || "D" },
      };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleItemRuleChange = (index: number, key: keyof ItemRule, val: string) => {
    setLocalConfig((prev) => {
      const updated = [...prev.itemRules];
      updated[index] = { ...updated[index], [key]: val };
      const newConfig = { ...prev, itemRules: updated };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleAddItemRule = () => {
    setLocalConfig((prev) => {
      const newConfig = {
        ...prev,
        itemRules: [
          ...prev.itemRules,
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
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleDeleteItemRule = (index: number) => {
    setLocalConfig((prev) => {
      const newConfig = {
        ...prev,
        itemRules: prev.itemRules.filter((_, i) => i !== index),
      };
      saveWifiFullConfig(newConfig);
      onConfigChange(newConfig);
      return newConfig;
    });
  };

  const handleSave = () => {
    saveWifiFullConfig(localConfig);
    onConfigChange(localConfig);
    setSuccessMsg("WiFi 讀取設定已儲存！匯入 Excel 時將先依據此規則篩選，符合才匯入。");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  const handleReset = () => {
    setLocalConfig(defaultWifiFullConfig);
    saveWifiFullConfig(defaultWifiFullConfig);
    onConfigChange(defaultWifiFullConfig);
    setSuccessMsg("已還原為 WiFi 標準設定 (SN: D4, Time: E1, Station: D1, Mode: C1, Config: B2, 實測值: D)！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  // 匯出設定成 Excel
  const handleExportConfigExcel = () => {
    const currentSubTabs = localConfig.subTabs || [];
    const modePrefixRulesToExport =
      localConfig.modePrefixRules && localConfig.modePrefixRules.length > 0
        ? localConfig.modePrefixRules
        : [
            {
              id: "w_mp_default",
              mode: localConfig.modePrefix || "WIFI",
              prefix: localConfig.modePrefix || "WIFI",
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
    XLSX.utils.book_append_sheet(wb, ws, "WiFi_Setting");
    XLSX.writeFile(wb, "WiFi_Setting_Config.xlsx");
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
              id: `w_mp_${r}`,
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
              id: `sub_w_${r}`,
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
          const importedPrefix = activeMp ? (activeMp.prefix || activeMp.mode) : (localConfig.modePrefix || "WIFI");
          const updated: WifiFullConfig = {
            metadataFields: newMeta.length > 0 ? newMeta : localConfig.metadataFields,
            modePrefixRules: newModePrefix.length > 0 ? newModePrefix : localConfig.modePrefixRules,
            modePrefix: importedPrefix,
            currentMode: activeMp ? activeMp.mode : localConfig.currentMode,
            currentPrefix: importedPrefix,
            subTabs: newSubTabs.length > 0 ? newSubTabs : localConfig.subTabs,
            itemRules: newItemRules.length > 0 ? newItemRules : localConfig.itemRules,
            autoFolder: localConfig.autoFolder,
          };
          setLocalConfig(updated);
          saveWifiFullConfig(updated);
          onConfigChange(updated);
          if (onModePrefixChange) {
            onModePrefixChange(importedPrefix);
          }
          setSuccessMsg("已成功從 Excel 匯入 WiFi 設定表格 (包含模式與分頁前綴及子分頁規則)！");
          setTimeout(() => setSuccessMsg(""), 3500);
        }
      } catch (err: any) {
        alert("WiFi 設定檔匯入失敗: " + (err.message || String(err)));
      }
    };
    reader.readAsBinaryString(file as Blob);
  };

  // 匯出第 2 區塊「測項規則與名稱對照」成 Excel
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
    XLSX.utils.book_append_sheet(wb, ws, "WiFi_Item_Rules");
    XLSX.writeFile(wb, "WiFi_Item_Rules.xlsx");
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
            id: `rule_wifi_${Date.now()}_${r}`,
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
          alert("未在檔案中解析到有效的 WiFi 測項規則！請確認檔案欄位包含「顯示名稱」或「規則」。");
          return;
        }

        setLocalConfig((prev) => {
          const existingMap = new Map<string, ItemRule>();
          prev.itemRules.forEach((rule) => {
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
          const updated = { ...prev, itemRules: merged };
          saveWifiFullConfig(updated);
          onConfigChange(updated);
          return updated;
        });

        setSuccessMsg(`成功匯入 ${importedRules.length} 筆 WiFi 測項規則並完成合併！`);
        setTimeout(() => setSuccessMsg(""), 3500);
      } catch (err: any) {
        alert("匯入測項規則失敗: " + (err.message || String(err)));
      } finally {
        if (e.target) e.target.value = "";
      }
    };
    reader.readAsBinaryString(file as Blob);
  };

  const handleClearItemRules = () => {
    const updated = { ...localConfig, itemRules: [] };
    setLocalConfig(updated);
    saveWifiFullConfig(updated);
    onConfigChange(updated);
    setSuccessMsg("已全部清空所有 WiFi 測項規則！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  const handleClearMetadata = () => {
    const updated = { ...localConfig, metadataFields: [] };
    setLocalConfig(updated);
    saveWifiFullConfig(updated);
    onConfigChange(updated);
    setSuccessMsg("已清空所有橫欄名稱設定！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  const handleClearAllConfig = () => {
    const updated: WifiFullConfig = {
      metadataFields: [],
      itemRules: [],
    };
    setLocalConfig(updated);
    saveWifiFullConfig(updated);
    onConfigChange(updated);
    setSuccessMsg("已全部清空所有 WiFi 設定！");
    setTimeout(() => setSuccessMsg(""), 3500);
  };

  const handleAddSubTab = () => {
    const currentList = localConfig.subTabs || [];
    const newTab: SubTabConfig = {
      id: `sub_w_${Date.now()}`,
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
    const newConfig: WifiFullConfig = { ...localConfig, subTabs: updated };
    setLocalConfig(newConfig);
    saveWifiFullConfig(newConfig);
    onConfigChange(newConfig);
  };

  const handleSubTabChange = (index: number, key: keyof SubTabConfig, val: string) => {
    const currentList = [...(localConfig.subTabs || [])];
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
    const newConfig: WifiFullConfig = { ...localConfig, subTabs: currentList };
    setLocalConfig(newConfig);
    saveWifiFullConfig(newConfig);
    onConfigChange(newConfig);
  };

  const handleDeleteSubTab = (index: number) => {
    const currentList = localConfig.subTabs || [];
    const updated = currentList.filter((_, i) => i !== index);
    const newConfig: WifiFullConfig = { ...localConfig, subTabs: updated };
    setLocalConfig(newConfig);
    saveWifiFullConfig(newConfig);
    onConfigChange(newConfig);
  };

  return (
    <div className="flex-1 flex flex-col bg-gray-50 overflow-y-auto p-3 sm:p-6 min-h-0">
      <div className="max-w-5xl w-full mx-auto space-y-4 sm:space-y-6">
        {/* Top Control Bar */}
        <div className="bg-white border border-gray-300 rounded-md p-4 shadow-xs flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h2 className="text-base sm:text-lg font-bold text-gray-900 flex items-center gap-2">
              <Wifi size={20} className="text-emerald-600" />
              WiFi SETTING (橫式多台總表讀取規則設定)
            </h2>
            <p className="text-gray-500 text-xs mt-0.5">
              設定匯入 WiFi 產線測試報告時，各欄位名稱、儲存格座標與去除規則。
            </p>
          </div>

          <div className="flex items-center gap-2 flex-wrap">
            <button
              onClick={handleReset}
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs cursor-pointer"
              title="還原為預設 WiFi 座標與規則設定"
            >
              <RotateCcw size={14} />
              還原 WiFi 範本
            </button>
            <button
              onClick={handleExportConfigExcel}
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs cursor-pointer"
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
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors shadow-2xs cursor-pointer"
              title="匯入 WiFi 設定 Excel 檔案"
            >
              <Upload size={14} />
              匯入設定檔
            </button>
            <button
              onClick={handleClearAllConfig}
              className="flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-red-700 bg-white border border-red-300 rounded hover:bg-red-50 transition-colors shadow-2xs cursor-pointer"
              title="全部清空所有橫欄設定與測項規則"
            >
              <Trash2 size={14} />
              全部清空設定
            </button>
            <button
              onClick={handleSave}
              className="flex items-center gap-1 px-3.5 py-1.5 text-xs font-bold text-white bg-blue-600 border border-blue-700 rounded hover:bg-blue-700 transition-colors shadow-xs cursor-pointer"
            >
              <Save size={14} />
              儲存設定
            </button>
            <button
              onClick={() => {
                handleSave();
                onApplyAndReturnToData();
              }}
              className="flex items-center gap-1 px-3.5 py-1.5 text-xs font-bold text-white bg-green-600 border border-green-700 rounded hover:bg-green-700 transition-colors shadow-xs cursor-pointer"
            >
              <Check size={14} />
              儲存並回 WIFI DATA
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
                <SlidersHorizontal size={15} className="text-emerald-600" />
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
                  ? "bg-emerald-50/60 border-emerald-300 text-emerald-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.chart === true}
                  onChange={(e) => handleToggleTab("chart", e.target.checked)}
                  className="w-4 h-4 text-emerald-600 rounded border-gray-300 focus:ring-emerald-500 cursor-pointer accent-emerald-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <BarChart3 size={15} className={localConfig.enabledTabs?.chart === true ? "text-emerald-600" : "text-gray-400"} />
                    CHART 分頁
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">圖表折線分析</span>
                </div>
              </label>

              {/* CPK Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.cpk === true
                  ? "bg-emerald-50/60 border-emerald-300 text-emerald-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.cpk === true}
                  onChange={(e) => handleToggleTab("cpk", e.target.checked)}
                  className="w-4 h-4 text-emerald-600 rounded border-gray-300 focus:ring-emerald-500 cursor-pointer accent-emerald-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <BarChart3 size={15} className={localConfig.enabledTabs?.cpk === true ? "text-emerald-600" : "text-gray-400"} />
                    CPK 分頁
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">製程能力與直方圖</span>
                </div>
              </label>

              {/* Compare Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.compare === true
                  ? "bg-emerald-50/60 border-emerald-300 text-emerald-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.compare === true}
                  onChange={(e) => handleToggleTab("compare", e.target.checked)}
                  className="w-4 h-4 text-emerald-600 rounded border-gray-300 focus:ring-emerald-500 cursor-pointer accent-emerald-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <GitCompare size={15} className={localConfig.enabledTabs?.compare === true ? "text-emerald-600" : "text-gray-400"} />
                    Compare 分頁
                  </span>
                  <span className="text-[11px] text-gray-500 font-normal">多檔案數據比對</span>
                </div>
              </label>

              {/* Plot Tab */}
              <label className={`flex items-center gap-2.5 p-3 rounded-lg border transition-all cursor-pointer select-none ${
                localConfig.enabledTabs?.grr === true
                  ? "bg-emerald-50/60 border-emerald-300 text-emerald-950 font-semibold shadow-2xs"
                  : "bg-gray-50 border-gray-200 text-gray-500 opacity-70 hover:bg-gray-100"
              }`}>
                <input
                  type="checkbox"
                  checked={localConfig.enabledTabs?.grr === true}
                  onChange={(e) => handleToggleTab("grr", e.target.checked)}
                  className="w-4 h-4 text-emerald-600 rounded border-gray-300 focus:ring-emerald-500 cursor-pointer accent-emerald-600"
                />
                <div className="flex flex-col">
                  <span className="text-xs sm:text-sm font-bold flex items-center gap-1.5">
                    <TrendingUp size={15} className={localConfig.enabledTabs?.grr === true ? "text-emerald-600" : "text-gray-400"} />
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
                <FolderSync size={15} className="text-emerald-600" />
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
                    ? "bg-emerald-50/70 border-emerald-300 text-emerald-950 font-semibold shadow-2xs"
                    : "bg-gray-50 border-gray-200 text-gray-600 hover:bg-gray-100"
                }`}
              >
                <input
                  type="checkbox"
                  checked={Boolean(localConfig.autoFolder?.enabled)}
                  onChange={(e) => handleAutoFolderChange({ enabled: e.target.checked })}
                  className="w-4 h-4 text-emerald-600 rounded border-gray-300 focus:ring-emerald-500 cursor-pointer accent-emerald-600"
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
                    className="w-full px-3 py-1.5 pr-7 text-xs font-mono border border-gray-300 rounded-md bg-white text-gray-800 focus:outline-none focus:ring-1 focus:ring-emerald-500"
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
                  className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-emerald-700 bg-emerald-50 border border-emerald-300 rounded-md hover:bg-emerald-100 transition-colors shadow-2xs cursor-pointer whitespace-nowrap"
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
                  className="w-3.5 h-3.5 text-emerald-600 rounded border-gray-300 accent-emerald-600 cursor-pointer"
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
                  className="w-3.5 h-3.5 text-emerald-600 rounded border-gray-300 accent-emerald-600 cursor-pointer"
                />
                <span>包含 CSV 檔（Excel + CSV）</span>
              </label>

              <label className="flex items-center gap-1.5 cursor-pointer select-none pt-2">
                <input
                  type="checkbox"
                  checked={localConfig.autoFolder?.skipDuplicates !== false}
                  onChange={(e) => handleAutoFolderChange({ skipDuplicates: e.target.checked })}
                  className="w-3.5 h-3.5 text-emerald-600 rounded border-gray-300 accent-emerald-600 cursor-pointer"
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
                  className="px-2 py-1 text-xs font-medium border border-gray-300 rounded bg-white text-gray-800 focus:outline-none focus:ring-1 focus:ring-emerald-500 cursor-pointer"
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

        {/* SECTION 1: 橫欄名稱 / 儲存格座標 / 規則(去除) */}
        <div className="bg-white border border-gray-300 rounded-md shadow-xs overflow-hidden">
          <div className="bg-gray-100 px-4 py-2 border-b border-gray-300 flex items-center justify-between">
            <div>
              <span className="text-xs font-bold text-gray-700 uppercase tracking-wide">
                1. 橫欄名稱與儲存格座標設定
              </span>
              <p className="text-[11px] text-gray-500 mt-0.5">
                設定各橫欄讀取座標 (如 Time 填 E1，Station 填 D1)。規則可填去除字串 (如 Config:)、去除前幾位 (如 7 或 去除前7碼)，或只取區間位碼 (如 1-10、3~12 或 只取3到12碼)。可用上/下箭頭或拖曳調整順序，DATA 分頁橫欄順序將即時同步。
              </p>
            </div>
            <div className="flex items-center gap-2">
              <button
                onClick={handleAddMetadataRow}
                className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded hover:bg-blue-100 transition-colors cursor-pointer"
              >
                <Plus size={13} />
                新增橫欄
              </button>
              {localConfig.metadataFields.length > 0 && (
                <button
                  onClick={handleClearMetadata}
                  className="flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-red-600 bg-red-50 border border-red-200 rounded hover:bg-red-100 transition-colors cursor-pointer"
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
                onClick={handleAddSubTab}
                className="flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-emerald-700 bg-emerald-50 border border-emerald-400 rounded-md hover:bg-emerald-100 transition-colors shadow-2xs cursor-pointer whitespace-nowrap"
              >
                <Plus size={14} />
                新增 WiFi 子分頁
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
                  className="w-4 h-4 text-emerald-600 rounded border-gray-300 focus:ring-emerald-500 accent-emerald-600 cursor-pointer"
                />
                <span className="text-xs font-bold text-gray-800 leading-tight">
                  啟用模式/分頁前綴 (Mode Prefix):
                </span>
              </label>
              <div className="w-36 sm:w-40">
                <input
                  type="text"
                  disabled={localConfig.useModePrefix === false}
                  value={localConfig.modePrefix || "WIFI"}
                  onChange={(e) => handleModePrefixChange(e.target.value)}
                  className={`w-full px-3 py-1.5 text-xs font-bold border rounded focus:ring-1 uppercase shadow-2xs ${
                    localConfig.useModePrefix === false
                      ? "bg-gray-100 text-gray-400 border-gray-300 cursor-not-allowed"
                      : "bg-white text-emerald-600 border-emerald-400 focus:bg-white focus:ring-emerald-500"
                  }`}
                  placeholder="例如: WIFI"
                />
              </div>
              <div className="flex items-center gap-2 flex-wrap">
                <span className="text-xs text-gray-500 font-medium">常用範本:</span>
                {["wwan", "LTE", "WIFI", "5G", "RF"].map((tmpl) => {
                  const isSelected =
                    localConfig.useModePrefix !== false &&
                    (localConfig.modePrefix || "WIFI").toUpperCase() === tmpl.toUpperCase();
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
                          ? "bg-emerald-600 text-white border-emerald-600 shadow-xs"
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
                          <span className="font-bold text-emerald-700 font-mono">
                            {localConfig.useModePrefix !== false
                              ? `${localConfig.modePrefix || "WIFI"} RAW DATA`
                              : "RAW DATA"}
                          </span>
                          <span className="bg-emerald-100 text-emerald-800 text-[10px] font-bold px-2 py-0.5 rounded-full border border-emerald-200 whitespace-nowrap font-sans">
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
                    {(localConfig.subTabs || []).map((tab, idx) => (
                      <tr key={tab.id || idx} className="bg-white hover:bg-emerald-50/30 transition-colors">
                        <td className="p-1.5 px-3">
                          <div className="flex items-center gap-1.5">
                            {localConfig.useModePrefix !== false && (
                              <span className="text-[11px] font-bold text-emerald-700 bg-emerald-50 border border-emerald-200 px-1.5 py-1 rounded select-none shrink-0 font-mono">
                                {localConfig.modePrefix || "WIFI"}
                              </span>
                            )}
                            <input
                              type="text"
                              value={tab.name}
                              onChange={(e) => handleSubTabChange(idx, "name", e.target.value)}
                              placeholder="子分頁名稱"
                              className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 font-bold text-emerald-800 bg-transparent"
                            />
                          </div>
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.include1 || tab.rule1 || ""}
                            onChange={(e) => handleSubTabChange(idx, "include1", e.target.value)}
                            placeholder="例如: ANT0"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 text-gray-800 placeholder-gray-400 bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.include2 || tab.rule2 || ""}
                            onChange={(e) => handleSubTabChange(idx, "include2", e.target.value)}
                            placeholder="例如: TX"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 text-gray-800 placeholder-gray-400 bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.include3 || tab.rule3 || ""}
                            onChange={(e) => handleSubTabChange(idx, "include3", e.target.value)}
                            placeholder="選填，例如: 2.4G"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 text-gray-800 placeholder-gray-400 bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.exclude1 ?? tab.exclude ?? ""}
                            onChange={(e) => handleSubTabChange(idx, "exclude1", e.target.value)}
                            placeholder="例如: ANT1"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 text-red-600 font-bold placeholder:text-gray-400 placeholder:font-normal bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.exclude2 ?? ""}
                            onChange={(e) => handleSubTabChange(idx, "exclude2", e.target.value)}
                            placeholder="選填，例如: 5G"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 text-red-600 font-bold placeholder:text-gray-400 placeholder:font-normal bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-3">
                          <input
                            type="text"
                            value={tab.exclude3 ?? ""}
                            onChange={(e) => handleSubTabChange(idx, "exclude3", e.target.value)}
                            placeholder="選填，例如: RX"
                            className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-emerald-500 text-red-600 font-bold placeholder:text-gray-400 placeholder:font-normal bg-transparent font-mono"
                          />
                        </td>
                        <td className="p-1.5 px-2 text-center">
                          <button
                            type="button"
                            onClick={() => handleDeleteSubTab(idx)}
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
                  className="border border-emerald-500 text-emerald-700 bg-emerald-50 font-mono text-xs px-3 py-1 rounded shadow-2xs font-bold"
                >
                  {localConfig.useModePrefix !== false
                    ? `${localConfig.modePrefix || "WIFI"} RAW DATA`
                    : "RAW DATA"}
                </button>
                {(localConfig.subTabs || []).map((tab, idx) => (
                  <button
                    key={tab.id || idx}
                    type="button"
                    className="border border-gray-300 text-gray-700 bg-white font-mono text-xs px-3 py-1 rounded shadow-2xs hover:bg-gray-50"
                  >
                    {localConfig.useModePrefix !== false
                      ? `${localConfig.modePrefix || "WIFI"} ${tab.name || `TAB_${idx + 1}`}`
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
                3. 測項規則與名稱對照 (顯示名稱 / MAX / MIN / 規則)
              </span>
              <span className="text-[11px] text-gray-500 bg-white px-2 py-0.5 rounded border border-gray-200 font-mono">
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
                  value={getWifiMeasuredCol(localConfig)}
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
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[110px]">規則1(包含)</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[110px]">規則2</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[110px]">規則3</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[110px]">規則4</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[110px]">規則5</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[110px]">規則6</th>
                  <th className="py-2 px-3 text-left border-r border-gray-300 min-w-[130px] text-rose-700">排除關鍵字</th>
                  <th className="py-2 px-2 text-center w-14 font-sans">操作</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-gray-200 font-mono">
                {localConfig.itemRules.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="p-4 text-center text-gray-400 font-sans">
                      尚未新增任何測項規則，點擊上方「新增測項規則」或「匯入測項規則」開始設定。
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
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.displayName}
                          onChange={(e) => handleItemRuleChange(realIndex, "displayName", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono font-bold text-gray-900 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="例如: 2.4G_11b_1M_Tx_ANT0"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.min}
                          onChange={(e) => handleItemRuleChange(realIndex, "min", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono font-bold text-orange-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="17.5"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.max}
                          onChange={(e) => handleItemRuleChange(realIndex, "max", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono font-bold text-orange-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="20.5"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule1}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule1", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono text-gray-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="2.4G"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule2}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule2", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono text-gray-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="11b"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule3}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule3", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono text-gray-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="Tx"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule4}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule4", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono text-gray-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="ANT0"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule5 || ""}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule5", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono text-gray-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="規則5"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.rule6 || ""}
                          onChange={(e) => handleItemRuleChange(realIndex, "rule6", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono text-gray-700 border border-gray-300 rounded focus:bg-white focus:ring-1 focus:ring-blue-500 bg-transparent"
                          placeholder="規則6"
                        />
                      </td>
                      <td className="p-1.5 px-3 border-r border-gray-300">
                        <input
                          type="text"
                          value={rule.exclude || ""}
                          onChange={(e) => handleItemRuleChange(realIndex, "exclude", e.target.value)}
                          className="w-full px-2 py-1 text-xs font-mono border border-rose-200 rounded focus:bg-white focus:ring-1 focus:ring-rose-500 bg-rose-50/30 text-rose-800 placeholder-rose-300"
                          placeholder="例如: LOSS, CAL"
                          title="若原始測項名稱包含此關鍵字則排除不匹配（多個關鍵字可用逗號或空白分隔）"
                        />
                      </td>
                      <td className="p-1.5 px-2 text-center">
                        <button
                          onClick={() => handleDeleteItemRule(realIndex)}
                          className="p-1 text-gray-400 hover:text-red-600 rounded hover:bg-gray-100 transition-colors cursor-pointer"
                          title="刪除此規則"
                        >
                          <Trash2 size={14} />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}
