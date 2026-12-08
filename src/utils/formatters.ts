export function isLteHeader(header: string): boolean {
  if (!header || header === "SN" || header === "Time") return false;
  const regex = /^([a-zA-Z0-9]+)_([LMH]CH|[LMH])_(Tx|Rx).*?_(ANT[0-9]+)(?:_.*)?$/i;
  return regex.test(header);
}

/**
 * Checks whether a test header is a 5G NR item (starting with 'n' or 'N', e.g. n25_H_Tx_ANT0).
 */
export function is5gHeader(header: string): boolean {
  if (!header || header === "SN" || header === "Time") return false;
  const trimmed = header.trim();
  const formatted = formatLteHeader(trimmed);
  const lowerH = trimmed.toLowerCase();
  const lowerF = formatted.toLowerCase();
  return (
    lowerH.startsWith("n") ||
    lowerF.startsWith("n") ||
    lowerH.startsWith("5g_n") ||
    lowerH.startsWith("nr_n") ||
    lowerH.startsWith("nr5g_")
  );
}

export function isWifiHeader(header: string): boolean {
  if (!header || header === "SN" || header === "Time") return false;
  const wifiMatch = /(?:WIFI_)?(TX|RX)_(\d+)_([A-Za-z0-9]+)(?:-[0-9]+)?/i;
  const btMatch = /BT_(TX|RX)_([A-Za-z0-9]+)_(\d+)/i;
  const wifiBandMatch = /^(?:2\.4G|5G|6G)_[A-Za-z0-9_]+/i;
  return (
    wifiMatch.test(header) ||
    btMatch.test(header) ||
    wifiBandMatch.test(header) ||
    /wifi/i.test(header)
  );
}

import { ItemRule, matchItemRule, isPlaceholderRule, parseExcludeKeywords } from "../components/LteSettingView";
import { matchWifiItemRule } from "../components/WifiSettingView";

/**
 * Formats LTE RF test title into concise display format:
 * EX. B8_LCH_Tx_Max_power_BW10_RB12_23dBm_ANT0     -> B8_L_Tx_ANT0
 * EX. B71_LCH_Tx_Max_power_BW10_RB12_23dBm_ANT0_6H -> B71_L_Tx_ANT0
 * EX. B13_MCH_Rx_Power_BW10_RB20_-80dBm_ANT0       -> B13_M_Rx_ANT0
 * EX. B8_LCH_Tx_Max_power_BW10_RB12_23dBm_ANT1     -> B8_L_Tx_ANT1
 * EX. B71_L_Tx_ANT0                                -> B71_L_Tx_ANT0
 * EX. [NR] n41_MCH_Tx_Max_power_BW10_ANT1_6V       -> n41_M_Tx_ANT1
 * EX. n41_MCH_TX_ANT1                              -> n41_M_Tx_ANT1
 */
export function formatLteHeader(header: string): string {
  if (!header || header === "SN" || header === "Time") return header;

  const clean = header
    .replace(/^\[(?:NR|LTE|5G|RF)\]\s*/i, "")
    .replace(/^(?:5G_|NR_|RF_)/i, "")
    .trim();

  // Handles both full QSPR names (with or without condition suffixes e.g. _6H, _5V, _7H, _7V, _3.3V)
  // as well as short names like B71_L_Tx_ANT0, B71_L_Tx_ANT0_6H, n41_MCH_TX_ANT1
  const regex = /^([a-zA-Z0-9]+)_([LMH]CH|[LMH])_(Tx|Rx).*?_(ANT[0-9]+)(?:_.*)?$/i;
  const match = clean.match(regex);
  if (match) {
    const band = match[1];
    const ch = match[2].charAt(0).toUpperCase();
    const type = match[3].toLowerCase() === "tx" ? "Tx" : "Rx";
    const ant = match[4].toUpperCase();
    return `${band}_${ch}_${type}_${ant}`;
  }

  return header;
}

/**
 * Formats WIFI RF test title into concise display format:
 * EX. WIFI_TX_2412_OFDM-54_NON_HT_BW-20_ANT1_13.0_POWER_DBM_RMS_AVG_S1_7H -> TX_2412_OFDM
 * EX. WIFI_RX_2412_OFDM-54_NON_HT_BW-20_ANT1_-70.0_RSSI_RX1_7H            -> RX_2412_OFDM
 * EX. WIFI_TX_2412_CCK-11_NON_HT_BW-20_ANT1_15.0_POWER_DBM_RMS_AVG_S1_7H  -> TX_2412_CCK
 * EX. WIFI_RX_2412_DSSS-1_NON_HT_BW-20_ANT1_-90.0_RSSI_RX1_7H             -> RX_2412_DSSS
 */
export function formatWifiHeader(header: string): string {
  if (!header || header === "SN" || header === "Time") return header;

  // Pattern 1: WIFI_(TX|RX)_(\d+)_([A-Za-z0-9]+)(?:-[0-9]+)?
  const wifiMatch = header.match(/(?:WIFI_)?(TX|RX)_(\d+)_([A-Za-z0-9]+)(?:-[0-9]+)?/i);
  if (wifiMatch) {
    const type = wifiMatch[1].toUpperCase();
    const freq = wifiMatch[2];
    const mod = wifiMatch[3].toUpperCase();
    return `${type}_${freq}_${mod}`;
  }

  // Pattern 2: BT_(TX|RX)_([A-Za-z0-9]+)_(\d+)
  const btMatch = header.match(/BT_(TX|RX)_([A-Za-z0-9]+)_(\d+)/i);
  if (btMatch) {
    const type = btMatch[1].toUpperCase();
    const mod = btMatch[2].toUpperCase();
    const freq = btMatch[3];
    return `${type}_${freq}_${mod}`;
  }

  return header;
}

/**
 * Normalizes test names by stripping condition/voltage/polarization suffixes.
 * E.g. B71_LCH_Tx_Max_power_BW10_RB12_23dBm_ANT0_6H -> B71_LCH_Tx_Max_power_BW10_RB12_23dBm_ANT0
 * E.g. B8_LCH_Tx_Max_power_BW10_RB12_23dBm_ANT0_5V  -> B8_LCH_Tx_Max_power_BW10_RB12_23dBm_ANT0
 * E.g. B71_L_Tx_ANT0_6H                              -> B71_L_Tx_ANT0
 */
export function normalizeTestName(name: string): string {
  if (!name) return "";
  let n = name.trim();
  // Strip condition suffixes after ANT (e.g. _ANT0_6H -> _ANT0, _ANT1_5V -> _ANT1)
  n = n.replace(/(ANT\d+)(?:_[A-Za-z0-9_.-]+)$/i, "$1");
  // Strip trailing voltage/temp/polarization suffix e.g. _5V, _6H, _7V, _3.3V, _H, _V
  n = n.replace(/_[\d.]+[VvHh]$/i, "");
  n = n.replace(/_[HV]$/i, "");
  return n.trim();
}

/**
 * Finds the best matching header from existing table headers for an incoming test name.
 */
export function findMatchingHeader(test: string, existingHeaders: string[]): string {
  if (!test) return test;
  if (existingHeaders.includes(test)) return test;

  const sLte = formatLteHeader(test);
  if (sLte !== test) {
    if (existingHeaders.includes(sLte)) return sLte;
    const matchByFormat = existingHeaders.find((h) => formatLteHeader(h) === sLte);
    if (matchByFormat) return matchByFormat;
    // Prefer the short format name for new headers
    return sLte;
  }

  const sWifi = formatWifiHeader(test);
  if (sWifi !== test) {
    if (existingHeaders.includes(sWifi)) return sWifi;
    const matchByWifi = existingHeaders.find((h) => formatWifiHeader(h) === sWifi);
    if (matchByWifi) return matchByWifi;
    // Prefer the short format name for new headers
    return sWifi;
  }

  const norm = normalizeTestName(test);
  if (norm && existingHeaders.includes(norm)) return norm;

  return norm || test;
}

const headerKeyCache = new Map<string, string>();
const rowSchemaSigCache = new WeakMap<Record<string, any>, string>();
const rulesLookupCache = new WeakMap<ItemRule[], Map<string, ItemRule>>();
const NOT_FOUND_KEY = "__RF_KEY_NOT_FOUND__";

export function clearHeaderKeyCache() {
  headerKeyCache.clear();
}

function getRowSchemaSig(row: Record<string, any>): string {
  let sig = rowSchemaSigCache.get(row);
  if (sig !== undefined) return sig;
  const keys = Object.keys(row);
  const len = keys.length;
  sig = len === 0 ? "0" : `${len}|${keys[0]}|${keys[len >> 1]}|${keys[len - 1]}`;
  rowSchemaSigCache.set(row, sig);
  return sig;
}

function getRuleMap(rules: ItemRule[]): Map<string, ItemRule> {
  let map = rulesLookupCache.get(rules);
  if (map) return map;
  map = new Map<string, ItemRule>();
  for (let i = 0; i < rules.length; i++) {
    const r = rules[i];
    if (!r.displayName) continue;
    const lower = r.displayName.trim().toLowerCase();
    if (!map.has(lower)) map.set(lower, r);
    const norm = lower.replace(/[_\-\s]+/g, "");
    if (norm && !map.has(norm)) map.set(norm, r);
  }
  rulesLookupCache.set(rules, map);
  return map;
}

/**
 * Safely extracts a cell value from a row for a given header,
 * checking direct match, short formatted name (e.g. B71_L_Tx_ANT0),
 * normalized name without suffix, or any matching key in the row.
 * Uses high-performance key resolution caching (including negative hits) across rows with identical schema.
 */
export function getRowValue(
  row: Record<string, any> | undefined,
  header: string,
  rules?: ItemRule[]
): string {
  if (!row || !header) return "";

  // Fast path 1: Direct match
  const direct = row[header];
  if (direct !== undefined && direct !== "") {
    return String(direct);
  }

  // Fast path 2: Cached key resolution lookup (with O(1) WeakMap schema signature)
  const schemaSig = getRowSchemaSig(row);
  const rulesSig = rules ? rules.length : 0;
  const cacheKey = `${schemaSig}__${header}__${rulesSig}`;

  const cachedKey = headerKeyCache.get(cacheKey);
  if (cachedKey !== undefined) {
    if (cachedKey === NOT_FOUND_KEY) {
      return "";
    }
    if (cachedKey in row) {
      const val = row[cachedKey];
      return val !== undefined && val !== "" ? String(val) : "";
    }
  }

  const recordAndReturn = (foundKey: string, foundVal: any): string => {
    headerKeyCache.set(cacheKey, foundKey);
    return String(foundVal);
  };

  // 1.1 Case-insensitive and normalized direct match (e.g. n41_MCH_TX_ANT1 vs n41_MCH_Tx_ANT1)
  const lowerHeader = header.toLowerCase();
  const normHeader = lowerHeader.replace(/[_\-\s]+/g, "");
  const entries = Object.entries(row);
  for (let i = 0; i < entries.length; i++) {
    const k = entries[i][0];
    const val = entries[i][1];
    if (val === undefined || val === "") continue;
    const lowerK = k.toLowerCase();
    if (lowerK === lowerHeader) {
      return recordAndReturn(k, val);
    }
    if (normHeader.length > 0 && lowerK.replace(/[_\-\s]+/g, "") === normHeader) {
      return recordAndReturn(k, val);
    }
  }

  // 1.2 Match via ItemRules if available (O(1) rule map lookup)
  if (rules && rules.length > 0) {
    const ruleMap = getRuleMap(rules);
    const targetRule = ruleMap.get(lowerHeader) || (normHeader ? ruleMap.get(normHeader) : undefined);
    if (targetRule) {
      const targetActiveRules = [
        targetRule.rule1,
        targetRule.rule2,
        targetRule.rule3,
        targetRule.rule4,
        targetRule.rule5,
        targetRule.rule6,
      ]
        .map((r) => (r || "").replace(/\u00A0/g, " ").trim())
        .filter((r) => r.length > 0 && !isPlaceholderRule(r));

      const targetExcludes = parseExcludeKeywords(targetRule.exclude);
      const targetDispLower = targetRule.displayName.trim().toLowerCase();
      const targetDispNorm = targetDispLower.replace(/[_\-\s]+/g, "");
      const singleRuleArr = [targetRule];

      for (let i = 0; i < entries.length; i++) {
        const k = entries[i][0];
        const val = entries[i][1];
        if (val === undefined || val === "") continue;
        if (k === "SN" || k === "Time" || k === "Station" || k === "Mode" || k === "Phase" || k === "Config" || k === "Result") continue;
        const lowerK = k.toLowerCase();
        const normK = lowerK.replace(/[_\-\s]+/g, "");
        if (targetActiveRules.length === 0 && targetExcludes.length === 0) {
          if (
            lowerK.startsWith(targetDispLower) ||
            normK.startsWith(targetDispNorm) ||
            lowerK.includes(targetDispLower)
          ) {
            return recordAndReturn(k, val);
          }
        }
        if (matchItemRule(k, singleRuleArr) || matchWifiItemRule(k, singleRuleArr)) {
          return recordAndReturn(k, val);
        }
      }

      // 若該測項規則有設定包含條件 (規則1~6) 或排除關鍵字，且沒有任何欄位完全符合時，不可降級使用模糊名稱比對
      if (targetActiveRules.length > 0 || targetExcludes.length > 0) {
        headerKeyCache.set(cacheKey, NOT_FOUND_KEY);
        return "";
      }
    }
  }

  // 2. Formatted LTE short name match
  const lteShort = formatLteHeader(header);
  if (lteShort !== header && row[lteShort] !== undefined && row[lteShort] !== "") {
    return recordAndReturn(lteShort, row[lteShort]);
  }

  // 3. Formatted WiFi short name match
  const wifiShort = formatWifiHeader(header);
  if (wifiShort !== header && row[wifiShort] !== undefined && row[wifiShort] !== "") {
    return recordAndReturn(wifiShort, row[wifiShort]);
  }

  // 4. Normalized name without suffix match
  const norm = normalizeTestName(header);
  if (norm !== header && row[norm] !== undefined && row[norm] !== "") {
    return recordAndReturn(norm, row[norm]);
  }

  // 5. Scan row keys if any key formats to the same short name
  for (let i = 0; i < entries.length; i++) {
    const k = entries[i][0];
    const val = entries[i][1];
    if (val === undefined || val === "") continue;
    if (k === header || k === "SN" || k === "Time" || k === "Station" || k === "Mode" || k === "Phase" || k === "Config" || k === "Result") continue;
    if (lteShort && formatLteHeader(k) === lteShort) {
      return recordAndReturn(k, val);
    }
    if (wifiShort && formatWifiHeader(k) === wifiShort) {
      return recordAndReturn(k, val);
    }
    if (norm && normalizeTestName(k) === norm) {
      return recordAndReturn(k, val);
    }
  }

  headerKeyCache.set(cacheKey, NOT_FOUND_KEY);
  return "";
}


export const LTE_BAND_TX_FREQ_MAP: Record<string, { L: number; M: number; H: number }> = {
  B71: { L: 668, M: 680.5, H: 693 },
  N71: { L: 668, M: 680.5, H: 693 },
  B12: { L: 704, M: 707.5, H: 711 },
  B13: { L: 779.5, M: 782, H: 784.5 },
  B14: { L: 790.5, M: 793, H: 795.5 },
  B17: { L: 706.5, M: 710, H: 713.5 },
  B28: { L: 705.5, M: 724, H: 742.5 },
  B20: { L: 837, M: 847, H: 857 },
  B5: { L: 826.5, M: 836.5, H: 846.5 },
  N5: { L: 826.5, M: 836.5, H: 846.5 },
  B18: { L: 817.5, M: 822.5, H: 827.5 },
  B19: { L: 832.5, M: 837.5, H: 842.5 },
  B26: { L: 819, M: 831.5, H: 844 },
  B8: { L: 885, M: 897.5, H: 910 },
  N8: { L: 885, M: 897.5, H: 910 },
  B4: { L: 1715, M: 1745, H: 1775 },
  B66: { L: 1715, M: 1745, H: 1775 },
  N66: { L: 1715, M: 1745, H: 1775 },
  B3: { L: 1715, M: 1747.5, H: 1780 },
  N3: { L: 1715, M: 1747.5, H: 1780 },
  B2: { L: 1855, M: 1882.5, H: 1910 },
  B25: { L: 1855, M: 1882.5, H: 1910 },
  N25: { L: 1855, M: 1882.5, H: 1910 },
  B1: { L: 1925, M: 1950, H: 1975 },
  N1: { L: 1925, M: 1950, H: 1975 },
  B30: { L: 2307.5, M: 2310, H: 2312.5 },
  B40: { L: 2305, M: 2350, H: 2395 },
  N40: { L: 2305, M: 2350, H: 2395 },
  B7: { L: 2505, M: 2535, H: 2565 },
  B38: { L: 2575, M: 2595, H: 2615 },
  B41: { L: 2501, M: 2593, H: 2685 },
  N41: { L: 2501, M: 2593, H: 2685 },
  B48: { L: 3555, M: 3625, H: 3695 },
  N77: { L: 3750, M: 3850, H: 3950 },
  N78: { L: 3500, M: 3650, H: 3800 },
  N79: { L: 4500, M: 4700, H: 4900 },
};

export const LTE_BAND_RX_FREQ_MAP: Record<string, { L: number; M: number; H: number }> = {
  B71: { L: 619, M: 634, H: 649 },
  N71: { L: 619, M: 634, H: 649 },
  B12: { L: 731, M: 737.5, H: 744 },
  B13: { L: 748.5, M: 751, H: 753.5 },
  B14: { L: 760.5, M: 763, H: 765.5 },
  B17: { L: 736.5, M: 740, H: 743.5 },
  B28: { L: 760.5, M: 779, H: 797.5 },
  B20: { L: 793, M: 803, H: 813 },
  B5: { L: 871.5, M: 881.5, H: 891.5 },
  N5: { L: 871.5, M: 881.5, H: 891.5 },
  B18: { L: 862.5, M: 867.5, H: 872.5 },
  B19: { L: 877.5, M: 882.5, H: 887.5 },
  B26: { L: 864, M: 876.5, H: 889 },
  B8: { L: 930, M: 942.5, H: 955 },
  N8: { L: 930, M: 942.5, H: 955 },
  B4: { L: 2115, M: 2145, H: 2175 },
  B66: { L: 2115, M: 2145, H: 2175 },
  N66: { L: 2115, M: 2145, H: 2175 },
  B3: { L: 1810, M: 1842.5, H: 1875 },
  N3: { L: 1810, M: 1842.5, H: 1875 },
  B2: { L: 1935, M: 1962.5, H: 1990 },
  B25: { L: 1935, M: 1962.5, H: 1990 },
  N25: { L: 1935, M: 1962.5, H: 1990 },
  B1: { L: 2115, M: 2140, H: 2165 },
  N1: { L: 2115, M: 2140, H: 2165 },
  B30: { L: 2352.5, M: 2355, H: 2357.5 },
  B40: { L: 2305, M: 2350, H: 2395 },
  N40: { L: 2305, M: 2350, H: 2395 },
  B7: { L: 2625, M: 2655, H: 2685 },
  B38: { L: 2575, M: 2595, H: 2615 },
  B41: { L: 2501, M: 2593, H: 2685 },
  N41: { L: 2501, M: 2593, H: 2685 },
  B48: { L: 3555, M: 3625, H: 3695 },
  N77: { L: 3750, M: 3850, H: 3950 },
  N78: { L: 3500, M: 3650, H: 3800 },
  N79: { L: 4500, M: 4700, H: 4900 },
};

export const LTE_BAND_FREQ_MAP = LTE_BAND_TX_FREQ_MAP;

/**
 * Extracts exact frequency in MHz and formatted display label for any test header.
 * E.g. "B71_668MHz" -> { freqMHz: 668, displayLabel: "B71_668MHz" }
 * E.g. "B71_L_Tx_ANT0" -> { freqMHz: 668, displayLabel: "B71_668MHz" }
 * E.g. "B71_L_Rx_ANT0" -> { freqMHz: 619, displayLabel: "B71_619MHz" }
 */
export function getExactHeaderFreqMHz(header: string, isRxContext?: boolean): {
  freqMHz: number;
  displayLabel: string;
  band: string;
  ch: string;
} {
  if (!header) return { freqMHz: 99999, displayLabel: header, band: "", ch: "" };

  const clean = header.trim();
  const lower = clean.toLowerCase();

  const isRx =
    isRxContext ||
    lower.includes("rx") ||
    lower.includes("sens") ||
    lower.includes("rssi") ||
    lower.includes("per");

  const freqMap = isRx ? LTE_BAND_RX_FREQ_MAP : LTE_BAND_TX_FREQ_MAP;

  // 1. Check if explicit MHz is present in header, e.g. "B71_668MHz" or "668MHz" or "2412MHz"
  const mhzMatch = clean.match(/(?:([A-Za-z0-9]+)_)?(\d+(?:\.\d+)?)\s*MHz/i);
  if (mhzMatch) {
    const bandPart = (mhzMatch[1] || "").toUpperCase();
    const num = parseFloat(mhzMatch[2]);
    if (!isNaN(num)) {
      const label = bandPart ? `${bandPart}_${num}MHz` : `${num}MHz`;
      return { freqMHz: num, displayLabel: label, band: bandPart, ch: "" };
    }
  }

  // 2. Check WiFi / BT frequency e.g. "WIFI_TX_2412_..." or "TX_2412_OFDM"
  const wifiMatch = clean.match(/(?:WIFI_|BT_)?(?:TX|RX)_(\d{4})/i);
  if (wifiMatch) {
    const freq = parseInt(wifiMatch[1], 10);
    return { freqMHz: freq, displayLabel: clean, band: "WIFI", ch: "" };
  }

  // 3. Check LTE / 5G Band & Channel L/M/H e.g. "B71_L_Tx_ANT0" or "B71_LCH_..." or "n41_MCH_..."
  const lteMatch =
    clean.match(/^([a-zA-Z0-9]+)_([LMH]CH|[LMH])(?:_(Tx|Rx))?/i) ||
    clean.match(/^([a-zA-Z0-9]+).*?_([LMH]CH|[LMH])/i);

  if (lteMatch) {
    const band = lteMatch[1].toUpperCase();
    const ch = lteMatch[2].charAt(0).toUpperCase() as "L" | "M" | "H";
    const bandInfo = freqMap[band] || LTE_BAND_TX_FREQ_MAP[band];
    if (bandInfo && bandInfo[ch] !== undefined) {
      const freq = bandInfo[ch];
      return { freqMHz: freq, displayLabel: `${band}_${freq}MHz`, band, ch };
    }
  }

  // 4. Fallback: extract any 3-4 digit number
  const digitMatch = clean.match(/\d{3,4}/);
  if (digitMatch) {
    const num = parseFloat(digitMatch[0]);
    if (!isNaN(num)) return { freqMHz: num, displayLabel: clean, band: "", ch: "" };
  }

  return { freqMHz: 99999, displayLabel: clean, band: "", ch: "" };
}

/**
 * Returns an approximate frequency (in MHz) for standard LTE bands for sorting purposes.
 */
export function getBandFrequency(bandName: string): number {
  if (!bandName || bandName === "SN" || bandName === "Time") return 99999;
  const b = bandName.toUpperCase().replace(/[^0-9]/g, '');
  const num = parseInt(b, 10);
  if (isNaN(num)) return 99999;
  
  const freqMap: Record<number, number> = {
    71: 600,
    12: 700, 13: 700, 14: 700, 17: 700, 28: 700, 29: 700, 85: 700,
    20: 800, 27: 800,
    5: 850, 18: 850, 19: 850, 26: 850,
    8: 900,
    11: 1500, 21: 1500, 32: 1500, 74: 1500, 75: 1500,
    4: 1700, 66: 1700, 10: 1700,
    3: 1800, 9: 1800,
    2: 1900, 25: 1900, 33: 1900, 35: 1900, 39: 1900,
    1: 2100, 34: 2100,
    30: 2300, 40: 2300,
    7: 2500, 38: 2500, 41: 2500,
    42: 3500, 43: 3500, 48: 3500,
    46: 5200,
    77: 3700,
    78: 3500,
    79: 4700,
    257: 28000,
    258: 26000,
    260: 39000,
    261: 28000
  };
  
  return (freqMap[num] || num * 1000) + (num / 100);
}

/**
 * Sorts an array of formatted or raw LTE headers by exact frequency in MHz ascending.
 * EX: B71_668MHz < B12_704MHz < B14_793MHz < B26_819MHz < B20_837MHz < B8_885MHz ...
 */
export function sortLteHeadersByFrequency(headers: string[], isRxContext?: boolean): string[] {
  const metaPriority = ["Time", "SN", "Station", "Config", "Result", "Mode", "Phase", "Chamber"];
  return [...headers].sort((a, b) => {
    const idxA = metaPriority.findIndex((m) => m.toLowerCase() === a.toLowerCase());
    const idxB = metaPriority.findIndex((m) => m.toLowerCase() === b.toLowerCase());
    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
    if (idxA !== -1) return -1;
    if (idxB !== -1) return 1;

    const infoA = getExactHeaderFreqMHz(a, isRxContext);
    const infoB = getExactHeaderFreqMHz(b, isRxContext);

    if (infoA.freqMHz !== infoB.freqMHz) {
      return infoA.freqMHz - infoB.freqMHz;
    }

    if (infoA.band !== infoB.band) {
      return infoA.band.localeCompare(infoB.band);
    }

    return a.localeCompare(b);
  });
}

/**
 * Extracts frequency (in MHz) from a Wi-Fi or Bluetooth header (raw or formatted).
 * EX: WIFI_TX_2412_OFDM-54_... -> 2412
 * EX: TX_2412_OFDM            -> 2412
 * EX: WIFI_RX_5180_MCS0_...   -> 5180
 * EX: BT_TX_BDR_2402_...      -> 2402
 * EX: TX_2402_BDR             -> 2402
 */
export function getWifiFrequency(header: string): number {
  if (!header || header === "SN" || header === "Time") return 99999;

  // Pattern 1: WIFI_(TX|RX)_(\d+) or (TX|RX)_(\d+) or WIFI_(\d+)
  const wifiMatch = header.match(/(?:WIFI_)?(?:TX|RX)_(\d+)/i) || header.match(/WIFI_(\d+)/i);
  if (wifiMatch) {
    return parseInt(wifiMatch[1], 10);
  }

  // Pattern 2: BT_(TX|RX)_([A-Za-z0-9]+)_(\d+)
  const btMatch = header.match(/BT_(?:TX|RX)_[A-Za-z0-9]+_(\d+)/i);
  if (btMatch) {
    return parseInt(btMatch[1], 10);
  }

  // Pattern 3: (TX|RX)_(\d+)_[A-Za-z0-9]+ formatted BT
  const formattedBtMatch = header.match(/(?:TX|RX)_(\d+)_[A-Za-z0-9]+/i);
  if (formattedBtMatch) {
    return parseInt(formattedBtMatch[1], 10);
  }

  // Pattern 4: Fallback looking for 4-digit frequency
  const numMatch = header.match(/(?:^|[^0-9])(\d{4})(?:[^0-9]|$)/);
  if (numMatch) {
    return parseInt(numMatch[1], 10);
  }

  return 99999;
}

/**
 * Sorts an array of WIFI/BT headers by frequency in ascending order (e.g. 2412 < 2437 < 2462 < 5180 < 5500 < 5825 < 5905 < 6525 < 7105),
 * then by TX before RX as secondary sort, then by formatted short name as tertiary sort.
 * Keeps "SN" at position 0, "Time" at position 1.
 */
export function sortWifiHeadersByFrequency(headers: string[]): string[] {
  const metaPriority = ["Time", "SN", "Station", "Config", "Result", "Mode", "Phase", "Chamber"];
  return [...headers].sort((a, b) => {
    const idxA = metaPriority.findIndex((m) => m.toLowerCase() === a.toLowerCase());
    const idxB = metaPriority.findIndex((m) => m.toLowerCase() === b.toLowerCase());
    if (idxA !== -1 && idxB !== -1) return idxA - idxB;
    if (idxA !== -1) return -1;
    if (idxB !== -1) return 1;

    const freqA = getWifiFrequency(a);
    const freqB = getWifiFrequency(b);

    if (freqA !== freqB) {
      return freqA - freqB;
    }

    const isRxA = /(?:_|^)(?:RX|SENS|RSSI|PER)(?:_|$)/i.test(a);
    const isRxB = /(?:_|^)(?:RX|SENS|RSSI|PER)(?:_|$)/i.test(b);
    if (isRxA !== isRxB) {
      return isRxA ? 1 : -1;
    }

    // Secondary sort: by formatted short name (e.g., TX_2412_CCK before TX_2412_OFDM)
    const shortA = formatWifiHeader(a);
    const shortB = formatWifiHeader(b);
    if (shortA !== shortB) {
      return shortA.localeCompare(shortB);
    }

    return a.localeCompare(b);
  });
}

/**
 * Parses raw time string (such as "20260909T143527", "Start_Time:20260909T143527", or date string)
 * and formats into "YYYY-MM-DD HH:mm" when time is present (or "YYYY-MM-DD" if date-only).
 * EX: "20260909T143527" -> "2026-09-09 14:35"
 */
export function formatDateTime(val: any): string {
  if (val === undefined || val === null || val === "") return "";

  const formatYmdHm = (
    y: number | string,
    m: number | string,
    d: number | string,
    hh?: number | string,
    mm?: number | string
  ) => {
    const datePart = `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    if (hh !== undefined && mm !== undefined && String(hh) !== "" && String(mm) !== "") {
      return `${datePart} ${String(hh).padStart(2, "0")}:${String(mm).padStart(2, "0")}`;
    }
    return datePart;
  };

  if (val instanceof Date) {
    if (!isNaN(val.getTime())) {
      return formatYmdHm(
        val.getFullYear(),
        val.getMonth() + 1,
        val.getDate(),
        val.getHours(),
        val.getMinutes()
      );
    }
    return "";
  }

  // Handle Excel serial date numbers (numeric or numeric string e.g. 46274.6079)
  const rawTrimmed = typeof val === "string" ? val.trim() : val;
  const serialNum =
    typeof rawTrimmed === "number"
      ? rawTrimmed
      : typeof rawTrimmed === "string" && /^\d{5}(?:\.\d+)?$/.test(rawTrimmed)
      ? Number(rawTrimmed)
      : NaN;
  if (!isNaN(serialNum) && serialNum > 30000 && serialNum < 60000) {
    const excelEpochMs = Date.UTC(1899, 11, 30);
    const totalSeconds = Math.round(serialNum * 86400);
    const date = new Date(excelEpochMs + totalSeconds * 1000);
    if (!isNaN(date.getTime())) {
      const y = date.getUTCFullYear();
      const m = date.getUTCMonth() + 1;
      const d = date.getUTCDate();
      const hasTimeFraction = Math.abs(serialNum - Math.trunc(serialNum)) > 1e-7;
      if (hasTimeFraction) {
        return formatYmdHm(y, m, d, date.getUTCHours(), date.getUTCMinutes());
      }
      return formatYmdHm(y, m, d);
    }
  }

  let str = String(val).trim();
  // Remove possible prefix like "Start_Time:", "Start_Time :", "StartTime:", "Time:"
  str = str.replace(/^(?:Start_?Time|End_?Time|Test_?Time|Time)\s*[:=]\s*/i, "").trim();

  // Pattern: 20260909T143527, 20260909_143527, 20260909143527, 20260909T1435, 20260909T14:35:27
  const compactMatch = str.match(
    /^(\d{4})(\d{2})(\d{2})[T_\s-]?(\d{2}):?(\d{2})(?::?(\d{2}))?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?$/i
  );
  if (compactMatch) {
    const [, y, m, d, hh, mm] = compactMatch;
    return formatYmdHm(y, m, d, hh, mm);
  }

  // Standard formatted with time: 2026-09-09 14:35:27, 2026/09/09 14:35, 2026-09-09T14:35:27, or AM/PM/上午/下午
  const stdWithTimeMatch = str.match(
    /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})[\sT]+(?:(上午|下午|AM|PM)\s*)?(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\.\d+)?(?:\s*(上午|下午|AM|PM))?(?:Z|[+-]\d{2}:?\d{2})?$/i
  );
  if (stdWithTimeMatch) {
    const [, y, m, d, meridiemBefore, rawHh, mm, , meridiemAfter] = stdWithTimeMatch;
    let hhNum = parseInt(rawHh, 10);
    const meridiem = (meridiemBefore || meridiemAfter || "").toUpperCase();
    if ((meridiem === "PM" || meridiem === "下午") && hhNum < 12) {
      hhNum += 12;
    } else if ((meridiem === "AM" || meridiem === "上午") && hhNum === 12) {
      hhNum = 0;
    }
    return formatYmdHm(y, m, d, hhNum, mm);
  }

  // Slash MM/DD/YYYY or MM/DD/YY with time (e.g. Excel formatted "11/16/2026 14:35" or "11/16/26 2:35 PM")
  const slashWithTimeMatch = str.match(
    /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})[\sT]+(?:(上午|下午|AM|PM)\s*)?(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?(?:\s*(上午|下午|AM|PM))?$/i
  );
  if (slashWithTimeMatch) {
    const [, m, d, rawY, meridiemBefore, rawHh, mm, , meridiemAfter] = slashWithTimeMatch;
    const y = rawY.length === 2 ? `20${rawY}` : rawY;
    let hhNum = parseInt(rawHh, 10);
    const meridiem = (meridiemBefore || meridiemAfter || "").toUpperCase();
    if ((meridiem === "PM" || meridiem === "下午") && hhNum < 12) {
      hhNum += 12;
    } else if ((meridiem === "AM" || meridiem === "上午") && hhNum === 12) {
      hhNum = 0;
    }
    return formatYmdHm(y, m, d, hhNum, mm);
  }

  // Standard date only: 2026-09-09 or 2026/09/09
  const stdDateOnlyMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (stdDateOnlyMatch) {
    const [, y, m, d] = stdDateOnlyMatch;
    return formatYmdHm(y, m, d);
  }

  // Date only pattern: 20260909
  const dateOnlyCompact = str.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (dateOnlyCompact) {
    const [, y, m, d] = dateOnlyCompact;
    return formatYmdHm(y, m, d);
  }

  // Try standard Date parsing
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime()) && parsed.getFullYear() > 2000) {
    const y = parsed.getFullYear();
    const m = parsed.getMonth() + 1;
    const d = parsed.getDate();
    if (/\d{1,2}:\d{2}/.test(str)) {
      return formatYmdHm(y, m, d, parsed.getHours(), parsed.getMinutes());
    }
    return formatYmdHm(y, m, d);
  }

  return str;
}

/**
 * Extracts just the YYYY-MM-DD date part from a formatted or raw time string for filtering.
 */
export function extractDateOnly(val: any): string {
  if (!val) return "";
  const formatted = formatDateTime(val);
  const match = formatted.match(/^(\d{4}[-/]\d{1,2}[-/]\d{1,2})/);
  if (match) {
    return match[1].replace(/\//g, "-");
  }
  return "";
}

/**
 * Parses raw time value into milliseconds since epoch. Returns 0 if invalid or empty.
 */
export function parseTimeToMillis(val: any): number {
  if (val === undefined || val === null || val === "") return 0;
  const rawTrimmed = typeof val === "string" ? val.trim() : val;
  const serialNum =
    typeof rawTrimmed === "number"
      ? rawTrimmed
      : typeof rawTrimmed === "string" && /^\d{5}(?:\.\d+)?$/.test(rawTrimmed)
      ? Number(rawTrimmed)
      : NaN;
  if (!isNaN(serialNum) && serialNum > 30000 && serialNum < 60000) {
    const excelEpoch = new Date(Date.UTC(1899, 11, 30));
    const ms = Math.round(serialNum * 86400 * 1000);
    return excelEpoch.getTime() + ms;
  }
  let str = String(val)
    .trim()
    .replace(/^(?:Start_?Time|End_?Time|Test_?Time|Time)\s*[:=]\s*/i, "")
    .trim();
  const compactMatch = str.match(/^(\d{4})(\d{2})(\d{2})[T_\s-]?(\d{2}):?(\d{2})(?::?(\d{2}))?/);
  if (compactMatch) {
    const [, y, m, d, hh, mm, ss = "00"] = compactMatch;
    const p = Date.parse(`${y}/${m}/${d} ${hh}:${mm}:${ss}`);
    if (!isNaN(p)) return p;
  }
  const stdTimeMatch = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s+|T)(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?/);
  if (stdTimeMatch) {
    const [, y, m, d, hh, mm, ss = "00"] = stdTimeMatch;
    const p = Date.parse(
      `${y}/${m.padStart(2, "0")}/${d.padStart(2, "0")} ${hh.padStart(2, "0")}:${mm.padStart(2, "0")}:${ss.padStart(2, "0")}`
    );
    if (!isNaN(p)) return p;
  }
  const formatted = formatDateTime(val);
  if (!formatted) return 0;
  const parsed = Date.parse(formatted.replace(/-/g, "/"));
  return isNaN(parsed) ? 0 : parsed;
}

/**
 * Deduplicates rows with identical SN by retaining only the newest record.
 * "Newest" is determined by comparing testing time (Time column).
 * If timestamps are identical or missing, the row with the higher index (appearing later) is kept.
 */
export function filterLatestRowsBySN<T extends Record<string, any>>(rows: T[]): T[] {
  const latestMap = new Map<string, { row: T; timeVal: number; index: number }>();
  const rowsWithoutSN: T[] = [];

  rows.forEach((row, index) => {
    const rawSn = row["SN"];
    const sn = rawSn ? String(rawSn).trim() : "";
    if (!sn) {
      rowsWithoutSN.push(row);
      return;
    }

    const timeVal = parseTimeToMillis(row["Time"]);
    const existing = latestMap.get(sn);

    if (!existing) {
      latestMap.set(sn, { row, timeVal, index });
    } else {
      const isNewer =
        timeVal > existing.timeVal ||
        (timeVal === existing.timeVal && index > existing.index);

      if (isNewer) {
        latestMap.set(sn, { row, timeVal, index });
      }
    }
  });

  const retainedSet = new Set(Array.from(latestMap.values()).map((item) => item.row));
  return rows.filter((row) => retainedSet.has(row) || rowsWithoutSN.includes(row));
}

/**
 * Smart detection of DUT SN from raw sheet data and cell configuration.
 * Avoids picking trivial numbers like "1.0", "1", "0" when an explicit DUT_SN or SN exists.
 */
export function extractDutSn(
  rawData: any[][],
  getCellVal: (coord: string) => string,
  configuredCell?: string,
  fileName?: string
): string {
  // 1. High priority: Scan top 35 rows and 15 columns for explicit DUT_SN / SN label
  for (let r = 0; r < Math.min(35, rawData.length); r++) {
    const row = rawData[r];
    if (!row || !Array.isArray(row)) continue;
    for (let c = 0; c < Math.min(15, row.length); c++) {
      const cellStr = String(row[c] || "").trim();
      if (!cellStr) continue;

      // Check for e.g. "DUT_SN: ABC123456" or "DUT-SN: ABC123456" or "DUTSN: ABC123456"
      const dutSnMatch = cellStr.match(/DUT_?SN[:\s]+([A-Za-z0-9_\-]+)/i);
      if (dutSnMatch && dutSnMatch[1] && !/^(?:PASS|FAIL|OK|NG|1\.0|1|0|2\.0|2)$/i.test(dutSnMatch[1])) {
        return dutSnMatch[1].trim();
      }

      // Check for standalone label cell e.g. "DUT_SN" / "DUT SN" with SN in the adjacent cell
      if (/^(?:DUT_?SN|DUT\s*SN)$/i.test(cellStr) && c + 1 < row.length) {
        const nextVal = String(row[c + 1] || "").trim();
        if (nextVal && !/^(?:PASS|FAIL|OK|NG|1\.0|1|0|2\.0|2)$/i.test(nextVal)) {
          return nextVal.replace(/^(?:DUT_?SN[:\s]*|SN[:\s]*)/i, "").trim();
        }
      }

      // Check for "SN: ABC123456" (ignore if value is just numeric 1.0 or single digit)
      const snMatch = cellStr.match(/^SN[:\s]+([A-Za-z0-9_\-]+)/i);
      if (snMatch && snMatch[1] && !/^(?:PASS|FAIL|OK|NG|1\.0|1|0|2\.0|2)$/i.test(snMatch[1])) {
        return snMatch[1].trim();
      }

      // Check for "SN" label with SN in adjacent cell
      if (/^SN$/i.test(cellStr) && c + 1 < row.length) {
        const nextVal = String(row[c + 1] || "").trim();
        if (nextVal && nextVal.length >= 4 && !/^(?:PASS|FAIL|OK|NG|1\.0|1|0|2\.0|2)$/i.test(nextVal)) {
          return nextVal.trim();
        }
      }
    }
  }

  // 2. Check configured cell if provided and not empty
  if (configuredCell && configuredCell.trim()) {
    let val = getCellVal(configuredCell.trim());
    if (val) {
      val = val.replace(/^(?:DUT_?SN[:\s]*|SN[:\s]*)/i, "").trim();
      // Ignore if value is just a trivial number like 1.0, 1, 0, or boolean
      if (!/^(?:1\.0|1|0|2\.0|2|PASS|FAIL|OK|NG)$/i.test(val)) {
        return val;
      }
    }
  }

  // 3. Fallback: Search any cell with (DUT_SN|SN) pattern even if no colon
  for (let r = 0; r < Math.min(15, rawData.length); r++) {
    const row = rawData[r];
    if (!row || !Array.isArray(row)) continue;
    for (let c = 0; c < Math.min(10, row.length); c++) {
      const cellStr = String(row[c] || "").trim();
      const m = cellStr.match(/(?:DUT_?SN|DUTSN)[:\s]*([A-Za-z0-9_\-]+)/i);
      if (m && m[1] && !/^(?:1\.0|1|0)$/.test(m[1])) {
        return m[1].trim();
      }
    }
  }

  // 4. Default to file name without extension
  if (fileName) {
    return fileName.replace(/\.[^/.]+$/, "");
  }
  return "";
}

/**
 * Smart detection of overall test Result (PASS / FAIL) from configured cell or raw sheet header area.
 */
export function extractTestResult(
  rawData: any[][],
  getCellVal: (coord: string) => string,
  configuredCell?: string
): string {
  const normalizeRes = (val: string): string => {
    const clean = val.replace(/^(?:Overall[_\s]*|Test[_\s]*)?Result[:\s]*/i, "").trim();
    if (!clean) return "";
    const upper = clean.toUpperCase();
    if (upper === "PASS" || upper === "OK") return "PASS";
    if (upper === "FAIL" || upper === "NG") return "FAIL";
    return clean;
  };

  if (configuredCell && configuredCell.trim()) {
    const val = getCellVal(configuredCell.trim());
    if (val) {
      const normalized = normalizeRes(val);
      if (normalized) return normalized;
    }
  }

  for (let r = 0; r < Math.min(25, rawData.length); r++) {
    const row = rawData[r];
    if (!row || !Array.isArray(row)) continue;
    for (let c = 0; c < Math.min(15, row.length); c++) {
      const cellStr = String(row[c] || "").trim();
      if (!cellStr) continue;

      const inlineMatch = cellStr.match(/^(?:Overall[_\s]*|Test[_\s]*)?Result[:\s]+(PASS|FAIL|OK|NG|[A-Za-z0-9_\-]+)$/i);
      if (inlineMatch && inlineMatch[1]) {
        return normalizeRes(inlineMatch[1]);
      }

      if (/^(?:Overall[_\s]*|Test[_\s]*)?Result$/i.test(cellStr) && c + 1 < row.length) {
        const nextVal = String(row[c + 1] || "").trim();
        if (nextVal && /^(?:PASS|FAIL|OK|NG)$/i.test(nextVal)) {
          return normalizeRes(nextVal);
        }
      }
    }
  }

  return "";
}

/**
 * Strips leading characters, extracts a 1-based inclusive character range, or removes a prefix/substring from a cell value.
 * Supports:
 * 1. Chained rules separated by ";" or "|", e.g. "Start_Time:; 1-10"
 * 2. Character range extraction (1-based inclusive), e.g. "1-10", "3~12", "3到12", "只取3到12碼", "取第3到12位", "slice:3-12"
 * 3. Number or N-character removal specifiers e.g. "7", "7碼", "前7碼", "去除前7碼", "cut:7", "7位"
 * 4. String prefix removal e.g. "Config:", "Start_Time:", "Station_ID:FATP-OTA-RF-CELL_"
 * 5. Case-insensitive prefix/substring removal
 */
export function applyStripRule(val: any, stripRule: string): string {
  if (val === undefined || val === null) return "";
  const str = String(val).trim();
  if (!str || !stripRule) return str;

  const rule = stripRule.trim();
  if (!rule) return str;

  // Support multiple rules chained with ; or | (applied left-to-right)
  if (/[;|；｜]/.test(rule)) {
    const parts = rule
      .split(/[;|；｜]+/)
      .map((p) => p.trim())
      .filter(Boolean);
    return parts.reduce((acc, part) => applyStripRule(acc, part), str);
  }

  // 1. Match extracting character range (1-based inclusive):
  // e.g. "1-10", "3~12", "3到12", "3至12", "只取3到12碼", "取第3到第12碼", "3-12位", "slice:3-12"
  const rangeMatch = rule.match(
    /^(?:只取|僅取|取|保留|擷取|截取|第|slice|keep|mid|range)?[:：\s]*(?:第)?\s*(\d+)\s*(?:-|~|～|到|至)\s*(?:第)?\s*(\d+)\s*(?:碼|位|字元|字|個)?$/i
  );
  if (rangeMatch) {
    const rawStart = parseInt(rangeMatch[1], 10);
    const rawEnd = parseInt(rangeMatch[2], 10);
    if (!isNaN(rawStart) && !isNaN(rawEnd)) {
      const minPos = Math.min(rawStart, rawEnd);
      const maxPos = Math.max(rawStart, rawEnd);
      const startIdx = minPos <= 1 ? 0 : minPos - 1;
      const endIdx = maxPos;
      return str.slice(startIdx, endIdx).trim();
    }
  }

  // 2. Match cutting N leading characters: e.g. "7", "7碼", "前7碼", "去除前7碼", "前7位", "去除前7", "cut:7", "strip:7"
  const digitMatch = rule.match(/^(?:去除|切除|前|cut|trim|strip)?[:\s]*(\d+)\s*(?:碼|位|字|個)?$/i);
  if (digitMatch) {
    const numToCut = parseInt(digitMatch[1], 10);
    if (!isNaN(numToCut) && numToCut > 0) {
      return str.slice(numToCut).trim();
    }
  }

  // 3. Direct string prefix replacement
  if (str.startsWith(rule)) {
    return str.slice(rule.length).trim();
  }

  // 4. Case-insensitive string prefix replacement
  const lowerStr = str.toLowerCase();
  const lowerRule = rule.toLowerCase();
  if (lowerStr.startsWith(lowerRule)) {
    return str.slice(rule.length).trim();
  }

  // 5. Case-insensitive global replacement if string contains the rule
  try {
    const escaped = rule.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return str.replace(new RegExp(escaped, "gi"), "").trim();
  } catch (_) {
    return str;
  }
}
