import { useState, useMemo, useRef, useEffect, type MouseEvent } from "react";
import { createPortal } from "react-dom";
import * as XLSX from "xlsx";
import {
  Copy,
  Check,
  Download,
  ChevronDown,
  ChevronUp,
  Filter,
  ListFilter,
  ArrowUp,
  ArrowDown,
  RotateCcw,
  Maximize2,
  Minimize2,
  Search,
  X,
} from "lucide-react";

export interface CpkTableRowData {
  header: string;
  category: string;
  cpk: number | null;
  quantity: number;
  lowerLimit: number | null;
  upperLimit: number | null;
  failQty: number;
  failRatePct: number;
  mean: number | null;
  stddev: number | null;
}

type ColumnKey =
  | "channel"
  | "cpk"
  | "quantity"
  | "lowerLimit"
  | "upperLimit"
  | "failQty"
  | "failRatePct"
  | "mean"
  | "stddev";

type SortDirection = "asc" | "desc";

type NumericOp = "all" | "lt" | "lte" | "gt" | "gte" | "eq";

interface NumericFilter {
  op: NumericOp;
  value: string;
}

interface CpkSummaryTableProps {
  title: string;
  selectedCategory: string;
  items: { header: string; category: string }[];
  valuesByHeaderMap: Map<string, number[]>;
  minSpecMap: Map<string, number>;
  maxSpecMap: Map<string, number>;
  onSelectChannel?: (header: string) => void;
}

const COLUMNS: {
  key: ColumnKey;
  label: string;
  align: "left" | "right";
  tooltip: string;
}[] = [
  { key: "channel", label: "Measurement name", align: "left", tooltip: "測試項目名稱（點擊項目可聚焦至該項 CPK 直方圖）" },
  {
    key: "cpk",
    label: "Cpk *",
    align: "right",
    tooltip: "Cpk = min((Upper Limit - Mean) / (3 × STDDEV), (Mean - Lower Limit) / (3 × STDDEV))",
  },
  { key: "quantity", label: "Quantity", align: "right", tooltip: "有效量測樣本數 (N)" },
  { key: "lowerLimit", label: "Lower Limit", align: "right", tooltip: "規格下限 (LSL)" },
  { key: "upperLimit", label: "Upper Limit", align: "right", tooltip: "規格上限 (USL)" },
  { key: "failQty", label: "Fail qty", align: "right", tooltip: "超出上下限規格之樣本數" },
  { key: "failRatePct", label: "Fail rate (%)", align: "right", tooltip: "Fail qty / Quantity × 100%" },
  { key: "mean", label: "Mean", align: "right", tooltip: "樣本平均值" },
  { key: "stddev", label: "STDDEV", align: "right", tooltip: "樣本標準差 (STDEV.S)" },
];

function formatTrimmedNumber(val: number | null, maxDecimals: number): string {
  if (val === null || val === undefined || !Number.isFinite(val)) return "-";
  const fixed = parseFloat(val.toFixed(maxDecimals));
  return Object.is(fixed, -0) ? "0" : String(fixed);
}

function getNumericColumnValue(row: CpkTableRowData, key: Exclude<ColumnKey, "channel">): number | null {
  return row[key];
}

export default function CpkSummaryTable({
  title,
  selectedCategory,
  items,
  valuesByHeaderMap,
  minSpecMap,
  maxSpecMap,
  onSelectChannel,
}: CpkSummaryTableProps) {
  const [isCollapsed, setIsCollapsed] = useState<boolean>(true);
  const [isExpandedHeight, setIsExpandedHeight] = useState<boolean>(false);
  const [copied, setCopied] = useState<boolean>(false);

  // Sorting state
  const [sortConfig, setSortConfig] = useState<{ key: ColumnKey; dir: SortDirection } | null>(null);

  // Channel checklist filter (null = all selected / unfiltered)
  const [selectedChannels, setSelectedChannels] = useState<Set<string> | null>(null);
  const [channelSearch, setChannelSearch] = useState<string>("");

  // Numeric filters per column
  const [numericFilters, setNumericFilters] = useState<Partial<Record<Exclude<ColumnKey, "channel">, NumericFilter>>>({});

  // Popover state
  const [openMenu, setOpenMenu] = useState<{
    key: ColumnKey;
    top: number;
    left: number;
  } | null>(null);
  const popoverRef = useRef<HTMLDivElement | null>(null);

  // Reset channel selection filter when switching categories
  useEffect(() => {
    setSelectedChannels(null);
    setChannelSearch("");
    setOpenMenu(null);
  }, [selectedCategory]);

  // Close popover on outside click or Escape
  useEffect(() => {
    if (!openMenu) return;
    const handleOutside = (e: globalThis.MouseEvent) => {
      if (popoverRef.current && !popoverRef.current.contains(e.target as Node)) {
        setOpenMenu(null);
      }
    };
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") setOpenMenu(null);
    };
    document.addEventListener("mousedown", handleOutside);
    document.addEventListener("keydown", handleKey);
    return () => {
      document.removeEventListener("mousedown", handleOutside);
      document.removeEventListener("keydown", handleKey);
    };
  }, [openMenu]);

  // Compute statistical rows for all items in the current view
  const rawRows: CpkTableRowData[] = useMemo(() => {
    return items.map((item) => {
      const vals = valuesByHeaderMap.get(item.header) || [];
      const quantity = vals.length;

      let lsl = minSpecMap.has(item.header) ? minSpecMap.get(item.header)! : null;
      let usl = maxSpecMap.has(item.header) ? maxSpecMap.get(item.header)! : null;
      if (lsl !== null && usl !== null && lsl > usl) {
        const tmp = lsl;
        lsl = usl;
        usl = tmp;
      }

      let sum = 0;
      let failQty = 0;
      for (let i = 0; i < quantity; i++) {
        const v = vals[i];
        sum += v;
        if ((lsl !== null && v < lsl) || (usl !== null && v > usl)) {
          failQty++;
        }
      }

      const mean = quantity > 0 ? sum / quantity : null;
      const failRatePct = quantity > 0 ? (failQty / quantity) * 100 : 0;

      let stddev: number | null = null;
      if (quantity >= 2 && mean !== null) {
        let sqSum = 0;
        for (let i = 0; i < quantity; i++) {
          const d = vals[i] - mean;
          sqSum += d * d;
        }
        stddev = Math.sqrt(sqSum / (quantity - 1));
      }

      let cpk: number | null = null;
      if (mean !== null && stddev !== null && stddev > 0) {
        const cpu = usl !== null ? (usl - mean) / (3 * stddev) : null;
        const cpl = lsl !== null ? (mean - lsl) / (3 * stddev) : null;
        cpk = cpu !== null && cpl !== null ? Math.min(cpu, cpl) : (cpu ?? cpl);
      }

      return {
        header: item.header,
        category: item.category,
        cpk,
        quantity,
        lowerLimit: lsl,
        upperLimit: usl,
        failQty,
        failRatePct,
        mean,
        stddev,
      };
    });
  }, [items, valuesByHeaderMap, minSpecMap, maxSpecMap]);

  const allChannelNames = useMemo(() => rawRows.map((r) => r.header), [rawRows]);

  const isColumnFiltered = (key: ColumnKey): boolean => {
    if (key === "channel") {
      return selectedChannels !== null && selectedChannels.size < allChannelNames.length;
    }
    const nf = numericFilters[key];
    return Boolean(nf && nf.op !== "all" && nf.value.trim() !== "" && !isNaN(Number(nf.value)));
  };

  const hasAnyActiveFilterOrSort = useMemo(() => {
    if (sortConfig !== null) return true;
    if (selectedChannels !== null && selectedChannels.size < allChannelNames.length) return true;
    for (const key of Object.keys(numericFilters) as Exclude<ColumnKey, "channel">[]) {
      const nf = numericFilters[key];
      if (nf && nf.op !== "all" && nf.value.trim() !== "" && !isNaN(Number(nf.value))) {
        return true;
      }
    }
    return false;
  }, [sortConfig, selectedChannels, allChannelNames.length, numericFilters]);

  const filteredAndSortedRows = useMemo(() => {
    let list = rawRows.filter((row) => {
      if (selectedChannels !== null && !selectedChannels.has(row.header)) {
        return false;
      }

      for (const colKey of Object.keys(numericFilters) as Exclude<ColumnKey, "channel">[]) {
        const nf = numericFilters[colKey];
        if (!nf || nf.op === "all" || nf.value.trim() === "") continue;
        const target = Number(nf.value);
        if (isNaN(target)) continue;
        const cellVal = getNumericColumnValue(row, colKey);
        if (cellVal === null) return false;
        if (nf.op === "lt" && !(cellVal < target)) return false;
        if (nf.op === "lte" && !(cellVal <= target)) return false;
        if (nf.op === "gt" && !(cellVal > target)) return false;
        if (nf.op === "gte" && !(cellVal >= target)) return false;
        if (nf.op === "eq" && !(Math.abs(cellVal - target) < 1e-6)) return false;
      }

      return true;
    });

    if (sortConfig) {
      const { key, dir } = sortConfig;
      const mult = dir === "asc" ? 1 : -1;
      list = [...list].sort((a, b) => {
        if (key === "channel") {
          return a.header.localeCompare(b.header, undefined, { numeric: true }) * mult;
        }
        const va = getNumericColumnValue(a, key);
        const vb = getNumericColumnValue(b, key);
        if (va === null && vb === null) return 0;
        if (va === null) return 1;
        if (vb === null) return -1;
        return (va - vb) * mult;
      });
    }

    return list;
  }, [rawRows, selectedChannels, numericFilters, sortConfig]);

  const handleOpenMenu = (e: MouseEvent<HTMLButtonElement>, key: ColumnKey) => {
    e.stopPropagation();
    if (openMenu?.key === key) {
      setOpenMenu(null);
      return;
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const menuWidth = key === "channel" ? 260 : 228;
    const left = Math.max(8, Math.min(rect.right - menuWidth, window.innerWidth - menuWidth - 8));
    const top = Math.min(rect.bottom + 4, window.innerHeight - 320);
    setOpenMenu({ key, top: Math.max(8, top), left });
  };

  const handleResetAll = () => {
    setSortConfig(null);
    setSelectedChannels(null);
    setNumericFilters({});
    setChannelSearch("");
    setOpenMenu(null);
  };

  const handleCopyTable = () => {
    const headerLine = COLUMNS.map((c) => c.label).join("\t");
    const bodyLines = filteredAndSortedRows.map((r) =>
      [
        r.header,
        formatTrimmedNumber(r.cpk, 5),
        r.quantity,
        formatTrimmedNumber(r.lowerLimit, 4),
        formatTrimmedNumber(r.upperLimit, 4),
        r.failQty,
        `${r.failRatePct.toFixed(2)}%`,
        formatTrimmedNumber(r.mean, 4),
        formatTrimmedNumber(r.stddev, 5),
      ].join("\t")
    );
    navigator.clipboard.writeText([headerLine, ...bodyLines].join("\n"));
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  };

  const handleExportExcel = () => {
    const sheetData = [
      COLUMNS.map((c) => c.label),
      ...filteredAndSortedRows.map((r) => [
        r.header,
        r.cpk !== null ? parseFloat(r.cpk.toFixed(5)) : "",
        r.quantity,
        r.lowerLimit !== null ? parseFloat(r.lowerLimit.toFixed(4)) : "",
        r.upperLimit !== null ? parseFloat(r.upperLimit.toFixed(4)) : "",
        r.failQty,
        `${r.failRatePct.toFixed(2)}%`,
        r.mean !== null ? parseFloat(r.mean.toFixed(4)) : "",
        r.stddev !== null ? parseFloat(r.stddev.toFixed(5)) : "",
      ]),
    ];

    const ws = XLSX.utils.aoa_to_sheet(sheetData);
    ws["!cols"] = [
      { wch: 24 },
      { wch: 12 },
      { wch: 10 },
      { wch: 13 },
      { wch: 13 },
      { wch: 10 },
      { wch: 14 },
      { wch: 12 },
      { wch: 12 },
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "CPK_Summary");
    const safeCat = selectedCategory.replace(/[\\/:*?"<>|\s]+/g, "_");
    const safeTitle = title.replace(/[\\/:*?"<>|\s]+/g, "_");
    const dateStr = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `${safeTitle}_${safeCat}_Table_${dateStr}.xlsx`);
  };

  const toggleChannelSelection = (ch: string) => {
    setSelectedChannels((prev) => {
      const next = prev ? new Set(prev) : new Set(allChannelNames);
      if (next.has(ch)) {
        next.delete(ch);
      } else {
        next.add(ch);
      }
      if (next.size === allChannelNames.length) return null;
      return next;
    });
  };

  const filteredMenuChannels = useMemo(() => {
    if (!channelSearch.trim()) return allChannelNames;
    const q = channelSearch.toLowerCase();
    return allChannelNames.filter((ch) => ch.toLowerCase().includes(q));
  }, [allChannelNames, channelSearch]);

  if (rawRows.length === 0) return null;

  return (
    <div className="max-w-6xl mx-auto mb-4 bg-white border border-gray-300 rounded-lg shadow-xs overflow-hidden">
      {/* Toolbar */}
      <div className="px-3 py-1.5 bg-gray-50 border-b border-gray-200 flex items-center justify-between gap-2 flex-wrap">
        <div className="flex items-center gap-2 text-xs">
          <span className="font-bold text-gray-800">CPK 測項數據統計總表</span>
          <span className="text-gray-500">
            （{selectedCategory} · 顯示{" "}
            <strong className="text-gray-700">{filteredAndSortedRows.length}</strong> / {rawRows.length} 項）
          </span>
        </div>

        <div className="flex items-center gap-1.5 flex-wrap">
          {hasAnyActiveFilterOrSort && (
            <button
              type="button"
              onClick={handleResetAll}
              className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-emerald-700 bg-emerald-50 border border-emerald-300 rounded hover:bg-emerald-100 transition-colors cursor-pointer"
              title="清除所有欄位排序與篩選條件"
            >
              <RotateCcw size={11} />
              <span>清除篩選</span>
            </button>
          )}

          {!isCollapsed && filteredAndSortedRows.length > 15 && (
            <button
              type="button"
              onClick={() => setIsExpandedHeight((v) => !v)}
              className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors cursor-pointer"
              title={isExpandedHeight ? "恢復固定捲動高度" : "展開完整表格高度"}
            >
              {isExpandedHeight ? <Minimize2 size={11} /> : <Maximize2 size={11} />}
              <span>{isExpandedHeight ? "固定高度" : "展開全部"}</span>
            </button>
          )}

          <button
            type="button"
            onClick={handleCopyTable}
            className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors cursor-pointer"
            title="複製為 Excel / Google Sheets 表格格式"
          >
            {copied ? (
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
            onClick={handleExportExcel}
            className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-emerald-800 bg-emerald-50 border border-emerald-300 rounded hover:bg-emerald-100 transition-colors cursor-pointer"
            title="匯出此統計總表為 Excel (.xlsx)"
          >
            <Download size={12} />
            <span>匯出 Excel</span>
          </button>

          <button
            type="button"
            onClick={() => setIsCollapsed((v) => !v)}
            className="flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-gray-700 bg-white border border-gray-300 rounded hover:bg-gray-100 transition-colors cursor-pointer"
          >
            {isCollapsed ? <ChevronDown size={12} /> : <ChevronUp size={12} />}
            <span>{isCollapsed ? "展開表格" : "收合"}</span>
          </button>
        </div>
      </div>

      {/* Spreadsheet Table */}
      {!isCollapsed && (
        <div
          className={`overflow-x-auto ${
            isExpandedHeight ? "" : "max-h-[460px] overflow-y-auto"
          }`}
        >
          <table className="w-full border-collapse text-xs select-text">
            <thead className="sticky top-0 z-10 bg-white shadow-[0_2px_0_0_#15803d]">
              <tr>
                {COLUMNS.map((col, idx) => {
                  const filtered = isColumnFiltered(col.key);
                  const isSorted = sortConfig?.key === col.key;
                  const isLast = idx === COLUMNS.length - 1;
                  return (
                    <th
                      key={col.key}
                      title={col.tooltip}
                      className={`px-2.5 py-1.5 bg-white text-gray-900 font-bold whitespace-nowrap border-b-2 border-emerald-700 ${
                        !isLast ? "border-r border-r-gray-300" : ""
                      } ${col.align === "left" ? "text-left" : "text-left"}`}
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span
                          className="cursor-pointer hover:text-emerald-800 transition-colors inline-flex items-center gap-1"
                          onClick={() =>
                            setSortConfig((prev) => {
                              if (!prev || prev.key !== col.key) return { key: col.key, dir: "asc" };
                              if (prev.dir === "asc") return { key: col.key, dir: "desc" };
                              return null;
                            })
                          }
                        >
                          <span>{col.label}</span>
                          {isSorted &&
                            (sortConfig.dir === "asc" ? (
                              <ArrowUp size={12} className="text-emerald-700 shrink-0" />
                            ) : (
                              <ArrowDown size={12} className="text-emerald-700 shrink-0" />
                            ))}
                        </span>

                        <button
                          type="button"
                          onClick={(e) => handleOpenMenu(e, col.key)}
                          className={`p-0.5 rounded transition-colors cursor-pointer shrink-0 ${
                            filtered || openMenu?.key === col.key
                              ? "bg-emerald-100 text-emerald-700"
                              : "text-emerald-600/80 hover:bg-emerald-50 hover:text-emerald-800"
                          }`}
                          title={`排序或篩選 ${col.label}`}
                        >
                          {filtered ? (
                            <Filter size={12} className="fill-emerald-700 text-emerald-700" />
                          ) : (
                            <ListFilter size={12} />
                          )}
                        </button>
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>

            <tbody className="bg-white text-gray-900 font-sans">
              {filteredAndSortedRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={COLUMNS.length}
                    className="px-4 py-6 text-center text-gray-500 border-b border-gray-200"
                  >
                    沒有符合目前欄位篩選條件的測項。
                    <button
                      type="button"
                      onClick={handleResetAll}
                      className="ml-2 text-emerald-700 font-semibold hover:underline cursor-pointer"
                    >
                      清除篩選
                    </button>
                  </td>
                </tr>
              ) : (
                filteredAndSortedRows.map((row) => {
                  const cpkClass =
                    row.cpk === null
                      ? "text-gray-400"
                      : row.cpk < 1.0
                      ? "text-rose-700 font-semibold bg-rose-50/50"
                      : row.cpk < 1.33
                      ? "text-amber-700 font-semibold bg-amber-50/40"
                      : "text-gray-900";
                  const failClass =
                    row.failQty > 0 ? "text-rose-700 font-semibold bg-rose-50/50" : "text-gray-900";

                  return (
                    <tr
                      key={row.header}
                      className="hover:bg-blue-50/40 transition-colors"
                    >
                      <td className="px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-left font-normal text-gray-900">
                        {onSelectChannel ? (
                          <button
                            type="button"
                            onClick={() => onSelectChannel(row.header)}
                            className="text-left hover:text-blue-700 hover:underline cursor-pointer"
                            title={`點擊檢視 ${row.header} 的 CPK 直方圖`}
                          >
                            {row.header}
                          </button>
                        ) : (
                          row.header
                        )}
                      </td>
                      <td
                        className={`px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-right tabular-nums ${cpkClass}`}
                      >
                        {formatTrimmedNumber(row.cpk, 5)}
                      </td>
                      <td className="px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-right tabular-nums text-gray-900">
                        {row.quantity}
                      </td>
                      <td className="px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-right tabular-nums text-gray-900">
                        {formatTrimmedNumber(row.lowerLimit, 4)}
                      </td>
                      <td className="px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-right tabular-nums text-gray-900">
                        {formatTrimmedNumber(row.upperLimit, 4)}
                      </td>
                      <td
                        className={`px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-right tabular-nums ${failClass}`}
                      >
                        {row.failQty}
                      </td>
                      <td
                        className={`px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-right tabular-nums ${failClass}`}
                      >
                        {row.failRatePct.toFixed(2)}%
                      </td>
                      <td className="px-2.5 py-1 border-r border-b border-gray-200 whitespace-nowrap text-right tabular-nums text-gray-900">
                        {formatTrimmedNumber(row.mean, 4)}
                      </td>
                      <td className="px-2.5 py-1 border-b border-gray-200 whitespace-nowrap text-right tabular-nums text-gray-900">
                        {formatTrimmedNumber(row.stddev, 5)}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      )}

      {/* Column Filter & Sort Popover (Portal) */}
      {openMenu &&
        createPortal(
          <div
            ref={popoverRef}
            style={{ top: openMenu.top, left: openMenu.left }}
            className="fixed z-50 bg-white border border-gray-300 rounded-lg shadow-xl text-xs text-gray-800 p-2.5"
          >
            <div className="flex items-center justify-between gap-2 pb-1.5 mb-2 border-b border-gray-200">
              <span className="font-bold text-gray-900">
                {COLUMNS.find((c) => c.key === openMenu.key)?.label}
              </span>
              <button
                type="button"
                onClick={() => setOpenMenu(null)}
                className="text-gray-400 hover:text-gray-700 cursor-pointer"
              >
                <X size={13} />
              </button>
            </div>

            {/* Sort Actions */}
            <div className="flex flex-col gap-1 pb-2 mb-2 border-b border-gray-200">
              <button
                type="button"
                onClick={() => {
                  setSortConfig({ key: openMenu.key, dir: "asc" });
                  setOpenMenu(null);
                }}
                className={`flex items-center gap-2 px-2 py-1 rounded text-left cursor-pointer ${
                  sortConfig?.key === openMenu.key && sortConfig.dir === "asc"
                    ? "bg-emerald-50 text-emerald-800 font-semibold"
                    : "hover:bg-gray-100"
                }`}
              >
                <ArrowUp size={12} />
                <span>{openMenu.key === "channel" ? "依名稱 A → Z 排序" : "由小到大排序"}</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setSortConfig({ key: openMenu.key, dir: "desc" });
                  setOpenMenu(null);
                }}
                className={`flex items-center gap-2 px-2 py-1 rounded text-left cursor-pointer ${
                  sortConfig?.key === openMenu.key && sortConfig.dir === "desc"
                    ? "bg-emerald-50 text-emerald-800 font-semibold"
                    : "hover:bg-gray-100"
                }`}
              >
                <ArrowDown size={12} />
                <span>{openMenu.key === "channel" ? "依名稱 Z → A 排序" : "由大到小排序"}</span>
              </button>
              {sortConfig?.key === openMenu.key && (
                <button
                  type="button"
                  onClick={() => {
                    setSortConfig(null);
                    setOpenMenu(null);
                  }}
                  className="flex items-center gap-2 px-2 py-1 rounded text-left text-gray-500 hover:bg-gray-100 cursor-pointer"
                >
                  <RotateCcw size={12} />
                  <span>恢復預設順序</span>
                </button>
              )}
            </div>

            {/* Filter Section */}
            {openMenu.key === "channel" ? (
              <div className="w-[236px] flex flex-col gap-2">
                <div className="relative">
                  <Search size={12} className="absolute left-2 top-1/2 -translate-y-1/2 text-gray-400" />
                  <input
                    type="text"
                    value={channelSearch}
                    onChange={(e) => setChannelSearch(e.target.value)}
                    placeholder="搜尋 Measurement name..."
                    className="w-full pl-6 pr-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-emerald-600"
                  />
                </div>
                <div className="flex items-center justify-between text-[11px] px-0.5">
                  <button
                    type="button"
                    onClick={() => {
                      if (channelSearch.trim()) {
                        setSelectedChannels((prev) => {
                          const next = prev ? new Set(prev) : new Set<string>();
                          filteredMenuChannels.forEach((ch) => next.add(ch));
                          return next.size === allChannelNames.length ? null : next;
                        });
                      } else {
                        setSelectedChannels(null);
                      }
                    }}
                    className="text-emerald-700 font-semibold hover:underline cursor-pointer"
                  >
                    全選
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      if (channelSearch.trim()) {
                        setSelectedChannels((prev) => {
                          const next = prev ? new Set(prev) : new Set(allChannelNames);
                          filteredMenuChannels.forEach((ch) => next.delete(ch));
                          return next;
                        });
                      } else {
                        setSelectedChannels(new Set());
                      }
                    }}
                    className="text-gray-600 hover:underline cursor-pointer"
                  >
                    全不選
                  </button>
                </div>
                <div className="max-h-44 overflow-y-auto border border-gray-200 rounded p-1 flex flex-col gap-0.5">
                  {filteredMenuChannels.map((ch) => {
                    const checked = selectedChannels === null || selectedChannels.has(ch);
                    return (
                      <label
                        key={ch}
                        className="flex items-center gap-2 px-1.5 py-1 rounded hover:bg-gray-100 cursor-pointer select-none"
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleChannelSelection(ch)}
                          className="rounded border-gray-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                        />
                        <span className="truncate font-mono text-[11px]">{ch}</span>
                      </label>
                    );
                  })}
                  {filteredMenuChannels.length === 0 && (
                    <div className="py-3 text-center text-gray-400 text-[11px]">無符合項目</div>
                  )}
                </div>
              </div>
            ) : (
              (() => {
                const colKey = openMenu.key as Exclude<ColumnKey, "channel">;
                const curFilter = numericFilters[colKey] || { op: "all", value: "" };
                const updateFilter = (next: NumericFilter) => {
                  setNumericFilters((prev) => ({ ...prev, [colKey]: next }));
                };
                return (
                  <div className="w-[206px] flex flex-col gap-2">
                    <div className="text-[11px] font-semibold text-gray-600">數值條件篩選</div>
                    <select
                      value={curFilter.op}
                      onChange={(e) =>
                        updateFilter({ op: e.target.value as NumericOp, value: curFilter.value })
                      }
                      className="w-full px-2 py-1 text-xs border border-gray-300 rounded bg-white focus:outline-none focus:ring-1 focus:ring-emerald-600"
                    >
                      <option value="all">無條件（顯示全部）</option>
                      <option value="lt">小於 (&lt;)</option>
                      <option value="lte">小於等於 (&le;)</option>
                      <option value="gt">大於 (&gt;)</option>
                      <option value="gte">大於等於 (&ge;)</option>
                      <option value="eq">等於 (=)</option>
                    </select>
                    {curFilter.op !== "all" && (
                      <input
                        type="number"
                        step="any"
                        value={curFilter.value}
                        onChange={(e) => updateFilter({ op: curFilter.op, value: e.target.value })}
                        placeholder="輸入數值..."
                        className="w-full px-2 py-1 text-xs border border-gray-300 rounded focus:outline-none focus:ring-1 focus:ring-emerald-600 font-mono"
                        autoFocus
                      />
                    )}
                    {curFilter.op !== "all" && (
                      <button
                        type="button"
                        onClick={() => updateFilter({ op: "all", value: "" })}
                        className="text-[11px] text-gray-500 hover:text-gray-800 text-right cursor-pointer"
                      >
                        清除此欄篩選
                      </button>
                    )}
                  </div>
                );
              })()
            )}
          </div>,
          document.body
        )}
    </div>
  );
}
