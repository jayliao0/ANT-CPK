import React from "react";
import { Calendar, X, ArrowRight } from "lucide-react";

interface DateRangeFilterProps {
  startDate: string;
  endDate: string;
  onStartDateChange: (date: string) => void;
  onEndDateChange: (date: string) => void;
  onRangeChange?: (start: string, end: string) => void;
  onClear: () => void;
  availableDates: string[];
  dateCounts: Record<string, number>;
  totalCount: number;
  filteredCount: number;
  showLeftDivider?: boolean;
}

export const DateRangeFilter: React.FC<DateRangeFilterProps> = ({
  startDate,
  endDate,
  onStartDateChange,
  onEndDateChange,
  onRangeChange,
  onClear,
  availableDates,
  dateCounts,
  totalCount,
  filteredCount,
  showLeftDivider = true,
}) => {
  const isSingleDate = Boolean(startDate && endDate && startDate === endDate);
  const isCustomRange = Boolean((startDate || endDate) && !isSingleDate);
  const hasFilter = Boolean(startDate || endDate);

  const minAvailable = availableDates.length > 0 ? availableDates[0] : undefined;
  const maxAvailable = availableDates.length > 0 ? availableDates[availableDates.length - 1] : undefined;

  let selectValue = "";
  if (isSingleDate && availableDates.includes(startDate)) {
    selectValue = startDate;
  } else if (hasFilter) {
    selectValue = "CUSTOM";
  }

  const handleSelectChange = (e: React.ChangeEvent<HTMLSelectElement>) => {
    const val = e.target.value;
    if (val === "") {
      onClear();
    } else if (val === "CUSTOM") {
      if (!startDate && !endDate && minAvailable && maxAvailable) {
        if (onRangeChange) {
          onRangeChange(minAvailable, maxAvailable);
        } else {
          onStartDateChange(minAvailable);
          onEndDateChange(maxAvailable);
        }
      }
    } else {
      // Picked a specific single date
      if (onRangeChange) {
        onRangeChange(val, val);
      } else {
        onStartDateChange(val);
        onEndDateChange(val);
      }
    }
  };

  const handleStartChange = (val: string) => {
    onStartDateChange(val);
    if (val && endDate && val > endDate) {
      onEndDateChange(val);
    }
  };

  const handleEndChange = (val: string) => {
    onEndDateChange(val);
    if (val && startDate && val < startDate) {
      onStartDateChange(val);
    }
  };

  return (
    <div
      className={`flex items-center flex-wrap gap-1.5 ${
        showLeftDivider ? "ml-2 pl-2 border-l border-slate-300" : ""
      }`}
    >
      <div className="flex items-center gap-1 shrink-0">
        <Calendar className="w-3.5 h-3.5 text-slate-500 shrink-0" />
        <span className="text-xs font-medium text-slate-600 whitespace-nowrap">日期:</span>
      </div>

      {/* Quick selection dropdown */}
      <select
        value={selectValue}
        onChange={handleSelectChange}
        className={`h-7 text-xs border rounded-md px-2 bg-white transition-colors focus:outline-none focus:ring-1 focus:ring-blue-500 cursor-pointer tabular-nums ${
          hasFilter
            ? "border-blue-400 bg-blue-50/50 text-blue-800 font-semibold"
            : "border-slate-300 text-slate-700 hover:border-slate-400"
        }`}
      >
        <option value="">全部日期 ({totalCount})</option>
        {availableDates.map((date) => (
          <option key={date} value={date}>
            單日: {date} ({dateCounts[date] || 0} 筆)
          </option>
        ))}
        {availableDates.length > 1 && (
          <option value="CUSTOM">
            自訂區間 ({minAvailable} ~ {maxAvailable})
          </option>
        )}
      </select>

      {/* Date Range Inputs: Start Date ~ End Date */}
      <div
        className={`h-7 flex items-center gap-1 bg-white px-2 rounded-md border transition-colors ${
          hasFilter ? "border-blue-400 bg-blue-50/30" : "border-slate-300 hover:border-slate-400"
        }`}
      >
        <span className="text-[11px] text-slate-400 font-medium whitespace-nowrap">起</span>
        <input
          type="date"
          value={startDate}
          min={minAvailable}
          max={endDate || maxAvailable}
          onChange={(e) => handleStartChange(e.target.value)}
          className="text-xs text-slate-700 bg-transparent focus:outline-none cursor-pointer tabular-nums"
          title="選擇開始日期 (Start Date)"
        />
        <ArrowRight className="w-3 h-3 text-slate-400 shrink-0" />
        <span className="text-[11px] text-slate-400 font-medium whitespace-nowrap">訖</span>
        <input
          type="date"
          value={endDate}
          min={startDate || minAvailable}
          max={maxAvailable}
          onChange={(e) => handleEndChange(e.target.value)}
          className="text-xs text-slate-700 bg-transparent focus:outline-none cursor-pointer tabular-nums"
          title="選擇結束日期 (End Date)"
        />
      </div>

      {/* Clear Button */}
      {hasFilter && (
        <button
          type="button"
          onClick={onClear}
          className="h-7 text-xs text-rose-600 hover:text-rose-700 font-medium px-2 rounded-md bg-rose-50 hover:bg-rose-100 border border-rose-200 flex items-center gap-0.5 cursor-pointer transition-colors whitespace-nowrap"
          title="清除日期區間篩選"
        >
          <X className="w-3 h-3" />
          <span>清除</span>
        </button>
      )}
    </div>
  );
};

export default DateRangeFilter;
