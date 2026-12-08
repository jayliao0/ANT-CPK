/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef, useEffect, useMemo } from "react";
import { ChevronDown, Check, X, Search, Filter } from "lucide-react";

export interface MultiSelectFilterProps {
  label: string; // e.g. "Config", "Station", "Mode"
  options: string[]; // List of unique values
  selectedValues: string[]; // Currently selected values (empty array = All)
  onChange: (selected: string[]) => void;
  counts?: Record<string, number>; // Item count per value
  colorTheme?: "indigo" | "teal" | "amber" | "blue" | "purple";
  className?: string;
}

export const MultiSelectFilter: React.FC<MultiSelectFilterProps> = ({
  label,
  options,
  selectedValues,
  onChange,
  counts,
  colorTheme = "indigo",
  className = "",
}) => {
  const [isOpen, setIsOpen] = useState<boolean>(false);
  const [searchTerm, setSearchTerm] = useState<string>("");
  const dropdownRef = useRef<HTMLDivElement>(null);

  // Close when clicking outside
  useEffect(() => {
    const handleClickOutside = (e: MouseEvent) => {
      if (dropdownRef.current && !dropdownRef.current.contains(e.target as Node)) {
        setIsOpen(false);
      }
    };
    if (isOpen) {
      document.addEventListener("mousedown", handleClickOutside);
    }
    return () => {
      document.removeEventListener("mousedown", handleClickOutside);
    };
  }, [isOpen]);

  const hasFilter = selectedValues.length > 0;

  // Filter options by search term
  const filteredOptions = useMemo(() => {
    if (!searchTerm.trim()) return options;
    const term = searchTerm.toLowerCase().trim();
    return options.filter((opt) => opt.toLowerCase().includes(term));
  }, [options, searchTerm]);

  // Toggle single option
  const toggleOption = (val: string) => {
    if (selectedValues.includes(val)) {
      onChange(selectedValues.filter((v) => v !== val));
    } else {
      onChange([...selectedValues, val]);
    }
  };

  // Select All
  const handleSelectAll = () => {
    onChange([...options]);
  };

  // Clear All
  const handleClear = () => {
    onChange([]);
  };

  // Color theme definitions
  const themeStyles = {
    indigo: {
      activeBorder: "border-indigo-500",
      activeBg: "bg-indigo-50/70",
      activeText: "text-indigo-800",
      badgeBg: "bg-indigo-600",
      checkColor: "text-indigo-600",
    },
    teal: {
      activeBorder: "border-teal-500",
      activeBg: "bg-teal-50/70",
      activeText: "text-teal-800",
      badgeBg: "bg-teal-600",
      checkColor: "text-teal-600",
    },
    amber: {
      activeBorder: "border-amber-500",
      activeBg: "bg-amber-50/70",
      activeText: "text-amber-800",
      badgeBg: "bg-amber-600",
      checkColor: "text-amber-600",
    },
    blue: {
      activeBorder: "border-blue-500",
      activeBg: "bg-blue-50/70",
      activeText: "text-blue-800",
      badgeBg: "bg-blue-600",
      checkColor: "text-blue-600",
    },
    purple: {
      activeBorder: "border-purple-500",
      activeBg: "bg-purple-50/70",
      activeText: "text-purple-800",
      badgeBg: "bg-purple-600",
      checkColor: "text-purple-600",
    },
  }[colorTheme];

  // Button title text
  const buttonDisplayText = useMemo(() => {
    if (!hasFilter) {
      return `全部 ${label} (${options.length})`;
    }
    if (selectedValues.length === 1) {
      return `${label}: ${selectedValues[0]}`;
    }
    return `${label} (${selectedValues.length}/${options.length})`;
  }, [hasFilter, label, options.length, selectedValues]);

  return (
    <div className={`relative inline-block text-left ${className}`} ref={dropdownRef}>
      {/* Trigger Button */}
      <div className="flex items-center">
        <button
          type="button"
          onClick={() => setIsOpen((prev) => !prev)}
          className={`h-7 flex items-center gap-1.5 px-2.5 text-xs font-medium rounded-md border transition-colors cursor-pointer whitespace-nowrap tabular-nums ${
            hasFilter
              ? `${themeStyles.activeBorder} ${themeStyles.activeBg} ${themeStyles.activeText} font-semibold`
              : "border-slate-300 bg-white text-slate-700 hover:border-slate-400 hover:bg-slate-50"
          }`}
          title={`點擊篩選 ${label} (可複選)`}
        >
          <Filter size={12} className={`shrink-0 ${hasFilter ? "text-current" : "text-slate-400"}`} />
          <span className="truncate max-w-[150px]">{buttonDisplayText}</span>
          <ChevronDown
            size={13}
            className={`shrink-0 transition-transform duration-150 ${isOpen ? "rotate-180" : ""}`}
          />
        </button>

        {/* Quick clear button if filtered */}
        {hasFilter && (
          <button
            type="button"
            onClick={(e) => {
              e.stopPropagation();
              handleClear();
            }}
            className="ml-1 h-6 w-6 flex items-center justify-center text-slate-400 hover:text-slate-600 rounded hover:bg-slate-200/70 transition-colors cursor-pointer"
            title={`清除 ${label} 篩選`}
          >
            <X size={13} />
          </button>
        )}
      </div>

      {/* Dropdown Menu */}
      {isOpen && (
        <div className="absolute left-0 mt-1.5 w-60 bg-white border border-gray-300 rounded-md shadow-xl z-50 py-1 flex flex-col text-xs animate-in fade-in zoom-in-95 duration-100">
          {/* Header Actions */}
          <div className="px-2.5 py-1.5 bg-gray-50 border-b border-gray-200 flex items-center justify-between">
            <span className="font-bold text-gray-700">
              篩選 {label}
              {hasFilter && (
                <span className="ml-1 text-[11px] font-normal text-gray-500">
                  (已選 {selectedValues.length} 項)
                </span>
              )}
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={handleSelectAll}
                className="text-[11px] text-blue-600 hover:text-blue-800 font-semibold cursor-pointer"
              >
                全選
              </button>
              <span className="text-gray-300">|</span>
              <button
                type="button"
                onClick={handleClear}
                className="text-[11px] text-gray-500 hover:text-red-600 font-semibold cursor-pointer"
              >
                清空
              </button>
            </div>
          </div>

          {/* Search Bar (shown if >= 5 options) */}
          {options.length >= 5 && (
            <div className="p-1.5 border-b border-gray-100">
              <div className="relative">
                <Search size={13} className="absolute left-2 top-2 text-gray-400" />
                <input
                  type="text"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  placeholder={`搜尋 ${label}...`}
                  className="w-full pl-7 pr-2 py-1 text-xs border border-gray-200 rounded focus:outline-none focus:ring-1 focus:ring-blue-500 bg-gray-50/50"
                  autoFocus
                />
              </div>
            </div>
          )}

          {/* Options List */}
          <div className="max-h-56 overflow-y-auto divide-y divide-gray-100 p-1">
            {filteredOptions.length === 0 ? (
              <div className="px-3 py-3 text-center text-gray-400 text-xs">
                查無符合項目
              </div>
            ) : (
              filteredOptions.map((opt) => {
                const isChecked = selectedValues.includes(opt);
                const count = counts?.[opt];
                return (
                  <button
                    key={opt}
                    type="button"
                    onClick={() => toggleOption(opt)}
                    className={`w-full flex items-center justify-between px-2.5 py-1.5 rounded cursor-pointer transition-colors text-left ${
                      isChecked
                        ? "bg-blue-50/80 text-blue-900 font-medium"
                        : "hover:bg-gray-50 text-gray-700"
                    }`}
                  >
                    <div className="flex items-center gap-2 min-w-0 pr-1">
                      <div
                        className={`w-3.5 h-3.5 rounded border flex items-center justify-center transition-colors shrink-0 ${
                          isChecked
                            ? "bg-blue-600 border-blue-600 text-white"
                            : "border-gray-300 bg-white"
                        }`}
                      >
                        {isChecked && <Check size={11} strokeWidth={3} />}
                      </div>
                      <span className="truncate">{opt}</span>
                    </div>

                    {count !== undefined && (
                      <span className="shrink-0 text-[10px] text-gray-400 bg-gray-100 px-1.5 py-0.2 rounded font-mono">
                        {count}
                      </span>
                    )}
                  </button>
                );
              })
            )}
          </div>

          {/* Footer status */}
          <div className="px-2.5 py-1.5 bg-gray-50 border-t border-gray-200 flex items-center justify-between text-[11px] text-gray-500">
            <span>
              {hasFilter ? `已選 ${selectedValues.length} 項` : "顯示全部"}
            </span>
            <button
              type="button"
              onClick={() => setIsOpen(false)}
              className="px-2 py-0.5 bg-white border border-gray-300 rounded hover:bg-gray-100 text-gray-700 font-medium cursor-pointer"
            >
              完成
            </button>
          </div>
        </div>
      )}
    </div>
  );
};

export default MultiSelectFilter;
