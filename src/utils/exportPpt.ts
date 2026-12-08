import pptxgen from "pptxgenjs";
import html2canvas from "html2canvas-pro";
import { formatLteHeader, formatWifiHeader } from "./formatters";

export interface ExportPptOptions {
  activeTab: string;
  onProgress?: (msg: string) => void;
}

export interface CapturedImageInfo {
  dataUrl: string;
  width: number;
  height: number;
}

export interface CpkExportItemData {
  header: string;
  values: number[];
  minSpec: number | null;
  maxSpec: number | null;
  goldenValues: { sn: string; val: number }[];
  showWithinCurve: boolean;
  showOverallCurve: boolean;
}

export interface CpkExportSectionData {
  category: string;
  items: CpkExportItemData[];
}

/**
 * Checks whether a category name refers to "ALL" / "全部" / "所有"
 * so that it is never exported as a standalone section cover slide.
 */
export function isAllCategory(catName: string): boolean {
  if (!catName) return false;
  const s = catName.trim().toLowerCase();
  return (
    s === "all" ||
    s === "全部" ||
    s === "所有" ||
    s === "全部 (all)" ||
    s === "全部(all)" ||
    s === "all (全部)" ||
    s === "all data" ||
    s.startsWith("全部") ||
    s.startsWith("所有")
  );
}

/**
 * Captures an HTML element as a crisp JPEG data URL along with pixel dimensions.
 * Uses `ignoreElements` to skip cloning unrelated DOM subtrees and JPEG compression
 * for dramatically faster rendering and smaller PPTX output.
 */
async function captureElementToDataUrl(element: HTMLElement): Promise<CapturedImageInfo> {
  const canvas = await html2canvas(element, {
    scale: 1.35,
    useCORS: true,
    backgroundColor: "#ffffff",
    logging: false,
    windowWidth: element.scrollWidth || 1200,
    ignoreElements: (el) => {
      if (el.tagName === "HEAD" || el.tagName === "STYLE" || el.tagName === "LINK") return false;
      if (document.head && document.head.contains(el)) return false;
      return el !== element && !element.contains(el) && !el.contains(element);
    },
  });

  return {
    dataUrl: canvas.toDataURL("image/jpeg", 0.92),
    width: canvas.width,
    height: canvas.height,
  };
}

/**
 * Computes exact position (x, y) and dimensions (w, h) in inches
 * so the image fits completely inside the given bounding box without distortion,
 * centered horizontally and vertically, guaranteed not to overflow the slide.
 */
function fitImageIntoBounds(
  imgWidth: number,
  imgHeight: number,
  boundX: number,
  boundY: number,
  maxW: number,
  maxH: number
): { x: number; y: number; w: number; h: number } {
  if (!imgWidth || !imgHeight || imgWidth <= 0 || imgHeight <= 0) {
    return { x: boundX, y: boundY, w: maxW, h: maxH };
  }

  const ratio = Math.min(maxW / imgWidth, maxH / imgHeight);
  const w = Number((imgWidth * ratio).toFixed(3));
  const h = Number((imgHeight * ratio).toFixed(3));

  const x = Number((boundX + (maxW - w) / 2).toFixed(3));
  const y = Number((boundY + (maxH - h) / 2).toFixed(3));

  return { x, y, w, h };
}

function normalPdf(x: number, mean: number, stdev: number): number {
  if (stdev <= 0) return 0;
  const exponent = -0.5 * Math.pow((x - mean) / stdev, 2);
  return (1 / (stdev * Math.sqrt(2 * Math.PI))) * Math.exp(exponent);
}

function drawRoundedRect(
  ctx: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  r: number
) {
  const radius = Math.min(r, w / 2, h / 2);
  ctx.beginPath();
  ctx.moveTo(x + radius, y);
  ctx.lineTo(x + w - radius, y);
  ctx.quadraticCurveTo(x + w, y, x + w, y + radius);
  ctx.lineTo(x + w, y + h - radius);
  ctx.quadraticCurveTo(x + w, y + h, x + w - radius, y + h);
  ctx.lineTo(x + radius, y + h);
  ctx.quadraticCurveTo(x, y + h, x, y + h - radius);
  ctx.lineTo(x, y + radius);
  ctx.quadraticCurveTo(x, y, x + radius, y);
  ctx.closePath();
}

function truncateTextToWidth(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number
): string {
  if (ctx.measureText(text).width <= maxWidth) return text;
  let lo = 0;
  let hi = text.length;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (ctx.measureText(text.slice(0, mid) + "...").width <= maxWidth) {
      lo = mid;
    } else {
      hi = mid - 1;
    }
  }
  return text.slice(0, lo) + "...";
}

/**
 * Renders a complete CPK Histogram Card directly on a 2D Canvas without touching the DOM.
 * Produces crisp 1480x760 visuals matching CpkHistogramCard in ~2-4ms per card.
 */
function renderCpkCardToCanvas(
  canvas: HTMLCanvasElement,
  ctx: CanvasRenderingContext2D,
  category: string,
  item: CpkExportItemData
): CapturedImageInfo {
  const W = canvas.width;
  const H = canvas.height;
  const SANS = "Inter, Arial, 'Microsoft JhengHei', sans-serif";
  const MONO = "ui-monospace, SFMono-Regular, Menlo, Consolas, monospace";

  // Clear white background
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, W, H);

  // Outer Card Border
  drawRoundedRect(ctx, 2, 2, W - 4, H - 4, 12);
  ctx.fillStyle = "#ffffff";
  ctx.fill();
  ctx.lineWidth = 2;
  ctx.strokeStyle = "#d1d5db";
  ctx.stroke();

  const validVals = item.values.filter(
    (v) => v !== undefined && v !== null && !isNaN(v) && isFinite(v)
  );
  const n = validVals.length;

  let lsl = item.minSpec !== null && !isNaN(item.minSpec) ? item.minSpec : null;
  let usl = item.maxSpec !== null && !isNaN(item.maxSpec) ? item.maxSpec : null;
  if (lsl !== null && usl !== null && lsl > usl) {
    const tmp = lsl;
    lsl = usl;
    usl = tmp;
  }
  const target =
    lsl !== null && usl !== null ? (lsl + usl) / 2 : lsl !== null ? lsl : usl !== null ? usl : null;

  // Compute capability stats if n >= 2
  let mean = 0;
  let overallStdev = 0;
  let withinStdev = 0;
  let cp: number | null = null;
  let cpl: number | null = null;
  let cpu: number | null = null;
  let cpk: number | null = null;
  let pp: number | null = null;
  let ppl: number | null = null;
  let ppu: number | null = null;
  let ppk: number | null = null;
  let cpm: number | null = null;
  let minVal = 0;
  let maxVal = 0;
  let valSpan = 0;

  if (n >= 2) {
    let sum = 0;
    minVal = validVals[0];
    maxVal = validVals[0];
    for (let i = 0; i < n; i++) {
      const v = validVals[i];
      sum += v;
      if (v < minVal) minVal = v;
      if (v > maxVal) maxVal = v;
    }
    mean = sum / n;
    let varSum = 0;
    let mrSum = 0;
    for (let i = 0; i < n; i++) {
      const d = validVals[i] - mean;
      varSum += d * d;
      if (i > 0) mrSum += Math.abs(validVals[i] - validVals[i - 1]);
    }
    overallStdev = Math.sqrt(varSum / (n - 1));
    const avgMr = mrSum / (n - 1);
    withinStdev = avgMr > 0 ? avgMr / 1.128 : overallStdev;
    valSpan = maxVal - minVal;

    cpu = usl !== null && withinStdev > 0 ? (usl - mean) / (3 * withinStdev) : null;
    cpl = lsl !== null && withinStdev > 0 ? (mean - lsl) / (3 * withinStdev) : null;
    cp = usl !== null && lsl !== null && withinStdev > 0 ? (usl - lsl) / (6 * withinStdev) : null;
    cpk = cpu !== null && cpl !== null ? Math.min(cpu, cpl) : (cpu ?? cpl);

    ppu = usl !== null && overallStdev > 0 ? (usl - mean) / (3 * overallStdev) : null;
    ppl = lsl !== null && overallStdev > 0 ? (mean - lsl) / (3 * overallStdev) : null;
    pp = usl !== null && lsl !== null && overallStdev > 0 ? (usl - lsl) / (6 * overallStdev) : null;
    ppk = ppu !== null && ppl !== null ? Math.min(ppu, ppl) : (ppu ?? ppl);

    cpm =
      usl !== null && lsl !== null && target !== null && overallStdev > 0
        ? (usl - lsl) / (6 * Math.sqrt(overallStdev * overallStdev + Math.pow(mean - target, 2)))
        : null;
  }

  const fmt = (val: number | null | undefined, digits = 2) => {
    if (val === null || val === undefined || isNaN(val)) return "*";
    return val.toFixed(digits);
  };

  // Header Section
  let badgeText = "N/A";
  let badgeBg = "#f3f4f6";
  let badgeBorder = "#d1d5db";
  let badgeFg = "#374151";
  if (cpk !== null) {
    if (cpk >= 1.67) {
      badgeText = `Cpk ${fmt(cpk)} (優良)`;
      badgeBg = "#d1fae5";
      badgeBorder = "#6ee7b7";
      badgeFg = "#065f46";
    } else if (cpk >= 1.33) {
      badgeText = `Cpk ${fmt(cpk)} (合格)`;
      badgeBg = "#dcfce7";
      badgeBorder = "#86efac";
      badgeFg = "#166534";
    } else if (cpk >= 1.0) {
      badgeText = `Cpk ${fmt(cpk)} (警戒)`;
      badgeBg = "#fef3c7";
      badgeBorder = "#fcd34d";
      badgeFg = "#92400e";
    } else {
      badgeText = `Cpk ${fmt(cpk)} (不合格)`;
      badgeBg = "#ffe4e6";
      badgeBorder = "#fda4af";
      badgeFg = "#9f1239";
    }
  }

  // Draw right-aligned N & Cpk Badge first to measure left header space
  ctx.font = `bold 15px ${MONO}`;
  const nText = `N = ${n}`;
  const nWidth = ctx.measureText(nText).width;
  const nX = W - 28 - nWidth;
  ctx.fillStyle = "#6b7280";
  ctx.textAlign = "left";
  ctx.textBaseline = "middle";
  ctx.fillText(nText, nX, 40);

  ctx.font = `bold 15px ${SANS}`;
  const badgePadX = 16;
  const badgeW = ctx.measureText(badgeText).width + badgePadX * 2;
  const badgeH = 30;
  const badgeX = nX - 18 - badgeW;
  const badgeY = 25;
  drawRoundedRect(ctx, badgeX, badgeY, badgeW, badgeH, 15);
  ctx.fillStyle = badgeBg;
  ctx.fill();
  ctx.lineWidth = 1.5;
  ctx.strokeStyle = badgeBorder;
  ctx.stroke();
  ctx.fillStyle = badgeFg;
  ctx.textAlign = "center";
  ctx.fillText(badgeText, badgeX + badgeW / 2, 40);

  // Left header: category tag + title + short badge
  let curX = 28;
  ctx.font = `bold 14px ${SANS}`;
  const catW = ctx.measureText(category).width + 20;
  drawRoundedRect(ctx, curX, 26, catW, 28, 6);
  ctx.fillStyle = "#eef2ff";
  ctx.fill();
  ctx.lineWidth = 1;
  ctx.strokeStyle = "#c7d2fe";
  ctx.stroke();
  ctx.fillStyle = "#4338ca";
  ctx.textAlign = "center";
  ctx.fillText(category, curX + catW / 2, 40);
  curX += catW + 14;

  const shortLte = formatLteHeader(item.header);
  const shortWifi = formatWifiHeader(item.header);
  const shortLabel =
    shortLte !== item.header
      ? { text: shortLte, bg: "#dbeafe", border: "#bfdbfe", fg: "#1e40af" }
      : shortWifi !== item.header
      ? { text: shortWifi, bg: "#d1fae5", border: "#a7f3d0", fg: "#065f46" }
      : null;

  let shortBadgeW = 0;
  if (shortLabel) {
    ctx.font = `bold 14px ${MONO}`;
    shortBadgeW = ctx.measureText(shortLabel.text).width + 20;
  }

  const maxTitleW = Math.max(120, badgeX - curX - (shortBadgeW > 0 ? shortBadgeW + 24 : 18));
  ctx.font = `bold 20px ${MONO}`;
  const titleStr = truncateTextToWidth(ctx, item.header, maxTitleW);
  ctx.fillStyle = "#111827";
  ctx.textAlign = "left";
  ctx.fillText(titleStr, curX, 40);
  curX += ctx.measureText(titleStr).width + 12;

  if (shortLabel && curX + shortBadgeW < badgeX - 10) {
    drawRoundedRect(ctx, curX, 26, shortBadgeW, 28, 6);
    ctx.fillStyle = shortLabel.bg;
    ctx.fill();
    ctx.lineWidth = 1;
    ctx.strokeStyle = shortLabel.border;
    ctx.stroke();
    ctx.fillStyle = shortLabel.fg;
    ctx.font = `bold 14px ${MONO}`;
    ctx.textAlign = "center";
    ctx.fillText(shortLabel.text, curX + shortBadgeW / 2, 40);
  }

  // Header separator
  ctx.beginPath();
  ctx.moveTo(24, 72);
  ctx.lineTo(W - 24, 72);
  ctx.lineWidth = 1.5;
  ctx.strokeStyle = "#e5e7eb";
  ctx.stroke();

  if (n < 2) {
    ctx.font = `600 22px ${SANS}`;
    ctx.fillStyle = "#6b7280";
    ctx.textAlign = "center";
    ctx.fillText("數據點不足（至少需要 2 個量測值），無法生成 CPK 直方圖。", W / 2, H / 2);
    return {
      dataUrl: canvas.toDataURL("image/jpeg", 0.92),
      width: W,
      height: H,
    };
  }

  // Left Chart Area
  const chartBoxX = 24;
  const chartBoxY = 92;
  const chartBoxW = 942;
  const chartBoxH = 640;

  drawRoundedRect(ctx, chartBoxX, chartBoxY, chartBoxW, chartBoxH, 8);
  ctx.fillStyle = "#faf9f6";
  ctx.fill();
  ctx.lineWidth = 1.5;
  ctx.strokeStyle = "#9ca3af";
  ctx.stroke();

  const padLeft = 72;
  const padRight = 40;
  const padTop = 58;
  const padBottom = 74;
  const plotX = chartBoxX + padLeft;
  const plotY = chartBoxY + padTop;
  const plotW = chartBoxW - padLeft - padRight;
  const plotH = chartBoxH - padTop - padBottom;

  // Binning
  const numBins = Math.max(6, Math.min(16, Math.ceil(Math.sqrt(n)) + 3));
  const binWidth = valSpan > 0 ? valSpan / numBins : 0.1;
  const bins: { min: number; max: number; count: number }[] = [];
  for (let i = 0; i < numBins; i++) {
    const bMin = minVal + i * binWidth;
    bins.push({ min: bMin, max: bMin + binWidth, count: 0 });
  }
  for (let idx = 0; idx < n; idx++) {
    const v = validVals[idx];
    let bIdx = binWidth > 0 ? Math.floor((v - minVal) / binWidth) : 0;
    if (bIdx < 0) bIdx = 0;
    if (bIdx >= numBins) bIdx = numBins - 1;
    bins[bIdx].count++;
  }

  let maxBinCount = 1;
  for (let i = 0; i < numBins; i++) {
    if (bins[i].count > maxBinCount) maxBinCount = bins[i].count;
  }
  const peakWithinCount =
    item.showWithinCurve && withinStdev > 0 ? n * binWidth * normalPdf(mean, mean, withinStdev) : 0;
  const peakOverallCount =
    item.showOverallCurve && overallStdev > 0 ? n * binWidth * normalPdf(mean, mean, overallStdev) : 0;
  const maxYValue = Math.max(maxBinCount, peakWithinCount, peakOverallCount) * 1.18;

  const sigmaMax = Math.max(overallStdev, withinStdev, 0.01);
  const dataLower = Math.min(minVal, lsl !== null ? lsl : minVal, mean - 3.5 * sigmaMax);
  const dataUpper = Math.max(maxVal, usl !== null ? usl : maxVal, mean + 3.5 * sigmaMax);
  const plotSpan = Math.max(dataUpper - dataLower, 0.2);
  const plotMinX = dataLower - plotSpan * 0.08;
  const plotMaxX = dataUpper + plotSpan * 0.08;

  const toPx = (x: number) => plotX + ((x - plotMinX) / (plotMaxX - plotMinX)) * plotW;
  const toPy = (y: number) => plotY + plotH - (y / maxYValue) * plotH;

  // Plot background
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(plotX, plotY, plotW, plotH);
  ctx.lineWidth = 1.5;
  ctx.strokeStyle = "#444444";
  ctx.strokeRect(plotX, plotY, plotW, plotH);

  // Y grid & ticks
  const yTickCount = 5;
  ctx.font = `500 14px ${SANS}`;
  for (let i = 0; i < yTickCount; i++) {
    const val = Math.round((i / (yTickCount - 1)) * maxYValue);
    const py = toPy(val);
    ctx.beginPath();
    ctx.moveTo(plotX, py);
    ctx.lineTo(plotX + plotW, py);
    ctx.lineWidth = 1;
    ctx.strokeStyle = "#f0f0f0";
    ctx.stroke();

    ctx.beginPath();
    ctx.moveTo(plotX - 7, py);
    ctx.lineTo(plotX, py);
    ctx.strokeStyle = "#444444";
    ctx.stroke();

    ctx.fillStyle = "#555555";
    ctx.textAlign = "right";
    ctx.textBaseline = "middle";
    ctx.fillText(String(val), plotX - 11, py);
  }

  // X ticks
  const xTickCount = 7;
  ctx.font = `500 14px ${SANS}`;
  for (let i = 0; i < xTickCount; i++) {
    const v = plotMinX + (i / (xTickCount - 1)) * (plotMaxX - plotMinX);
    const px = toPx(v);
    ctx.beginPath();
    ctx.moveTo(px, plotY + plotH);
    ctx.lineTo(px, plotY + plotH + 7);
    ctx.lineWidth = 1.2;
    ctx.strokeStyle = "#444444";
    ctx.stroke();

    ctx.fillStyle = "#555555";
    ctx.textAlign = "center";
    ctx.textBaseline = "top";
    ctx.fillText(v.toFixed(2), px, plotY + plotH + 11);
  }

  // Histogram bars
  for (let i = 0; i < bins.length; i++) {
    const bin = bins[i];
    const x0 = toPx(bin.min);
    const x1 = toPx(bin.max);
    const barW = Math.max(x1 - x0, 2);
    const barH = (bin.count / maxYValue) * plotH;
    const barY = plotY + plotH - barH;
    ctx.fillStyle = "rgba(184, 184, 184, 0.7)";
    ctx.fillRect(x0, barY, barW, barH);
    ctx.lineWidth = 1.2;
    ctx.strokeStyle = "#333333";
    ctx.strokeRect(x0, barY, barW, barH);
  }

  // Clip curves inside plot box
  ctx.save();
  ctx.beginPath();
  ctx.rect(plotX, plotY, plotW, plotH);
  ctx.clip();

  const curvePoints = 90;
  if (item.showWithinCurve && withinStdev > 0) {
    ctx.beginPath();
    for (let i = 0; i <= curvePoints; i++) {
      const x = plotMinX + (i / curvePoints) * (plotMaxX - plotMinX);
      const y = n * binWidth * normalPdf(x, mean, withinStdev);
      const px = toPx(x);
      const py = toPy(y);
      if (i === 0) ctx.moveTo(px, py);
      else ctx.lineTo(px, py);
    }
    ctx.lineWidth = 2.6;
    ctx.strokeStyle = "#d32f2f";
    ctx.setLineDash([]);
    ctx.stroke();
  }

  if (item.showOverallCurve && overallStdev > 0) {
    ctx.beginPath();
    for (let i = 0; i <= curvePoints; i++) {
      const x = plotMinX + (i / curvePoints) * (plotMaxX - plotMinX);
      const y = n * binWidth * normalPdf(x, mean, overallStdev);
      const px = toPx(x);
      const py = toPy(y);
      if (i === 0) ctx.moveTo(px, py);
      else ctx.lineTo(px, py);
    }
    ctx.lineWidth = 2.6;
    ctx.strokeStyle = "#222222";
    ctx.setLineDash([8, 5]);
    ctx.stroke();
    ctx.setLineDash([]);
  }
  ctx.restore();

  // Reference vertical lines (LSL, Target, USL, Golden)
  const drawRefLine = (
    xVal: number,
    color: string,
    lineW: number,
    dash: number[],
    topLabel: string,
    topYOffset: number,
    bottomLabel?: string
  ) => {
    const px = toPx(xVal);
    if (px < plotX - 20 || px > plotX + plotW + 20) return;
    ctx.save();
    ctx.beginPath();
    ctx.moveTo(px, plotY);
    ctx.lineTo(px, plotY + plotH);
    ctx.lineWidth = lineW;
    ctx.strokeStyle = color;
    ctx.setLineDash(dash);
    ctx.stroke();
    ctx.setLineDash([]);

    ctx.fillStyle = color;
    ctx.font = `bold 15px ${SANS}`;
    ctx.textAlign = "center";
    ctx.textBaseline = "bottom";
    ctx.fillText(topLabel, px, plotY - topYOffset);

    if (bottomLabel !== undefined) {
      ctx.font = `bold 14px ${SANS}`;
      ctx.textBaseline = "top";
      ctx.fillText(bottomLabel, px, plotY + plotH + 34);
    }
    ctx.restore();
  };

  if (lsl !== null) drawRefLine(lsl, "#d32f2f", 2.2, [7, 5], "LSL", 8, String(lsl));
  if (target !== null) drawRefLine(target, "#2e7d32", 2.0, [5, 4], "Target", 8);
  if (usl !== null) drawRefLine(usl, "#d32f2f", 2.2, [7, 5], "USL", 8, String(usl));

  if (item.goldenValues && item.goldenValues.length > 0) {
    item.goldenValues.forEach((gv, gIdx) => {
      if (gv.val === null || gv.val === undefined || isNaN(gv.val) || !isFinite(gv.val)) return;
      drawRefLine(gv.val, "#d97706", 3.6, [8, 4], gv.sn, 24 + gIdx * 16, String(gv.val));
    });
  }

  // Plot Border crisp re-stroke
  ctx.lineWidth = 1.5;
  ctx.strokeStyle = "#444444";
  ctx.strokeRect(plotX, plotY, plotW, plotH);

  // Legend Box (top right of plot)
  const legendItems: { label: string; color: string; lw: number; dash: number[]; textColor: string; bold?: boolean }[] = [];
  if (item.showWithinCurve) {
    legendItems.push({ label: "Within", color: "#d32f2f", lw: 2.5, dash: [], textColor: "#333333" });
  }
  if (item.showOverallCurve) {
    legendItems.push({ label: "Overall", color: "#222222", lw: 2.5, dash: [6, 4], textColor: "#333333" });
  }
  if (item.goldenValues && item.goldenValues.length > 0) {
    legendItems.push({ label: "Golden Sample", color: "#f59e0b", lw: 3.5, dash: [6, 3], textColor: "#d97706", bold: true });
  }
  if (legendItems.length > 0) {
    const legW = 166;
    const legH = 18 + legendItems.length * 24;
    const legX = plotX + plotW - legW - 12;
    const legY = plotY + 12;
    drawRoundedRect(ctx, legX, legY, legW, legH, 5);
    ctx.fillStyle = "rgba(255,255,255,0.95)";
    ctx.fill();
    ctx.lineWidth = 1.2;
    ctx.strokeStyle = "#888888";
    ctx.stroke();

    legendItems.forEach((li, idx) => {
      const cy = legY + 20 + idx * 24;
      ctx.beginPath();
      ctx.moveTo(legX + 12, cy);
      ctx.lineTo(legX + 46, cy);
      ctx.lineWidth = li.lw;
      ctx.strokeStyle = li.color;
      ctx.setLineDash(li.dash);
      ctx.stroke();
      ctx.setLineDash([]);

      ctx.fillStyle = li.textColor;
      ctx.font = `${li.bold ? "bold" : "600"} 14px ${SANS}`;
      ctx.textAlign = "left";
      ctx.textBaseline = "middle";
      ctx.fillText(li.label, legX + 54, cy);
    });
  }

  // Right Side: 3 Statistics Cards
  const rightX = 986;
  const rightW = W - rightX - 24;

  const drawStatBox = (
    boxY: number,
    headerTitle: string,
    rows: { label: string; value: string; highlightBg?: string; highlightFg?: string }[]
  ): number => {
    const hdrH = 38;
    const rowH = 34;
    const padY = 8;
    const boxH = hdrH + padY * 2 + rows.length * rowH;

    drawRoundedRect(ctx, rightX, boxY, rightW, boxH, 7);
    ctx.fillStyle = "#ffffff";
    ctx.fill();
    ctx.lineWidth = 1.4;
    ctx.strokeStyle = "#9ca3af";
    ctx.stroke();

    // Header fill (top rounded)
    ctx.save();
    drawRoundedRect(ctx, rightX, boxY, rightW, boxH, 7);
    ctx.clip();
    ctx.fillStyle = "#f3f4f6";
    ctx.fillRect(rightX, boxY, rightW, hdrH);
    ctx.beginPath();
    ctx.moveTo(rightX, boxY + hdrH);
    ctx.lineTo(rightX + rightW, boxY + hdrH);
    ctx.lineWidth = 1;
    ctx.strokeStyle = "#d1d5db";
    ctx.stroke();
    ctx.restore();

    ctx.fillStyle = "#1f2937";
    ctx.font = `bold 16px ${SANS}`;
    ctx.textAlign = "left";
    ctx.textBaseline = "middle";
    ctx.fillText(headerTitle, rightX + 14, boxY + hdrH / 2);

    rows.forEach((r, idx) => {
      const ry = boxY + hdrH + padY + idx * rowH;
      if (r.highlightBg) {
        drawRoundedRect(ctx, rightX + 8, ry + 2, rightW - 16, rowH - 4, 4);
        ctx.fillStyle = r.highlightBg;
        ctx.fill();
      } else if (idx > 0) {
        ctx.beginPath();
        ctx.moveTo(rightX + 12, ry);
        ctx.lineTo(rightX + rightW - 12, ry);
        ctx.lineWidth = 1;
        ctx.strokeStyle = "#f3f4f6";
        ctx.stroke();
      }

      ctx.fillStyle = r.highlightFg || "#4b5563";
      ctx.font = `${r.highlightFg ? "bold" : "600"} 15px ${SANS}`;
      ctx.textAlign = "left";
      ctx.fillText(r.label, rightX + 16, ry + rowH / 2);

      ctx.fillStyle = r.highlightFg || "#111827";
      ctx.font = `bold 15px ${MONO}`;
      ctx.textAlign = "right";
      ctx.fillText(r.value, rightX + rightW - 16, ry + rowH / 2);
    });

    return boxY + boxH;
  };

  let nextBoxY = 92;
  nextBoxY = drawStatBox(nextBoxY, "Potential (Within) Capability", [
    { label: "Cp", value: fmt(cp) },
    { label: "CPL", value: fmt(cpl) },
    { label: "CPU", value: fmt(cpu) },
    { label: "Cpk", value: fmt(cpk), highlightBg: "rgba(239, 246, 255, 0.9)", highlightFg: "#1e3a8a" },
  ]) + 16;

  nextBoxY = drawStatBox(nextBoxY, "Overall Capability", [
    { label: "Pp", value: fmt(pp) },
    { label: "PPL", value: fmt(ppl) },
    { label: "PPU", value: fmt(ppu) },
    { label: "Ppk", value: fmt(ppk), highlightBg: "rgba(255, 251, 235, 0.95)", highlightFg: "#78350f" },
    { label: "Cpm", value: fmt(cpm) },
  ]) + 16;

  // Box 3: Process Data
  const procH = Math.max(150, 732 - nextBoxY);
  drawRoundedRect(ctx, rightX, nextBoxY, rightW, procH, 7);
  ctx.fillStyle = "rgba(249, 250, 251, 0.8)";
  ctx.fill();
  ctx.lineWidth = 1.2;
  ctx.strokeStyle = "#d1d5db";
  ctx.stroke();

  ctx.fillStyle = "#1f2937";
  ctx.font = `bold 15px ${SANS}`;
  ctx.textAlign = "left";
  ctx.textBaseline = "middle";
  ctx.fillText("Process Data", rightX + 14, nextBoxY + 20);

  ctx.beginPath();
  ctx.moveTo(rightX + 12, nextBoxY + 36);
  ctx.lineTo(rightX + rightW - 12, nextBoxY + 36);
  ctx.lineWidth = 1;
  ctx.strokeStyle = "#e5e7eb";
  ctx.stroke();

  const procPairs: [string, string][] = [
    ["LSL:", lsl !== null ? String(lsl) : "None"],
    ["USL:", usl !== null ? String(usl) : "None"],
    ["Target:", target !== null ? target.toFixed(2) : "None"],
    ["Sample N:", String(n)],
    ["Mean:", mean.toFixed(2)],
    ["StDev(w):", withinStdev.toFixed(3)],
    ["StDev(o):", overallStdev.toFixed(3)],
    ["Range:", valSpan.toFixed(2)],
  ];
  const colW = (rightW - 28) / 2;
  const rowStep = Math.min(30, Math.floor((procH - 46) / 4));
  procPairs.forEach(([lbl, val], idx) => {
    const col = idx % 2;
    const row = Math.floor(idx / 2);
    const px = rightX + 14 + col * colW;
    const py = nextBoxY + 52 + row * rowStep;
    ctx.fillStyle = "#374151";
    ctx.font = `500 14px ${MONO}`;
    ctx.textAlign = "left";
    ctx.fillText(lbl, px, py);
    const lblW = ctx.measureText(lbl + " ").width;
    ctx.fillStyle = "#111827";
    ctx.font = `bold 14px ${MONO}`;
    ctx.fillText(val, px + lblW, py);
  });

  return {
    dataUrl: canvas.toDataURL("image/jpeg", 0.92),
    width: W,
    height: H,
  };
}

/**
 * Exports CPK data directly to PowerPoint using fast offscreen Canvas 2D rendering.
 * Eliminates DOM mounting and html2canvas cloning for 10x-30x faster export.
 */
export async function exportCpkDataToPpt(
  tabTitle: string,
  sections: CpkExportSectionData[],
  onProgress?: (current: number, total: number, message: string) => void,
  signal?: AbortSignal
): Promise<void> {
  if (signal?.aborted) {
    throw new Error("EXPORT_CANCELLED");
  }

  const validSections = sections.filter(
    (s) => s.category && !isAllCategory(s.category) && s.items.length > 0
  );
  const totalCards = validSections.reduce((acc, s) => acc + s.items.length, 0);
  if (totalCards === 0) {
    throw new Error("當前視圖無可供匯出的 CPK 卡片。請確認已有測試資料。");
  }

  const ppt = new pptxgen();
  ppt.layout = "LAYOUT_16x9";
  ppt.author = "RF Test System";
  ppt.company = "Compal";
  ppt.title = `${tabTitle} Capability Report`;

  const SLIDE_WIDTH = 10.0;
  const SLIDE_HEIGHT = 5.625;
  const HEADER_HEIGHT = 0.65;
  const MARGIN_H = 0.4;
  const MARGIN_BOTTOM = 0.35;

  const contentBoundX = MARGIN_H;
  const contentBoundY = HEADER_HEIGHT + 0.15;
  const contentMaxW = SLIDE_WIDTH - MARGIN_H * 2;
  const contentMaxH = SLIDE_HEIGHT - contentBoundY - MARGIN_BOTTOM;

  // 1. Cover slide
  const coverSlide = ppt.addSlide();
  coverSlide.background = { color: "0F172A" };
  coverSlide.addText("RF CPK 製程能力分析報告", {
    x: 0.8,
    y: 1.5,
    w: 8.4,
    h: 0.8,
    fontSize: 30,
    bold: true,
    color: "FFFFFF",
    fontFace: "Arial",
  });
  coverSlide.addText(`分析項目: ${tabTitle}`, {
    x: 0.8,
    y: 2.4,
    w: 8.4,
    h: 0.5,
    fontSize: 18,
    bold: true,
    color: "38BDF8",
    fontFace: "Arial",
  });
  coverSlide.addText(
    `匯出時間: ${new Date().toLocaleString("zh-TW", { hour12: false })}\n分析 Title 總數: ${totalCards} 項 | 包含類別: ${validSections.map((s) => s.category).join("、")}`,
    {
      x: 0.8,
      y: 3.2,
      w: 8.4,
      h: 0.8,
      fontSize: 12,
      color: "94A3B8",
      fontFace: "Arial",
    }
  );

  // Single reusable offscreen canvas
  const canvas = document.createElement("canvas");
  canvas.width = 1480;
  canvas.height = 760;
  const ctx = canvas.getContext("2d");
  if (!ctx) {
    throw new Error("瀏覽器無法初始化 Canvas 2D 繪圖環境。");
  }

  let processedIndex = 0;
  for (let sIdx = 0; sIdx < validSections.length; sIdx++) {
    if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

    const section = validSections[sIdx];
    const category = section.category;

    const dividerSlide = ppt.addSlide();
    dividerSlide.background = { color: "1E293B" };
    dividerSlide.addShape(ppt.ShapeType.rect, {
      x: 1.2,
      y: 1.5,
      w: 7.6,
      h: 0.05,
      fill: { color: "38BDF8" },
      line: { color: "38BDF8" },
    });
    dividerSlide.addText(category, {
      x: 0.8,
      y: 1.8,
      w: 8.4,
      h: 1.1,
      fontSize: 36,
      bold: true,
      color: "FFFFFF",
      align: "center",
      fontFace: "Arial",
    });
    dividerSlide.addText(`${tabTitle} - CPK 製程能力分析`, {
      x: 0.8,
      y: 2.95,
      w: 8.4,
      h: 0.45,
      fontSize: 16,
      bold: true,
      color: "38BDF8",
      align: "center",
      fontFace: "Arial",
    });
    dividerSlide.addText(`包含測項數: ${section.items.length} 項`, {
      x: 0.8,
      y: 3.5,
      w: 8.4,
      h: 0.4,
      fontSize: 13,
      color: "94A3B8",
      align: "center",
      fontFace: "Arial",
    });

    for (let cIdx = 0; cIdx < section.items.length; cIdx++) {
      if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

      const item = section.items[cIdx];
      processedIndex++;

      // Yield & update progress every 6 cards (plus first and last) to avoid redundant React re-renders
      if (processedIndex === 1 || processedIndex % 6 === 0 || processedIndex === totalCards) {
        onProgress?.(
          processedIndex,
          totalCards,
          `正在極速繪製 ${category} (${cIdx + 1}/${section.items.length}): ${item.header}`
        );
        await new Promise((r) => setTimeout(r, 0));
        if (signal?.aborted) throw new Error("EXPORT_CANCELLED");
      }

      const { dataUrl, width, height } = renderCpkCardToCanvas(canvas, ctx, category, item);

      const slide = ppt.addSlide();
      slide.background = { color: "F8FAFC" };

      slide.addShape(ppt.ShapeType.rect, {
        x: 0,
        y: 0,
        w: SLIDE_WIDTH,
        h: HEADER_HEIGHT,
        fill: { color: "1E293B" },
        line: { color: "1E293B" },
      });
      slide.addText(`${category} - ${item.header}`, {
        x: 0.4,
        y: 0.12,
        w: 7.2,
        h: 0.42,
        fontSize: 13,
        bold: true,
        color: "FFFFFF",
        fontFace: "Arial",
      });
      slide.addText(`${cIdx + 1} / ${section.items.length}  (總計 ${processedIndex}/${totalCards})`, {
        x: 7.4,
        y: 0.15,
        w: 2.2,
        h: 0.35,
        fontSize: 10,
        color: "94A3B8",
        align: "right",
        fontFace: "Arial",
      });

      const fitted = fitImageIntoBounds(
        width,
        height,
        contentBoundX,
        contentBoundY,
        contentMaxW,
        contentMaxH
      );
      slide.addImage({
        data: dataUrl,
        x: fitted.x,
        y: fitted.y,
        w: fitted.w,
        h: fitted.h,
      });
    }
  }

  if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

  onProgress?.(totalCards, totalCards, "正在封裝下載 PPT 簡報檔...");
  await new Promise((r) => setTimeout(r, 0));
  if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

  const filename = `${tabTitle.replace(/\s+/g, "_")}_Report_${new Date().toISOString().slice(0, 10)}.pptx`;
  await ppt.writeFile({ fileName: filename });
}

/**
 * Exports charts from LTE CHART or WIFI CHART into a PowerPoint presentation
 */
export interface ExportChartPptOptions {
  skipDividers?: boolean;
  onProgress?: (current: number, total: number, message: string) => void;
  signal?: AbortSignal;
  customFileName?: string;
  reportSubtitle?: string;
}

/**
 * Exports charts from LTE/WIFI CHART or GRR into a PowerPoint presentation
 */
export async function exportChartsToPpt(
  tabTitle: string,
  containerSelector: string = "#charts-export-container",
  options?: ExportChartPptOptions
): Promise<void> {
  if (options?.signal?.aborted) {
    throw new Error("EXPORT_CANCELLED");
  }

  const container = document.querySelector(containerSelector) as HTMLElement | null;
  let chartCards: HTMLElement[] = [];

  if (container) {
    chartCards = Array.from(container.querySelectorAll<HTMLElement>(".rf-chart-card, .grr-chart-card"));
  }

  if (chartCards.length === 0) {
    const singleCanvas = document.querySelector<HTMLElement>("#export-chart-canvas");
    if (singleCanvas) {
      chartCards = [singleCanvas];
    } else {
      const allCards = Array.from(document.querySelectorAll<HTMLElement>(".rf-chart-card, .grr-chart-card"));
      if (allCards.length > 0) chartCards = allCards;
    }
  }

  if (chartCards.length === 0) {
    throw new Error("找不到圖表容器，請確認當前頁面有圖表顯示。");
  }

  const ppt = new pptxgen();
  ppt.layout = "LAYOUT_16x9";
  ppt.author = "RF Test System";
  ppt.company = "Compal";
  ppt.title = `${tabTitle} Analysis Report`;

  const SLIDE_WIDTH = 10.0;
  const SLIDE_HEIGHT = 5.625;
  const HEADER_HEIGHT = 0.65;
  const MARGIN_H = 0.4;
  const MARGIN_BOTTOM = 0.35;

  const contentBoundX = MARGIN_H;
  const contentBoundY = HEADER_HEIGHT + 0.15;
  const contentMaxW = SLIDE_WIDTH - MARGIN_H * 2;
  const contentMaxH = SLIDE_HEIGHT - contentBoundY - MARGIN_BOTTOM;

  // 1. Cover slide
  const coverSlide = ppt.addSlide();
  coverSlide.background = { color: "0F172A" };
  coverSlide.addText(options?.reportSubtitle || "RF 測試結果分析報告", {
    x: 0.8,
    y: 1.5,
    w: 8.4,
    h: 0.8,
    fontSize: 30,
    bold: true,
    color: "FFFFFF",
    fontFace: "Arial",
  });
  coverSlide.addText(`項目類別: ${tabTitle}`, {
    x: 0.8,
    y: 2.4,
    w: 8.4,
    h: 0.5,
    fontSize: 18,
    bold: true,
    color: "38BDF8",
    fontFace: "Arial",
  });
  coverSlide.addText(
    `匯出時間: ${new Date().toLocaleString("zh-TW", { hour12: false })}\n包含圖表數: ${chartCards.length} 張`,
    {
      x: 0.8,
      y: 3.2,
      w: 8.4,
      h: 0.8,
      fontSize: 12,
      color: "94A3B8",
      fontFace: "Arial",
    }
  );

  // 2. Add each chart card to a separate slide
  let currentCategory = "";
  const shouldSkipDividers = options?.skipDividers !== false;

  for (let i = 0; i < chartCards.length; i++) {
    if (options?.signal?.aborted) {
      throw new Error("EXPORT_CANCELLED");
    }

    const card = chartCards[i];
    const category = card.getAttribute("data-category") || "Unknown Category";
    const titleEl = card.querySelector("h2, h3");
    const chartName = titleEl?.textContent?.trim() || category || `Chart ${i + 1}`;

    options?.onProgress?.(
      i + 1,
      chartCards.length,
      `正在擷取圖表 (${i + 1}/${chartCards.length}): ${chartName}`
    );

    await new Promise((r) => setTimeout(r, 0));

    if (options?.signal?.aborted) {
      throw new Error("EXPORT_CANCELLED");
    }

    if (!shouldSkipDividers && category !== currentCategory && !isAllCategory(category)) {
      currentCategory = category;
      const dividerSlide = ppt.addSlide();
      dividerSlide.background = { color: "1E293B" };
      dividerSlide.addText(category, {
        x: 1.0,
        y: 2.2,
        w: 8.0,
        h: 1.2,
        fontSize: 36,
        bold: true,
        color: "FFFFFF",
        align: "center",
        fontFace: "Arial",
      });
    }

    const { dataUrl, width, height } = await captureElementToDataUrl(card);

    const slide = ppt.addSlide();
    slide.background = { color: "F8FAFC" };

    slide.addShape(ppt.ShapeType.rect, {
      x: 0,
      y: 0,
      w: SLIDE_WIDTH,
      h: HEADER_HEIGHT,
      fill: { color: "1E293B" },
      line: { color: "1E293B" },
    });
    slide.addText(`${tabTitle} - ${chartName}`, {
      x: 0.4,
      y: 0.12,
      w: 7.5,
      h: 0.42,
      fontSize: 14,
      bold: true,
      color: "FFFFFF",
      fontFace: "Arial",
    });
    slide.addText(`${i + 1} / ${chartCards.length}`, {
      x: 8.2,
      y: 0.15,
      w: 1.4,
      h: 0.35,
      fontSize: 10,
      color: "94A3B8",
      align: "right",
      fontFace: "Arial",
    });

    const fitted = fitImageIntoBounds(width, height, contentBoundX, contentBoundY, contentMaxW, contentMaxH);

    slide.addImage({
      data: dataUrl,
      x: fitted.x,
      y: fitted.y,
      w: fitted.w,
      h: fitted.h,
    });
  }

  if (options?.signal?.aborted) {
    throw new Error("EXPORT_CANCELLED");
  }

  options?.onProgress?.(chartCards.length, chartCards.length, "正在封裝下載 PPT 簡報檔...");
  await new Promise((r) => setTimeout(r, 0));

  const filename = options?.customFileName || `${tabTitle.replace(/\s+/g, "_")}_Report_${new Date().toISOString().slice(0, 10)}.pptx`;
  await ppt.writeFile({ fileName: filename });
}

/**
 * Exports CPK histograms from LTE CPK or WIFI CPK into a PowerPoint presentation (DOM fallback)
 */
export async function exportCpkToPpt(
  tabTitle: string,
  containerSelector: string = "#cpk-ppt-export-container, #cpk-export-container",
  onProgress?: (current: number, total: number, message: string) => void,
  signal?: AbortSignal
): Promise<void> {
  if (signal?.aborted) {
    throw new Error("EXPORT_CANCELLED");
  }

  const container = document.querySelector(containerSelector);
  if (!container) {
    throw new Error("找不到 CPK 容器，請確認當前頁面有 CPK 圖表顯示。");
  }

  const categorySections = container.querySelectorAll<HTMLElement>(".cpk-export-category-section");
  const validSections: { category: string; cards: HTMLElement[] }[] = [];

  if (categorySections.length > 0) {
    categorySections.forEach((section) => {
      const cat = (section.getAttribute("data-category") || "").trim();
      if (!cat || isAllCategory(cat)) return;
      const cards = Array.from(section.querySelectorAll<HTMLElement>(".cpk-card-exportable"));
      if (cards.length > 0) {
        validSections.push({ category: cat, cards });
      }
    });
  }

  if (validSections.length === 0) {
    const allCards = Array.from(container.querySelectorAll<HTMLElement>(".cpk-card-exportable"));
    const catMap = new Map<string, HTMLElement[]>();

    allCards.forEach((c) => {
      const cat = (c.getAttribute("data-category") || tabTitle).trim();
      const groupKey = isAllCategory(cat) ? tabTitle : cat;
      if (!catMap.has(groupKey)) {
        catMap.set(groupKey, []);
      }
      catMap.get(groupKey)!.push(c);
    });

    catMap.forEach((cards, cat) => {
      if (cards.length > 0) {
        validSections.push({ category: cat, cards });
      }
    });
  }

  const totalCards = validSections.reduce((acc, s) => acc + s.cards.length, 0);
  if (totalCards === 0) {
    throw new Error("當前視圖無可供匯出的 CPK 卡片。請確認已有測試資料。");
  }

  const ppt = new pptxgen();
  ppt.layout = "LAYOUT_16x9";
  ppt.author = "RF Test System";
  ppt.company = "Compal";
  ppt.title = `${tabTitle} Capability Report`;

  const SLIDE_WIDTH = 10.0;
  const SLIDE_HEIGHT = 5.625;
  const HEADER_HEIGHT = 0.65;
  const MARGIN_H = 0.4;
  const MARGIN_BOTTOM = 0.35;

  const contentBoundX = MARGIN_H;
  const contentBoundY = HEADER_HEIGHT + 0.15;
  const contentMaxW = SLIDE_WIDTH - MARGIN_H * 2;
  const contentMaxH = SLIDE_HEIGHT - contentBoundY - MARGIN_BOTTOM;

  const coverSlide = ppt.addSlide();
  coverSlide.background = { color: "0F172A" };
  coverSlide.addText("RF CPK 製程能力分析報告", {
    x: 0.8,
    y: 1.5,
    w: 8.4,
    h: 0.8,
    fontSize: 30,
    bold: true,
    color: "FFFFFF",
    fontFace: "Arial",
  });
  coverSlide.addText(`分析項目: ${tabTitle}`, {
    x: 0.8,
    y: 2.4,
    w: 8.4,
    h: 0.5,
    fontSize: 18,
    bold: true,
    color: "38BDF8",
    fontFace: "Arial",
  });
  coverSlide.addText(
    `匯出時間: ${new Date().toLocaleString("zh-TW", { hour12: false })}\n分析 Title 總數: ${totalCards} 項 | 包含類別: ${validSections.map((s) => s.category).join("、")}`,
    {
      x: 0.8,
      y: 3.2,
      w: 8.4,
      h: 0.8,
      fontSize: 12,
      color: "94A3B8",
      fontFace: "Arial",
    }
  );

  let processedIndex = 0;
  for (let sIdx = 0; sIdx < validSections.length; sIdx++) {
    const section = validSections[sIdx];
    const category = section.category;

    const dividerSlide = ppt.addSlide();
    dividerSlide.background = { color: "1E293B" };
    dividerSlide.addShape(ppt.ShapeType.rect, {
      x: 1.2,
      y: 1.5,
      w: 7.6,
      h: 0.05,
      fill: { color: "38BDF8" },
      line: { color: "38BDF8" },
    });
    dividerSlide.addText(category, {
      x: 0.8,
      y: 1.8,
      w: 8.4,
      h: 1.1,
      fontSize: 36,
      bold: true,
      color: "FFFFFF",
      align: "center",
      fontFace: "Arial",
    });
    dividerSlide.addText(`${tabTitle} - CPK 製程能力分析`, {
      x: 0.8,
      y: 2.95,
      w: 8.4,
      h: 0.45,
      fontSize: 16,
      bold: true,
      color: "38BDF8",
      align: "center",
      fontFace: "Arial",
    });
    dividerSlide.addText(`包含測項數: ${section.cards.length} 項`, {
      x: 0.8,
      y: 3.5,
      w: 8.4,
      h: 0.4,
      fontSize: 13,
      color: "94A3B8",
      align: "center",
      fontFace: "Arial",
    });

    if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

    for (let cIdx = 0; cIdx < section.cards.length; cIdx++) {
      if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

      const card = section.cards[cIdx];
      processedIndex++;

      const titleEl = card.querySelector("h3");
      const itemName = titleEl?.textContent?.trim() || `Item ${cIdx + 1}`;

      onProgress?.(
        processedIndex,
        totalCards,
        `正在處理 ${category} (${cIdx + 1}/${section.cards.length}): ${itemName}`
      );

      await new Promise((r) => setTimeout(r, 0));

      if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

      const { dataUrl, width, height } = await captureElementToDataUrl(card);

      const slide = ppt.addSlide();
      slide.background = { color: "F8FAFC" };

      slide.addShape(ppt.ShapeType.rect, {
        x: 0,
        y: 0,
        w: SLIDE_WIDTH,
        h: HEADER_HEIGHT,
        fill: { color: "1E293B" },
        line: { color: "1E293B" },
      });
      slide.addText(`${category} - ${itemName}`, {
        x: 0.4,
        y: 0.12,
        w: 7.2,
        h: 0.42,
        fontSize: 13,
        bold: true,
        color: "FFFFFF",
        fontFace: "Arial",
      });
      slide.addText(`${cIdx + 1} / ${section.cards.length}  (總計 ${processedIndex}/${totalCards})`, {
        x: 7.4,
        y: 0.15,
        w: 2.2,
        h: 0.35,
        fontSize: 10,
        color: "94A3B8",
        align: "right",
        fontFace: "Arial",
      });

      const fitted = fitImageIntoBounds(
        width,
        height,
        contentBoundX,
        contentBoundY,
        contentMaxW,
        contentMaxH
      );

      slide.addImage({
        data: dataUrl,
        x: fitted.x,
        y: fitted.y,
        w: fitted.w,
        h: fitted.h,
      });
    }
  }

  if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

  onProgress?.(totalCards, totalCards, "正在封裝下載 PPT 簡報檔...");
  await new Promise((r) => setTimeout(r, 0));

  if (signal?.aborted) throw new Error("EXPORT_CANCELLED");

  const filename = `${tabTitle.replace(/\s+/g, "_")}_Report_${new Date().toISOString().slice(0, 10)}.pptx`;
  await ppt.writeFile({ fileName: filename });
}
