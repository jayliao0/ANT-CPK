import * as XLSX from "xlsx";
import type { ParsedSheetPayload, WorkerParseResponse } from "./xlsxWorker";

export interface ParsedWorkbookResult {
  sheetNames: string[];
  sheets: Record<string, ParsedSheetPayload>;
  docCreatedMs?: number;
}

function parseOnMainThread(buffer: ArrayBuffer, metaCoords: string[]): ParsedWorkbookResult {
  const workbook = XLSX.read(buffer, {
    type: "array",
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
  });
  const createdRaw = workbook?.Props?.CreatedDate;
  const modifiedRaw = workbook?.Props?.ModifiedDate;
  let docCreatedMs: number | undefined = undefined;
  if (createdRaw instanceof Date && !isNaN(createdRaw.getTime())) {
    docCreatedMs = createdRaw.getTime();
  } else if (typeof createdRaw === "string" || typeof createdRaw === "number") {
    const p = new Date(createdRaw).getTime();
    if (!isNaN(p)) docCreatedMs = p;
  } else if (modifiedRaw instanceof Date && !isNaN(modifiedRaw.getTime())) {
    docCreatedMs = modifiedRaw.getTime();
  }
  const sheetNames = workbook?.SheetNames || [];
  const sheets: Record<string, ParsedSheetPayload> = {};

  for (let i = 0; i < sheetNames.length; i++) {
    const sName = sheetNames[i];
    const ws = workbook.Sheets[sName];
    if (!ws) continue;

    let rowCount = 0;
    if (ws["!ref"]) {
      const decoded = XLSX.utils.decode_range(ws["!ref"]);
      rowCount = decoded.e.r - decoded.s.r + 1;
    }

    const rawData = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
    const metaCells: Record<string, string> = {};
    for (let c = 0; c < metaCoords.length; c++) {
      const coord = metaCoords[c];
      if (!coord) continue;
      const cell = ws[coord];
      if (cell) {
        const wStr = cell.w !== undefined && cell.w !== null ? String(cell.w).trim() : "";
        const vNum = typeof cell.v === "number" ? cell.v : NaN;
        if (
          cell.t === "n" &&
          !isNaN(vNum) &&
          vNum > 30000 &&
          vNum < 60000 &&
          Math.abs(vNum - Math.trunc(vNum)) > 1e-7 &&
          (!wStr || (!wStr.includes(":") && /[-/]/.test(wStr)))
        ) {
          metaCells[coord] = String(vNum);
        } else if (wStr !== "") {
          metaCells[coord] = wStr;
        } else if (cell.v !== undefined && cell.v !== null) {
          metaCells[coord] = String(cell.v).trim();
        }
      }
    }

    sheets[sName] = { rowCount, rawData, metaCells };
  }

  return { sheetNames, sheets, docCreatedMs };
}

export class XlsxWorkerPool {
  private workers: Worker[] = [];
  private nextId = 1;
  private workerCursor = 0;
  private pending = new Map<
    number,
    { resolve: (res: ParsedWorkbookResult) => void; reject: (err: any) => void }
  >();
  private fallbackOnly = false;

  constructor(poolSize?: number) {
    if (typeof Worker === "undefined") {
      this.fallbackOnly = true;
      return;
    }
    const size =
      poolSize ??
      Math.min(8, Math.max(2, typeof navigator !== "undefined" ? navigator.hardwareConcurrency || 4 : 4));
    try {
      for (let i = 0; i < size; i++) {
        const w = new Worker(new URL("./xlsxWorker.ts", import.meta.url), { type: "module" });
        w.onmessage = (ev: MessageEvent<WorkerParseResponse>) => {
          const { id, sheetNames, sheets, docCreatedMs, error } = ev.data;
          const req = this.pending.get(id);
          if (!req) return;
          this.pending.delete(id);
          if (error) {
            req.reject(new Error(error));
          } else {
            req.resolve({ sheetNames, sheets, docCreatedMs });
          }
        };
        w.onerror = (err) => {
          // Reject any pending requests for simplicity and mark fallback
          this.fallbackOnly = true;
          this.pending.forEach((p) => p.reject(err));
          this.pending.clear();
        };
        this.workers.push(w);
      }
    } catch {
      this.fallbackOnly = true;
      this.terminate();
    }
  }

  async parseBuffer(buffer: ArrayBuffer, metaCoords: string[]): Promise<ParsedWorkbookResult> {
    if (this.fallbackOnly || this.workers.length === 0) {
      return parseOnMainThread(buffer, metaCoords);
    }

    const id = this.nextId++;
    const worker = this.workers[this.workerCursor % this.workers.length];
    this.workerCursor++;

    return new Promise<ParsedWorkbookResult>((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      try {
        worker.postMessage({ id, buffer, metaCoords }, [buffer]);
      } catch {
        this.pending.delete(id);
        resolve(parseOnMainThread(buffer, metaCoords));
      }
    }).catch(() => {
      if (buffer.byteLength === 0) {
        return { sheetNames: [], sheets: {} };
      }
      return parseOnMainThread(buffer, metaCoords);
    });
  }

  terminate() {
    for (const w of this.workers) {
      try {
        w.terminate();
      } catch {}
    }
    this.workers = [];
    this.pending.clear();
  }
}
