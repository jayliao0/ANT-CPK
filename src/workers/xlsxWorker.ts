import * as XLSX from "xlsx";

export interface WorkerParseRequest {
  id: number;
  buffer: ArrayBuffer;
  metaCoords: string[];
}

export interface ParsedSheetPayload {
  rowCount: number;
  rawData: any[][];
  metaCells: Record<string, string>;
}

export interface WorkerParseResponse {
  id: number;
  sheetNames: string[];
  sheets: Record<string, ParsedSheetPayload>;
  docCreatedMs?: number;
  error?: string;
}

function extractDocCreatedMs(workbook: XLSX.WorkBook): number | undefined {
  const createdRaw = workbook?.Props?.CreatedDate;
  if (createdRaw instanceof Date && !isNaN(createdRaw.getTime())) {
    return createdRaw.getTime();
  }
  if (typeof createdRaw === "string" || typeof createdRaw === "number") {
    const p = new Date(createdRaw).getTime();
    if (!isNaN(p)) return p;
  }
  const modifiedRaw = workbook?.Props?.ModifiedDate;
  if (modifiedRaw instanceof Date && !isNaN(modifiedRaw.getTime())) {
    return modifiedRaw.getTime();
  }
  if (typeof modifiedRaw === "string" || typeof modifiedRaw === "number") {
    const p = new Date(modifiedRaw).getTime();
    if (!isNaN(p)) return p;
  }
  return undefined;
}

self.onmessage = (e: MessageEvent<WorkerParseRequest>) => {
  const { id, buffer, metaCoords } = e.data;
  try {
    const workbook = XLSX.read(buffer, {
      type: "array",
      cellFormula: false,
      cellHTML: false,
      cellStyles: false,
    });

    const docCreatedMs = extractDocCreatedMs(workbook);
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

    const resp: WorkerParseResponse = { id, sheetNames, sheets, docCreatedMs };
    (self as unknown as Worker).postMessage(resp);
  } catch (err: any) {
    const resp: WorkerParseResponse = {
      id,
      sheetNames: [],
      sheets: {},
      error: err?.message || String(err),
    };
    (self as unknown as Worker).postMessage(resp);
  }
};
