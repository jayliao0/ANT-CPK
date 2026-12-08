/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface DirectoryHandleLike {
  kind: "directory";
  name: string;
  values(): AsyncIterableIterator<DirectoryHandleLike | FileHandleLike>;
  queryPermission?: (descriptor?: { mode?: "read" | "readwrite" }) => Promise<PermissionState>;
  requestPermission?: (descriptor?: { mode?: "read" | "readwrite" }) => Promise<PermissionState>;
}

export interface FileHandleLike {
  kind: "file";
  name: string;
  getFile(): Promise<File>;
}

export interface AutoFolderConfig {
  enabled: boolean;
  folderPath: string;
  includeSubfolders?: boolean;
  skipDuplicates?: boolean;
  autoPollSeconds?: number;
}

export const defaultAutoFolderConfig: AutoFolderConfig = {
  enabled: false,
  folderPath: "",
  includeSubfolders: true,
  skipDuplicates: true,
  autoPollSeconds: 0,
};

const DB_NAME = "rf_auto_folder_handles_db_v1";
const STORE_NAME = "handles";

export function isExcelOrCsvFilename(name: string): boolean {
  if (!name) return false;
  const trimmed = name.trim();
  if (trimmed.startsWith("~$") || trimmed.startsWith(".")) return false;
  return /\.(xlsx|xls|csv)$/i.test(trimmed);
}

export function getFileFingerprint(file: File): string {
  const rel = (file as any)._folderRelativePath || (file as any).webkitRelativePath || file.name;
  return `${rel}::${file.size}::${file.lastModified}`;
}

function openHandlesDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === "undefined") {
      reject(new Error("IndexedDB not supported"));
      return;
    }
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error("Failed to open IndexedDB"));
  });
}

// Synchronous in-memory cache of persisted DirectoryHandles so click handlers never lose Chromium user activation waiting on IndexedDB
const inMemoryHandles = new Map<"lte" | "wifi", DirectoryHandleLike>();
let handlesPreloaded = false;

export function getCachedDirectoryHandleSync(
  modeKey: "lte" | "wifi"
): DirectoryHandleLike | null {
  return inMemoryHandles.get(modeKey) || null;
}

export function isDirectoryHandlesPreloaded(): boolean {
  return handlesPreloaded;
}

export async function preloadDirectoryHandles(): Promise<void> {
  try {
    await Promise.all([loadDirectoryHandle("lte"), loadDirectoryHandle("wifi")]);
  } finally {
    handlesPreloaded = true;
  }
}

export async function saveDirectoryHandle(
  modeKey: "lte" | "wifi",
  handle: DirectoryHandleLike
): Promise<void> {
  inMemoryHandles.set(modeKey, handle);
  try {
    const db = await openHandlesDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, "readwrite");
      tx.objectStore(STORE_NAME).put(handle, modeKey);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch (err) {
    console.warn("Could not persist DirectoryHandle to IndexedDB:", err);
  }
}

export async function loadDirectoryHandle(
  modeKey: "lte" | "wifi"
): Promise<DirectoryHandleLike | null> {
  const mem = inMemoryHandles.get(modeKey);
  if (mem) return mem;
  try {
    const db = await openHandlesDb();
    const res = await new Promise<DirectoryHandleLike | null>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, "readonly");
      const req = tx.objectStore(STORE_NAME).get(modeKey);
      req.onsuccess = () => resolve((req.result as DirectoryHandleLike) || null);
      req.onerror = () => reject(req.error);
    });
    db.close();
    if (res) {
      inMemoryHandles.set(modeKey, res);
    }
    return res;
  } catch {
    return null;
  }
}

export async function clearDirectoryHandle(modeKey: "lte" | "wifi"): Promise<void> {
  inMemoryHandles.delete(modeKey);
  try {
    const db = await openHandlesDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, "readwrite");
      tx.objectStore(STORE_NAME).delete(modeKey);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // ignore
  }
}

// In-memory fallback cache for environments where showDirectoryPicker is restricted (e.g. iframe)
const fallbackFolderCache = new Map<
  "lte" | "wifi",
  { folderName: string; files: File[]; updatedAt: number }
>();

export function setCachedFolderFiles(
  modeKey: "lte" | "wifi",
  folderName: string,
  files: File[]
) {
  const excelFiles = files.filter((f) => isExcelOrCsvFilename(f.name));
  fallbackFolderCache.set(modeKey, {
    folderName,
    files: excelFiles,
    updatedAt: Date.now(),
  });
}

export function getCachedFolderFiles(
  modeKey: "lte" | "wifi",
  includeSubfolders = false
): { folderName: string; files: File[]; updatedAt: number } | null {
  const entry = fallbackFolderCache.get(modeKey);
  if (!entry) return null;
  if (includeSubfolders) return entry;
  const filtered = entry.files.filter((f) => {
    const rel = (f as any).webkitRelativePath as string | undefined;
    if (!rel) return true;
    // Top-level files in webkitdirectory have format "FolderName/file.xlsx" (2 segments)
    const parts = rel.split("/").filter(Boolean);
    return parts.length <= 2;
  });
  return {
    folderName: entry.folderName,
    files: filtered,
    updatedAt: entry.updatedAt,
  };
}

export function clearCachedFolderFiles(modeKey: "lte" | "wifi") {
  fallbackFolderCache.delete(modeKey);
}

export async function verifyDirectoryReadPermission(
  handle: DirectoryHandleLike,
  requestIfNeeded = true
): Promise<boolean> {
  try {
    if (typeof handle.queryPermission === "function") {
      const state = await handle.queryPermission({ mode: "read" });
      if (state === "granted") return true;
      if (state === "prompt" && requestIfNeeded && typeof handle.requestPermission === "function") {
        const reqState = await handle.requestPermission({ mode: "read" });
        return reqState === "granted";
      }
      return false;
    }
    return true;
  } catch {
    return false;
  }
}

export async function readExcelFilesFromDirectoryHandle(
  handle: DirectoryHandleLike,
  includeSubfolders = true,
  onProgress?: (scannedDirs: number, foundFiles: number) => void
): Promise<File[]> {
  const collected: File[] = [];
  let scannedDirs = 0;

  async function walk(dir: DirectoryHandleLike, prefix: string) {
    scannedDirs += 1;
    const fileEntries: FileHandleLike[] = [];
    const subDirs: DirectoryHandleLike[] = [];

    for await (const entry of dir.values()) {
      if (entry.kind === "file") {
        if (isExcelOrCsvFilename(entry.name)) {
          fileEntries.push(entry);
        }
      } else if (entry.kind === "directory" && includeSubfolders) {
        if (!entry.name.startsWith(".")) {
          subDirs.push(entry);
        }
      }
    }

    // Read file handles in parallel batches of 12 for fast scanning on local & network folders
    const BATCH_SIZE = 12;
    for (let i = 0; i < fileEntries.length; i += BATCH_SIZE) {
      const batch = fileEntries.slice(i, i + BATCH_SIZE);
      const files = await Promise.all(
        batch.map(async (entry) => {
          try {
            const file = await entry.getFile();
            if (prefix && !(file as any)._folderRelativePath) {
              try {
                Object.defineProperty(file, "_folderRelativePath", {
                  value: `${prefix}/${entry.name}`,
                  configurable: true,
                });
              } catch {
                // ignore
              }
            }
            return file;
          } catch (e) {
            console.warn(`Failed reading file ${entry.name} from folder:`, e);
            return null;
          }
        })
      );
      for (const f of files) {
        if (f) collected.push(f);
      }
      onProgress?.(scannedDirs, collected.length);
    }

    onProgress?.(scannedDirs, collected.length);

    for (const sub of subDirs) {
      try {
        await walk(sub, prefix ? `${prefix}/${sub.name}` : sub.name);
      } catch (e) {
        console.warn(`Failed reading subfolder ${sub.name}:`, e);
      }
    }
  }

  await walk(handle, handle.name || "");

  collected.sort((a, b) => a.lastModified - b.lastModified || a.name.localeCompare(b.name));
  return collected;
}

export type PickDirectoryResult =
  | { status: "handle"; folderName: string; handle: DirectoryHandleLike }
  | { status: "cancelled" }
  | { status: "use_fallback"; reason: string };

export async function tryPickDirectoryHandle(
  modeKey: "lte" | "wifi"
): Promise<PickDirectoryResult> {
  const pickerFn = (window as any).showDirectoryPicker as
    | ((opts?: { mode?: "read" | "readwrite" }) => Promise<DirectoryHandleLike>)
    | undefined;

  if (typeof pickerFn !== "function") {
    return { status: "use_fallback", reason: "unsupported" };
  }

  try {
    const handle = await pickerFn({ mode: "read" });
    await saveDirectoryHandle(modeKey, handle);
    clearCachedFolderFiles(modeKey);
    return {
      status: "handle",
      folderName: handle.name || "已選取資料夾",
      handle,
    };
  } catch (err: any) {
    if (err?.name === "AbortError") {
      return { status: "cancelled" };
    }
    // Cross-origin iframe or security block -> use webkitdirectory fallback
    return {
      status: "use_fallback",
      reason: err?.message || err?.name || "security_error",
    };
  }
}

interface WebkitEntryLike {
  isFile: boolean;
  isDirectory: boolean;
  name: string;
  fullPath?: string;
  file?: (cb: (file: File) => void, errCb?: (err: any) => void) => void;
  createReader?: () => {
    readEntries: (
      cb: (entries: WebkitEntryLike[]) => void,
      errCb?: (err: any) => void
    ) => void;
  };
}

async function readAllDirectoryEntries(entry: WebkitEntryLike): Promise<WebkitEntryLike[]> {
  if (!entry.createReader) return [];
  const reader = entry.createReader();
  const all: WebkitEntryLike[] = [];
  while (true) {
    const batch = await new Promise<WebkitEntryLike[]>((resolve) => {
      try {
        reader.readEntries(
          (entries) => resolve(entries || []),
          () => resolve([])
        );
      } catch {
        resolve([]);
      }
    });
    if (!batch || batch.length === 0) break;
    all.push(...batch);
  }
  return all;
}

export async function extractExcelFilesFromDataTransfer(
  dataTransfer: DataTransfer
): Promise<{ files: File[]; folderNames: string[]; totalScanned: number }> {
  const collected: File[] = [];
  const folderNames: string[] = [];
  let totalScanned = 0;

  const items = Array.from(dataTransfer.items || []);
  const entries: WebkitEntryLike[] = [];

  for (const item of items) {
    const getEntry = (item as any).webkitGetAsEntry as (() => WebkitEntryLike | null) | undefined;
    if (typeof getEntry === "function") {
      const entry = getEntry.call(item);
      if (entry) {
        entries.push(entry);
        if (entry.isDirectory && entry.name) {
          folderNames.push(entry.name);
        }
      }
    }
  }

  async function walkEntry(entry: WebkitEntryLike, pathPrefix: string) {
    if (entry.isFile && entry.file) {
      totalScanned += 1;
      if (!isExcelOrCsvFilename(entry.name)) return;
      const file = await new Promise<File | null>((resolve) => {
        try {
          entry.file!(
            (f) => resolve(f),
            () => resolve(null)
          );
        } catch {
          resolve(null);
        }
      });
      if (file) {
        const relPath = pathPrefix ? `${pathPrefix}/${entry.name}` : entry.name;
        try {
          Object.defineProperty(file, "_folderRelativePath", {
            value: relPath,
            configurable: true,
          });
        } catch {
          // ignore
        }
        collected.push(file);
      }
    } else if (entry.isDirectory) {
      const children = await readAllDirectoryEntries(entry);
      const nextPrefix = pathPrefix ? `${pathPrefix}/${entry.name}` : entry.name;
      for (const child of children) {
        await walkEntry(child, nextPrefix);
      }
    }
  }

  if (entries.length > 0) {
    for (const entry of entries) {
      await walkEntry(entry, "");
    }
  } else {
    const directFiles = Array.from(dataTransfer.files || []);
    totalScanned = directFiles.length;
    for (const f of directFiles) {
      if (isExcelOrCsvFilename(f.name)) {
        collected.push(f);
      }
    }
  }

  collected.sort((a, b) => {
    const pa = (a as any)._folderRelativePath || (a as any).webkitRelativePath || a.name;
    const pb = (b as any)._folderRelativePath || (b as any).webkitRelativePath || b.name;
    return pa.localeCompare(pb, undefined, { numeric: true });
  });

  return { files: collected, folderNames, totalScanned };
}

