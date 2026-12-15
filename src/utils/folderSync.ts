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

const IGNORED_SCAN_DIRS = new Set([
  "node_modules",
  "__pycache__",
  "system volume information",
  "$recycle.bin",
  ".git",
  ".svn",
  ".vscode",
]);

export interface ReadFolderProgressInfo {
  phase: "listing" | "reading";
  scannedDirs: number;
  foundFiles: number;
  loadedFiles: number;
  skippedKnown: number;
}

export interface ReadFolderOptions {
  includeSubfolders?: boolean;
  skipRelativePaths?: Set<string>;
  onProgress?: (info: ReadFolderProgressInfo) => void;
}

export async function readExcelFilesFromDirectoryHandle(
  handle: DirectoryHandleLike,
  options: ReadFolderOptions = {}
): Promise<{ files: File[]; skippedKnown: number }> {
  const includeSubfolders = options.includeSubfolders !== false;
  const skipRelativePaths = options.skipRelativePaths;
  const onProgress = options.onProgress;

  const dirQueue: { dir: DirectoryHandleLike; prefix: string; isRoot: boolean }[] = [
    { dir: handle, prefix: handle.name || "", isRoot: true },
  ];
  let dirQueueHead = 0;
  const pendingFiles: { entry: FileHandleLike; relPath: string }[] = [];
  let fileQueueHead = 0;
  const collected: File[] = [];
  let scannedDirs = 0;
  let skippedKnown = 0;
  let loadedCount = 0;
  let activeDirWorkers = 0;
  let activeFileWorkers = 0;
  let dirWalkDone = false;
  let rootError: any = null;
  let lastReportAt = 0;

  const report = (phase: "listing" | "reading", loadedFiles: number, force = false) => {
    if (!onProgress) return;
    const now = typeof performance !== "undefined" ? performance.now() : Date.now();
    if (!force && now - lastReportAt < 180) return;
    lastReportAt = now;
    onProgress({
      phase,
      scannedDirs,
      foundFiles: pendingFiles.length,
      loadedFiles,
      skippedKnown,
    });
  };

  // Pipeline Phase 1 (directory traversal, 16 concurrent) + Phase 2 (getFile(), 24 concurrent)
  // so matched Excel/CSV files start reading immediately without waiting for the entire tree scan.
  const DIR_CONCURRENCY = 16;
  const FILE_CONCURRENCY = 24;

  await new Promise<void>((resolve) => {
    const maybeResolve = () => {
      if (dirWalkDone && activeFileWorkers === 0 && fileQueueHead >= pendingFiles.length) {
        resolve();
      }
    };

    const pumpFiles = () => {
      while (activeFileWorkers < FILE_CONCURRENCY && fileQueueHead < pendingFiles.length) {
        const { entry, relPath } = pendingFiles[fileQueueHead++];
        activeFileWorkers++;
        (async () => {
          try {
            const file = await entry.getFile();
            try {
              Object.defineProperty(file, "_folderRelativePath", {
                value: relPath,
                configurable: true,
              });
            } catch {
              // ignore
            }
            collected.push(file);
          } catch (e) {
            console.warn(`Failed reading file ${entry.name} from folder:`, e);
          } finally {
            loadedCount++;
            activeFileWorkers--;
            report(dirWalkDone ? "reading" : "listing", loadedCount);
            if (fileQueueHead < pendingFiles.length) {
              pumpFiles();
            }
            maybeResolve();
          }
        })();
      }
      maybeResolve();
    };

    const finishDirWalkIfDone = () => {
      if (!dirWalkDone && activeDirWorkers === 0 && dirQueueHead >= dirQueue.length) {
        dirWalkDone = true;
        if (pendingFiles.length > 0 && loadedCount < pendingFiles.length) {
          report("reading", loadedCount, true);
        }
        pumpFiles();
        maybeResolve();
      }
    };

    const pumpDirs = () => {
      while (activeDirWorkers < DIR_CONCURRENCY && dirQueueHead < dirQueue.length) {
        const task = dirQueue[dirQueueHead++];
        activeDirWorkers++;
        (async () => {
          try {
            scannedDirs++;
            for await (const entry of task.dir.values()) {
              const name = entry.name;
              if (entry.kind === "file") {
                // Strictly only read Excel (.xlsx/.xls) and CSV (.csv); skip all other file types
                if (isExcelOrCsvFilename(name)) {
                  const relPath = task.prefix ? `${task.prefix}/${name}` : name;
                  if (skipRelativePaths && skipRelativePaths.has(relPath)) {
                    skippedKnown++;
                  } else {
                    pendingFiles.push({ entry, relPath });
                    if (activeFileWorkers < FILE_CONCURRENCY) {
                      pumpFiles();
                    }
                  }
                }
              } else if (entry.kind === "directory" && includeSubfolders) {
                if (
                  !name.startsWith(".") &&
                  !name.startsWith("$") &&
                  !IGNORED_SCAN_DIRS.has(name.toLowerCase())
                ) {
                  dirQueue.push({
                    dir: entry,
                    prefix: task.prefix ? `${task.prefix}/${name}` : name,
                    isRoot: false,
                  });
                  if (activeDirWorkers < DIR_CONCURRENCY) {
                    pumpDirs();
                  }
                }
              }
            }
            report("listing", loadedCount);
          } catch (e) {
            if (task.isRoot) {
              rootError = e;
            } else {
              console.warn(`Failed reading subfolder ${task.prefix}:`, e);
            }
          } finally {
            activeDirWorkers--;
            if (dirQueueHead < dirQueue.length) {
              pumpDirs();
            }
            finishDirWalkIfDone();
          }
        })();
      }
      finishDirWalkIfDone();
    };

    pumpDirs();
  });

  if (rootError) {
    throw rootError;
  }

  collected.sort((a, b) => a.lastModified - b.lastModified || a.name.localeCompare(b.name));
  return { files: collected, skippedKnown };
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

