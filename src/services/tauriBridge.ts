import { invoke } from "@tauri-apps/api/core";
import { listen } from "@tauri-apps/api/event";
import {
  getBrowserFileBytes,
  setBrowserFileBytes,
} from "@/services/documentBufferStore";
import type {
  AppSettings,
  DocumentTemplate,
  FileMetadata,
  ModuleType,
  RecentFile,
  SaveFileResult,
  UpsertRecentFileInput,
} from "@/types";

const DEFAULT_APP_SETTINGS: AppSettings = {
  defaultSaveDir: "",
  autoSaveEnabled: true,
  autoSaveIntervalMinutes: 3,
  createBackupBeforeOverwrite: true,
  compactSidebarByDefault: false,
};

const LS_RECENT_KEY = "vn_office_recent_files_v1";
const LS_SETTINGS_KEY = "vn_office_settings_v1";
const LS_DRAFTS_PREFIX = "vn_office_draft_v1_";

export function isTauriRuntime(): boolean {
  return typeof window !== "undefined" && "__TAURI_INTERNALS__" in window;
}

function readLsJson<T>(key: string, fallback: T): T {
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return fallback;
    return JSON.parse(raw) as T;
  } catch {
    return fallback;
  }
}

function writeLsJson<T>(key: string, value: T): void {
  try {
    window.localStorage.setItem(key, JSON.stringify(value));
  } catch {
    // Ignore storage quota errors in browser preview
  }
}

function sortRecent(items: RecentFile[]): RecentFile[] {
  return [...items].sort((a, b) => {
    if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
    return b.lastOpenedAt.localeCompare(a.lastOpenedAt);
  });
}

export async function dbGetRecentFiles(): Promise<RecentFile[]> {
  if (isTauriRuntime()) {
    return invoke<RecentFile[]>("db_get_recent_files");
  }
  return sortRecent(readLsJson<RecentFile[]>(LS_RECENT_KEY, []));
}

export async function dbUpsertRecentFile(
  input: UpsertRecentFileInput
): Promise<RecentFile[]> {
  if (isTauriRuntime()) {
    return invoke<RecentFile[]>("db_upsert_recent_file", { input });
  }
  const current = readLsJson<RecentFile[]>(LS_RECENT_KEY, []);
  const now = new Date().toISOString();
  const idx = current.findIndex((item) => item.path === input.path);
  if (idx >= 0) {
    current[idx] = {
      ...current[idx],
      name: input.name,
      fileType: input.fileType,
      sizeBytes: input.sizeBytes,
      lastOpenedAt: now,
      exists: true,
    };
  } else {
    current.push({
      id: Date.now(),
      path: input.path,
      name: input.name,
      fileType: input.fileType,
      sizeBytes: input.sizeBytes,
      lastOpenedAt: now,
      pinned: false,
      exists: true,
    });
  }
  const sorted = sortRecent(current).slice(0, 100);
  writeLsJson(LS_RECENT_KEY, sorted);
  return sorted;
}

export async function dbRemoveRecentFile(path: string): Promise<RecentFile[]> {
  if (isTauriRuntime()) {
    return invoke<RecentFile[]>("db_remove_recent_file", { path });
  }
  const next = readLsJson<RecentFile[]>(LS_RECENT_KEY, []).filter(
    (item) => item.path !== path
  );
  writeLsJson(LS_RECENT_KEY, next);
  return sortRecent(next);
}

export async function dbTogglePinRecentFile(
  path: string
): Promise<RecentFile[]> {
  if (isTauriRuntime()) {
    return invoke<RecentFile[]>("db_toggle_pin_recent_file", { path });
  }
  const next = readLsJson<RecentFile[]>(LS_RECENT_KEY, []).map((item) =>
    item.path === path ? { ...item, pinned: !item.pinned } : item
  );
  const sorted = sortRecent(next);
  writeLsJson(LS_RECENT_KEY, sorted);
  return sorted;
}

export async function dbClearRecentFiles(): Promise<void> {
  if (isTauriRuntime()) {
    return invoke<void>("db_clear_recent_files");
  }
  writeLsJson(LS_RECENT_KEY, []);
}

export async function dbGetSettings(): Promise<AppSettings> {
  if (isTauriRuntime()) {
    return invoke<AppSettings>("db_get_settings");
  }
  return {
    ...DEFAULT_APP_SETTINGS,
    ...readLsJson<Partial<AppSettings>>(LS_SETTINGS_KEY, {}),
  };
}

export async function dbSaveSettings(
  settings: AppSettings
): Promise<AppSettings> {
  if (isTauriRuntime()) {
    return invoke<AppSettings>("db_save_settings", { settings });
  }
  writeLsJson(LS_SETTINGS_KEY, settings);
  return settings;
}

export async function dbListTemplates(): Promise<DocumentTemplate[]> {
  if (isTauriRuntime()) {
    return invoke<DocumentTemplate[]>("db_list_templates");
  }
  return [];
}

export async function checkFileExists(path: string): Promise<FileMetadata> {
  if (isTauriRuntime()) {
    return invoke<FileMetadata>("check_file_exists", { path });
  }
  const parts = path.split(/[\\/]/);
  const name = parts[parts.length - 1] ?? path;
  const dotIdx = name.lastIndexOf(".");
  const extension = dotIdx >= 0 ? name.slice(dotIdx + 1).toLowerCase() : "";
  const cached = getBrowserFileBytes(path);
  return {
    exists: true,
    path,
    name,
    extension,
    sizeBytes: cached ? cached.byteLength : 0,
    modifiedAt: new Date().toISOString(),
  };
}

export async function readFileBytes(path: string): Promise<Uint8Array> {
  if (isTauriRuntime()) {
    const buffer = await invoke<ArrayBuffer>("read_file_bytes", { path });
    return new Uint8Array(buffer);
  }
  const cached = getBrowserFileBytes(path);
  if (!cached) {
    throw new Error(
      "Không tìm thấy dữ liệu tệp trong bộ nhớ trình duyệt. Vui lòng chọn lại tệp từ máy tính."
    );
  }
  return cached;
}

export async function writeFileSafe(
  path: string,
  bytes: Uint8Array,
  createBackup: boolean
): Promise<SaveFileResult> {
  if (isTauriRuntime()) {
    return invoke<SaveFileResult>("write_file_safe", bytes, {
      headers: {
        "x-path": encodeURIComponent(path),
        "x-backup": createBackup ? "1" : "0",
      },
    });
  }
  // Browser preview fallback: trigger download blob
  const blob = new Blob([new Uint8Array(bytes)]);
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const fileName = path.split(/[\\/]/).pop() || "tai-lieu";
  a.href = url;
  a.download = fileName;
  a.click();
  URL.revokeObjectURL(url);
  if (path.toLowerCase().endsWith(".docx")) setBrowserFileBytes(path, bytes);
  return {
    path,
    backupPath: null,
    bytesWritten: bytes.byteLength,
    savedAt: new Date().toISOString(),
  };
}

export async function saveAutosaveDraft(
  draftId: string,
  content: string
): Promise<string> {
  if (isTauriRuntime()) {
    return invoke<string>("save_autosave_draft", { draftId, content });
  }
  window.localStorage.setItem(LS_DRAFTS_PREFIX + draftId, content);
  return draftId;
}

export async function loadAutosaveDraft(
  draftId: string
): Promise<string | null> {
  if (isTauriRuntime()) {
    return invoke<string | null>("load_autosave_draft", { draftId });
  }
  return window.localStorage.getItem(LS_DRAFTS_PREFIX + draftId);
}

export async function clearAutosaveDraft(draftId: string): Promise<void> {
  if (isTauriRuntime()) {
    return invoke<void>("clear_autosave_draft", { draftId });
  }
  window.localStorage.removeItem(LS_DRAFTS_PREFIX + draftId);
}

export async function getDefaultDocumentsDir(): Promise<string> {
  if (isTauriRuntime()) {
    return invoke<string>("get_default_documents_dir");
  }
  return "";
}

// Subscribe before draining so files dropped during startup are not missed.
// Ignore event payloads. Only Rust can populate this queue.
export async function listenForNativeFiles(open: (path: string) => Promise<void>) {
  if (!isTauriRuntime()) return () => {};
  const drain = async () => {
    const paths = await invoke<string[]>("take_pending_files");
    for (const path of paths) await open(path);
  };
  const unlisten = await listen("documents-ready", drain);
  await drain();
  return unlisten;
}

export async function openNativeFileDialog(): Promise<string | null> {
  if (!isTauriRuntime()) {
    return new Promise((resolve) => {
      const input = document.createElement("input");
      input.type = "file";
      input.accept = ".docx,.xlsx,.xls,.ods,.pdf";
      input.onchange = async () => {
        const file = input.files?.[0];
        if (!file) {
          resolve(null);
          return;
        }
        try {
          const buf = await file.arrayBuffer();
          setBrowserFileBytes(file.name, new Uint8Array(buf));
          resolve(file.name);
        } catch {
          resolve(null);
        }
      };
      input.oncancel = () => resolve(null);
      input.click();
    });
  }

  return invoke<string | null>("select_document");
}

export async function saveNativeFileDialog(
  defaultFileName: string,
  moduleType: ModuleType,
  defaultDir?: string
): Promise<string | null> {
  if (!isTauriRuntime()) {
    return defaultFileName;
  }

  return invoke<string | null>("select_save_path", {
    defaultFileName, moduleType, defaultDir,
  });
}

export interface SelectedImageFile {
  path: string;
  name: string;
  bytes: Uint8Array;
  mimeType: "image/png" | "image/jpeg";
}

export async function openNativeMultiPdfDialog(): Promise<
  Array<{ path: string; name: string }>
> {
  if (!isTauriRuntime()) {
    return new Promise((resolve) => {
      const input = document.createElement("input");
      input.type = "file";
      input.multiple = true;
      input.accept = ".pdf,application/pdf";
      input.onchange = async () => {
        const files = Array.from(input.files ?? []);
        const results: Array<{ path: string; name: string }> = [];
        for (const file of files) {
          try {
            const buf = await file.arrayBuffer();
            setBrowserFileBytes(file.name, new Uint8Array(buf));
            results.push({ path: file.name, name: file.name });
          } catch {
            // Skip unreadable file in browser preview
          }
        }
        resolve(results);
      };
      input.oncancel = () => resolve([]);
      input.click();
    });
  }

  const list = await invoke<string[]>("select_pdfs");
  return list.map((filePath) => {
    const parts = filePath.split(/[\\/]/);
    return {
      path: filePath,
      name: parts[parts.length - 1] || filePath,
    };
  });
}

export async function openNativeImageDialog(): Promise<SelectedImageFile | null> {
  // A user-picked File supplies signature bytes without granting disk access to images.
  return new Promise((resolve) => {
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/png,image/jpeg";
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) {
        resolve(null);
        return;
      }
      try {
        const buf = await file.arrayBuffer();
        const mimeType: "image/png" | "image/jpeg" =
          file.type === "image/jpeg" ||
          file.name.toLowerCase().endsWith(".jpg") ||
          file.name.toLowerCase().endsWith(".jpeg")
            ? "image/jpeg"
            : "image/png";
        resolve({
          path: file.name,
          name: file.name,
          bytes: new Uint8Array(buf),
          mimeType,
        });
      } catch {
        resolve(null);
      }
    };
    input.oncancel = () => resolve(null);
    input.click();
  });
}

export async function openNativeFolderDialog(
  defaultPath?: string
): Promise<string | null> {
  if (!isTauriRuntime()) {
    return null;
  }

  return invoke<string | null>("select_folder", { defaultPath });
}

export async function revealFileInFolder(path: string): Promise<void> {
  if (!isTauriRuntime()) {
    throw new Error(
      "Tính năng mở thư mục chứa tệp chỉ hoạt động trên ứng dụng Desktop (Tauri)."
    );
  }
  await invoke<void>("reveal_selected_file", { path });
}

/**
 * Invokes the embedded GenOffice Rust xlsx-engine (calamine + ironcalc) via Tauri IPC.
 * Returns null in browser preview mode so the frontend falls back cleanly to SheetJS.
 */
export async function xlsxEngineCall(
  request: Record<string, unknown>
): Promise<Record<string, unknown> | null> {
  if (!isTauriRuntime()) {
    return null;
  }
  const raw = await invoke<string>("xlsx_engine_call", {
    requestJson: JSON.stringify(request),
  });
  return JSON.parse(raw) as Record<string, unknown>;
}
