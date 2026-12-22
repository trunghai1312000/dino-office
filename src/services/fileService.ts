import {
  checkFileExists,
  openNativeFileDialog,
  openNativeFolderDialog,
  openNativeImageDialog,
  openNativeMultiPdfDialog,
  readFileBytes,
  saveNativeFileDialog,
  writeFileSafe,
  type SelectedImageFile,
} from "@/services/tauriBridge";
import type {
  AppSettings,
  DocumentTab,
  FileMetadata,
  ModuleType,
  SaveFileResult,
} from "@/types";

export function getModuleTypeFromPath(path: string): ModuleType | null {
  const lower = path.toLowerCase();
  if (lower.endsWith(".docx")) return "docx";
  if (
    lower.endsWith(".xlsx") ||
    lower.endsWith(".xls") ||
    lower.endsWith(".ods")
  ) {
    return "xlsx";
  }
  if (lower.endsWith(".pdf")) return "pdf";
  return null;
}

export function getFileNameFromPath(path: string): string {
  const parts = path.split(/[\\/]/);
  return parts[parts.length - 1] || path;
}

export function getDirectoryFromPath(path: string): string {
  const normalized = path.replace(/\\/g, "/");
  const idx = normalized.lastIndexOf("/");
  if (idx <= 0) return path;
  return path.slice(0, idx);
}

export function formatFileSize(bytes: number): string {
  if (!bytes || bytes <= 0) return "—";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

export function formatRelativeTimeVi(isoDate: string): string {
  const date = new Date(isoDate);
  if (Number.isNaN(date.getTime())) return "Không rõ";

  const diffMs = Date.now() - date.getTime();
  const diffMin = Math.floor(diffMs / 60000);
  if (diffMin < 1) return "Vừa xong";
  if (diffMin < 60) return `${diffMin} phút trước`;

  const diffHours = Math.floor(diffMin / 60);
  if (diffHours < 24) return `${diffHours} giờ trước`;

  const diffDays = Math.floor(diffHours / 24);
  if (diffDays === 1) return "Hôm qua";
  if (diffDays < 7) return `${diffDays} ngày trước`;

  return date.toLocaleDateString("vi-VN", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
  });
}

export interface OpenedFilePayload {
  metadata: FileMetadata;
  moduleType: ModuleType;
}

export async function openFileFromDisk(nativePath?: string): Promise<OpenedFilePayload | null> {
  const selectedPath = nativePath ?? await openNativeFileDialog();
  if (!selectedPath) return null;

  const moduleType = getModuleTypeFromPath(selectedPath);
  if (!moduleType) {
    throw new Error(
      "Định dạng tệp chưa được hỗ trợ. Vui lòng chọn tệp .docx, .xlsx hoặc .pdf."
    );
  }

  const metadata = await checkFileExists(selectedPath);
  if (!metadata.exists) {
    throw new Error("Tệp không tồn tại hoặc không thể truy cập.");
  }

  return { metadata, moduleType };
}

export async function verifyFileExists(path: string): Promise<FileMetadata> {
  return checkFileExists(path);
}

export async function saveBytesWithDialogOrPath(
  tab: DocumentTab,
  bytes: Uint8Array,
  settings: AppSettings,
  forceSaveAs = false
): Promise<SaveFileResult | null> {
  let targetPath = forceSaveAs ? null : tab.filePath;
  if (!targetPath) {
    targetPath = await saveNativeFileDialog(
      tab.title,
      tab.moduleType,
      settings.defaultSaveDir || undefined
    );
  }
  if (!targetPath) return null;

  return writeFileSafe(
    targetPath,
    bytes,
    settings.createBackupBeforeOverwrite
  );
}

export async function pickFolderFromDisk(
  defaultPath?: string
): Promise<string | null> {
  return openNativeFolderDialog(defaultPath);
}

export async function readBytesFromDisk(path: string): Promise<Uint8Array> {
  return readFileBytes(path);
}

export async function pickMultiplePdfs(): Promise<
  Array<{ path: string; name: string }>
> {
  return openNativeMultiPdfDialog();
}

export async function pickSignatureImage(): Promise<SelectedImageFile | null> {
  return openNativeImageDialog();
}

export async function saveBytesToNewPath(
  defaultFileName: string,
  moduleType: ModuleType,
  bytes: Uint8Array,
  settings: AppSettings
): Promise<SaveFileResult | null> {
  const targetPath = await saveNativeFileDialog(
    defaultFileName,
    moduleType,
    settings.defaultSaveDir || undefined
  );
  if (!targetPath) return null;
  return writeFileSafe(targetPath, bytes, settings.createBackupBeforeOverwrite);
}

export function buildErrorMessage(error: unknown, fallback: string): string {
  if (typeof error === "string" && error.trim()) return error;
  if (error instanceof Error && error.message.trim()) return error.message;
  return fallback;
}
