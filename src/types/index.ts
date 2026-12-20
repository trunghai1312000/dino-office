export type ModuleType = "docx" | "xlsx" | "pdf";

export type NavView = "home" | "docx" | "xlsx" | "pdf" | "templates" | "settings";

export interface FileMetadata {
  exists: boolean;
  path: string;
  name: string;
  extension: string;
  sizeBytes: number;
  modifiedAt: string | null;
}

export interface SaveFileResult {
  path: string;
  backupPath: string | null;
  bytesWritten: number;
  savedAt: string;
}

export interface RecentFile {
  id: number;
  path: string;
  name: string;
  fileType: ModuleType;
  sizeBytes: number;
  lastOpenedAt: string;
  pinned: boolean;
  exists: boolean;
}

export interface UpsertRecentFileInput {
  path: string;
  name: string;
  fileType: ModuleType;
  sizeBytes: number;
}

export interface AppSettings {
  defaultSaveDir: string;
  autoSaveEnabled: boolean;
  autoSaveIntervalMinutes: number;
  createBackupBeforeOverwrite: boolean;
  compactSidebarByDefault: boolean;
}

export interface DocumentTemplate {
  id: string;
  title: string;
  description: string;
  moduleType: ModuleType;
  category: string;
  standardBadge: string;
  previewSnippet: string;
  isBuiltin: boolean;
}

export interface DocumentTab {
  id: string;
  title: string;
  moduleType: ModuleType;
  filePath: string | null;
  sizeBytes: number;
  isDirty: boolean;
  isExistingDiskFile: boolean;
  templateId?: string;
  templatePreview?: string;
  draftContent?: string;
  lastSavedAt: string | null;
  openedAt: string;
}

export type ToastVariant = "success" | "warning" | "danger" | "info";

export interface ToastMessage {
  id: string;
  variant: ToastVariant;
  title: string;
  description?: string;
}
