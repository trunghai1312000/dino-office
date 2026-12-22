import { create } from "zustand";
import {
  addUserTemplate,
  deleteUserTemplate as removeUserTemplate,
  loadUserTemplates,
  renameUserTemplate as updateUserTemplate,
  toDocumentTemplate,
} from "@/services/userTemplatesStore";
import {
  deleteTabBuffer,
  getTabBuffer,
  serializeTab,
  setTabBuffer,
} from "@/services/documentBufferStore";
import {
  buildErrorMessage,
  getFileNameFromPath,
  openFileFromDisk,
  saveBytesWithDialogOrPath,
  verifyFileExists,
} from "@/services/fileService";
import {
  clearAutosaveDraft,
  dbClearRecentFiles,
  dbGetRecentFiles,
  dbGetSettings,
  dbRemoveRecentFile,
  dbSaveSettings,
  dbTogglePinRecentFile,
  dbUpsertRecentFile,
  getDefaultDocumentsDir,
} from "@/services/tauriBridge";
import type {
  AppSettings,
  DocumentTab,
  DocumentTemplate,
  DocxTabSummary,
  ModuleType,
  NavView,
  RecentFile,
  ReportsOverviewState,
  ToastMessage,
  ToastVariant,
} from "@/types";

const DEFAULT_APP_SETTINGS: AppSettings = {
  defaultSaveDir: "",
  autoSaveEnabled: true,
  autoSaveIntervalMinutes: 3,
  createBackupBeforeOverwrite: true,
  compactSidebarByDefault: false,
};

export type AppTheme = "light" | "dark";
const THEME_STORAGE_KEY = "vn_office_theme_v1";

export type ReportsTabId = "calendar" | "rules" | "timeline" | "stats";
const REMINDER_SNOOZE_KEY = "vn_office_reminder_snooze_v1";

function readReminderSnooze(): string | null {
  if (typeof window === "undefined") return null;
  try {
    return window.localStorage.getItem(REMINDER_SNOOZE_KEY);
  } catch {
    return null;
  }
}

function writeReminderSnooze(isoDate: string | null): void {
  if (typeof window === "undefined") return;
  try {
    if (isoDate) window.localStorage.setItem(REMINDER_SNOOZE_KEY, isoDate);
    else window.localStorage.removeItem(REMINDER_SNOOZE_KEY);
  } catch {
    // Ignore storage errors
  }
}

export type VisualTheme = "default" | "vn";
const VISUAL_THEME_STORAGE_KEY = "vn_office_visual_theme_v1";

export function readStoredTheme(): AppTheme {
  if (typeof window === "undefined") return "light";
  try {
    return window.localStorage.getItem(THEME_STORAGE_KEY) === "dark"
      ? "dark"
      : "light";
  } catch {
    return "light";
  }
}

export function applyThemeClass(theme: AppTheme): void {
  if (typeof document !== "undefined") {
    document.documentElement.classList.toggle("dark", theme === "dark");
  }
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(THEME_STORAGE_KEY, theme);
    } catch {
      // Ignore storage errors
    }
  }
}

export function readStoredVisualTheme(): VisualTheme {
  if (typeof window === "undefined") return "vn";
  try {
    return window.localStorage.getItem(VISUAL_THEME_STORAGE_KEY) === "default"
      ? "default"
      : "vn";
  } catch {
    return "vn";
  }
}

export function applyVisualTheme(visualTheme: VisualTheme): void {
  if (typeof document !== "undefined") {
    document.documentElement.dataset.visualTheme = visualTheme;
  }
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(VISUAL_THEME_STORAGE_KEY, visualTheme);
    } catch {
      // Ignore storage errors
    }
  }
}

interface AppState {
  activeView: NavView;
  sidebarCollapsed: boolean;
  openTabs: DocumentTab[];
  tabBufferVersions: Record<string, number>;
  docxTabSummaries: Record<string, DocxTabSummary>;
  activeTabId: string | null;
  recentFiles: RecentFile[];
  templates: DocumentTemplate[];
  settings: AppSettings;
  toasts: ToastMessage[];
  isInitialized: boolean;
  isLoadingRecent: boolean;
  isSaving: boolean;
  aiDrawerOpen: boolean;
  theme: AppTheme;
  visualTheme: VisualTheme;
  reportsOverview: ReportsOverviewState;
  reportsCreateRequested: boolean;
  reportsInitialTab: ReportsTabId | null;
  reminderBannerSnoozedUntil: string | null;

  initializeApp: () => Promise<void>;
  setActiveView: (view: NavView) => void;
  toggleSidebar: () => void;
  setSidebarCollapsed: (collapsed: boolean) => void;
  toggleAiDrawer: () => void;
  setAiDrawerOpen: (open: boolean) => void;
  setTheme: (theme: AppTheme) => void;
  toggleTheme: () => void;
  setVisualTheme: (visualTheme: VisualTheme) => void;
  setReportsOverview: (overview: ReportsOverviewState) => void;
  refreshReportsOverview: () => void;
  openReportsCreate: () => void;
  clearReportsCreateRequest: () => void;
  openReportsTab: (tab: ReportsTabId) => void;
  clearReportsInitialTab: () => void;
  snoozeReminderBannerOneDay: () => void;

  refreshRecentFiles: () => Promise<void>;
  openFromDisk: (nativePath?: string) => Promise<void>;
  openRecentFile: (recent: RecentFile) => Promise<void>;
  createNewDocument: (
    moduleType: ModuleType,
    template?: DocumentTemplate
  ) => void;
  setActiveTab: (tabId: string) => void;
  closeTab: (tabId: string) => void;
  markTabDirty: (tabId: string, isDirty: boolean) => void;
  setDocxTabSummary: (tabId: string, summary: DocxTabSummary) => void;
  updateTabDraftContent: (tabId: string, content: string) => void;
  updateTabBinaryBuffer: (
    tabId: string,
    bytes: Uint8Array,
    markDirty?: boolean
  ) => void;
  openBufferAsPdfTab: (
    bytes: Uint8Array,
    filePath: string,
    title: string
  ) => Promise<void>;
  openBufferAsDocxTab: (
    bytes: Uint8Array,
    filePath: string | null,
    title: string
  ) => Promise<void>;
  saveActiveTab: (forceSaveAs?: boolean) => Promise<void>;

  removeRecentFile: (path: string) => Promise<void>;
  togglePinRecentFile: (path: string) => Promise<void>;
  clearRecentFiles: () => Promise<void>;
  updateSettings: (partial: Partial<AppSettings>) => Promise<void>;

  saveUserTemplate: (input: {
    name: string;
    category?: string;
    description?: string;
    moduleType?: "docx" | "xlsx";
    htmlContent?: string;
    previewSnippet?: string;
  }) => DocumentTemplate;
  renameUserTemplate: (
    id: string,
    name: string,
    category?: string,
    description?: string
  ) => void;
  deleteUserTemplate: (id: string) => void;

  addToast: (variant: ToastVariant, title: string, description?: string) => void;
  dismissToast: (id: string) => void;
}

const DEFAULT_TITLES: Record<ModuleType, string> = {
  docx: "Tài liệu mới.docx",
  xlsx: "Bảng tính mới.xlsx",
  pdf: "Tài liệu PDF mới.pdf",
};

const MODULE_EXTENSION: Record<ModuleType, string> = {
  docx: ".docx",
  xlsx: ".xlsx",
  pdf: ".pdf",
};

function makeId(prefix: string): string {
  return `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
}

export const useAppStore = create<AppState>((set, get) => ({
  activeView: "home",
  sidebarCollapsed: false,
  openTabs: [],
  tabBufferVersions: {},
  docxTabSummaries: {},
  activeTabId: null,
  recentFiles: [],
  templates: [],
  settings: { ...DEFAULT_APP_SETTINGS },
  toasts: [],
  isInitialized: false,
  isLoadingRecent: false,
  isSaving: false,
  aiDrawerOpen: false,
  theme: readStoredTheme(),
  visualTheme: readStoredVisualTheme(),
  reportsOverview: {
    status: "ready",
    errorMessage: null,
    overdueCount: 0,
    dueSoonCount: 0,
    upcomingItems: [],
  },
  reportsCreateRequested: false,
  reportsInitialTab: null,
  reminderBannerSnoozedUntil: readReminderSnooze(),

  toggleAiDrawer: () => set((s) => ({ aiDrawerOpen: !s.aiDrawerOpen })),
  setAiDrawerOpen: (open) => set({ aiDrawerOpen: open }),
  setTheme: (theme) => {
    applyThemeClass(theme);
    set({ theme });
  },
  toggleTheme: () =>
    set((s) => {
      const next: AppTheme = s.theme === "dark" ? "light" : "dark";
      applyThemeClass(next);
      return { theme: next };
    }),
  setVisualTheme: (visualTheme) => {
    applyVisualTheme(visualTheme);
    set({ visualTheme });
  },
  setReportsOverview: (overview) => set({ reportsOverview: overview }),
  refreshReportsOverview: () =>
    set({
      reportsOverview: {
        status: "ready",
        errorMessage: null,
        overdueCount: 0,
        dueSoonCount: 0,
        upcomingItems: [],
      },
    }),
  openReportsCreate: () =>
    set({
      activeView: "reports",
      reportsCreateRequested: true,
    }),
  clearReportsCreateRequest: () => set({ reportsCreateRequested: false }),
  openReportsTab: (tab) =>
    set({
      activeView: "reports",
      reportsInitialTab: tab,
    }),
  clearReportsInitialTab: () => set({ reportsInitialTab: null }),
  snoozeReminderBannerOneDay: () => {
    const tomorrow = new Date();
    tomorrow.setDate(tomorrow.getDate() + 1);
    const iso = `${tomorrow.getFullYear()}-${String(tomorrow.getMonth() + 1).padStart(2, "0")}-${String(tomorrow.getDate()).padStart(2, "0")}`;
    writeReminderSnooze(iso);
    set({ reminderBannerSnoozedUntil: iso });
  },

  initializeApp: async () => {
    if (get().isInitialized) return;
    set({ isLoadingRecent: true });
    try {
      const [settings, recentFiles, defaultDocsDir] =
        await Promise.all([
          dbGetSettings(),
          dbGetRecentFiles(),
          getDefaultDocumentsDir().catch(() => ""),
        ]);

      const userTemplates = loadUserTemplates().map(toDocumentTemplate);

      const mergedSettings: AppSettings = {
        ...DEFAULT_APP_SETTINGS,
        ...settings,
        defaultSaveDir: settings.defaultSaveDir || defaultDocsDir,
      };

      set({
        settings: mergedSettings,
        recentFiles,
        templates: userTemplates,
        sidebarCollapsed: mergedSettings.compactSidebarByDefault,
        isInitialized: true,
        isLoadingRecent: false,
      });
    } catch (error) {
      set({ isInitialized: true, isLoadingRecent: false });
      get().addToast(
        "warning",
        "Không thể tải dữ liệu cục bộ",
        buildErrorMessage(
          error,
          "Ứng dụng sẽ chạy với cấu hình mặc định."
        )
      );
    }
  },

  setActiveView: (view) => {
    if (view === "docx" || view === "xlsx" || view === "pdf") {
      const { openTabs, activeTabId } = get();
      const currentTab = openTabs.find((t) => t.id === activeTabId);
      if (!currentTab || currentTab.moduleType !== view) {
        const match = openTabs.find((t) => t.moduleType === view);
        set({ activeView: view, activeTabId: match ? match.id : null });
        return;
      }
    }
    set({ activeView: view });
  },

  toggleSidebar: () =>
    set((state) => ({ sidebarCollapsed: !state.sidebarCollapsed })),

  setSidebarCollapsed: (collapsed) => set({ sidebarCollapsed: collapsed }),

  refreshRecentFiles: async () => {
    set({ isLoadingRecent: true });
    try {
      const recentFiles = await dbGetRecentFiles();
      set({ recentFiles, isLoadingRecent: false });
    } catch (error) {
      set({ isLoadingRecent: false });
      get().addToast(
        "danger",
        "Không thể làm mới danh sách tệp gần đây",
        buildErrorMessage(error, "Vui lòng thử lại.")
      );
    }
  },

  openFromDisk: async (nativePath) => {
    try {
      const opened = await openFileFromDisk(nativePath);
      if (!opened) return;

      const { metadata, moduleType } = opened;
      const existingTab = get().openTabs.find(
        (t) => t.filePath === metadata.path
      );

      if (existingTab) {
        set({
          activeTabId: existingTab.id,
          activeView: existingTab.moduleType,
        });
      } else {
        const newTab: DocumentTab = {
          id: makeId("tab"),
          title: metadata.name || getFileNameFromPath(metadata.path),
          moduleType,
          filePath: metadata.path,
          sizeBytes: metadata.sizeBytes,
          isDirty: false,
          isExistingDiskFile: true,
          lastSavedAt: metadata.modifiedAt,
          openedAt: new Date().toISOString(),
        };
        set((state) => ({
          openTabs: [...state.openTabs, newTab],
          activeTabId: newTab.id,
          activeView: moduleType,
        }));
      }

      const recentFiles = await dbUpsertRecentFile({
        path: metadata.path,
        name: metadata.name || getFileNameFromPath(metadata.path),
        fileType: moduleType,
        sizeBytes: metadata.sizeBytes,
      });
      set({ recentFiles });

      get().addToast(
        "success",
        "Đã mở tệp thành công",
        metadata.name || getFileNameFromPath(metadata.path)
      );
    } catch (error) {
      get().addToast(
        "danger",
        "Không thể mở tệp",
        buildErrorMessage(
          error,
          "Đã xảy ra lỗi khi đọc tệp từ máy tính."
        )
      );
    }
  },

  openRecentFile: async (recent) => {
    try {
      const metadata = await verifyFileExists(recent.path);
      if (!metadata.exists) {
        set((state) => ({
          recentFiles: state.recentFiles.map((item) =>
            item.path === recent.path ? { ...item, exists: false } : item
          ),
        }));
        get().addToast(
          "warning",
          "Tệp không còn tồn tại",
          `Không tìm thấy "${recent.name}" tại đường dẫn cũ. Tệp có thể đã bị xóa hoặc di chuyển.`
        );
        return;
      }

      const existingTab = get().openTabs.find(
        (t) => t.filePath === recent.path
      );
      if (existingTab) {
        set({
          activeTabId: existingTab.id,
          activeView: existingTab.moduleType,
        });
      } else {
        const newTab: DocumentTab = {
          id: makeId("tab"),
          title: metadata.name || recent.name,
          moduleType: recent.fileType,
          filePath: recent.path,
          sizeBytes: metadata.sizeBytes,
          isDirty: false,
          isExistingDiskFile: true,
          lastSavedAt: metadata.modifiedAt,
          openedAt: new Date().toISOString(),
        };
        set((state) => ({
          openTabs: [...state.openTabs, newTab],
          activeTabId: newTab.id,
          activeView: recent.fileType,
        }));
      }

      const recentFiles = await dbUpsertRecentFile({
        path: recent.path,
        name: metadata.name || recent.name,
        fileType: recent.fileType,
        sizeBytes: metadata.sizeBytes,
      });
      set({ recentFiles });
    } catch (error) {
      if (error === "Tệp này chưa được bạn chọn trong ứng dụng.") {
        // Entries predating trusted_paths require a fresh native selection.
        get().addToast("info", "Vui lòng chọn lại tệp", recent.name);
        await get().openFromDisk();
        return;
      }
      get().addToast(
        "danger",
        "Lỗi mở tệp gần đây",
        buildErrorMessage(error, "Không thể kiểm tra tệp trên ổ đĩa.")
      );
    }
  },

  createNewDocument: (moduleType, template) => {
    const ext = MODULE_EXTENSION[moduleType];
    const baseName = template
      ? `${template.title}${ext}`
      : DEFAULT_TITLES[moduleType];

    const newTab: DocumentTab = {
      id: makeId("tab"),
      title: baseName,
      moduleType,
      filePath: null,
      sizeBytes: 0,
      isDirty: false,
      isExistingDiskFile: false,
      templateId: template?.id,
      templatePreview: template?.previewSnippet,
      draftContent: template?.htmlContent ?? "",
      lastSavedAt: null,
      openedAt: new Date().toISOString(),
    };

    set((state) => ({
      openTabs: [...state.openTabs, newTab],
      activeTabId: newTab.id,
      activeView: moduleType,
    }));

    get().addToast(
      "info",
      template ? "Đã tạo tài liệu từ mẫu" : "Đã tạo tài liệu mới",
      baseName
    );
  },

  setActiveTab: (tabId) => {
    const tab = get().openTabs.find((t) => t.id === tabId);
    if (!tab) return;
    set({ activeTabId: tab.id, activeView: tab.moduleType });
  },

  closeTab: (tabId) => {
    const { openTabs, activeTabId, activeView } = get();
    const target = openTabs.find((t) => t.id === tabId);
    if (!target) return;

    const remaining = openTabs.filter((t) => t.id !== tabId);
    deleteTabBuffer(tabId);
    void clearAutosaveDraft(tabId).catch(() => undefined);

    set((state) => {
      const nextVersions = { ...state.tabBufferVersions };
      delete nextVersions[tabId];
      const nextDocxSummaries = { ...state.docxTabSummaries };
      delete nextDocxSummaries[tabId];
      return { tabBufferVersions: nextVersions, docxTabSummaries: nextDocxSummaries };
    });

    if (activeTabId !== tabId) {
      set({ openTabs: remaining });
      return;
    }

    const sameModule = remaining.filter((t) => t.moduleType === activeView);
    if (sameModule.length > 0) {
      set({
        openTabs: remaining,
        activeTabId: sameModule[sameModule.length - 1].id,
      });
    } else if (remaining.length > 0) {
      const next = remaining[remaining.length - 1];
      set({
        openTabs: remaining,
        activeTabId: next.id,
      });
    } else {
      set({
        openTabs: [],
        activeTabId: null,
      });
    }
  },

  markTabDirty: (tabId, isDirty) =>
    set((state) => ({
      openTabs: state.openTabs.map((tab) =>
        tab.id === tabId ? { ...tab, isDirty } : tab
      ),
    })),

  setDocxTabSummary: (tabId, summary) =>
    set((state) => ({
      docxTabSummaries: {
        ...state.docxTabSummaries,
        [tabId]: summary,
      },
    })),

  updateTabDraftContent: (tabId, content) =>
    set((state) => ({
      openTabs: state.openTabs.map((tab) =>
        tab.id === tabId ? { ...tab, draftContent: content, isDirty: true } : tab
      ),
    })),

  updateTabBinaryBuffer: (tabId, bytes, markDirty = true) => {
    setTabBuffer(tabId, bytes);
    set((state) => ({
      openTabs: state.openTabs.map((tab) =>
        tab.id === tabId
          ? {
              ...tab,
              sizeBytes: bytes.byteLength,
              isDirty: markDirty ? true : tab.isDirty,
            }
          : tab
      ),
      tabBufferVersions: {
        ...state.tabBufferVersions,
        [tabId]: (state.tabBufferVersions[tabId] ?? 0) + 1,
      },
    }));
  },

  openBufferAsPdfTab: async (bytes, filePath, title) => {
    const existingTab = get().openTabs.find(
      (t) => t.filePath === filePath && t.moduleType === "pdf"
    );

    if (existingTab) {
      setTabBuffer(existingTab.id, bytes);
      set((state) => ({
        activeTabId: existingTab.id,
        activeView: "pdf",
        openTabs: state.openTabs.map((tab) =>
          tab.id === existingTab.id
            ? {
                ...tab,
                title,
                sizeBytes: bytes.byteLength,
                isDirty: false,
                isExistingDiskFile: true,
                lastSavedAt: new Date().toISOString(),
              }
            : tab
        ),
        tabBufferVersions: {
          ...state.tabBufferVersions,
          [existingTab.id]: (state.tabBufferVersions[existingTab.id] ?? 0) + 1,
        },
      }));
    } else {
      const id = makeId("tab");
      setTabBuffer(id, bytes);
      const newTab: DocumentTab = {
        id,
        title,
        moduleType: "pdf",
        filePath,
        sizeBytes: bytes.byteLength,
        isDirty: false,
        isExistingDiskFile: true,
        lastSavedAt: new Date().toISOString(),
        openedAt: new Date().toISOString(),
      };
      set((state) => ({
        openTabs: [...state.openTabs, newTab],
        activeTabId: id,
        activeView: "pdf",
        tabBufferVersions: {
          ...state.tabBufferVersions,
          [id]: 1,
        },
      }));
    }

    try {
      const recentFiles = await dbUpsertRecentFile({
        path: filePath,
        name: title,
        fileType: "pdf",
        sizeBytes: bytes.byteLength,
      });
      set({ recentFiles });
    } catch {
      // Non-blocking history update
    }
  },

  openBufferAsDocxTab: async (bytes, filePath, title) => {
    const existingTab = filePath
      ? get().openTabs.find(
          (t) => t.filePath === filePath && t.moduleType === "docx"
        )
      : undefined;

    if (existingTab && !existingTab.isDirty) {
      setTabBuffer(existingTab.id, bytes);
      set((state) => ({
        activeTabId: existingTab.id,
        activeView: "docx",
        openTabs: state.openTabs.map((tab) =>
          tab.id === existingTab.id
            ? {
                ...tab,
                title,
                draftContent: undefined,
                sizeBytes: bytes.byteLength,
                isDirty: false,
                isExistingDiskFile: Boolean(filePath),
                lastSavedAt: new Date().toISOString(),
              }
            : tab
        ),
        tabBufferVersions: {
          ...state.tabBufferVersions,
          [existingTab.id]: (state.tabBufferVersions[existingTab.id] ?? 0) + 1,
        },
      }));
    } else {
      const id = makeId("tab");
      setTabBuffer(id, bytes);
      const newTab: DocumentTab = {
        id,
        title,
        moduleType: "docx",
        filePath,
        sizeBytes: bytes.byteLength,
        isDirty: !filePath,
        isExistingDiskFile: Boolean(filePath),
        lastSavedAt: filePath ? new Date().toISOString() : null,
        openedAt: new Date().toISOString(),
      };
      set((state) => ({
        // A converted file must not replace an unsaved editor draft.
        openTabs: [
          ...state.openTabs.map((tab) => tab.id === existingTab?.id
            ? { ...tab, filePath: null, isExistingDiskFile: false, lastSavedAt: null }
            : tab),
          newTab,
        ],
        activeTabId: id,
        activeView: "docx",
        tabBufferVersions: {
          ...state.tabBufferVersions,
          [id]: 1,
        },
      }));
    }

    if (filePath) {
      try {
        const recentFiles = await dbUpsertRecentFile({
          path: filePath,
          name: title,
          fileType: "docx",
          sizeBytes: bytes.byteLength,
        });
        set({ recentFiles });
      } catch {
        // Non-blocking history update
      }
    }
  },

  saveActiveTab: async (forceSaveAs = false) => {
    const { openTabs, activeTabId, settings, isSaving } = get();
    if (isSaving) return;

    const tab = openTabs.find((t) => t.id === activeTabId);
    if (!tab) {
      get().addToast(
        "info",
        "Chưa có tài liệu nào đang mở",
        "Hãy mở hoặc tạo mới một tài liệu trước khi lưu."
      );
      return;
    }

    // Phase 2: Full safe atomic save for PDF binary buffers (.vnoffice.tmp + optional .bak)
    if (tab.moduleType === "pdf") {
      const pdfBytes = getTabBuffer(tab.id);
      if (!pdfBytes) {
        get().addToast(
          "warning",
          "Chưa có dữ liệu PDF để lưu",
          "Hãy mở một tệp .pdf từ máy tính hoặc gộp/tách tài liệu trước khi lưu."
        );
        return;
      }

      set({ isSaving: true });
      try {
        const result = await saveBytesWithDialogOrPath(
          tab,
          pdfBytes,
          settings,
          forceSaveAs
        );

        if (!result) {
          set({ isSaving: false });
          return;
        }

        const savedName = getFileNameFromPath(result.path);
        set((state) => ({
          isSaving: false,
          openTabs: state.openTabs.map((item) =>
            item.id === tab.id
              ? {
                  ...item,
                  title: savedName,
                  filePath: result.path,
                  sizeBytes: result.bytesWritten,
                  isDirty: false,
                  isExistingDiskFile: true,
                  lastSavedAt: result.savedAt,
                }
              : item
          ),
        }));

        const recentFiles = await dbUpsertRecentFile({
          path: result.path,
          name: savedName,
          fileType: "pdf",
          sizeBytes: result.bytesWritten,
        });
        set({ recentFiles });

        get().addToast(
          "success",
          "Đã lưu tệp PDF an toàn",
          result.backupPath
            ? `Đã tạo bản sao lưu (.bak) và lưu "${savedName}".`
            : `Đã lưu "${savedName}".`
        );
      } catch (error) {
        set({ isSaving: false });
        get().addToast(
          "danger",
          "Lưu tệp PDF thất bại",
          buildErrorMessage(error, "Không thể ghi tệp PDF xuống ổ đĩa.")
        );
      }
      return;
    }

    // Phase 3: Full safe atomic save for DOCX via registered lazy serializer
    if (tab.moduleType === "docx") {
      set({ isSaving: true });
      try {
        const docxBytes = await serializeTab(tab.id);
        if (!docxBytes) {
          set({ isSaving: false });
          get().addToast(
            "warning",
            "Trình soạn thảo chưa sẵn sàng",
            "Vui lòng mở lại tab văn bản này rồi thử lưu lại."
          );
          return;
        }

        const result = await saveBytesWithDialogOrPath(
          tab,
          docxBytes,
          settings,
          forceSaveAs
        );

        if (!result) {
          set({ isSaving: false });
          return;
        }

        const savedName = getFileNameFromPath(result.path);
        if (getTabBuffer(tab.id)) setTabBuffer(tab.id, docxBytes);
        void clearAutosaveDraft(tab.id).catch(() => undefined);

        set((state) => ({
          isSaving: false,
          openTabs: state.openTabs.map((item) =>
            item.id === tab.id
              ? {
                  ...item,
                  title: savedName,
                  filePath: result.path,
                  sizeBytes: result.bytesWritten,
                  isDirty: false,
                  isExistingDiskFile: true,
                  lastSavedAt: result.savedAt,
                }
              : item
          ),
        }));

        const recentFiles = await dbUpsertRecentFile({
          path: result.path,
          name: savedName,
          fileType: "docx",
          sizeBytes: result.bytesWritten,
        });
        set({ recentFiles });

        get().addToast(
          "success",
          "Đã lưu văn bản (.docx) an toàn",
          result.backupPath
            ? `Đã tạo bản sao lưu (.bak) và lưu "${savedName}".`
            : `Đã lưu "${savedName}".`
        );
      } catch (error) {
        set({ isSaving: false });
        get().addToast(
          "danger",
          "Lưu tệp DOCX thất bại",
          buildErrorMessage(error, "Không thể ghi tệp .docx xuống ổ đĩa.")
        );
      }
      return;
    }

    // Phase 4: Full safe atomic save for XLSX via registered lazy serializer
    if (tab.moduleType === "xlsx") {
      set({ isSaving: true });
      try {
        const xlsxBytes = await serializeTab(tab.id);
        if (!xlsxBytes) {
          set({ isSaving: false });
          get().addToast(
            "warning",
            "Bảng tính chưa sẵn sàng",
            "Vui lòng mở lại tab bảng tính này rồi thử lưu lại."
          );
          return;
        }

        const result = await saveBytesWithDialogOrPath(
          tab,
          xlsxBytes,
          settings,
          forceSaveAs
        );

        if (!result) {
          set({ isSaving: false });
          return;
        }

        const savedName = getFileNameFromPath(result.path);
        void clearAutosaveDraft(tab.id).catch(() => undefined);

        set((state) => ({
          isSaving: false,
          openTabs: state.openTabs.map((item) =>
            item.id === tab.id
              ? {
                  ...item,
                  title: savedName,
                  filePath: result.path,
                  sizeBytes: result.bytesWritten,
                  isDirty: false,
                  isExistingDiskFile: true,
                  lastSavedAt: result.savedAt,
                }
              : item
          ),
        }));

        const recentFiles = await dbUpsertRecentFile({
          path: result.path,
          name: savedName,
          fileType: "xlsx",
          sizeBytes: result.bytesWritten,
        });
        set({ recentFiles });

        get().addToast(
          "success",
          "Đã lưu bảng tính (.xlsx) an toàn",
          result.backupPath
            ? `Đã tạo bản sao lưu (.bak) và lưu "${savedName}".`
            : `Đã lưu "${savedName}".`
        );
      } catch (error) {
        set({ isSaving: false });
        get().addToast(
          "danger",
          "Lưu tệp bảng tính thất bại",
          buildErrorMessage(error, "Không thể ghi tệp .xlsx xuống ổ đĩa.")
        );
      }
      return;
    }
  },

  removeRecentFile: async (path) => {
    try {
      const recentFiles = await dbRemoveRecentFile(path);
      set({ recentFiles });
    } catch (error) {
      get().addToast(
        "danger",
        "Không thể xóa khỏi lịch sử",
        buildErrorMessage(error, "Vui lòng thử lại.")
      );
    }
  },

  togglePinRecentFile: async (path) => {
    try {
      const recentFiles = await dbTogglePinRecentFile(path);
      set({ recentFiles });
    } catch (error) {
      get().addToast(
        "danger",
        "Không thể cập nhật ghim tệp",
        buildErrorMessage(error, "Vui lòng thử lại.")
      );
    }
  },

  clearRecentFiles: async () => {
    try {
      await dbClearRecentFiles();
      set({ recentFiles: [] });
      get().addToast("success", "Đã xóa lịch sử tệp gần đây");
    } catch (error) {
      get().addToast(
        "danger",
        "Không thể xóa lịch sử",
        buildErrorMessage(error, "Vui lòng thử lại.")
      );
    }
  },

  updateSettings: async (partial) => {
    const next = { ...get().settings, ...partial };
    set({ settings: next });
    try {
      const saved = await dbSaveSettings(next);
      set({ settings: saved });
      get().addToast("success", "Đã lưu cài đặt");
    } catch (error) {
      get().addToast(
        "danger",
        "Không thể lưu cài đặt",
        buildErrorMessage(error, "Đã xảy ra lỗi khi ghi cấu hình.")
      );
    }
  },

  saveUserTemplate: (input) => {
    const created = addUserTemplate(input);
    const list = loadUserTemplates().map(toDocumentTemplate);
    set({ templates: list });
    get().addToast("success", `Đã lưu mẫu "${created.name}"`, "Có thể dùng lại trong Kho mẫu của tôi.");
    return toDocumentTemplate(created);
  },

  renameUserTemplate: (id, name, category, description) => {
    const list = updateUserTemplate(id, name, category, description).map(toDocumentTemplate);
    set({ templates: list });
    get().addToast("success", `Đã cập nhật mẫu "${name}"`);
  },

  deleteUserTemplate: (id) => {
    const list = removeUserTemplate(id).map(toDocumentTemplate);
    set({ templates: list });
    get().addToast("info", "Đã xóa mẫu khỏi kho");
  },

  addToast: (variant, title, description) => {
    const id = makeId("toast");
    set((state) => ({
      toasts: [...state.toasts.slice(-4), { id, variant, title, description }],
    }));
    window.setTimeout(() => {
      get().dismissToast(id);
    }, 4500);
  },

  dismissToast: (id) =>
    set((state) => ({
      toasts: state.toasts.filter((t) => t.id !== id),
    })),
}));
