import { useEffect, useState, type MouseEvent as ReactMouseEvent, type ReactNode } from "react";
import { createPortal } from "react-dom";
import { useEditorState, type Editor } from "@tiptap/react";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  ArrowRight,
  ArrowUpDown,
  Bold,
  Bookmark,
  BookmarkPlus,
  BookOpen,
  Calculator,
  Calendar,
  Check,
  ChevronDown,
  ChevronUp,
  Circle,
  Clipboard,
  Columns3,
  Copy,
  Eraser,
  FileCheck2,
  FileDiff,
  FilePlus2,
  FileText,
  FolderOpen,
  Frame,
  Grid,
  Hash,
  Highlighter,
  ImagePlus,
  IndentDecrease,
  IndentIncrease,
  Info,
  Italic,
  LayoutTemplate,
  Link2,
  List,
  ListOrdered,
  ListTree,
  Lock,
  Mail,
  Maximize2,
  MessageSquare,
  MessageSquarePlus,
  Minus,
  MousePointer2,
  MoveHorizontal,
  Paintbrush,
  Palette,
  PanelBottom,
  PenTool,
  Pilcrow,
  Plus,
  Printer,
  Quote,
  Redo2,
  RefreshCw,
  RemoveFormatting,
  Replace,
  Ruler,
  Save,
  Scissors,
  Search,
  Shapes,
  Sigma,
  Smile,
  Sparkles,
  Square,
  Stamp,
  Strikethrough,
  Subscript,
  Superscript,
  Table2,
  Type,
  Underline,
  Undo2,
} from "lucide-react";
import {
  INK_HIGHLIGHTER_COLORS,
  INK_PEN_COLORS,
  INK_WIDTH_PRESETS,
  type InkTool,
} from "@/modules/docx/features/inkEngine";
import type { MarkupViewMode } from "@/modules/docx/features/reviewEngine";
import type { DocxShapeType } from "@/modules/docx/ShapeNodeView";
import {
  DOCX_THEMES,
  DOCX_THEME_COLORS,
  DOCX_THEME_FONTS,
  PAGE_COLOR_SWATCHES,
  PARAGRAPH_SPACING_PRESETS,
  STYLE_SET_PRESETS,
  VISUAL_STYLE_GALLERY_ITEMS,
} from "@/modules/docx/features/designPresets";
import {
  PAGE_MARGIN_PRESETS,
  type DocxDocumentConfig,
  type DocxViewMode,
  type PaperSize,
} from "@/modules/docx/types";
import { buildErrorMessage, pickSignatureImage } from "@/services/fileService";
import { revealFileInFolder } from "@/services/tauriBridge";
import { useAppStore } from "@/store/useAppStore";
import type { DocumentTab } from "@/types";

export type RibbonTabId =
  | "file"
  | "home"
  | "insert"
  | "draw"
  | "design"
  | "layout"
  | "references"
  | "review"
  | "view";

interface DocxRibbonProps {
  editor: Editor | null;
  activeTab: DocumentTab;
  config: DocxDocumentConfig;
  viewMode: DocxViewMode;
  showRuler: boolean;
  showGridlines: boolean;
  showNavPane: boolean;
  showInvisibles: boolean;
  formatPainterActive: boolean;
  collapsed: boolean;
  commentsCount: number;
  commentsOpen: boolean;
  onToggleCollapsed: () => void;
  onChangeConfig: (partial: Partial<DocxDocumentConfig>) => void;
  onChangeViewMode: (mode: DocxViewMode) => void;
  onToggleRuler: () => void;
  onToggleGridlines: () => void;
  onToggleNavPane: () => void;
  onToggleInvisibles: () => void;
  onToggleFormatPainter: () => void;
  onToggleComments: () => void;
  onOpenFind: (showReplace: boolean) => void;
  onOpenFontDialog: () => void;
  onOpenParagraphDialog: () => void;
  onOpenPageSetup: () => void;
  onOpenHeaderFooter: () => void;
  onOpenProperties: () => void;
  onOpenSaveTemplate: () => void;
  onOpenWatermark: () => void;
  onOpenPageBorder: () => void;
  onOpenBordersShading: () => void;
  onOpenDropCap: () => void;
  onOpenDateTime: () => void;
  onOpenIcons: () => void;
  onOpenTabsModal: () => void;
  onOpenEquation: () => void;
  onOpenAutoToc: () => void;
  onUpdateAutoToc: () => void;
  onOpenFootnote: () => void;
  onInsertQuickFootnote: () => void;
  onInsertQuickEndnote: () => void;
  onOpenBookmark: () => void;
  onOpenCrossRef: () => void;
  onOpenCaption: () => void;
  onToggleCitations: () => void;
  citationsOpen: boolean;
  citationsCount: number;
  onInsertBibliography: () => void;
  onOpenBulletsNumbering: () => void;
  onOpenTableSort: () => void;
  onOpenTableFormula: () => void;
  // Phase 2C — Review & Draw Ink
  trackChanges: boolean;
  trackChangesLocked: boolean;
  markupView: MarkupViewMode;
  trackedChangesCount: number;
  protectionActive: boolean;
  onToggleTrackChanges: () => void;
  onChangeMarkupView: (mode: MarkupViewMode) => void;
  onAcceptChange: (all: boolean) => void;
  onRejectChange: (all: boolean) => void;
  onAddQuickComment: () => void;
  onOpenCompare: () => void;
  onOpenProtect: () => void;
  inkTool: InkTool;
  inkColor: string;
  inkWidth: number;
  inkStrokeCount: number;
  onChangeInkTool: (tool: InkTool) => void;
  onChangeInkColor: (color: string) => void;
  onChangeInkWidth: (width: number) => void;
  onUndoInk: () => void;
  onClearInk: () => void;
  drawingShapeType: DocxShapeType | null;
  onStartDrawShape: (type: DocxShapeType | null) => void;
  // Phase 2D — Mail Merge & Direct Header/Footer
  mailMergeOpen: boolean;
  mailMergeCount: number;
  hfEditing: boolean;
  onToggleMailMerge: () => void;
  onToggleHfEditing: () => void;
  onInsertLink: () => void;
  onPastePlainText: () => void;
  onFitZoom: (mode: "width" | "page" | "reset") => void;
}

const TABS: Array<{ id: RibbonTabId; label: string }> = [
  { id: "file", label: "Tệp" },
  { id: "home", label: "Trang đầu" },
  { id: "insert", label: "Chèn" },
  { id: "draw", label: "Vẽ" },
  { id: "design", label: "Thiết kế" },
  { id: "layout", label: "Bố cục" },
  { id: "references", label: "Tham chiếu" },
  { id: "review", label: "Xem lại" },
  { id: "view", label: "Xem" },
];

const FONT_OPTIONS = [
  "Times New Roman",
  "Be Vietnam Pro",
  "Arial",
  "Calibri",
  "Georgia",
];

const COLOR_SWATCHES = [
  "#0F172A",
  "#475569",
  "#2563EB",
  "#1D4ED8",
  "#DC2626",
  "#16A34A",
  "#D97706",
  "#7C3AED",
];

const HIGHLIGHT_SWATCHES = [
  "#FEF08A",
  "#BBF7D0",
  "#BFDBFE",
  "#FBCFE8",
  "#FED7AA",
  "#E2E8F0",
];

const SPECIAL_CHARS = [
  "₫", "°", "±", "×", "÷", "≤", "≥", "≠", "→", "←",
  "✓", "✗", "☐", "☑", "§", "…", "–", "—", "“", "”",
];

const SHAPE_PRESETS: Array<{
  type: DocxShapeType;
  label: string;
  icon: typeof Square;
}> = [
  { type: "line-short", label: "Đường gạch ngắn", icon: Minus },
  { type: "line-full", label: "Đường kẻ ngang", icon: MoveHorizontal },
  { type: "rect", label: "Hình chữ nhật", icon: Square },
  { type: "rounded", label: "Hình bo góc", icon: Square },
  { type: "circle", label: "Hình tròn / Elip", icon: Circle },
  { type: "arrow", label: "Mũi tên", icon: ArrowRight },
  { type: "textbox", label: "Hộp văn bản", icon: Type },
];

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 8192) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 8192));
  }
  return btoa(binary);
}

interface PopoverAnchor {
  left: number;
  bottom: number;
}

function RibbonPopover({
  anchor,
  widthPx = 224,
  className = "",
  onClose,
  children,
}: {
  anchor: PopoverAnchor;
  widthPx?: number;
  className?: string;
  onClose: () => void;
  children: ReactNode;
}) {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);

  const vw = typeof window !== "undefined" ? window.innerWidth : 1280;
  const vh = typeof window !== "undefined" ? window.innerHeight : 720;
  const left = Math.max(8, Math.min(anchor.left, vw - widthPx - 12));
  const top = Math.min(anchor.bottom + 4, vh - 120);
  const maxHeight = Math.max(140, vh - top - 16);

  return createPortal(
    <>
      <div className="fixed inset-0 z-[89]" onClick={onClose} />
      <div
        role="menu"
        style={{ position: "fixed", left, top, width: widthPx, maxHeight }}
        className={`z-[90] bg-white border border-workspace-border rounded-lg shadow-2xl overflow-y-auto ${className}`}
      >
        {children}
      </div>
    </>,
    document.body
  );
}

function RibbonGroup({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="flex flex-col justify-between px-3 border-r border-slate-200/90 last:border-r-0 shrink-0">
      <div className="flex items-center gap-1.5 min-h-[60px]">{children}</div>
      <span className="text-[11px] font-medium text-slate-500 text-center leading-none pt-1 select-none">
        {label}
      </span>
    </div>
  );
}

function SmallBtn({
  active,
  disabled,
  title,
  onClick,
  children,
}: {
  active?: boolean;
  disabled?: boolean;
  title: string;
  onClick: (e: ReactMouseEvent<HTMLButtonElement>) => void;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      disabled={disabled}
      onClick={onClick}
      className={`h-8 min-w-[30px] px-2 rounded flex items-center justify-center gap-1 text-xs font-medium transition-colors disabled:opacity-35 disabled:cursor-not-allowed [&_svg]:w-4 [&_svg]:h-4 ${
        active
          ? "bg-blue-50 text-workspace-primary ring-1 ring-blue-200"
          : "text-workspace-muted hover:text-workspace-ink hover:bg-slate-100"
      }`}
    >
      {children}
    </button>
  );
}

function BigBtn({
  icon,
  label,
  active,
  disabled,
  title,
  onClick,
}: {
  icon: ReactNode;
  label: string;
  active?: boolean;
  disabled?: boolean;
  title?: string;
  onClick: (e: ReactMouseEvent<HTMLButtonElement>) => void;
}) {
  return (
    <button
      type="button"
      title={title ?? label}
      disabled={disabled}
      onClick={onClick}
      className={`h-[58px] min-w-[56px] px-2.5 rounded-lg flex flex-col items-center justify-center gap-1.5 text-[11.5px] font-medium leading-tight whitespace-nowrap transition-colors disabled:opacity-35 disabled:cursor-not-allowed ${
        active
          ? "bg-blue-50 text-workspace-primary ring-1 ring-blue-200"
          : "text-workspace-ink hover:bg-slate-100"
      }`}
    >
      <span className="shrink-0 [&_svg]:w-[18px] [&_svg]:h-[18px]">{icon}</span>
      <span>{label}</span>
    </button>
  );
}

export function DocxRibbon({
  editor,
  activeTab,
  config,
  viewMode,
  showRuler,
  showGridlines,
  showNavPane,
  showInvisibles,
  formatPainterActive,
  collapsed,
  commentsCount,
  commentsOpen,
  onToggleCollapsed,
  onChangeConfig,
  onChangeViewMode,
  onToggleRuler,
  onToggleGridlines,
  onToggleNavPane,
  onToggleInvisibles,
  onToggleFormatPainter,
  onToggleComments,
  onOpenFind,
  onOpenFontDialog,
  onOpenParagraphDialog,
  onOpenPageSetup,
  onOpenHeaderFooter,
  onOpenProperties,
  onOpenSaveTemplate,
  onOpenWatermark,
  onOpenPageBorder,
  onOpenBordersShading,
  onOpenDropCap,
  onOpenDateTime,
  onOpenIcons,
  onOpenTabsModal,
  onOpenEquation,
  onOpenAutoToc,
  onUpdateAutoToc,
  onOpenFootnote,
  onInsertQuickFootnote,
  onInsertQuickEndnote,
  onOpenBookmark,
  onOpenCrossRef,
  onOpenCaption,
  onToggleCitations,
  citationsOpen,
  citationsCount,
  onInsertBibliography,
  onOpenBulletsNumbering,
  onOpenTableSort,
  onOpenTableFormula,
  trackChanges,
  trackChangesLocked,
  markupView,
  trackedChangesCount,
  protectionActive,
  onToggleTrackChanges,
  onChangeMarkupView,
  onAcceptChange,
  onRejectChange,
  onAddQuickComment,
  onOpenCompare,
  onOpenProtect,
  inkTool,
  inkColor,
  inkWidth,
  inkStrokeCount,
  onChangeInkTool,
  onChangeInkColor,
  onChangeInkWidth,
  onUndoInk,
  onClearInk,
  drawingShapeType,
  onStartDrawShape,
  mailMergeOpen,
  mailMergeCount,
  hfEditing,
  onToggleMailMerge,
  onToggleHfEditing,
  onInsertLink,
  onPastePlainText,
  onFitZoom,
}: DocxRibbonProps) {
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const openRecentFile = useAppStore((s) => s.openRecentFile);
  const recentFiles = useAppStore((s) => s.recentFiles);
  const templates = useAppStore((s) => s.templates);
  const saveActiveTab = useAppStore((s) => s.saveActiveTab);
  const settings = useAppStore((s) => s.settings);
  const updateSettings = useAppStore((s) => s.updateSettings);
  const addToast = useAppStore((s) => s.addToast);

  const [activeRibbon, setActiveRibbon] = useState<RibbonTabId>("home");
  const [menuState, setMenuState] = useState<{
    name: string;
    anchor: PopoverAnchor;
  } | null>(null);
  const [tableHover, setTableHover] = useState({ rows: 3, cols: 3 });
  const [fontSizeDraft, setFontSizeDraft] = useState<string | null>(null);

  const toggleMenu = (name: string, e: ReactMouseEvent<HTMLElement>) => {
    const rect = e.currentTarget.getBoundingClientRect();
    setMenuState((prev) =>
      prev?.name === name
        ? null
        : { name, anchor: { left: rect.left, bottom: rect.bottom } }
    );
  };
  const closeMenus = () => setMenuState(null);
  const menu = menuState?.name ?? null;
  const menuAnchor = menuState?.anchor ?? { left: 8, bottom: 80 };

  // Narrow reactive selector for shouldRerenderOnTransaction: false
  // Plain text typing will NOT trigger unnecessary DocxRibbon re-renders.
  const edState = useEditorState({
    editor,
    selector: ({ editor: ed }) => {
      if (!ed) {
        return {
          font: "Times New Roman",
          fontSizeRaw: "13pt",
          color: "#0F172A",
          blockStyle: "p",
          bold: false,
          italic: false,
          underline: false,
          strike: false,
          sup: false,
          sub: false,
          alignLeft: false,
          alignCenter: false,
          alignRight: false,
          alignJustify: false,
          bulletList: false,
          orderedList: false,
          inTable: false,
          canUndo: false,
          canRedo: false,
        };
      }
      const ts = ed.getAttributes("textStyle");
      return {
        font: (ts.fontFamily as string | undefined) || "Times New Roman",
        fontSizeRaw: (ts.fontSize as string | undefined) || "13pt",
        color: (ts.color as string | undefined) || "#0F172A",
        blockStyle: ed.isActive("heading", { level: 1 })
          ? "h1"
          : ed.isActive("heading", { level: 2 })
            ? "h2"
            : ed.isActive("heading", { level: 3 })
              ? "h3"
              : ed.isActive("blockquote")
                ? "blockquote"
                : "p",
        bold: ed.isActive("bold"),
        italic: ed.isActive("italic"),
        underline: ed.isActive("underline"),
        strike: ed.isActive("strike"),
        sup: ed.isActive("superscriptMark"),
        sub: ed.isActive("subscriptMark"),
        alignLeft: ed.isActive({ textAlign: "left" }),
        alignCenter: ed.isActive({ textAlign: "center" }),
        alignRight: ed.isActive({ textAlign: "right" }),
        alignJustify: ed.isActive({ textAlign: "justify" }),
        bulletList: ed.isActive("bulletList"),
        orderedList: ed.isActive("orderedList"),
        inTable: ed.isActive("table"),
        canUndo: ed.can().undo(),
        canRedo: ed.can().redo(),
      };
    },
  });

  const currentFont = edState?.font ?? "Times New Roman";
  const currentFontSizeRaw = edState?.fontSizeRaw ?? "13pt";
  const currentFontSizeNum = currentFontSizeRaw.replace("pt", "");
  const currentColor = edState?.color ?? "#0F172A";

  const commitFontSize = (raw: string) => {
    const val = parseFloat(raw.replace(",", "."));
    setFontSizeDraft(null);
    if (!editor || !Number.isFinite(val)) return;
    const clamped = Math.max(8, Math.min(72, Math.round(val * 2) / 2));
    editor.chain().focus().setFontSize(`${clamped}pt`).run();
  };

  const handleInsertImage = async () => {
    if (!editor) return;
    try {
      const selected = await pickSignatureImage();
      if (!selected) return;
      const base64 = uint8ToBase64(selected.bytes);
      editor
        .chain()
        .focus()
        .setImage({
          src: `data:${selected.mimeType};base64,${base64}`,
          alt: selected.name,
        })
        .run();
    } catch (error) {
      addToast(
        "danger",
        "Không thể chèn ảnh",
        buildErrorMessage(error, "Vui lòng chọn tệp PNG hoặc JPG hợp lệ.")
      );
    }
  };

  const handleRevealFolder = async () => {
    if (!activeTab.filePath) {
      addToast(
        "info",
        "Tài liệu chưa lưu",
        "Hãy lưu tệp xuống máy tính trước khi mở thư mục chứa tệp."
      );
      return;
    }
    try {
      await revealFileInFolder(activeTab.filePath);
    } catch (error) {
      addToast("warning", "Không thể mở thư mục", buildErrorMessage(error, ""));
    }
  };

  const handlePrint = () => {
    try {
      window.print();
    } catch {
      addToast("danger", "Không thể mở hộp thoại in");
    }
  };

  const currentBlockStyle = edState?.blockStyle ?? "p";

  const recentDocx = recentFiles.filter((f) => f.fileType === "docx").slice(0, 6);

  return (
    <div className="no-print shrink-0 relative z-30 bg-white border-b border-workspace-border select-none">
      {/* Tab Header Strip */}
      <div className="h-10 px-3 border-b border-slate-100 flex items-center justify-between gap-2">
        <div className="flex items-center gap-1 overflow-x-auto">
          {TABS.map((tab) => {
            const active = activeRibbon === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => {
                  setActiveRibbon(tab.id);
                  if (collapsed) onToggleCollapsed();
                }}
                onDoubleClick={onToggleCollapsed}
                className={`relative h-10 px-3.5 text-[13px] font-medium transition-colors whitespace-nowrap ${
                  active
                    ? "text-workspace-primary font-semibold"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                {tab.label}
                {active && !collapsed && (
                  <span className="absolute left-2 right-2 bottom-0 h-[2.5px] rounded-t bg-workspace-primary" />
                )}
              </button>
            );
          })}
        </div>

        <button
          type="button"
          onClick={onToggleCollapsed}
          title={collapsed ? "Mở rộng Ribbon" : "Thu gọn Ribbon"}
          aria-label="Thu gọn/mở rộng Ribbon"
          className="h-7 px-2 rounded text-slate-400 hover:text-workspace-ink hover:bg-slate-100 flex items-center gap-1 text-xs"
        >
          {collapsed ? (
            <ChevronDown className="w-4 h-4" />
          ) : (
            <ChevronUp className="w-4 h-4" />
          )}
        </button>
      </div>

      {/* Ribbon Body */}
      {!collapsed && (
        <div className="px-3 py-2 flex items-stretch gap-0 overflow-x-auto min-h-[88px]">
          {/* ================= FILE TAB ================= */}
          {activeRibbon === "file" && (
            <>
              <RibbonGroup label="Tài liệu">
                <BigBtn
                  icon={<FilePlus2 className="w-4 h-4 text-workspace-primary" />}
                  label="Tạo mới"
                  onClick={() => createNewDocument("docx")}
                />
                <BigBtn
                  icon={<FolderOpen className="w-4 h-4 text-workspace-primary" />}
                  label="Mở .docx"
                  onClick={() => void openFromDisk()}
                />
                <BigBtn
                  icon={<Save className="w-4 h-4 text-workspace-primary" />}
                  label="Lưu"
                  title="Lưu (Ctrl+S)"
                  onClick={() => void saveActiveTab(false)}
                />
                <BigBtn
                  icon={<FileCheck2 className="w-4 h-4 text-slate-600" />}
                  label="Lưu thành"
                  onClick={() => void saveActiveTab(true)}
                />
                <BigBtn
                  icon={<BookmarkPlus className="w-4 h-4 text-blue-600" />}
                  label="Lưu làm mẫu"
                  title="Lưu tài liệu hiện tại vào Kho mẫu của tôi"
                  onClick={onOpenSaveTemplate}
                />
                <div className="relative">
                  <BigBtn
                    icon={<LayoutTemplate className="w-4 h-4 text-emerald-600" />}
                    label="Mẫu của tôi"
                    onClick={(e) => toggleMenu("my-templates", e)}
                  />
                  {menu === "my-templates" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={260} className="py-1 text-xs" onClose={closeMenus}>
                      {templates.filter((t) => t.moduleType === "docx").length === 0 ? (
                        <div className="px-3 py-2 text-workspace-muted">
                          Chưa có mẫu nào — bấm &quot;Lưu làm mẫu&quot; hoặc nhập .docx ở Kho mẫu.
                        </div>
                      ) : (
                        templates
                          .filter((t) => t.moduleType === "docx")
                          .map((tpl) => (
                            <button
                              key={tpl.id}
                              type="button"
                              onClick={() => {
                                closeMenus();
                                createNewDocument("docx", tpl);
                              }}
                              className="w-full px-3 py-1.5 text-left hover:bg-slate-50 flex items-center justify-between gap-2"
                            >
                              <span className="truncate font-medium text-workspace-ink">
                                {tpl.title}
                              </span>
                              <span className="text-[10px] text-slate-400 shrink-0">
                                {tpl.category}
                              </span>
                            </button>
                          ))
                      )}
                    </RibbonPopover>
                  )}
                </div>
              </RibbonGroup>

              <RibbonGroup label="Gần đây & Thư mục">
                <div className="relative">
                  <BigBtn
                    icon={<FileText className="w-4 h-4 text-slate-600" />}
                    label="Gần đây"
                    onClick={(e) => toggleMenu("recent", e)}
                  />
                  {menu === "recent" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={260} className="py-1 text-xs" onClose={closeMenus}>
                      {recentDocx.length === 0 ? (
                        <div className="px-3 py-2 text-workspace-muted">
                          Chưa có tệp .docx mở gần đây
                        </div>
                      ) : (
                        recentDocx.map((f) => (
                          <button
                            key={f.path}
                            type="button"
                            onClick={() => {
                              closeMenus();
                              void openRecentFile(f);
                            }}
                            className="w-full px-3 py-1.5 text-left hover:bg-slate-50 truncate text-workspace-ink"
                          >
                            {f.name}
                          </button>
                        ))
                      )}
                    </RibbonPopover>
                  )}
                </div>
                <BigBtn
                  icon={<FolderOpen className="w-4 h-4 text-amber-600" />}
                  label="Mở thư mục"
                  onClick={() => void handleRevealFolder()}
                />
              </RibbonGroup>

              <RibbonGroup label="Xuất & In">
                <BigBtn
                  icon={<Printer className="w-4 h-4 text-slate-700" />}
                  label="In (Ctrl+P)"
                  onClick={handlePrint}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-rose-600" />}
                  label="Xuất PDF"
                  onClick={() => {
                    addToast(
                      "info",
                      "Xuất PDF chuẩn A4",
                      "Chọn máy in 'Microsoft Print to PDF' trong hộp thoại In."
                    );
                    handlePrint();
                  }}
                />
              </RibbonGroup>

              <RibbonGroup label="An toàn & Thông tin">
                <BigBtn
                  icon={<Info className="w-4 h-4 text-slate-600" />}
                  label="Thuộc tính"
                  onClick={onOpenProperties}
                />
                <button
                  type="button"
                  onClick={() =>
                    void updateSettings({
                      createBackupBeforeOverwrite:
                        !settings.createBackupBeforeOverwrite,
                    })
                  }
                  className={`h-[48px] px-2.5 rounded-lg border text-[10px] font-medium flex flex-col items-center justify-center gap-0.5 transition-colors ${
                    settings.createBackupBeforeOverwrite
                      ? "bg-green-50 border-green-200 text-green-800"
                      : "bg-slate-50 border-slate-200 text-slate-500"
                  }`}
                >
                  <span>Sao lưu .bak</span>
                  <strong>
                    {settings.createBackupBeforeOverwrite ? "Đang bật" : "Đã tắt"}
                  </strong>
                </button>
              </RibbonGroup>
            </>
          )}

          {/* ================= HOME TAB ================= */}
          {activeRibbon === "home" && editor && (
            <>
              <RibbonGroup label="Bảng tạm">
                <BigBtn
                  icon={<Clipboard className="w-4 h-4 text-workspace-primary" />}
                  label="Dán thuần"
                  title="Dán chỉ văn bản thuần (Ctrl+Shift+V)"
                  onClick={onPastePlainText}
                />
                <div className="flex flex-col gap-0.5">
                  <SmallBtn
                    title="Cắt (Ctrl+X)"
                    onClick={() => document.execCommand("cut")}
                  >
                    <Scissors className="w-3.5 h-3.5" />
                  </SmallBtn>
                  <SmallBtn
                    title="Sao chép (Ctrl+C)"
                    onClick={() => document.execCommand("copy")}
                  >
                    <Copy className="w-3.5 h-3.5" />
                  </SmallBtn>
                </div>
                <BigBtn
                  icon={<Paintbrush className="w-4 h-4 text-amber-600" />}
                  label="Chép định dạng"
                  active={formatPainterActive}
                  onClick={onToggleFormatPainter}
                />
                <div className="flex flex-col gap-0.5">
                  <SmallBtn
                    title="Hoàn tác (Ctrl+Z)"
                    disabled={!editor.can().undo()}
                    onClick={() => editor.chain().focus().undo().run()}
                  >
                    <Undo2 className="w-3.5 h-3.5" />
                  </SmallBtn>
                  <SmallBtn
                    title="Làm lại (Ctrl+Y)"
                    disabled={!editor.can().redo()}
                    onClick={() => editor.chain().focus().redo().run()}
                  >
                    <Redo2 className="w-3.5 h-3.5" />
                  </SmallBtn>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Phông chữ">
                <div className="flex flex-col gap-1">
                  <div className="flex items-center gap-1">
                    <select
                      value={FONT_OPTIONS.includes(currentFont) ? currentFont : "Times New Roman"}
                      onChange={(e) =>
                        editor.chain().focus().setFontFamily(e.target.value).run()
                      }
                      aria-label="Phông chữ"
                      className="h-8 w-36 px-2 rounded border border-workspace-border bg-white text-xs text-workspace-ink focus:outline-none"
                    >
                      {FONT_OPTIONS.map((f) => (
                        <option key={f} value={f}>
                          {f}
                        </option>
                      ))}
                    </select>
                    <input
                      type="text"
                      inputMode="decimal"
                      aria-label="Cỡ chữ (pt)"
                      title="Nhập cỡ chữ (có thể gõ số lẻ như 13.5)"
                      value={fontSizeDraft ?? currentFontSizeNum}
                      onFocus={(e) => setFontSizeDraft(e.target.value)}
                      onChange={(e) => setFontSizeDraft(e.target.value)}
                      onBlur={(e) => commitFontSize(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === "Enter") {
                          e.preventDefault();
                          commitFontSize((e.target as HTMLInputElement).value);
                        }
                      }}
                      className="h-6 w-11 px-1 text-center rounded border border-workspace-border bg-white text-[11px] font-medium tabular-nums text-workspace-ink focus:outline-none focus:border-workspace-primary"
                    />
                    <SmallBtn
                      title="Tăng cỡ chữ (Ctrl+])"
                      onClick={() => editor.chain().focus().stepFontSize(1).run()}
                    >
                      <span className="text-[10px] font-bold">A▲</span>
                    </SmallBtn>
                    <SmallBtn
                      title="Giảm cỡ chữ (Ctrl+[)"
                      onClick={() => editor.chain().focus().stepFontSize(-1).run()}
                    >
                      <span className="text-[10px] font-bold">A▼</span>
                    </SmallBtn>
                    <div className="relative">
                      <SmallBtn
                        title="Đổi chữ hoa / thường"
                        onClick={(e) => toggleMenu("case", e)}
                      >
                        <span className="text-xs font-semibold">Aa</span>
                      </SmallBtn>
                      {menu === "case" && (
                        <RibbonPopover anchor={menuAnchor} widthPx={168} className="py-1 text-xs" onClose={closeMenus}>
                          {(
                            [
                              ["upper", "IN HOA"],
                              ["lower", "chữ thường"],
                              ["title", "Viết Hoa Đầu Từ"],
                              ["sentence", "Viết hoa đầu câu"],
                            ] as const
                          ).map(([mode, label]) => (
                            <button
                              key={mode}
                              type="button"
                              onClick={() => {
                                editor.chain().focus().transformSelectionCase(mode).run();
                                closeMenus();
                              }}
                              className="w-full px-3 py-1.5 text-left hover:bg-slate-50 text-workspace-ink"
                            >
                              {label}
                            </button>
                          ))}
                        </RibbonPopover>
                      )}
                    </div>
                  </div>

                  <div className="flex items-center gap-0.5">
                    <SmallBtn
                      title="In đậm (Ctrl+B)"
                      active={editor.isActive("bold")}
                      onClick={() => editor.chain().focus().toggleBold().run()}
                    >
                      <Bold className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="In nghiêng (Ctrl+I)"
                      active={editor.isActive("italic")}
                      onClick={() => editor.chain().focus().toggleItalic().run()}
                    >
                      <Italic className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Gạch chân (Ctrl+U)"
                      active={editor.isActive("underline")}
                      onClick={() => editor.chain().focus().toggleUnderline().run()}
                    >
                      <Underline className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Gạch ngang"
                      active={editor.isActive("strike")}
                      onClick={() => editor.chain().focus().toggleStrike().run()}
                    >
                      <Strikethrough className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Chỉ số trên"
                      active={editor.isActive("superscriptMark")}
                      onClick={() => editor.chain().focus().toggleSuperscript().run()}
                    >
                      <Superscript className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Chỉ số dưới"
                      active={editor.isActive("subscriptMark")}
                      onClick={() => editor.chain().focus().toggleSubscript().run()}
                    >
                      <Subscript className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <div className="relative">
                      <SmallBtn
                        title="Màu chữ"
                        onClick={(e) => toggleMenu("fontColor", e)}
                      >
                        <Palette className="w-3.5 h-3.5" />
                        <span
                          className="w-2 h-1 rounded-sm"
                          style={{ backgroundColor: currentColor }}
                        />
                      </SmallBtn>
                      {menu === "fontColor" && (
                        <RibbonPopover anchor={menuAnchor} widthPx={184} className="p-2" onClose={closeMenus}>
                          <div className="grid grid-cols-4 gap-1.5">
                            {COLOR_SWATCHES.map((hex) => (
                              <button
                                key={hex}
                                type="button"
                                onClick={() => {
                                  editor.chain().focus().setColor(hex).run();
                                  closeMenus();
                                }}
                                className="w-7 h-7 rounded border border-slate-200"
                                style={{ backgroundColor: hex }}
                              />
                            ))}
                          </div>
                          <button
                            type="button"
                            onClick={() => {
                              editor.chain().focus().unsetColor().run();
                              closeMenus();
                            }}
                            className="mt-1.5 w-full h-6 rounded text-[11px] hover:bg-slate-100 text-workspace-muted"
                          >
                            Mặc định
                          </button>
                        </RibbonPopover>
                      )}
                    </div>
                    <div className="relative">
                      <SmallBtn
                        title="Tô nền chữ"
                        active={editor.isActive("textHighlight")}
                        onClick={(e) => toggleMenu("highlight", e)}
                      >
                        <Highlighter className="w-3.5 h-3.5" />
                      </SmallBtn>
                      {menu === "highlight" && (
                        <RibbonPopover anchor={menuAnchor} widthPx={184} className="p-2" onClose={closeMenus}>
                          <div className="grid grid-cols-3 gap-1.5">
                            {HIGHLIGHT_SWATCHES.map((hex) => (
                              <button
                                key={hex}
                                type="button"
                                onClick={() => {
                                  editor.chain().focus().setHighlight(hex).run();
                                  closeMenus();
                                }}
                                className="h-6 rounded border border-slate-200"
                                style={{ backgroundColor: hex }}
                              />
                            ))}
                          </div>
                          <button
                            type="button"
                            onClick={() => {
                              editor.chain().focus().unsetHighlight().run();
                              closeMenus();
                            }}
                            className="mt-1.5 w-full h-6 rounded text-[11px] hover:bg-slate-100 text-workspace-muted"
                          >
                            Bỏ tô nền
                          </button>
                        </RibbonPopover>
                      )}
                    </div>
                    <SmallBtn
                      title="Xóa định dạng"
                      onClick={() =>
                        editor.chain().focus().clearNodes().unsetAllMarks().run()
                      }
                    >
                      <RemoveFormatting className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Hộp thoại Phông chữ chi tiết..."
                      onClick={onOpenFontDialog}
                    >
                      <span className="text-[10px] font-bold">↘</span>
                    </SmallBtn>
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Đoạn văn">
                <div className="flex flex-col gap-1">
                  <div className="flex items-center gap-0.5">
                    <SmallBtn
                      title="Danh sách chấm"
                      active={editor.isActive("bulletList")}
                      onClick={() => editor.chain().focus().toggleBulletList().run()}
                    >
                      <List className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Danh sách số"
                      active={editor.isActive("orderedList")}
                      onClick={() => editor.chain().focus().toggleOrderedList().run()}
                    >
                      <ListOrdered className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Tùy chọn dấu đầu dòng, đánh số & đa cấp..."
                      onClick={onOpenBulletsNumbering}
                    >
                      <ListTree className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Giảm thụt lề"
                      onClick={() => editor.chain().focus().decreaseIndent().run()}
                    >
                      <IndentDecrease className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Tăng thụt lề"
                      onClick={() => editor.chain().focus().increaseIndent().run()}
                    >
                      <IndentIncrease className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Thụt đầu dòng 1.27 cm"
                      onClick={() => editor.chain().focus().toggleFirstLineIndent().run()}
                    >
                      <span className="text-[10px] font-bold">↳¶</span>
                    </SmallBtn>
                    <SmallBtn
                      title="Hiện/ẩn ký tự ẩn (¶)"
                      active={showInvisibles}
                      onClick={onToggleInvisibles}
                    >
                      <Pilcrow className="w-3.5 h-3.5" />
                    </SmallBtn>
                  </div>
                  <div className="flex items-center gap-0.5">
                    <SmallBtn
                      title="Căn trái (Ctrl+L)"
                      active={editor.isActive({ textAlign: "left" })}
                      onClick={() => editor.chain().focus().setTextAlign("left").run()}
                    >
                      <AlignLeft className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Căn giữa (Ctrl+E)"
                      active={editor.isActive({ textAlign: "center" })}
                      onClick={() => editor.chain().focus().setTextAlign("center").run()}
                    >
                      <AlignCenter className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Căn phải (Ctrl+R)"
                      active={editor.isActive({ textAlign: "right" })}
                      onClick={() => editor.chain().focus().setTextAlign("right").run()}
                    >
                      <AlignRight className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Căn đều hai bên (Ctrl+J)"
                      active={editor.isActive({ textAlign: "justify" })}
                      onClick={() => editor.chain().focus().setTextAlign("justify").run()}
                    >
                      <AlignJustify className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <div className="relative">
                      <SmallBtn
                        title="Giãn dòng & khoảng cách đoạn"
                        onClick={(e) => toggleMenu("spacing", e)}
                      >
                        <span className="text-xs font-semibold">↕</span>
                      </SmallBtn>
                      {menu === "spacing" && (
                        <RibbonPopover anchor={menuAnchor} widthPx={160} className="py-1 text-xs" onClose={closeMenus}>
                          {["1.0", "1.15", "1.3", "1.5", "2.0"].map((lh) => (
                            <button
                              key={lh}
                              type="button"
                              onClick={() => {
                                editor.chain().focus().setLineHeight(lh).run();
                                closeMenus();
                              }}
                              className="w-full px-3 py-1 text-left hover:bg-slate-50 tabular-nums"
                            >
                              Giãn dòng {lh}×
                            </button>
                          ))}
                          <div className="my-1 border-t border-slate-100" />
                          <button
                            type="button"
                            onClick={() => {
                              editor.chain().focus().setParagraphSpacing({ spaceAfter: "6pt" }).run();
                              closeMenus();
                            }}
                            className="w-full px-3 py-1 text-left hover:bg-slate-50"
                          >
                            Cách sau: 6 pt
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              closeMenus();
                              onOpenParagraphDialog();
                            }}
                            className="w-full px-3 py-1 text-left font-medium text-workspace-primary hover:bg-blue-50"
                          >
                            Tùy chỉnh đoạn văn...
                          </button>
                        </RibbonPopover>
                      )}
                    </div>
                    <SmallBtn
                      title="Viền & Tô nền đoạn văn..."
                      onClick={onOpenBordersShading}
                    >
                      <Frame className="w-3.5 h-3.5" />
                    </SmallBtn>
                    <SmallBtn
                      title="Hộp thoại Đoạn văn chi tiết..."
                      onClick={onOpenParagraphDialog}
                    >
                      <span className="text-[10px] font-bold">↘</span>
                    </SmallBtn>
                  </div>
                </div>
              </RibbonGroup>

              <RibbonGroup label="Kiểu dáng">
                <div className="flex items-center gap-1">
                  {VISUAL_STYLE_GALLERY_ITEMS.map((item) => {
                    const active =
                      (item.id === "normal" && currentBlockStyle === "p") ||
                      item.id === currentBlockStyle;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => {
                          const chain = editor.chain().focus();
                          if (item.id === "h1") chain.setHeading({ level: 1 }).run();
                          else if (item.id === "h2") chain.setHeading({ level: 2 }).run();
                          else if (item.id === "h3") chain.setHeading({ level: 3 }).run();
                          else if (item.id === "title") {
                            chain.setHeading({ level: 1 }).setFontSize("22pt").run();
                          } else if (item.id === "quote") chain.toggleBlockquote().run();
                          else if (item.id === "no-spacing") {
                            chain
                              .setParagraph()
                              .setLineHeight("1.0")
                              .setParagraphSpacing({ spaceAfter: "0pt" })
                              .run();
                          } else {
                            chain.setParagraph().run();
                          }
                        }}
                        className={`h-[56px] min-w-[72px] px-2.5 rounded-md border flex flex-col items-center justify-center gap-0.5 transition-colors ${
                          active
                            ? "border-blue-500 bg-blue-50"
                            : "border-slate-200 bg-white hover:bg-slate-50"
                        }`}
                      >
                        <span style={item.previewStyle} className="leading-none">
                          {item.sample}
                        </span>
                        <span className="text-[10.5px] text-slate-500 whitespace-nowrap">
                          {item.label}
                        </span>
                      </button>
                    );
                  })}
                </div>
              </RibbonGroup>

              <RibbonGroup label="Chỉnh sửa">
                <BigBtn
                  icon={<Search className="w-4 h-4 text-slate-600" />}
                  label="Tìm"
                  title="Tìm kiếm (Ctrl+F)"
                  onClick={() => onOpenFind(false)}
                />
                <BigBtn
                  icon={<Replace className="w-4 h-4 text-slate-600" />}
                  label="Thay thế"
                  title="Tìm & Thay thế (Ctrl+H)"
                  onClick={() => onOpenFind(true)}
                />
              </RibbonGroup>
            </>
          )}

          {/* ================= INSERT TAB ================= */}
          {activeRibbon === "insert" && editor && (
            <>
              <RibbonGroup label="Trang">
                <BigBtn
                  icon={<FilePlus2 className="w-4 h-4 text-workspace-primary" />}
                  label="Ngắt trang"
                  title="Ngắt trang (Ctrl+Enter)"
                  onClick={() => editor.chain().focus().insertPageBreak().run()}
                />
              </RibbonGroup>

              <RibbonGroup label="Bảng">
                <div className="relative">
                  <BigBtn
                    icon={<Table2 className="w-4 h-4 text-workspace-primary" />}
                    label="Bảng"
                    onClick={(e) => toggleMenu("tableGrid", e)}
                  />
                  {menu === "tableGrid" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={216} className="p-2.5 text-xs" onClose={closeMenus}>
                      <div className="flex items-center justify-between pb-1.5 text-[11px]">
                        <span className="font-semibold">Chèn bảng</span>
                        <span className="text-workspace-primary font-semibold tabular-nums">
                          {tableHover.rows} × {tableHover.cols}
                        </span>
                      </div>
                      <div
                        className="grid grid-cols-8 gap-1 p-1 bg-slate-50 rounded border border-slate-200"
                        onMouseLeave={() => setTableHover({ rows: 3, cols: 3 })}
                      >
                        {Array.from({ length: 64 }, (_, i) => {
                          const r = Math.floor(i / 8) + 1;
                          const c = (i % 8) + 1;
                          const active = r <= tableHover.rows && c <= tableHover.cols;
                          return (
                            <button
                              key={i}
                              type="button"
                              onMouseEnter={() => setTableHover({ rows: r, cols: c })}
                              onClick={() => {
                                editor
                                  .chain()
                                  .focus()
                                  .insertTable({
                                    rows: r,
                                    cols: c,
                                    withHeaderRow: true,
                                  })
                                  .run();
                                closeMenus();
                              }}
                              className={`w-4 h-4 rounded-[2px] border ${
                                active
                                  ? "bg-blue-200 border-workspace-primary"
                                  : "bg-white border-slate-300"
                              }`}
                            />
                          );
                        })}
                      </div>
                    </RibbonPopover>
                  )}
                </div>
                <BigBtn
                  icon={<ArrowUpDown className="w-4 h-4 text-slate-600" />}
                  label="Sắp xếp"
                  title="Sắp xếp dữ liệu trong bảng đang chọn"
                  disabled={!edState?.inTable}
                  onClick={onOpenTableSort}
                />
                <BigBtn
                  icon={<Calculator className="w-4 h-4 text-blue-600" />}
                  label="Công thức"
                  title="Chèn công thức tính toán trong bảng (=SUM)"
                  disabled={!edState?.inTable}
                  onClick={onOpenTableFormula}
                />
              </RibbonGroup>

              <RibbonGroup label="Minh họa">
                <BigBtn
                  icon={<ImagePlus className="w-4 h-4 text-emerald-600" />}
                  label="Hình ảnh"
                  onClick={() => void handleInsertImage()}
                />
                <div className="relative">
                  <BigBtn
                    icon={<Shapes className="w-4 h-4 text-workspace-primary" />}
                    label="Hình khối"
                    onClick={(e) => toggleMenu("shapes", e)}
                  />
                  {menu === "shapes" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={216} className="py-1 text-xs" onClose={closeMenus}>
                      {SHAPE_PRESETS.map((s) => {
                        const Icon = s.icon;
                        return (
                          <button
                            key={s.type}
                            type="button"
                            onClick={() => {
                              editor.chain().focus().insertDocxShape(s.type).run();
                              closeMenus();
                            }}
                            className="w-full px-3 py-1.5 text-left hover:bg-slate-50 flex items-center gap-2 text-workspace-ink"
                          >
                            <Icon className="w-3.5 h-3.5 text-workspace-primary" />
                            {s.label}
                          </button>
                        );
                      })}
                    </RibbonPopover>
                  )}
                </div>
                <BigBtn
                  icon={<Type className="w-4 h-4 text-slate-700" />}
                  label="Hộp văn bản"
                  onClick={() => editor.chain().focus().insertDocxShape("textbox").run()}
                />
              </RibbonGroup>

              <RibbonGroup label="Liên kết & Ký tự">
                <BigBtn
                  icon={<Link2 className="w-4 h-4 text-blue-600" />}
                  label="Liên kết"
                  onClick={onInsertLink}
                />
                <BigBtn
                  icon={<Bookmark className="w-4 h-4 text-indigo-600" />}
                  label="Dấu trang"
                  title="Quản lý dấu trang (Bookmark)"
                  onClick={onOpenBookmark}
                />
                <BigBtn
                  icon={<BookmarkPlus className="w-4 h-4 text-emerald-600" />}
                  label="Tham chiếu"
                  title="Chèn tham chiếu chéo (Cross-Reference)"
                  onClick={onOpenCrossRef}
                />
                <BigBtn
                  icon={<Sigma className="w-4 h-4 text-blue-700" />}
                  label="Phương trình"
                  title="Chèn công thức toán học"
                  onClick={onOpenEquation}
                />
                <div className="relative">
                  <BigBtn
                    icon={<Plus className="w-4 h-4 text-slate-700" />}
                    label="Ký tự đặc biệt"
                    onClick={(e) => toggleMenu("symbols", e)}
                  />
                  {menu === "symbols" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={232} className="p-2" onClose={closeMenus}>
                      <div className="grid grid-cols-5 gap-1">
                        {SPECIAL_CHARS.map((ch) => (
                          <button
                            key={ch}
                            type="button"
                            onClick={() => {
                              editor.chain().focus().insertContent(ch).run();
                              closeMenus();
                            }}
                            className="h-7 rounded border border-slate-200 bg-slate-50 hover:bg-blue-50 hover:border-blue-300 text-xs font-medium"
                          >
                            {ch}
                          </button>
                        ))}
                      </div>
                    </RibbonPopover>
                  )}
                </div>
                <BigBtn
                  icon={<Smile className="w-4 h-4 text-blue-600" />}
                  label="Biểu tượng"
                  title="Chèn biểu tượng"
                  onClick={onOpenIcons}
                />
                <BigBtn
                  icon={<Calendar className="w-4 h-4 text-slate-600" />}
                  label="Ngày & Giờ"
                  title="Chọn định dạng ngày giờ để chèn"
                  onClick={onOpenDateTime}
                />
                <BigBtn
                  icon={<Type className="w-4 h-4 text-indigo-600" />}
                  label="Chữ lớn"
                  title="Chữ cái lớn đầu đoạn (Drop Cap)"
                  onClick={onOpenDropCap}
                />
              </RibbonGroup>

              <RibbonGroup label="Đầu / Chân trang">
                <BigBtn
                  icon={<PanelBottom className="w-4 h-4 text-workspace-primary" />}
                  label={hfEditing ? "Đang sửa HF" : "Sửa trực tiếp"}
                  title="Chỉnh sửa trực tiếp Đầu trang / Chân trang (Trang đầu / Chẵn / Lẻ)"
                  active={hfEditing}
                  onClick={onToggleHfEditing}
                />
                <BigBtn
                  icon={<Hash className="w-4 h-4 text-workspace-primary" />}
                  label="Tùy chọn / Số"
                  active={config.pageNumberEnabled}
                  onClick={onOpenHeaderFooter}
                />
              </RibbonGroup>
            </>
          )}

          {/* ================= LAYOUT TAB ================= */}
          {activeRibbon === "layout" && editor && (
            <>
              <RibbonGroup label="Lề trang">
                <div className="relative">
                  <BigBtn
                    icon={<Ruler className="w-4 h-4 text-workspace-primary" />}
                    label="Lề trang"
                    onClick={(e) => toggleMenu("margins", e)}
                  />
                  {menu === "margins" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={260} className="py-1 text-xs" onClose={closeMenus}>
                      {PAGE_MARGIN_PRESETS.map((p) => (
                        <button
                          key={p.id}
                          type="button"
                          onClick={() => {
                            onChangeConfig({ margins: { ...p.margins } });
                            closeMenus();
                          }}
                          className="w-full px-3 py-1.5 text-left hover:bg-slate-50"
                        >
                          <div className="font-semibold text-workspace-ink">
                            {p.label}
                          </div>
                          <div className="text-[10px] text-workspace-muted">
                            {p.description}
                          </div>
                        </button>
                      ))}
                      <div className="my-1 border-t border-slate-100" />
                      <button
                        type="button"
                        onClick={() => {
                          closeMenus();
                          onOpenPageSetup();
                        }}
                        className="w-full px-3 py-1.5 text-left font-medium text-workspace-primary hover:bg-blue-50"
                      >
                        Lề tùy chỉnh...
                      </button>
                    </RibbonPopover>
                  )}
                </div>
              </RibbonGroup>

              <RibbonGroup label="Hướng & Khổ giấy">
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-slate-700" />}
                  label="Dọc"
                  active={config.orientation === "portrait"}
                  onClick={() => onChangeConfig({ orientation: "portrait" })}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 rotate-90 text-slate-700" />}
                  label="Ngang"
                  active={config.orientation === "landscape"}
                  onClick={() => onChangeConfig({ orientation: "landscape" })}
                />
                <select
                  value={config.paperSize}
                  onChange={(e) =>
                    onChangeConfig({ paperSize: e.target.value as PaperSize })
                  }
                  aria-label="Khổ giấy"
                  className="h-8 px-2 rounded-md border border-workspace-border bg-white text-xs text-workspace-ink ml-1"
                >
                  <option value="A4">A4</option>
                  <option value="A5">A5</option>
                  <option value="Letter">Letter</option>
                </select>
              </RibbonGroup>

              <RibbonGroup label="Cột & Ngắt trang">
                {([1, 2, 3] as const).map((col) => (
                  <SmallBtn
                    key={col}
                    active={config.columns === col}
                    title={`Chia ${col} cột`}
                    onClick={() => onChangeConfig({ columns: col })}
                  >
                    <Columns3 className="w-3.5 h-3.5" />
                    <span>{col}</span>
                  </SmallBtn>
                ))}
                <BigBtn
                  icon={<FilePlus2 className="w-4 h-4 text-slate-600" />}
                  label="Ngắt trang"
                  onClick={() => editor.chain().focus().insertPageBreak().run()}
                />
                <BigBtn
                  icon={<MoveHorizontal className="w-4 h-4 text-slate-600" />}
                  label="Tab Stops"
                  title="Cấu hình điểm dừng Tab và đường dẫn chấm"
                  onClick={onOpenTabsModal}
                />
              </RibbonGroup>
            </>
          )}

          {/* ================= DRAW TAB ================= */}
          {activeRibbon === "draw" && editor && (
            <>
              <RibbonGroup label="Công cụ vẽ tay (Ink)">
                <BigBtn
                  icon={<MousePointer2 className="w-4 h-4 text-slate-700" />}
                  label="Con trỏ"
                  active={inkTool === "select"}
                  onClick={() => onChangeInkTool("select")}
                />
                <BigBtn
                  icon={<PenTool className="w-4 h-4 text-blue-600" />}
                  label="Bút mực"
                  active={inkTool === "pen"}
                  onClick={() => {
                    onChangeInkTool("pen");
                    if (INK_HIGHLIGHTER_COLORS.some((c) => c.hex === inkColor)) {
                      onChangeInkColor("#0F172A");
                    }
                  }}
                />
                <BigBtn
                  icon={<Highlighter className="w-4 h-4 text-amber-500" />}
                  label="Dạ quang"
                  active={inkTool === "highlighter"}
                  onClick={() => {
                    onChangeInkTool("highlighter");
                    if (!INK_HIGHLIGHTER_COLORS.some((c) => c.hex === inkColor)) {
                      onChangeInkColor("#FACC15");
                    }
                  }}
                />
                <BigBtn
                  icon={<Eraser className="w-4 h-4 text-rose-600" />}
                  label="Tẩy nét"
                  active={inkTool === "eraser"}
                  onClick={() => onChangeInkTool("eraser")}
                />
                <div className="flex flex-col gap-1 px-1.5">
                  <div className="flex items-center gap-1">
                    {(inkTool === "highlighter"
                      ? INK_HIGHLIGHTER_COLORS
                      : INK_PEN_COLORS
                    ).map((sw) => (
                      <button
                        key={sw.hex}
                        type="button"
                        title={sw.label}
                        onClick={() => onChangeInkColor(sw.hex)}
                        style={{ backgroundColor: sw.hex }}
                        className={`w-4 h-4 rounded-full border ${
                          inkColor === sw.hex
                            ? "ring-2 ring-blue-500 border-white"
                            : "border-slate-300"
                        }`}
                      />
                    ))}
                  </div>
                  <div className="flex items-center gap-1">
                    {INK_WIDTH_PRESETS.map((wp) => (
                      <button
                        key={wp.width}
                        type="button"
                        onClick={() => onChangeInkWidth(wp.width)}
                        className={`px-1.5 py-0.5 rounded text-[10px] border ${
                          inkWidth === wp.width
                            ? "bg-blue-50 border-blue-400 text-blue-700 font-semibold"
                            : "bg-white border-slate-200 text-slate-600 hover:bg-slate-50"
                        }`}
                      >
                        {wp.label}
                      </button>
                    ))}
                  </div>
                </div>
                <BigBtn
                  icon={<Undo2 className="w-4 h-4 text-slate-600" />}
                  label="Hoàn tác nét"
                  disabled={inkStrokeCount === 0}
                  onClick={onUndoInk}
                />
                <BigBtn
                  icon={<Eraser className="w-4 h-4 text-slate-500" />}
                  label={inkStrokeCount > 0 ? `Xóa (${inkStrokeCount})` : "Xóa hết"}
                  disabled={inkStrokeCount === 0}
                  onClick={onClearInk}
                />
              </RibbonGroup>

              <RibbonGroup label="Bút tô sáng">
                <BigBtn
                  icon={<Highlighter className="w-4 h-4 text-amber-500" />}
                  label="Tô vàng"
                  onClick={() => editor.chain().focus().setHighlight("#FEF08A").run()}
                />
                <BigBtn
                  icon={<Highlighter className="w-4 h-4 text-emerald-500" />}
                  label="Tô xanh"
                  onClick={() => editor.chain().focus().setHighlight("#BBF7D0").run()}
                />
                <BigBtn
                  icon={<Highlighter className="w-4 h-4 text-rose-500" />}
                  label="Tô hồng"
                  onClick={() => editor.chain().focus().setHighlight("#FECDD3").run()}
                />
                <BigBtn
                  icon={<RemoveFormatting className="w-4 h-4 text-slate-500" />}
                  label="Xóa tô sáng"
                  onClick={() => editor.chain().focus().unsetHighlight().run()}
                />
              </RibbonGroup>

              <RibbonGroup label="Vẽ hình trên trang">
                <BigBtn
                  icon={<Minus className="w-4 h-4 text-slate-700" />}
                  label="Đường ngắn"
                  title="Kéo chuột trên trang để vẽ đường kẻ ngắn"
                  active={drawingShapeType === "line-short"}
                  onClick={() =>
                    onStartDrawShape(drawingShapeType === "line-short" ? null : "line-short")
                  }
                />
                <BigBtn
                  icon={<MoveHorizontal className="w-4 h-4 text-slate-700" />}
                  label="Đường dài"
                  active={drawingShapeType === "line-full"}
                  onClick={() =>
                    onStartDrawShape(drawingShapeType === "line-full" ? null : "line-full")
                  }
                />
                <BigBtn
                  icon={<ArrowRight className="w-4 h-4 text-blue-600" />}
                  label="Mũi tên"
                  active={drawingShapeType === "arrow"}
                  onClick={() =>
                    onStartDrawShape(drawingShapeType === "arrow" ? null : "arrow")
                  }
                />
                <BigBtn
                  icon={<Square className="w-4 h-4 text-slate-700" />}
                  label="Chữ nhật"
                  active={drawingShapeType === "rect"}
                  onClick={() =>
                    onStartDrawShape(drawingShapeType === "rect" ? null : "rect")
                  }
                />
                <BigBtn
                  icon={<Circle className="w-4 h-4 text-emerald-600" />}
                  label="Hình tròn"
                  active={drawingShapeType === "circle"}
                  onClick={() =>
                    onStartDrawShape(drawingShapeType === "circle" ? null : "circle")
                  }
                />
                <BigBtn
                  icon={<PenTool className="w-4 h-4 text-indigo-600" />}
                  label="Hộp chữ"
                  active={drawingShapeType === "textbox"}
                  onClick={() =>
                    onStartDrawShape(drawingShapeType === "textbox" ? null : "textbox")
                  }
                />
              </RibbonGroup>
            </>
          )}

          {/* ================= DESIGN TAB ================= */}
          {activeRibbon === "design" && editor && (
            <>
              <RibbonGroup label="Chủ đề & Bộ kiểu">
                <div className="relative">
                  <BigBtn
                    icon={<Palette className="w-4 h-4 text-blue-600" />}
                    label="Chủ đề"
                    onClick={(e) => toggleMenu("themes", e)}
                  />
                  {menu === "themes" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={260} className="py-1 text-xs" onClose={closeMenus}>
                      {DOCX_THEMES.map((th) => (
                        <button
                          key={th.id}
                          type="button"
                          onClick={() => {
                            onChangeConfig({
                              themeId: th.id,
                              themeColorId: undefined,
                              themeFontId: undefined,
                            });
                            closeMenus();
                          }}
                          className={`w-full px-3 py-1.5 text-left flex items-center justify-between gap-2 hover:bg-slate-50 ${
                            config.themeId === th.id ? "bg-blue-50 text-blue-700 font-semibold" : ""
                          }`}
                        >
                          <span>{th.name}</span>
                          <span className="flex gap-0.5">
                            <span className="w-3 h-3 rounded-sm" style={{ background: `#${th.colors.accent1}` }} />
                            <span className="w-3 h-3 rounded-sm" style={{ background: `#${th.colors.accent2}` }} />
                            <span className="w-3 h-3 rounded-sm" style={{ background: `#${th.colors.accent3}` }} />
                          </span>
                        </button>
                      ))}
                    </RibbonPopover>
                  )}
                </div>

                <div className="flex items-center gap-1.5 px-1">
                  {STYLE_SET_PRESETS.slice(0, 4).map((ss) => (
                    <button
                      key={ss.id}
                      type="button"
                      onClick={() => onChangeConfig({ styleSetId: ss.id })}
                      className={`h-[56px] px-3 rounded-md border flex flex-col items-center justify-center gap-0.5 text-[11px] ${
                        (config.styleSetId ?? "default") === ss.id
                          ? "border-blue-500 bg-blue-50 text-blue-800 font-semibold"
                          : "border-slate-200 bg-white hover:bg-slate-50"
                      }`}
                    >
                      <span
                        className="text-sm leading-none"
                        style={{
                          fontWeight: Number(ss.headingWeight),
                          textTransform: ss.headingTransform,
                        }}
                      >
                        Tiêu đề
                      </span>
                      <span className="text-slate-500">{ss.label}</span>
                    </button>
                  ))}
                </div>

                <div className="relative">
                  <BigBtn
                    icon={<Palette className="w-4 h-4 text-emerald-600" />}
                    label="Màu sắc"
                    onClick={(e) => toggleMenu("theme-colors", e)}
                  />
                  {menu === "theme-colors" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={232} className="py-1 text-xs" onClose={closeMenus}>
                      {DOCX_THEME_COLORS.map((c) => (
                        <button
                          key={c.id}
                          type="button"
                          onClick={() => {
                            onChangeConfig({ themeColorId: c.id });
                            closeMenus();
                          }}
                          className="w-full px-3 py-1.5 text-left flex items-center justify-between hover:bg-slate-50"
                        >
                          <span>{c.name}</span>
                          <span className="flex gap-0.5">
                            <span className="w-3 h-3 rounded-sm" style={{ background: `#${c.colors.accent1}` }} />
                            <span className="w-3 h-3 rounded-sm" style={{ background: `#${c.colors.accent2}` }} />
                          </span>
                        </button>
                      ))}
                    </RibbonPopover>
                  )}
                </div>

                <div className="relative">
                  <BigBtn
                    icon={<Type className="w-4 h-4 text-slate-700" />}
                    label="Phông chữ"
                    onClick={(e) => toggleMenu("theme-fonts", e)}
                  />
                  {menu === "theme-fonts" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={248} className="py-1 text-xs" onClose={closeMenus}>
                      {DOCX_THEME_FONTS.map((f) => (
                        <button
                          key={f.id}
                          type="button"
                          onClick={() => {
                            onChangeConfig({ themeFontId: f.id });
                            closeMenus();
                          }}
                          className="w-full px-3 py-1.5 text-left hover:bg-slate-50"
                        >
                          <div className="font-semibold text-slate-800">{f.name}</div>
                          <div className="text-[10px] text-slate-500">
                            {f.fonts.major} / {f.fonts.minor}
                          </div>
                        </button>
                      ))}
                    </RibbonPopover>
                  )}
                </div>

                <div className="relative">
                  <BigBtn
                    icon={<AlignJustify className="w-4 h-4 text-slate-700" />}
                    label="Giãn đoạn"
                    onClick={(e) => toggleMenu("p-spacing", e)}
                  />
                  {menu === "p-spacing" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={216} className="py-1 text-xs" onClose={closeMenus}>
                      {PARAGRAPH_SPACING_PRESETS.map((sp) => (
                        <button
                          key={sp.id}
                          type="button"
                          onClick={() => {
                            onChangeConfig({ paragraphSpacingPreset: sp.id });
                            closeMenus();
                          }}
                          className={`w-full px-3 py-1.5 text-left hover:bg-slate-50 ${
                            (config.paragraphSpacingPreset ?? "default") === sp.id
                              ? "bg-blue-50 text-blue-700 font-medium"
                              : ""
                          }`}
                        >
                          {sp.label}
                        </button>
                      ))}
                    </RibbonPopover>
                  )}
                </div>
              </RibbonGroup>

              <RibbonGroup label="Nền trang">
                <BigBtn
                  icon={<Stamp className="w-4 h-4 text-slate-700" />}
                  label="Hình mờ"
                  active={Boolean(config.watermark)}
                  onClick={onOpenWatermark}
                />
                <div className="relative">
                  <BigBtn
                    icon={<Sparkles className="w-4 h-4 text-amber-600" />}
                    label="Màu trang"
                    onClick={(e) => toggleMenu("page-color", e)}
                  />
                  {menu === "page-color" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={216} className="p-2.5 text-xs" onClose={closeMenus}>
                      <div className="grid grid-cols-4 gap-1.5">
                        {PAGE_COLOR_SWATCHES.map((sw) => (
                          <button
                            key={sw.hex}
                            type="button"
                            title={sw.label}
                            onClick={() => {
                              onChangeConfig({ pageColor: sw.hex });
                              closeMenus();
                            }}
                            style={{ backgroundColor: sw.hex }}
                            className={`h-7 rounded border ${
                              (config.pageColor ?? "#FFFFFF") === sw.hex
                                ? "ring-2 ring-blue-500 border-blue-500"
                                : "border-slate-300"
                            }`}
                          />
                        ))}
                      </div>
                    </RibbonPopover>
                  )}
                </div>
                <BigBtn
                  icon={<Frame className="w-4 h-4 text-indigo-600" />}
                  label="Viền trang"
                  active={Boolean(config.pageBorder)}
                  onClick={onOpenPageBorder}
                />
              </RibbonGroup>
            </>
          )}

          {/* ================= REFERENCES TAB ================= */}
          {activeRibbon === "references" && editor && (
            <>
              <RibbonGroup label="Mục lục">
                <BigBtn
                  icon={<BookOpen className="w-4 h-4 text-blue-600" />}
                  label="Mục lục tự động"
                  title="Cấu hình & chèn mục lục từ Tiêu đề 1/2/3/4"
                  onClick={onOpenAutoToc}
                />
                <BigBtn
                  icon={<RefreshCw className="w-4 h-4 text-emerald-600" />}
                  label="Cập nhật ML"
                  title="Quét lại các tiêu đề và cập nhật mục lục"
                  onClick={onUpdateAutoToc}
                />
                <BigBtn
                  icon={<ListTree className="w-4 h-4 text-slate-700" />}
                  label="Điều hướng"
                  active={showNavPane}
                  onClick={onToggleNavPane}
                />
              </RibbonGroup>

              <RibbonGroup label="Chú thích chân">
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-blue-700" />}
                  label="Footnote"
                  title="Chèn chú thích chân trang tại con trỏ"
                  onClick={onInsertQuickFootnote}
                />
                <BigBtn
                  icon={<PanelBottom className="w-4 h-4 text-indigo-600" />}
                  label="Endnote"
                  title="Chèn chú thích cuối tài liệu tại con trỏ"
                  onClick={onInsertQuickEndnote}
                />
                <BigBtn
                  icon={<Hash className="w-4 h-4 text-slate-700" />}
                  label="Tùy chọn..."
                  title="Cấu hình kiểu số Footnote / Endnote"
                  onClick={onOpenFootnote}
                />
              </RibbonGroup>

              <RibbonGroup label="Trích dẫn & TLTK">
                <BigBtn
                  icon={<Quote className="w-4 h-4 text-blue-600" />}
                  label={citationsCount > 0 ? `Nguồn (${citationsCount})` : "Nguồn & trích dẫn"}
                  active={citationsOpen}
                  onClick={onToggleCitations}
                />
                <BigBtn
                  icon={<BookOpen className="w-4 h-4 text-emerald-700" />}
                  label="Danh mục TLTK"
                  title="Chèn hoặc cập nhật danh mục Tài liệu tham khảo"
                  onClick={onInsertBibliography}
                />
              </RibbonGroup>

              <RibbonGroup label="Chú thích & Liên kết">
                <BigBtn
                  icon={<Type className="w-4 h-4 text-slate-700" />}
                  label="Caption"
                  title="Chèn chú thích Hình / Bảng / Phương trình"
                  onClick={onOpenCaption}
                />
                <BigBtn
                  icon={<Bookmark className="w-4 h-4 text-indigo-600" />}
                  label="Dấu trang"
                  onClick={onOpenBookmark}
                />
                <BigBtn
                  icon={<BookmarkPlus className="w-4 h-4 text-emerald-600" />}
                  label="Tham chiếu chéo"
                  onClick={onOpenCrossRef}
                />
              </RibbonGroup>

              <RibbonGroup label="Trộn thư">
                <BigBtn
                  icon={<Mail className="w-4 h-4 text-blue-600" />}
                  label={mailMergeCount > 0 ? `Trộn thư (${mailMergeCount})` : "Trộn thư"}
                  title="Trộn thư hàng loạt từ CSV / Excel (.csv, .xlsx)"
                  active={mailMergeOpen}
                  onClick={onToggleMailMerge}
                />
              </RibbonGroup>
            </>
          )}

          {/* ================= REVIEW TAB ================= */}
          {activeRibbon === "review" && (
            <>
              <RibbonGroup label="Kiểm tra">
                <BigBtn
                  icon={<Info className="w-4 h-4 text-blue-600" />}
                  label="Đếm từ"
                  onClick={onOpenProperties}
                />
                <BigBtn
                  icon={<Search className="w-4 h-4 text-slate-600" />}
                  label="Tìm kiếm"
                  onClick={() => onOpenFind(false)}
                />
                <BigBtn
                  icon={<Replace className="w-4 h-4 text-slate-600" />}
                  label="Thay thế"
                  onClick={() => onOpenFind(true)}
                />
              </RibbonGroup>

              <RibbonGroup label="Bình luận">
                <BigBtn
                  icon={<MessageSquarePlus className="w-4 h-4 text-blue-600" />}
                  label="Thêm BL"
                  title="Thêm bình luận mới cho đoạn/chữ đang chọn"
                  onClick={onAddQuickComment}
                />
                <BigBtn
                  icon={<MessageSquare className="w-4 h-4 text-emerald-600" />}
                  label={commentsCount > 0 ? `Bình luận (${commentsCount})` : "Bình luận"}
                  active={commentsOpen}
                  onClick={onToggleComments}
                />
              </RibbonGroup>

              <RibbonGroup label="Theo dõi">
                <BigBtn
                  icon={<FileCheck2 className="w-4 h-4 text-blue-700" />}
                  label={trackChanges ? "Đang theo dõi" : "Theo dõi sửa"}
                  title="Bật/tắt chế độ Track Changes (ghi nhận thêm/xóa)"
                  active={trackChanges}
                  disabled={trackChangesLocked && trackChanges}
                  onClick={onToggleTrackChanges}
                />
                <div className="flex flex-col gap-0.5 px-1">
                  <span className="text-[10px] text-slate-500">Hiển thị:</span>
                  <select
                    value={markupView}
                    onChange={(e) => onChangeMarkupView(e.target.value as MarkupViewMode)}
                    className="h-7 px-1.5 rounded border border-workspace-border text-[11px] bg-white"
                  >
                    <option value="all">Tất cả đánh dấu</option>
                    <option value="none">Không đánh dấu</option>
                    <option value="original">Bản gốc</option>
                  </select>
                </div>
              </RibbonGroup>

              <RibbonGroup label={trackedChangesCount > 0 ? `Thay đổi (${trackedChangesCount})` : "Thay đổi"}>
                <div className="relative">
                  <BigBtn
                    icon={<Check className="w-4 h-4 text-emerald-600" />}
                    label="Chấp nhận"
                    disabled={trackedChangesCount === 0}
                    onClick={(e) => toggleMenu("accept", e)}
                  />
                  {menu === "accept" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={184} className="py-1 text-xs" onClose={closeMenus}>
                      <button
                        type="button"
                        onClick={() => {
                          onAcceptChange(false);
                          closeMenus();
                        }}
                        className="w-full px-3 py-1.5 text-left hover:bg-slate-50"
                      >
                        Chấp nhận thay đổi này
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          onAcceptChange(true);
                          closeMenus();
                        }}
                        className="w-full px-3 py-1.5 text-left hover:bg-slate-50 font-medium text-emerald-700"
                      >
                        Chấp nhận tất cả
                      </button>
                    </RibbonPopover>
                  )}
                </div>
                <div className="relative">
                  <BigBtn
                    icon={<RemoveFormatting className="w-4 h-4 text-rose-600" />}
                    label="Từ chối"
                    disabled={trackedChangesCount === 0}
                    onClick={(e) => toggleMenu("reject", e)}
                  />
                  {menu === "reject" && (
                    <RibbonPopover anchor={menuAnchor} widthPx={184} className="py-1 text-xs" onClose={closeMenus}>
                      <button
                        type="button"
                        onClick={() => {
                          onRejectChange(false);
                          closeMenus();
                        }}
                        className="w-full px-3 py-1.5 text-left hover:bg-slate-50"
                      >
                        Từ chối thay đổi này
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          onRejectChange(true);
                          closeMenus();
                        }}
                        className="w-full px-3 py-1.5 text-left hover:bg-slate-50 font-medium text-rose-700"
                      >
                        Từ chối tất cả
                      </button>
                    </RibbonPopover>
                  )}
                </div>
              </RibbonGroup>

              <RibbonGroup label="So sánh & Bảo vệ">
                <BigBtn
                  icon={<FileDiff className="w-4 h-4 text-indigo-600" />}
                  label="So sánh"
                  title="So sánh hai tệp .docx (Redline)"
                  onClick={onOpenCompare}
                />
                <BigBtn
                  icon={<Lock className="w-4 h-4 text-amber-600" />}
                  label={protectionActive ? "Đang khóa" : "Bảo vệ"}
                  title="Hạn chế chỉnh sửa & mật khẩu bảo vệ"
                  active={protectionActive}
                  onClick={onOpenProtect}
                />
              </RibbonGroup>
            </>
          )}

          {/* ================= VIEW TAB ================= */}
          {activeRibbon === "view" && (
            <>
              <RibbonGroup label="Chế độ xem">
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-workspace-primary" />}
                  label="Bố trí in"
                  active={viewMode === "print"}
                  onClick={() => onChangeViewMode("print")}
                />
                <BigBtn
                  icon={<Maximize2 className="w-4 h-4 text-slate-600" />}
                  label="Rộng tối đa"
                  active={viewMode === "wide"}
                  onClick={() => onChangeViewMode("wide")}
                />
              </RibbonGroup>

              <RibbonGroup label="Hiển thị">
                <BigBtn
                  icon={<Ruler className="w-4 h-4 text-workspace-primary" />}
                  label="Thước kẻ"
                  active={showRuler}
                  onClick={onToggleRuler}
                />
                <BigBtn
                  icon={<Grid className="w-4 h-4 text-slate-600" />}
                  label="Đường lưới bảng"
                  active={showGridlines}
                  onClick={onToggleGridlines}
                />
                <BigBtn
                  icon={<ListTree className="w-4 h-4 text-slate-600" />}
                  label="Mục lục trái"
                  active={showNavPane}
                  onClick={onToggleNavPane}
                />
              </RibbonGroup>

              <RibbonGroup label="Thu phóng">
                <BigBtn
                  icon={<span className="text-xs font-bold">100%</span>}
                  label="Thực tế"
                  onClick={() => onFitZoom("reset")}
                />
                <BigBtn
                  icon={<MoveHorizontal className="w-4 h-4 text-slate-600" />}
                  label="Vừa bề rộng"
                  onClick={() => onFitZoom("width")}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-slate-600" />}
                  label="Vừa trang"
                  onClick={() => onFitZoom("page")}
                />
              </RibbonGroup>
            </>
          )}
        </div>
      )}
    </div>
  );
}
