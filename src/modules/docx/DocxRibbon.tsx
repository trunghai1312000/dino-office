import { useState, type ReactNode } from "react";
import type { Editor } from "@tiptap/react";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  ArrowRight,
  Bold,
  Calendar,
  ChevronDown,
  ChevronUp,
  Circle,
  Clipboard,
  Columns3,
  Copy,
  FileCheck2,
  FilePlus2,
  FileText,
  FolderOpen,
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
  Maximize2,
  Minus,
  MoveHorizontal,
  Paintbrush,
  Palette,
  PanelBottom,
  Pilcrow,
  Plus,
  Printer,
  Redo2,
  RemoveFormatting,
  Replace,
  Ruler,
  Save,
  Scissors,
  Search,
  Shapes,
  Sparkles,
  Square,
  Strikethrough,
  Subscript,
  Superscript,
  Table2,
  Type,
  Underline,
  Undo2,
} from "lucide-react";
import type { DocxShapeType } from "@/modules/docx/ShapeNodeView";
import {
  PAGE_MARGIN_PRESETS,
  buildNd30DangBoBlock,
  buildNd30QuocHieuBlock,
  buildNd30SignatureBlock,
  type Nd30TemplateKind,
} from "@/modules/docx/nd30Builder";
import type {
  DocxDocumentConfig,
  DocxViewMode,
  PaperSize,
} from "@/modules/docx/types";
import { buildErrorMessage, pickSignatureImage } from "@/services/fileService";
import { revealFileInFolder } from "@/services/tauriBridge";
import { useAppStore } from "@/store/useAppStore";
import type { DocumentTab } from "@/types";

export type RibbonTabId =
  | "file"
  | "home"
  | "insert"
  | "layout"
  | "nd30"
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
  onToggleCollapsed: () => void;
  onChangeConfig: (partial: Partial<DocxDocumentConfig>) => void;
  onChangeViewMode: (mode: DocxViewMode) => void;
  onToggleRuler: () => void;
  onToggleGridlines: () => void;
  onToggleNavPane: () => void;
  onToggleInvisibles: () => void;
  onToggleFormatPainter: () => void;
  onOpenFind: (showReplace: boolean) => void;
  onOpenFontDialog: () => void;
  onOpenParagraphDialog: () => void;
  onOpenPageSetup: () => void;
  onOpenHeaderFooter: () => void;
  onOpenNd30Modal: (preset?: Nd30TemplateKind) => void;
  onOpenProperties: () => void;
  onNormalizeNd30: () => void;
  onInsertLink: () => void;
  onPastePlainText: () => void;
  onFitZoom: (mode: "width" | "page" | "reset") => void;
}

const TABS: Array<{ id: RibbonTabId; label: string }> = [
  { id: "file", label: "Tệp" },
  { id: "home", label: "Trang đầu" },
  { id: "insert", label: "Chèn" },
  { id: "layout", label: "Bố cục" },
  { id: "nd30", label: "Mẫu NĐ30" },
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
  { type: "line-short", label: "Gạch ngắn NĐ30", icon: Minus },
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

function RibbonGroup({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="flex flex-col justify-between px-2.5 border-r border-slate-200/90 last:border-r-0 shrink-0">
      <div className="flex items-center gap-1 min-h-[48px]">{children}</div>
      <span className="text-[10px] text-slate-400 text-center leading-none pt-0.5 select-none">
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
  onClick: () => void;
  children: ReactNode;
}) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      disabled={disabled}
      onClick={onClick}
      className={`h-7 min-w-[26px] px-1.5 rounded flex items-center justify-center gap-1 text-[11px] font-medium transition-colors disabled:opacity-35 disabled:cursor-not-allowed ${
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
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      title={title ?? label}
      disabled={disabled}
      onClick={onClick}
      className={`h-[48px] px-2 rounded-lg flex flex-col items-center justify-center gap-1 text-[10px] font-medium leading-tight whitespace-nowrap transition-colors disabled:opacity-35 disabled:cursor-not-allowed ${
        active
          ? "bg-blue-50 text-workspace-primary ring-1 ring-blue-200"
          : "text-workspace-ink hover:bg-slate-100"
      }`}
    >
      <span className="shrink-0">{icon}</span>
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
  onToggleCollapsed,
  onChangeConfig,
  onChangeViewMode,
  onToggleRuler,
  onToggleGridlines,
  onToggleNavPane,
  onToggleInvisibles,
  onToggleFormatPainter,
  onOpenFind,
  onOpenFontDialog,
  onOpenParagraphDialog,
  onOpenPageSetup,
  onOpenHeaderFooter,
  onOpenNd30Modal,
  onOpenProperties,
  onNormalizeNd30,
  onInsertLink,
  onPastePlainText,
  onFitZoom,
}: DocxRibbonProps) {
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const openRecentFile = useAppStore((s) => s.openRecentFile);
  const recentFiles = useAppStore((s) => s.recentFiles);
  const saveActiveTab = useAppStore((s) => s.saveActiveTab);
  const settings = useAppStore((s) => s.settings);
  const updateSettings = useAppStore((s) => s.updateSettings);
  const addToast = useAppStore((s) => s.addToast);

  const [activeRibbon, setActiveRibbon] = useState<RibbonTabId>("home");
  const [menu, setMenu] = useState<string | null>(null);
  const [tableHover, setTableHover] = useState({ rows: 3, cols: 3 });
  const [fontSizeDraft, setFontSizeDraft] = useState<string | null>(null);

  const toggleMenu = (name: string) =>
    setMenu((prev) => (prev === name ? null : name));
  const closeMenus = () => setMenu(null);

  const currentFont =
    (editor?.getAttributes("textStyle").fontFamily as string | undefined) ||
    "Times New Roman";
  const currentFontSizeRaw =
    (editor?.getAttributes("textStyle").fontSize as string | undefined) || "13pt";
  const currentFontSizeNum = currentFontSizeRaw.replace("pt", "");
  const currentColor =
    (editor?.getAttributes("textStyle").color as string | undefined) || "#0F172A";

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

  const currentBlockStyle = editor?.isActive("heading", { level: 1 })
    ? "h1"
    : editor?.isActive("heading", { level: 2 })
      ? "h2"
      : editor?.isActive("heading", { level: 3 })
        ? "h3"
        : editor?.isActive("blockquote")
          ? "blockquote"
          : "p";

  const recentDocx = recentFiles.filter((f) => f.fileType === "docx").slice(0, 6);

  return (
    <div className="no-print shrink-0 relative z-30 bg-white border-b border-workspace-border select-none">
      {menu && <div className="fixed inset-0 z-30" onClick={closeMenus} />}

      {/* Tab Header Strip */}
      <div className="h-8 px-3 border-b border-slate-100 flex items-center justify-between gap-2">
        <div className="flex items-center gap-0.5 overflow-x-auto">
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
                className={`relative h-8 px-3 text-xs font-medium transition-colors whitespace-nowrap ${
                  active
                    ? "text-workspace-primary font-semibold"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                {tab.label}
                {active && !collapsed && (
                  <span className="absolute left-2 right-2 bottom-0 h-[2px] rounded-t bg-workspace-primary" />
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
          className="h-6 px-1.5 rounded text-slate-400 hover:text-workspace-ink hover:bg-slate-100 flex items-center gap-1 text-[10px]"
        >
          {collapsed ? (
            <ChevronDown className="w-3.5 h-3.5" />
          ) : (
            <ChevronUp className="w-3.5 h-3.5" />
          )}
        </button>
      </div>

      {/* Ribbon Body */}
      {!collapsed && (
        <div className="px-2 py-1.5 flex items-stretch gap-0 overflow-x-auto min-h-[70px]">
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
              </RibbonGroup>

              <RibbonGroup label="Gần đây & Thư mục">
                <div className="relative">
                  <BigBtn
                    icon={<FileText className="w-4 h-4 text-slate-600" />}
                    label="Gần đây"
                    onClick={() => toggleMenu("recent")}
                  />
                  {menu === "recent" && (
                    <div className="fixed sm:absolute left-0 mt-1 z-50 w-64 bg-white border border-workspace-border rounded-lg shadow-xl py-1 text-xs">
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
                    </div>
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
                      className="h-6 w-32 px-1.5 rounded border border-workspace-border bg-white text-[11px] text-workspace-ink focus:outline-none"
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
                        onClick={() => toggleMenu("case")}
                      >
                        <span className="text-[11px] font-semibold">Aa</span>
                      </SmallBtn>
                      {menu === "case" && (
                        <div className="absolute left-0 mt-1 z-50 w-40 bg-white border border-workspace-border rounded-lg shadow-xl py-1 text-xs">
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
                        </div>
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
                        onClick={() => toggleMenu("fontColor")}
                      >
                        <Palette className="w-3.5 h-3.5" />
                        <span
                          className="w-2 h-1 rounded-sm"
                          style={{ backgroundColor: currentColor }}
                        />
                      </SmallBtn>
                      {menu === "fontColor" && (
                        <div className="absolute left-0 mt-1 z-50 w-44 bg-white border border-workspace-border rounded-lg shadow-xl p-2">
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
                        </div>
                      )}
                    </div>
                    <div className="relative">
                      <SmallBtn
                        title="Tô nền chữ"
                        active={editor.isActive("textHighlight")}
                        onClick={() => toggleMenu("highlight")}
                      >
                        <Highlighter className="w-3.5 h-3.5" />
                      </SmallBtn>
                      {menu === "highlight" && (
                        <div className="absolute left-0 mt-1 z-50 w-44 bg-white border border-workspace-border rounded-lg shadow-xl p-2">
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
                        </div>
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
                      title="Thụt đầu dòng 1.27cm (NĐ30)"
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
                        onClick={() => toggleMenu("spacing")}
                      >
                        <span className="text-[10px] font-semibold">↕</span>
                      </SmallBtn>
                      {menu === "spacing" && (
                        <div className="absolute left-0 mt-1 z-50 w-36 bg-white border border-workspace-border rounded-lg shadow-xl py-1 text-xs">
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
                        </div>
                      )}
                    </div>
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
                <select
                  value={currentBlockStyle}
                  onChange={(e) => {
                    const v = e.target.value;
                    const chain = editor.chain().focus();
                    if (v === "h1") chain.setHeading({ level: 1 }).run();
                    else if (v === "h2") chain.setHeading({ level: 2 }).run();
                    else if (v === "h3") chain.setHeading({ level: 3 }).run();
                    else if (v === "blockquote") chain.toggleBlockquote().run();
                    else chain.setParagraph().run();
                  }}
                  aria-label="Kiểu dáng đoạn văn"
                  className="h-8 px-2 rounded-md border border-workspace-border bg-white text-xs text-workspace-ink focus:outline-none"
                >
                  <option value="p">Bình thường</option>
                  <option value="h1">Tiêu đề 1 (A.)</option>
                  <option value="h2">Tiêu đề 2 (I.)</option>
                  <option value="h3">Tiêu đề 3 (1.)</option>
                  <option value="blockquote">Trích dẫn</option>
                </select>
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
                    onClick={() => toggleMenu("tableGrid")}
                  />
                  {menu === "tableGrid" && (
                    <div className="absolute left-0 mt-1 z-50 w-52 bg-white border border-workspace-border rounded-lg shadow-xl p-2 text-xs">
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
                    </div>
                  )}
                </div>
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
                    onClick={() => toggleMenu("shapes")}
                  />
                  {menu === "shapes" && (
                    <div className="absolute left-0 mt-1 z-50 w-52 bg-white border border-workspace-border rounded-lg shadow-xl py-1 text-xs">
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
                    </div>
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
                <div className="relative">
                  <BigBtn
                    icon={<Plus className="w-4 h-4 text-slate-700" />}
                    label="Ký tự đặc biệt"
                    onClick={() => toggleMenu("symbols")}
                  />
                  {menu === "symbols" && (
                    <div className="absolute left-0 mt-1 z-50 w-56 bg-white border border-workspace-border rounded-lg shadow-xl p-2">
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
                    </div>
                  )}
                </div>
                <BigBtn
                  icon={<Calendar className="w-4 h-4 text-slate-600" />}
                  label="Ngày hôm nay"
                  onClick={() => {
                    const now = new Date();
                    const d = String(now.getDate()).padStart(2, "0");
                    const m = String(now.getMonth() + 1).padStart(2, "0");
                    editor
                      .chain()
                      .focus()
                      .insertContent(`ngày ${d} tháng ${m} năm ${now.getFullYear()}`)
                      .run();
                  }}
                />
              </RibbonGroup>

              <RibbonGroup label="Đầu / Chân trang">
                <BigBtn
                  icon={<PanelBottom className="w-4 h-4 text-workspace-primary" />}
                  label="Header / Footer"
                  onClick={onOpenHeaderFooter}
                />
                <BigBtn
                  icon={<Hash className="w-4 h-4 text-workspace-primary" />}
                  label="Số trang"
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
                    onClick={() => toggleMenu("margins")}
                  />
                  {menu === "margins" && (
                    <div className="absolute left-0 mt-1 z-50 w-64 bg-white border border-workspace-border rounded-lg shadow-xl py-1 text-xs">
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
                    </div>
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
              </RibbonGroup>
            </>
          )}

          {/* ================= ND30 TAB ================= */}
          {activeRibbon === "nd30" && editor && (
            <>
              <RibbonGroup label="Chèn khối tiêu đề (không viền)">
                <BigBtn
                  icon={<LayoutTemplate className="w-4 h-4 text-workspace-primary" />}
                  label="Quốc hiệu - CQ"
                  onClick={() => {
                    editor.chain().focus().insertContent(buildNd30QuocHieuBlock()).run();
                    addToast("success", "Đã chèn khối Quốc hiệu – Tiêu ngữ");
                  }}
                />
                <BigBtn
                  icon={<LayoutTemplate className="w-4 h-4 text-red-600" />}
                  label="Tiêu đề Đảng"
                  onClick={() => {
                    editor.chain().focus().insertContent(buildNd30DangBoBlock()).run();
                    addToast("success", "Đã chèn khối Tiêu đề Đảng");
                  }}
                />
                <BigBtn
                  icon={<FileCheck2 className="w-4 h-4 text-slate-700" />}
                  label="Chữ ký / Nơi nhận"
                  onClick={() => {
                    editor.chain().focus().insertContent(buildNd30SignatureBlock()).run();
                    addToast("success", "Đã chèn khối Nơi nhận & Chữ ký");
                  }}
                />
              </RibbonGroup>

              <RibbonGroup label="Biểu mẫu dựng sẵn">
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-workspace-primary" />}
                  label="Công văn"
                  onClick={() => onOpenNd30Modal("nd30-cong-van")}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-workspace-primary" />}
                  label="Tờ trình"
                  onClick={() => onOpenNd30Modal("nd30-to-trinh")}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-workspace-primary" />}
                  label="Quyết định"
                  onClick={() => onOpenNd30Modal("nd30-quyet-dinh")}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-workspace-primary" />}
                  label="Báo cáo"
                  onClick={() => onOpenNd30Modal("nd30-bao-cao")}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-red-600" />}
                  label="Kiểm điểm"
                  onClick={() => onOpenNd30Modal("nd30-ban-kiem-diem")}
                />
                <BigBtn
                  icon={<FileText className="w-4 h-4 text-workspace-primary" />}
                  label="Biên bản"
                  onClick={() => onOpenNd30Modal("nd30-bien-ban-hop")}
                />
              </RibbonGroup>

              <RibbonGroup label="Chuẩn hóa">
                <BigBtn
                  icon={<Sparkles className="w-4 h-4 text-amber-600" />}
                  label="Chuẩn hóa NĐ30"
                  title="Đặt Times New Roman 13pt, lề 20/20/30/20mm, giãn dòng 1.3 và thụt đầu dòng 1.27cm"
                  onClick={onNormalizeNd30}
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
