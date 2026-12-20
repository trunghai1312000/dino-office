import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { EditorContent, useEditor } from "@tiptap/react";
import {
  AlertTriangle,
  FileText,
  FolderOpen,
  LayoutTemplate,
  Loader2,
  Plus,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { Modal } from "@/components/ui/Modal";
import {
  DocxContextMenu,
  type ContextTargetKind,
  type DocxContextMenuState,
} from "@/modules/docx/DocxContextMenu";
import { DocxFindReplaceBar } from "@/modules/docx/DocxFindReplaceBar";
import { DocxNavigationPane } from "@/modules/docx/DocxNavigationPane";
import { DocxRibbon } from "@/modules/docx/DocxRibbon";
import { DocxRuler } from "@/modules/docx/DocxRuler";
import { DocxStatusBar } from "@/modules/docx/DocxStatusBar";
import { FontDialogModal } from "@/modules/docx/FontDialogModal";
import { HeaderFooterModal } from "@/modules/docx/HeaderFooterModal";
import { ImagePropertiesModal } from "@/modules/docx/ImagePropertiesModal";
import { ND30QuickFillModal } from "@/modules/docx/ND30QuickFillModal";
import { PageSetupModal } from "@/modules/docx/PageSetupModal";
import { ParagraphDialogModal } from "@/modules/docx/ParagraphDialogModal";
import { TablePropertiesModal } from "@/modules/docx/TablePropertiesModal";
import { TabsModal } from "@/modules/docx/TabsModal";
import {
  exportHtmlToDocxBytes,
  importDocxBytesToHtml,
} from "@/modules/docx/docxService";
import {
  getStarterHtmlForTemplateId,
  type Nd30TemplateKind,
} from "@/modules/docx/nd30Builder";
import { createPaginationExtension } from "@/modules/docx/paginationPlugin";
import { createDocxExtensions } from "@/modules/docx/tiptapExtensions";
import {
  DEFAULT_DOCX_CONFIG,
  MM_TO_PX,
  getPaperDimensionsMm,
  getPaperDimensionsPx,
  type DocxDocumentConfig,
  type DocxViewMode,
  type FormatPainterSnapshot,
} from "@/modules/docx/types";
import {
  registerTabSerializer,
  unregisterTabSerializer,
} from "@/services/documentBufferStore";
import {
  buildErrorMessage,
  formatFileSize,
  readBytesFromDisk,
} from "@/services/fileService";
import { saveAutosaveDraft } from "@/services/tauriBridge";
import { useAppStore } from "@/store/useAppStore";
import type { DocumentTab } from "@/types";

function looksLikeHtml(str?: string): boolean {
  return Boolean(str && /<[a-z][\s\S]*>/i.test(str));
}

function countWordsAndChars(text: string): { words: number; chars: number } {
  const trimmed = text.trim();
  if (!trimmed) return { words: 0, chars: 0 };
  return {
    words: trimmed.split(/\s+/).filter(Boolean).length,
    chars: trimmed.length,
  };
}

interface DocxEditorPaneProps {
  tab: DocumentTab;
}

function DocxEditorPane({ tab }: DocxEditorPaneProps) {
  const settings = useAppStore((s) => s.settings);
  const updateTabDraftContent = useAppStore((s) => s.updateTabDraftContent);
  const markTabDirty = useAppStore((s) => s.markTabDirty);
  const addToast = useAppStore((s) => s.addToast);

  const [config, setConfig] = useState<DocxDocumentConfig>(DEFAULT_DOCX_CONFIG);
  const [viewMode, setViewMode] = useState<DocxViewMode>("print");
  const [zoomPercent, setZoomPercent] = useState(100);
  const [showRuler, setShowRuler] = useState(true);
  const [showGridlines, setShowGridlines] = useState(true);
  const [showNavPane, setShowNavPane] = useState(false);
  const [showInvisibles, setShowInvisibles] = useState(false);
  const [ribbonCollapsed, setRibbonCollapsed] = useState(false);
  const [formatPainter, setFormatPainter] =
    useState<FormatPainterSnapshot | null>(null);

  const [pageStats, setPageStats] = useState({ pageCount: 1, currentPage: 1 });
  const [textStats, setTextStats] = useState({ words: 0, chars: 0 });
  const [lastAutosavedLabel, setLastAutosavedLabel] = useState<string | null>(
    null
  );
  const [isLoadingDocx, setIsLoadingDocx] = useState(
    Boolean(
      tab.isExistingDiskFile && tab.filePath && !looksLikeHtml(tab.draftContent)
    )
  );
  const [loadError, setLoadError] = useState<string | null>(null);

  // Dialogs & bars
  const [findOpen, setFindOpen] = useState(false);
  const [showReplace, setShowReplace] = useState(false);
  const [nd30ModalOpen, setNd30ModalOpen] = useState(false);
  const [nd30PresetKind, setNd30PresetKind] = useState<
    Nd30TemplateKind | undefined
  >(undefined);
  const [pageSetupOpen, setPageSetupOpen] = useState(false);
  const [fontDialogOpen, setFontDialogOpen] = useState(false);
  const [paragraphDialogOpen, setParagraphDialogOpen] = useState(false);
  const [tabsModalOpen, setTabsModalOpen] = useState(false);
  const [headerFooterOpen, setHeaderFooterOpen] = useState(false);
  const [tablePropsOpen, setTablePropsOpen] = useState(false);
  const [imagePropsOpen, setImagePropsOpen] = useState(false);
  const [propertiesOpen, setPropertiesOpen] = useState(false);
  const [normalizeConfirmOpen, setNormalizeConfirmOpen] = useState(false);
  const [linkModalOpen, setLinkModalOpen] = useState(false);
  const [linkUrlDraft, setLinkUrlDraft] = useState("https://");

  const [ctxMenu, setCtxMenu] = useState<DocxContextMenuState>({
    open: false,
    x: 0,
    y: 0,
    kind: "text",
  });

  const configRef = useRef(config);
  configRef.current = config;
  const viewModeRef = useRef(viewMode);
  viewModeRef.current = viewMode;
  const isHydratingRef = useRef(true);
  const isDirtyRef = useRef(tab.isDirty);
  isDirtyRef.current = tab.isDirty;
  const statsTimerRef = useRef<number | null>(null);
  const painterRef = useRef<FormatPainterSnapshot | null>(null);
  painterRef.current = formatPainter;

  const extensions = useMemo(
    () => [
      ...createDocxExtensions(),
      createPaginationExtension({
        getConfig: () => configRef.current,
        getViewMode: () => viewModeRef.current,
        onStats: (next) => setPageStats(next),
      }),
    ],
    []
  );

  const editor = useEditor({
    extensions,
    content: "<p></p>",
    onUpdate: ({ editor: ed }) => {
      if (isHydratingRef.current) return;
      const html = ed.getHTML();
      updateTabDraftContent(tab.id, html);
      if (statsTimerRef.current !== null) window.clearTimeout(statsTimerRef.current);
      statsTimerRef.current = window.setTimeout(() => {
        setTextStats(countWordsAndChars(ed.getText()));
      }, 150);
    },
    onSelectionUpdate: ({ editor: ed }) => {
      // Apply Format Painter once when user selects target text
      const snap = painterRef.current;
      if (snap && !ed.state.selection.empty) {
        const chain = ed.chain();
        if (snap.fontFamily) chain.setFontFamily(snap.fontFamily);
        if (snap.fontSize) chain.setFontSize(snap.fontSize);
        if (snap.color) chain.setColor(snap.color);
        if (snap.highlight) chain.setHighlight(snap.highlight);
        if (snap.bold !== undefined) {
          if (snap.bold !== ed.isActive("bold")) chain.toggleBold();
        }
        if (snap.italic !== undefined) {
          if (snap.italic !== ed.isActive("italic")) chain.toggleItalic();
        }
        if (snap.underline !== undefined) {
          if (snap.underline !== ed.isActive("underline")) chain.toggleUnderline();
        }
        if (snap.strike !== undefined) {
          if (snap.strike !== ed.isActive("strike")) chain.toggleStrike();
        }
        if (snap.textAlign) chain.setTextAlign(snap.textAlign);
        chain.run();
        setFormatPainter(null);
      }
    },
  });

  useEffect(() => {
    return () => {
      if (statsTimerRef.current !== null) window.clearTimeout(statsTimerRef.current);
    };
  }, []);

  // Register lazy DOCX serializer for Ctrl+S / Save As
  useEffect(() => {
    if (!editor) return;
    registerTabSerializer(tab.id, () =>
      exportHtmlToDocxBytes(editor.getHTML(), {
        config: configRef.current,
        margins: configRef.current.margins,
      })
    );
    return () => unregisterTabSerializer(tab.id);
  }, [editor, tab.id]);

  // Hydrate content from cache, imported .docx, or NĐ30 starter template
  useEffect(() => {
    if (!editor) return;
    let cancelled = false;

    const hydrate = async () => {
      isHydratingRef.current = true;
      setLoadError(null);
      try {
        if (looksLikeHtml(tab.draftContent)) {
          editor.commands.setContent(tab.draftContent!, false);
          setTextStats(countWordsAndChars(editor.getText()));
          setIsLoadingDocx(false);
          return;
        }
        if (tab.isExistingDiskFile && tab.filePath) {
          setIsLoadingDocx(true);
          const bytes = await readBytesFromDisk(tab.filePath);
          if (cancelled) return;
          const imported = await importDocxBytesToHtml(bytes);
          if (cancelled) return;
          editor.commands.setContent(imported.html, false);
          if (imported.configPartial || imported.margins) {
            setConfig((prev) => ({
              ...prev,
              ...imported.configPartial,
              margins: imported.margins ?? imported.configPartial?.margins ?? prev.margins,
            }));
          }
          setTextStats(countWordsAndChars(editor.getText()));
          setIsLoadingDocx(false);
          return;
        }
        const starterHtml = getStarterHtmlForTemplateId(tab.templateId);
        editor.commands.setContent(starterHtml, false);
        setTextStats(countWordsAndChars(editor.getText()));
        setIsLoadingDocx(false);
      } catch (error) {
        if (cancelled) return;
        setLoadError(
          buildErrorMessage(
            error,
            "Không thể đọc tệp .docx từ máy tính. Tệp có thể bị hỏng."
          )
        );
        setIsLoadingDocx(false);
      } finally {
        if (!cancelled) isHydratingRef.current = false;
      }
    };

    void hydrate();
    return () => {
      cancelled = true;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editor, tab.id]);

  // Trigger pagination recalculation whenever config or viewMode changes
  useEffect(() => {
    if (!editor || editor.isDestroyed) return;
    editor.view.dispatch(editor.state.tr.setMeta("vnPaginationRefresh", Date.now()));
  }, [editor, config, viewMode]);

  // Periodic local auto-save draft
  useEffect(() => {
    if (!editor || !settings.autoSaveEnabled) return;
    const intervalMs = Math.max(1, settings.autoSaveIntervalMinutes) * 60 * 1000;
    const timer = window.setInterval(() => {
      if (!isDirtyRef.current) return;
      const now = new Date();
      const payload = JSON.stringify({
        title: tab.title,
        html: editor.getHTML(),
        config: configRef.current,
        savedAt: now.toISOString(),
      });
      void saveAutosaveDraft(tab.id, payload)
        .then(() => {
          setLastAutosavedLabel(
            now.toLocaleTimeString("vi-VN", {
              hour: "2-digit",
              minute: "2-digit",
            })
          );
        })
        .catch(() => undefined);
    }, intervalMs);
    return () => window.clearInterval(timer);
  }, [
    editor,
    settings.autoSaveEnabled,
    settings.autoSaveIntervalMinutes,
    tab.id,
    tab.title,
  ]);

  const handlePastePlainText = useCallback(async () => {
    if (!editor) return;
    try {
      const text = await navigator.clipboard.readText();
      if (text) editor.chain().focus().insertContent(text).run();
    } catch {
      addToast(
        "warning",
        "Không thể đọc bảng tạm",
        "Hãy nhấn Ctrl+Shift+V trực tiếp trong trang soạn thảo."
      );
    }
  }, [editor, addToast]);

  // Keyboard shortcuts: Ctrl+F/H, Ctrl+Shift+V
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const key = e.key.toLowerCase();
      if (key === "f") {
        e.preventDefault();
        setFindOpen(true);
      } else if (key === "h") {
        e.preventDefault();
        setFindOpen(true);
        setShowReplace(true);
      } else if (key === "v" && e.shiftKey) {
        e.preventDefault();
        void handlePastePlainText();
      }
    };
    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [handlePastePlainText]);

  const handleToggleFormatPainter = () => {
    if (!editor) return;
    if (formatPainter) {
      setFormatPainter(null);
      return;
    }
    const ts = editor.getAttributes("textStyle");
    const hl = editor.getAttributes("textHighlight");
    const pAttrs = editor.state.selection.$from.parent.attrs;
    setFormatPainter({
      bold: editor.isActive("bold"),
      italic: editor.isActive("italic"),
      underline: editor.isActive("underline"),
      strike: editor.isActive("strike"),
      fontFamily: (ts.fontFamily as string) || null,
      fontSize: (ts.fontSize as string) || null,
      color: (ts.color as string) || null,
      highlight: (hl.color as string) || null,
      textAlign: (pAttrs.textAlign as string) || null,
    });
    addToast(
      "info",
      "Chế độ sao chép định dạng",
      "Quét chọn đoạn văn bản đích để dán định dạng."
    );
  };

  const handleChangeConfig = useCallback(
    (partial: Partial<DocxDocumentConfig>) => {
      setConfig((prev) => ({ ...prev, ...partial }));
      markTabDirty(tab.id, true);
    },
    [markTabDirty, tab.id]
  );

  const handleApplyNd30Template = (html: string, templateTitle: string) => {
    if (!editor) return;
    editor.commands.setContent(html, true);
    updateTabDraftContent(tab.id, html);
    markTabDirty(tab.id, true);
    setTextStats(countWordsAndChars(editor.getText()));
    addToast(
      "success",
      "Đã áp dụng mẫu Nghị định 30",
      `Đã điền biểu mẫu "${templateTitle}".`
    );
  };

  const handleNormalizeNd30 = () => {
    if (!editor) return;
    const { doc } = editor.state;
    const tr = editor.state.tr;
    doc.forEach((node, pos) => {
      if (node.type.name === "paragraph") {
        tr.setNodeMarkup(pos, undefined, {
          ...node.attrs,
          lineHeight: "1.3",
          spaceAfter: "6pt",
        });
      }
    });
    editor.view.dispatch(tr);
    editor
      .chain()
      .focus()
      .selectAll()
      .setFontFamily("Times New Roman")
      .setFontSize("13pt")
      .setTextSelection(1)
      .run();
    handleChangeConfig({
      paperSize: "A4",
      orientation: "portrait",
      margins: { top: 20, bottom: 20, left: 30, right: 20 },
    });
    setNormalizeConfirmOpen(false);
    addToast(
      "success",
      "Đã chuẩn hóa theo NĐ 30/2020/NĐ-CP",
      "Times New Roman 13pt · Lề 20/20/30/20 mm · Giãn dòng 1.3× (có thể nhấn Ctrl+Z để hoàn tác)."
    );
  };

  const handleFitZoom = (mode: "width" | "page" | "reset") => {
    if (mode === "reset") {
      setZoomPercent(100);
      return;
    }
    const paperPx = getPaperDimensionsPx(config.paperSize, config.orientation);
    if (mode === "width") {
      const available = Math.max(400, window.innerWidth - (showNavPane ? 520 : 300));
      setZoomPercent(Math.max(50, Math.min(180, Math.round((available / paperPx.width) * 100))));
    } else {
      const availH = Math.max(400, window.innerHeight - 230);
      setZoomPercent(Math.max(50, Math.min(150, Math.round((availH / paperPx.height) * 100))));
    }
  };

  const handleContextMenu = (e: React.MouseEvent<HTMLDivElement>) => {
    e.preventDefault();
    const target = e.target as HTMLElement;
    let kind: ContextTargetKind = "text";

    if (target.closest("[data-header-footer]")) {
      kind = "headerFooter";
    } else if (
      target.tagName === "IMG" ||
      target.closest("[data-docx-shape]")
    ) {
      kind = "image";
    } else if (target.closest("table") || editor?.isActive("table")) {
      kind = "table";
    }

    setCtxMenu({
      open: true,
      x: e.clientX,
      y: e.clientY,
      kind,
    });
  };

  const paperMm = getPaperDimensionsMm(config.paperSize, config.orientation);
  const paperPx = getPaperDimensionsPx(config.paperSize, config.orientation);

  if (loadError) {
    return (
      <div className="flex-1 flex items-center justify-center p-8">
        <EmptyState
          className="max-w-lg w-full"
          icon={<AlertTriangle className="w-6 h-6 text-status-danger" />}
          title="Không thể mở tệp .docx"
          description={loadError}
        />
      </div>
    );
  }

  const showPage1Header =
    config.headerText || (config.pageNumberEnabled && config.pageNumberPosition === "top");
  const showPage1Footer =
    !config.differentFirstPage &&
    (config.footerText ||
      (config.pageNumberEnabled && config.pageNumberPosition === "bottom"));

  return (
    <div className="flex-1 flex flex-col min-h-0">
      {/* Dynamic @page CSS matching configured paper size, orientation & margins for Print/PDF */}
      <style>{`@media print { @page { size: ${paperMm.width}mm ${paperMm.height}mm; margin: ${config.margins.top}mm ${config.margins.right}mm ${config.margins.bottom}mm ${config.margins.left}mm; } }`}</style>

      <DocxRibbon
        editor={editor}
        activeTab={tab}
        config={config}
        viewMode={viewMode}
        showRuler={showRuler}
        showGridlines={showGridlines}
        showNavPane={showNavPane}
        showInvisibles={showInvisibles}
        formatPainterActive={Boolean(formatPainter)}
        collapsed={ribbonCollapsed}
        onToggleCollapsed={() => setRibbonCollapsed((v) => !v)}
        onChangeConfig={handleChangeConfig}
        onChangeViewMode={setViewMode}
        onToggleRuler={() => setShowRuler((v) => !v)}
        onToggleGridlines={() => setShowGridlines((v) => !v)}
        onToggleNavPane={() => setShowNavPane((v) => !v)}
        onToggleInvisibles={() => setShowInvisibles((v) => !v)}
        onToggleFormatPainter={handleToggleFormatPainter}
        onOpenFind={(sr) => {
          setFindOpen(true);
          setShowReplace(sr);
        }}
        onOpenFontDialog={() => setFontDialogOpen(true)}
        onOpenParagraphDialog={() => setParagraphDialogOpen(true)}
        onOpenPageSetup={() => setPageSetupOpen(true)}
        onOpenHeaderFooter={() => setHeaderFooterOpen(true)}
        onOpenNd30Modal={(kind) => {
          setNd30PresetKind(kind);
          setNd30ModalOpen(true);
        }}
        onOpenProperties={() => setPropertiesOpen(true)}
        onNormalizeNd30={() => setNormalizeConfirmOpen(true)}
        onInsertLink={() => {
          const prev = (editor?.getAttributes("docxLink").href as string) || "https://";
          setLinkUrlDraft(prev);
          setLinkModalOpen(true);
        }}
        onPastePlainText={() => void handlePastePlainText()}
        onFitZoom={handleFitZoom}
      />

      <DocxFindReplaceBar
        editor={editor}
        open={findOpen}
        showReplace={showReplace}
        onToggleReplace={() => setShowReplace((v) => !v)}
        onClose={() => setFindOpen(false)}
      />

      <div className="flex-1 flex min-h-0 overflow-hidden">
        <DocxNavigationPane
          editor={editor}
          open={showNavPane}
          onClose={() => setShowNavPane(false)}
        />

        {isLoadingDocx ? (
          <div className="flex-1 flex flex-col items-center justify-center gap-3 text-workspace-muted">
            <Loader2 className="w-6 h-6 animate-spin text-workspace-primary" />
            <p className="text-xs font-medium">
              Đang nhập nội dung văn bản (.docx)...
            </p>
          </div>
        ) : (
          <div className="flex-1 overflow-auto bg-workspace-bg">
            {showRuler && viewMode === "print" && (
              <DocxRuler
                editor={editor}
                config={config}
                zoomPercent={zoomPercent}
                onChangeMargins={(nextMargins) =>
                  handleChangeConfig({ margins: nextMargins })
                }
                onOpenPageSetup={() => setPageSetupOpen(true)}
                onOpenTabsModal={() => setTabsModalOpen(true)}
              />
            )}

            <div className="px-4 sm:px-6 py-5">
              <div
                onContextMenu={handleContextMenu}
                style={{
                  zoom: zoomPercent / 100,
                  width: viewMode === "print" ? `${paperPx.width}px` : "100%",
                  maxWidth: viewMode === "print" ? `${paperPx.width}px` : "1180px",
                  minHeight: viewMode === "print" ? `${paperPx.height}px` : "720px",
                  paddingTop: `${Math.round(config.margins.top * MM_TO_PX)}px`,
                  paddingBottom: `${Math.round(config.margins.bottom * MM_TO_PX)}px`,
                  paddingLeft: `${Math.round(config.margins.left * MM_TO_PX)}px`,
                  paddingRight: `${Math.round(config.margins.right * MM_TO_PX)}px`,
                  columnCount: viewMode === "wide" ? config.columns : undefined,
                  columnGap: config.columns > 1 ? "28px" : undefined,
                }}
                className={`vn-docx-print-sheet vn-docx-editor relative mx-auto mb-10 h-auto bg-white border border-workspace-border rounded-sm shadow-sheet transition-[padding] duration-150 ${
                  showGridlines ? "vn-show-gridlines" : "vn-hide-gridlines"
                } ${showInvisibles ? "vn-show-invisibles" : ""} ${
                  formatPainter ? "cursor-crosshair" : ""
                }`}
              >
                {/* Page 1 Header indicator (editable via double/right click) */}
                {showPage1Header && viewMode === "print" && (
                  <div
                    data-header-footer="header"
                    onDoubleClick={() => setHeaderFooterOpen(true)}
                    style={{
                      top: `${Math.max(10, Math.round(config.margins.top * MM_TO_PX * 0.35))}px`,
                      left: `${Math.round(config.margins.left * MM_TO_PX)}px`,
                      right: `${Math.round(config.margins.right * MM_TO_PX)}px`,
                    }}
                    className={`no-print absolute text-[10px] text-slate-500 cursor-pointer hover:text-workspace-primary vn-hf-align-${config.pageNumberAlign} flex items-center gap-2`}
                  >
                    {config.headerText && <span>{config.headerText}</span>}
                    {config.pageNumberEnabled && config.pageNumberPosition === "top" && (
                      <span>
                        {config.pageNumberFormat === "page-of-total"
                          ? `Trang 1 / ${pageStats.pageCount}`
                          : "1"}
                      </span>
                    )}
                  </div>
                )}

                <div
                  style={{
                    columnCount: viewMode === "print" && config.columns > 1 ? config.columns : undefined,
                    columnGap: config.columns > 1 ? "24px" : undefined,
                  }}
                >
                  <EditorContent editor={editor} />
                </div>

                {/* Page 1 Footer (hidden by default when differentFirstPage = true — chuẩn NĐ30) */}
                {showPage1Footer && viewMode === "print" && pageStats.pageCount === 1 && (
                  <div
                    data-header-footer="footer"
                    onDoubleClick={() => setHeaderFooterOpen(true)}
                    style={{
                      bottom: `${Math.max(12, Math.round(config.margins.bottom * MM_TO_PX * 0.35))}px`,
                      left: `${Math.round(config.margins.left * MM_TO_PX)}px`,
                      right: `${Math.round(config.margins.right * MM_TO_PX)}px`,
                    }}
                    className={`no-print absolute text-[10px] text-slate-500 cursor-pointer hover:text-workspace-primary vn-hf-align-${config.pageNumberAlign} flex items-center gap-2`}
                  >
                    {config.footerText && <span>{config.footerText}</span>}
                    {config.pageNumberEnabled &&
                      config.pageNumberPosition === "bottom" && (
                        <span>
                          {config.pageNumberFormat === "page-of-total"
                            ? `Trang 1 / ${pageStats.pageCount}`
                            : "1"}
                        </span>
                      )}
                  </div>
                )}
              </div>
            </div>
          </div>
        )}
      </div>

      <DocxStatusBar
        currentPage={pageStats.currentPage}
        pageCount={pageStats.pageCount}
        words={textStats.words}
        chars={textStats.chars}
        config={config}
        viewMode={viewMode}
        zoomPercent={zoomPercent}
        lastAutosavedLabel={lastAutosavedLabel}
        onChangeViewMode={setViewMode}
        onChangeZoom={setZoomPercent}
        onOpenPageSetup={() => setPageSetupOpen(true)}
      />

      {/* Right-click Context Menu */}
      <DocxContextMenu
        state={ctxMenu}
        editor={editor}
        onClose={() => setCtxMenu((prev) => ({ ...prev, open: false }))}
        onPastePlainText={() => void handlePastePlainText()}
        onOpenFontDialog={() => setFontDialogOpen(true)}
        onOpenParagraphDialog={() => setParagraphDialogOpen(true)}
        onOpenTableProperties={() => setTablePropsOpen(true)}
        onOpenImageProperties={() => setImagePropsOpen(true)}
        onOpenHeaderFooter={() => setHeaderFooterOpen(true)}
        onOpenPageSetup={() => setPageSetupOpen(true)}
        onInsertLink={() => {
          const prev = (editor?.getAttributes("docxLink").href as string) || "https://";
          setLinkUrlDraft(prev);
          setLinkModalOpen(true);
        }}
      />

      {/* Dialogs */}
      <FontDialogModal
        open={fontDialogOpen}
        editor={editor}
        onClose={() => setFontDialogOpen(false)}
      />
      <ParagraphDialogModal
        open={paragraphDialogOpen}
        editor={editor}
        onClose={() => setParagraphDialogOpen(false)}
        onOpenTabsModal={() => setTabsModalOpen(true)}
      />
      <TabsModal
        open={tabsModalOpen}
        editor={editor}
        onClose={() => setTabsModalOpen(false)}
      />
      <HeaderFooterModal
        open={headerFooterOpen}
        config={config}
        onClose={() => setHeaderFooterOpen(false)}
        onApply={handleChangeConfig}
      />
      <TablePropertiesModal
        open={tablePropsOpen}
        editor={editor}
        onClose={() => setTablePropsOpen(false)}
      />
      <ImagePropertiesModal
        open={imagePropsOpen}
        editor={editor}
        onClose={() => setImagePropsOpen(false)}
      />
      <ND30QuickFillModal
        open={nd30ModalOpen}
        initialKind={nd30PresetKind}
        onClose={() => setNd30ModalOpen(false)}
        onApply={handleApplyNd30Template}
      />
      <PageSetupModal
        open={pageSetupOpen}
        config={config}
        onClose={() => setPageSetupOpen(false)}
        onApply={(partial) => {
          handleChangeConfig(partial);
          addToast("info", "Đã cập nhật thiết lập trang");
        }}
      />

      {/* Hyperlink modal */}
      <Modal
        open={linkModalOpen}
        title="Chèn / sửa đường liên kết"
        onClose={() => setLinkModalOpen(false)}
        footer={
          <>
            <Button
              variant="ghost"
              size="sm"
              className="mr-auto text-status-danger"
              onClick={() => {
                editor?.chain().focus().unsetDocxLink().run();
                setLinkModalOpen(false);
              }}
            >
              Gỡ liên kết
            </Button>
            <Button variant="secondary" size="sm" onClick={() => setLinkModalOpen(false)}>
              Hủy
            </Button>
            <Button
              variant="primary"
              size="sm"
              onClick={() => {
                const url = linkUrlDraft.trim();
                if (url) editor?.chain().focus().setDocxLink(url).run();
                setLinkModalOpen(false);
              }}
            >
              Áp dụng
            </Button>
          </>
        }
      >
        <input
          type="url"
          value={linkUrlDraft}
          onChange={(e) => setLinkUrlDraft(e.target.value)}
          placeholder="https://example.com"
          className="w-full h-9 px-3 rounded-lg border border-workspace-border text-xs"
        />
      </Modal>

      {/* Document properties modal */}
      <Modal
        open={propertiesOpen}
        title="Thuộc tính tài liệu"
        onClose={() => setPropertiesOpen(false)}
        footer={
          <Button variant="primary" size="sm" onClick={() => setPropertiesOpen(false)}>
            Đóng
          </Button>
        }
      >
        <div className="grid grid-cols-2 gap-3 text-xs">
          <div>
            <div className="text-workspace-muted">Tên tệp</div>
            <div className="font-semibold text-workspace-ink break-words">{tab.title}</div>
          </div>
          <div>
            <div className="text-workspace-muted">Dung lượng</div>
            <div className="font-semibold text-workspace-ink tabular-nums">
              {formatFileSize(tab.sizeBytes)}
            </div>
          </div>
          <div>
            <div className="text-workspace-muted">Số trang / Số từ</div>
            <div className="font-semibold text-workspace-ink tabular-nums">
              {pageStats.pageCount} trang · {textStats.words} từ · {textStats.chars} ký tự
            </div>
          </div>
          <div>
            <div className="text-workspace-muted">Lần lưu gần nhất</div>
            <div className="font-semibold text-workspace-ink">
              {tab.lastSavedAt
                ? new Date(tab.lastSavedAt).toLocaleString("vi-VN")
                : "Chưa lưu xuống ổ đĩa"}
            </div>
          </div>
          <div className="col-span-2">
            <div className="text-workspace-muted">Đường dẫn</div>
            <div className="font-medium text-workspace-ink break-all">
              {tab.filePath || "(Bản nháp mới)"}
            </div>
          </div>
        </div>
      </Modal>

      {/* Normalize NĐ30 confirm modal */}
      <Modal
        open={normalizeConfirmOpen}
        title="Chuẩn hóa nhanh toàn văn bản theo NĐ30?"
        description="Hành động này sẽ đặt phông Times New Roman 13pt, khổ A4 dọc, lề 20/20/30/20 mm, giãn dòng 1.3× và cách sau đoạn 6pt. Bạn có thể nhấn Ctrl+Z để hoàn tác."
        onClose={() => setNormalizeConfirmOpen(false)}
        footer={
          <>
            <Button
              variant="secondary"
              size="sm"
              onClick={() => setNormalizeConfirmOpen(false)}
            >
              Hủy
            </Button>
            <Button variant="primary" size="sm" onClick={handleNormalizeNd30}>
              Chuẩn hóa ngay
            </Button>
          </>
        }
      />
    </div>
  );
}

export default function DocxModule() {
  const openTabs = useAppStore((s) => s.openTabs);
  const activeTabId = useAppStore((s) => s.activeTabId);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const setActiveView = useAppStore((s) => s.setActiveView);

  const activeTab =
    openTabs.find((t) => t.id === activeTabId && t.moduleType === "docx") ??
    openTabs.find((t) => t.moduleType === "docx") ??
    null;

  if (!activeTab) {
    return (
      <div className="flex-1 flex items-center justify-center p-8">
        <EmptyState
          className="max-w-lg w-full"
          icon={<FileText className="w-6 h-6" />}
          title="Chưa có tài liệu văn bản nào đang mở"
          description="Mở tệp .docx từ máy tính hoặc tạo văn bản mới với giao diện Ribbon chuẩn MS Word và biểu mẫu Nghị định 30/2020/NĐ-CP."
          action={
            <>
              <Button
                variant="primary"
                size="sm"
                icon={<FolderOpen className="w-4 h-4" />}
                onClick={() => void openFromDisk()}
              >
                Mở tệp .docx
              </Button>
              <Button
                variant="secondary"
                size="sm"
                icon={<Plus className="w-4 h-4" />}
                onClick={() => createNewDocument("docx")}
              >
                Tạo mới
              </Button>
              <Button
                variant="ghost"
                size="sm"
                icon={<LayoutTemplate className="w-4 h-4" />}
                onClick={() => setActiveView("templates")}
              >
                Chọn mẫu NĐ30
              </Button>
            </>
          }
        />
      </div>
    );
  }

  return <DocxEditorPane key={activeTab.id} tab={activeTab} />;
}
