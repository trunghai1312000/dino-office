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
import type { CommentInfo, DocProtection, DocumentProperties } from "@/engines/docx-engine";
import { DocxCommentsPane } from "@/modules/docx/DocxCommentsPane";
import {
  deleteParsedDocForTab,
  exportDocxWithBytePreservingPatch,
} from "@/modules/docx/docxEngineBridge";
import { DocxFindReplaceBar } from "@/modules/docx/DocxFindReplaceBar";
import { DocxNavigationPane } from "@/modules/docx/DocxNavigationPane";
import { DocxRibbon } from "@/modules/docx/DocxRibbon";
import { DocxRuler } from "@/modules/docx/DocxRuler";
import { DocxStatusBar } from "@/modules/docx/DocxStatusBar";
import { FontDialogModal } from "@/modules/docx/FontDialogModal";
import { HeaderFooterModal } from "@/modules/docx/HeaderFooterModal";
import { ImagePropertiesModal } from "@/modules/docx/ImagePropertiesModal";
import { PageSetupModal } from "@/modules/docx/PageSetupModal";
import { ParagraphDialogModal } from "@/modules/docx/ParagraphDialogModal";
import { TablePropertiesModal } from "@/modules/docx/TablePropertiesModal";
import { TabsModal } from "@/modules/docx/TabsModal";
import {
  BordersShadingDialog,
  PageBorderDialog,
  WatermarkDialog,
} from "@/modules/docx/features/DesignDialogs";
import {
  DateTimeDialog,
  DropCapDialog,
  IconsDialog,
} from "@/modules/docx/features/InsertDialogs";
import { SaveTemplateModal } from "@/modules/docx/features/SaveTemplateModal";
import { BulletsNumberingDialog } from "@/modules/docx/features/BulletsNumberingDialog";
import { CitationsPane } from "@/modules/docx/features/CitationsPane";
import {
  EquationModal,
  type EquationEditTarget,
} from "@/modules/docx/features/EquationModal";
import { PageNoteAreas } from "@/modules/docx/features/PageNoteAreas";
import {
  AutoTocDialog,
  BookmarkDialog,
  CaptionDialog,
  CrossReferenceDialog,
  FootnoteDialog,
} from "@/modules/docx/features/ReferenceDialogs";
import {
  TableFormulaDialog,
  TableSortDialog,
} from "@/modules/docx/features/TableToolsDialogs";
import { CompareDocumentsDialog } from "@/modules/docx/features/CompareDocumentsDialog";
import {
  HeaderFooterArea,
  type HfVariant,
} from "@/modules/docx/features/HeaderFooterArea";
import { InkOverlay } from "@/modules/docx/features/InkOverlay";
import { ShapeDrawOverlay } from "@/modules/docx/features/ShapeDrawOverlay";
import type { DocxShapeType } from "@/modules/docx/ShapeNodeView";
import { MailMergePanel } from "@/modules/docx/features/MailMergePanel";
import { ProtectDocumentDialog } from "@/modules/docx/features/ProtectDocumentDialog";
import {
  buildBatchMergedZipBytes,
  buildCombinedMergedHtml,
  type MergeData,
} from "@/modules/docx/features/mailMergeEngine";
import type { InkStroke, InkTool } from "@/modules/docx/features/inkEngine";
import {
  acceptAllTrackedChanges,
  acceptTrackedChangeRange,
  collectTrackedChanges,
  findTrackedChangeAtCursor,
  makeInitials,
  makeNextCommentId,
  rejectAllTrackedChanges,
  rejectTrackedChangeRange,
  type MarkupViewMode,
} from "@/modules/docx/features/reviewEngine";
import {
  buildAutoTocHtml,
  buildBibliographyHtml,
  buildCitationInlineHtml,
  collectTocHeadings,
  formatCitation,
  citationInstruction,
  formatNoteMarker,
  type CitationStyleId,
  type DocxNoteItem,
  type DocxNoteKind,
  type NoteNumberFormat,
  type SourceInfo,
  type TocStyleId,
} from "@/modules/docx/features/referenceEngine";
import { buildThemeCssVars } from "@/modules/docx/features/designPresets";
import {
  exportHtmlToDocxBytes,
  importDocxBytesToHtml,
  loadDocxTabBytes,
} from "@/modules/docx/docxService";
import { createPaginationExtension } from "@/modules/docx/paginationPlugin";
import {
  createDocxExtensions,
  createTrackChangesExtension,
} from "@/modules/docx/tiptapExtensions";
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
  getTabBuffer,
  registerTabSerializer,
  unregisterTabSerializer,
} from "@/services/documentBufferStore";
import {
  markdownToSafeDocxHtml,
  registerAiModuleBridge,
  unregisterAiModuleBridge,
} from "@/services/aiWorkspaceBridge";
import {
  buildErrorMessage,
  formatFileSize,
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
  const setDocxTabSummary = useAppStore((s) => s.setDocxTabSummary);
  const saveUserTemplate = useAppStore((s) => s.saveUserTemplate);
  const addToast = useAppStore((s) => s.addToast);

  const [config, setConfig] = useState<DocxDocumentConfig>(DEFAULT_DOCX_CONFIG);
  const [viewMode, setViewMode] = useState<DocxViewMode>("print");
  const [zoomPercent, setZoomPercent] = useState(100);
  const [showRuler, setShowRuler] = useState(true);
  const [showGridlines, setShowGridlines] = useState(false);
  const [showNavPane, setShowNavPane] = useState(false);
  const [showInvisibles, setShowInvisibles] = useState(false);
  const [ribbonCollapsed, setRibbonCollapsed] = useState(false);
  const [commentsOpen, setCommentsOpen] = useState(false);
  const [comments, setComments] = useState<CommentInfo[]>([]);
  const [docProperties, setDocProperties] = useState<DocumentProperties | null>(
    null
  );
  const [engineLabel, setEngineLabel] = useState<string | undefined>(undefined);
  const [formatPainter, setFormatPainter] =
    useState<FormatPainterSnapshot | null>(null);

  const [pageStats, setPageStats] = useState({ pageCount: 1, currentPage: 1 });
  const [textStats, setTextStats] = useState({ words: 0, chars: 0 });
  const [lastAutosavedLabel, setLastAutosavedLabel] = useState<string | null>(
    null
  );
  const [isLoadingDocx, setIsLoadingDocx] = useState(
    Boolean(
      !looksLikeHtml(tab.draftContent) && (getTabBuffer(tab.id) || (tab.isExistingDiskFile && tab.filePath))
    )
  );
  const [loadError, setLoadError] = useState<string | null>(null);

  // Dialogs & bars
  const [findOpen, setFindOpen] = useState(false);
  const [showReplace, setShowReplace] = useState(false);
  const [pageSetupOpen, setPageSetupOpen] = useState(false);
  const [fontDialogOpen, setFontDialogOpen] = useState(false);
  const [paragraphDialogOpen, setParagraphDialogOpen] = useState(false);
  const [tabsModalOpen, setTabsModalOpen] = useState(false);
  const [headerFooterOpen, setHeaderFooterOpen] = useState(false);
  const [tablePropsOpen, setTablePropsOpen] = useState(false);
  const [imagePropsOpen, setImagePropsOpen] = useState(false);
  const [propertiesOpen, setPropertiesOpen] = useState(false);
  const [linkModalOpen, setLinkModalOpen] = useState(false);
  // Phase 2A dialogs
  const [saveTemplateOpen, setSaveTemplateOpen] = useState(false);
  const [watermarkOpen, setWatermarkOpen] = useState(false);
  const [pageBorderOpen, setPageBorderOpen] = useState(false);
  const [bordersShadingOpen, setBordersShadingOpen] = useState(false);
  const [dropCapOpen, setDropCapOpen] = useState(false);
  const [dateTimeOpen, setDateTimeOpen] = useState(false);
  const [iconsOpen, setIconsOpen] = useState(false);
  // Phase 2B states & dialogs
  const [notes, setNotes] = useState<DocxNoteItem[]>([]);
  const [footnoteFormat, setFootnoteFormat] = useState<NoteNumberFormat>("decimal");
  const [endnoteFormat, setEndnoteFormat] = useState<NoteNumberFormat>("lower-roman");
  const [sources, setSources] = useState<SourceInfo[]>([]);
  const [citationStyle, setCitationStyle] = useState<CitationStyleId>("apa");
  const [citationsOpen, setCitationsOpen] = useState(false);
  const [equationOpen, setEquationOpen] = useState(false);
  const [equationEditTarget, setEquationEditTarget] = useState<EquationEditTarget | null>(null);
  const [autoTocOpen, setAutoTocOpen] = useState(false);
  const [footnoteDialogOpen, setFootnoteDialogOpen] = useState(false);
  const [bookmarkOpen, setBookmarkOpen] = useState(false);
  const [crossRefOpen, setCrossRefOpen] = useState(false);
  const [captionOpen, setCaptionOpen] = useState(false);
  const [bulletsNumberingOpen, setBulletsNumberingOpen] = useState(false);
  const [tableSortOpen, setTableSortOpen] = useState(false);
  const [tableFormulaOpen, setTableFormulaOpen] = useState(false);
  // Phase 2C — Review & Draw Ink
  const [trackChanges, setTrackChanges] = useState(false);
  const [trackAuthor, setTrackAuthor] = useState("Người dùng VN-Office");
  const [markupView, setMarkupView] = useState<MarkupViewMode>("all");
  const [trackedChangesCount, setTrackedChangesCount] = useState(0);
  const [commentsDirty, setCommentsDirty] = useState(false);
  const [protection, setProtection] = useState<DocProtection | null>(null);
  const [compareOpen, setCompareOpen] = useState(false);
  const [protectOpen, setProtectOpen] = useState(false);
  const [inkTool, setInkTool] = useState<InkTool>("select");
  const [inkColor, setInkColor] = useState("#0F172A");
  const [inkWidth, setInkWidth] = useState(2);
  const [inkStrokes, setInkStrokes] = useState<InkStroke[]>([]);
  const [drawingShapeType, setDrawingShapeType] = useState<DocxShapeType | null>(null);
  // Phase 2D — Direct Header/Footer & Mail Merge
  const [hfEditing, setHfEditing] = useState(false);
  const [hfVariant, setHfVariant] = useState<HfVariant>("default");
  const [hfDirty, setHfDirty] = useState(false);
  const [mailMergeOpen, setMailMergeOpen] = useState(false);
  const [mergeData, setMergeData] = useState<MergeData>({ fields: [], records: [] });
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
  const trackChangesRef = useRef(trackChanges);
  trackChangesRef.current = trackChanges;
  const trackAuthorRef = useRef(trackAuthor);
  trackAuthorRef.current = trackAuthor;
  const commentsRef = useRef(comments);
  commentsRef.current = comments;
  const commentsDirtyRef = useRef(commentsDirty);
  commentsDirtyRef.current = commentsDirty;
  const protectionRef = useRef<DocProtection | null>(protection);
  protectionRef.current = protection;
  const hfDirtyRef = useRef(hfDirty);
  hfDirtyRef.current = hfDirty;
  const isHydratingRef = useRef(true);
  const isDirtyRef = useRef(tab.isDirty);
  isDirtyRef.current = tab.isDirty;
  const statsTimerRef = useRef<number | null>(null);
  const painterRef = useRef<FormatPainterSnapshot | null>(null);
  painterRef.current = formatPainter;
  const scrollContainerRef = useRef<HTMLDivElement | null>(null);
  const sheetRef = useRef<HTMLDivElement | null>(null);
  const pageCountRef = useRef(1);
  pageCountRef.current = pageStats.pageCount;

  const extensions = useMemo(
    () => [
      ...createDocxExtensions(),
      createTrackChangesExtension({
        isEnabled: () => trackChangesRef.current,
        getAuthor: () => trackAuthorRef.current,
      }),
      createPaginationExtension({
        getConfig: () => configRef.current,
        getViewMode: () => viewModeRef.current,
        onStats: ({ pageCount, cursorPage }) => {
          setPageStats((prev) => ({
            pageCount,
            currentPage: isHydratingRef.current
              ? 1
              : Math.max(1, Math.min(pageCount, cursorPage || prev.currentPage)),
          }));
        },
      }),
    ],
    []
  );

  const editor = useEditor({
    extensions,
    content: "<p></p>",
    shouldRerenderOnTransaction: false,
    onUpdate: ({ editor: ed }) => {
      if (isHydratingRef.current) return;
      const html = ed.getHTML();
      updateTabDraftContent(tab.id, html);
      if (statsTimerRef.current !== null) window.clearTimeout(statsTimerRef.current);
      statsTimerRef.current = window.setTimeout(() => {
        setTextStats(countWordsAndChars(ed.getText()));
        setTrackedChangesCount(collectTrackedChanges(ed).length);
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

  // Register lazy DOCX serializer for Ctrl+S / Save As (byte-preserving patch via GenOffice saveDocx)
  useEffect(() => {
    if (!editor || isLoadingDocx || loadError) return;
    registerTabSerializer(tab.id, () =>
      exportDocxWithBytePreservingPatch(
        tab.id,
        editor.getHTML(),
        {
          config: configRef.current,
          margins: configRef.current.margins,
          ...(commentsDirtyRef.current ? { comments: commentsRef.current } : {}),
          ...(protectionRef.current !== null ? { protection: protectionRef.current } : {}),
          ...(hfDirtyRef.current ? { headerFooterDirty: true } : {}),
        },
        exportHtmlToDocxBytes
      )
    );
    return () => {
      unregisterTabSerializer(tab.id);
    };
  }, [editor, tab.id, isLoadingDocx, loadError]);

  // Register live Local AI bridge for DOCX (context reading + safe confirmed insert/replace)
  useEffect(() => {
    if (!editor) return;
    registerAiModuleBridge({
      moduleType: "docx",
      getContext: () => {
        const { from, to } = editor.state.selection;
        const selected =
          to > from ? editor.state.doc.textBetween(from, to, " ") : "";
        return {
          moduleType: "docx",
          title: tab.title,
          selection: selected.slice(0, 1500),
          summary: editor.getText().slice(0, 3500),
        };
      },
      executeAction: async (action) => {
        if (action.type === "docx_insert") {
          editor
            .chain()
            .focus()
            .insertContent(markdownToSafeDocxHtml(action.content))
            .run();
          return { ok: true, message: "Đã chèn nội dung vào văn bản Word." };
        }
        if (action.type === "docx_replace_selection") {
          editor
            .chain()
            .focus()
            .deleteSelection()
            .insertContent(markdownToSafeDocxHtml(action.content))
            .run();
          return { ok: true, message: "Đã thay thế đoạn đang chọn." };
        }
        return { ok: false, message: "Thao tác không phù hợp với module Word." };
      },
    });
    return () => unregisterAiModuleBridge("docx");
  }, [editor, tab.id, tab.title]);

  // Release cached ParsedDocFull when tab unmounts
  useEffect(() => {
    return () => {
      deleteParsedDocForTab(tab.id);
    };
  }, [tab.id]);

  // Hydrate content from cache, imported .docx, or NĐ30 starter template
  useEffect(() => {
    if (!editor) return;
    let cancelled = false;

    const hydrate = async () => {
      isHydratingRef.current = true;
      setLoadError(null);
      try {
        if (looksLikeHtml(tab.draftContent)) {
          editor.commands.setContent(tab.draftContent!, { emitUpdate: false });
          editor.commands.setTextSelection(1);
          if (scrollContainerRef.current) scrollContainerRef.current.scrollTop = 0;
          setPageStats((prev) => ({ ...prev, currentPage: 1 }));
          setTextStats(countWordsAndChars(editor.getText()));
          setIsLoadingDocx(false);
          return;
        }
        const bytes = await loadDocxTabBytes(tab);
        if (cancelled) return;
        if (bytes) {
          setIsLoadingDocx(true);
          const imported = await importDocxBytesToHtml(bytes, tab.id);
          if (cancelled) return;
          editor.commands.setContent(imported.html, { emitUpdate: false });
          editor.commands.setTextSelection(1);
          if (scrollContainerRef.current) scrollContainerRef.current.scrollTop = 0;
          setPageStats((prev) => ({ ...prev, currentPage: 1 }));
          if (imported.comments) setComments(imported.comments);
          if (imported.properties) setDocProperties(imported.properties);
          if (imported.protection) {
            setProtection(imported.protection);
            if (imported.protection.enforced && imported.protection.edit === "trackedChanges") {
              setTrackChanges(true);
            }
          }
          if (imported.engineLabel) setEngineLabel(imported.engineLabel);
          setTrackedChangesCount(collectTrackedChanges(editor).length);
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
        const starterHtml = tab.draftContent && tab.draftContent.trim()
          ? `<p>${tab.draftContent}</p>`
          : "<p></p>";
        editor.commands.setContent(starterHtml, { emitUpdate: false });
        editor.commands.setTextSelection(1);
        if (scrollContainerRef.current) scrollContainerRef.current.scrollTop = 0;
        setPageStats((prev) => ({ ...prev, currentPage: 1 }));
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

  // Sync dynamic document page summary to Topbar
  useEffect(() => {
    const label = config.customPaperMm
      ? `${config.customPaperMm.width}×${config.customPaperMm.height}mm`
      : config.paperSize;
    setDocxTabSummary(tab.id, {
      paperSize: label,
      orientation: config.orientation,
      margins: {
        top: config.margins.top,
        bottom: config.margins.bottom,
        left: config.margins.left,
        right: config.margins.right,
      },
    });
  }, [config, tab.id, setDocxTabSummary]);

  // Track visible page accurately while scrolling (rAF-throttled)
  useEffect(() => {
    const container = scrollContainerRef.current;
    if (!container || isLoadingDocx || viewMode !== "print") return;
    let rafId: number | null = null;
    const updateFromScroll = () => {
      rafId = null;
      const sheet = sheetRef.current;
      if (!sheet) return;
      const containerRect = container.getBoundingClientRect();
      const thresholdY = containerRect.top + containerRect.height * 0.35;
      const separators = sheet.querySelectorAll(
        '[data-page-break-widget="true"] .vn-page-separator'
      );
      let passed = 0;
      for (const sep of separators) {
        if (sep.getBoundingClientRect().top <= thresholdY) passed += 1;
      }
      const nextPage = Math.max(1, Math.min(pageCountRef.current, passed + 1));
      setPageStats((prev) =>
        prev.currentPage === nextPage ? prev : { ...prev, currentPage: nextPage }
      );
    };
    const onScroll = () => {
      if (rafId !== null) return;
      rafId = window.requestAnimationFrame(updateFromScroll);
    };
    container.addEventListener("scroll", onScroll, { passive: true });
    return () => {
      container.removeEventListener("scroll", onScroll);
      if (rafId !== null) window.cancelAnimationFrame(rafId);
    };
  }, [isLoadingDocx, viewMode]);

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
      if (
        "headerText" in partial ||
        "footerText" in partial ||
        "headerFirstText" in partial ||
        "footerFirstText" in partial ||
        "headerEvenText" in partial ||
        "footerEvenText" in partial ||
        "differentFirstPage" in partial ||
        "differentOddEven" in partial ||
        "pageNumberEnabled" in partial ||
        "pageNumberPosition" in partial ||
        "pageNumberAlign" in partial ||
        "pageNumberFormat" in partial
      ) {
        setHfDirty(true);
      }
      setConfig((prev) => ({ ...prev, ...partial }));
      markTabDirty(tab.id, true);
    },
    [markTabDirty, tab.id]
  );

  const downloadBytes = (bytes: Uint8Array, filename: string, mime: string) => {
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    const blob = new Blob([ab], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const handleExportCombinedMerge = async (data: MergeData) => {
    if (!editor) return;
    const combinedHtml = buildCombinedMergedHtml(editor.getHTML(), data);
    const bytes = await exportHtmlToDocxBytes(combinedHtml, {
      config: configRef.current,
      margins: configRef.current.margins,
    });
    const base = tab.title.replace(/\.docx$/i, "") || "van-ban";
    downloadBytes(
      bytes,
      `${base}-tron-thu.docx`,
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    );
    addToast("success", `Đã xuất 1 tệp .docx gộp (${data.records.length} bản ghi)`);
  };

  const handleExportBatchZipMerge = async (data: MergeData, pattern: string) => {
    if (!editor) return;
    const zipBytes = await buildBatchMergedZipBytes(
      editor.getHTML(),
      data,
      pattern,
      (mergedHtml) =>
        exportHtmlToDocxBytes(mergedHtml, {
          config: configRef.current,
          margins: configRef.current.margins,
        })
    );
    const base = tab.title.replace(/\.docx$/i, "") || "van-ban";
    downloadBytes(zipBytes, `${base}-tron-thu.zip`, "application/zip");
    addToast("success", `Đã đóng gói ${data.records.length} tệp .docx vào .zip`);
  };

  useEffect(() => {
    const onEditEq = (e: Event) => {
      const detail = (e as CustomEvent<EquationEditTarget>).detail;
      if (!detail || typeof detail.pos !== "number") return;
      setEquationEditTarget(detail);
      setEquationOpen(true);
    };
    window.addEventListener("vn-docx:edit-equation", onEditEq);
    return () => window.removeEventListener("vn-docx:edit-equation", onEditEq);
  }, []);

  const handleInsertOrUpdateEquation = (payload: {
    latex: string;
    omml: string;
    mathml: string;
    display: "inline" | "block";
    editPos?: number;
  }) => {
    if (!editor) return;
    if (typeof payload.editPos === "number") {
      editor.chain().focus().updateDocxEquationAt(payload.editPos, payload).run();
      addToast("success", "Đã cập nhật công thức toán");
    } else {
      editor.chain().focus().insertDocxEquation(payload).run();
      addToast("success", "Đã chèn công thức toán");
    }
    setEquationEditTarget(null);
  };

  const handleInsertOrUpdateToc = (opts: {
    title?: string;
    style: TocStyleId;
    maxLevel: number;
    showPageNumbers: boolean;
  }) => {
    if (!editor) return;
    const headings = collectTocHeadings(editor, opts.maxLevel);
    if (headings.length === 0) {
      addToast(
        "warning",
        "Chưa có tiêu đề để tạo mục lục",
        "Hãy định dạng các đề mục bằng Tiêu đề 1 / 2 / 3 trước."
      );
      return;
    }
    const html = buildAutoTocHtml(headings, {
      title: opts.title,
      style: opts.style,
      showPageNumbers: opts.showPageNumbers,
    });
    // Replace existing TOC block if present
    let tocStart = -1;
    let tocEnd = -1;
    editor.state.doc.descendants((node, pos) => {
      if (tocStart === -1 && node.type.name === "heading" && node.textContent.trim().toUpperCase() === "MỤC LỤC") {
        tocStart = pos;
        tocEnd = pos + node.nodeSize;
        return;
      }
      if (tocStart !== -1 && pos >= tocEnd) {
        if (node.type.name === "paragraph" && (node.attrs.marginLeft || node.textContent.includes("........"))) {
          tocEnd = pos + node.nodeSize;
        }
      }
    });
    if (tocStart !== -1 && tocEnd > tocStart) {
      editor
        .chain()
        .focus()
        .deleteRange({ from: tocStart, to: tocEnd })
        .insertContentAt(tocStart, html)
        .run();
      addToast("success", `Đã cập nhật mục lục (${headings.length} đề mục)`);
    } else {
      editor.chain().focus().insertContent(html).run();
      addToast("success", `Đã chèn mục lục (${headings.length} đề mục)`);
    }
  };

  // Sync editor editability with Document Protection mode
  useEffect(() => {
    if (!editor || editor.isDestroyed) return;
    const lockedRead =
      Boolean(protection?.enforced) &&
      (protection?.edit === "readOnly" || protection?.edit === "comments");
    const nextEditable = !lockedRead;
    if (editor.isEditable !== nextEditable) {
      editor.setEditable(nextEditable);
    }
    if (protection?.enforced && protection.edit === "trackedChanges" && !trackChanges) {
      setTrackChanges(true);
    }
  }, [editor, protection, trackChanges]);

  const handleAddComment = (text: string) => {
    const id = makeNextCommentId(comments);
    const author = trackAuthor.trim() || "Người dùng VN-Office";
    const next: CommentInfo = {
      id,
      author,
      initials: makeInitials(author),
      date: new Date().toISOString(),
      text,
      done: false,
    };
    setComments((prev) => [...prev, next]);
    setCommentsDirty(true);
    if (editor && !editor.state.selection.empty) {
      editor.chain().focus().setDocxCommentMark(id).run();
    }
    markTabDirty(tab.id, true);
    addToast("success", "Đã thêm bình luận");
  };

  const handleReplyComment = (parentId: string, text: string) => {
    const id = makeNextCommentId(comments);
    const author = trackAuthor.trim() || "Người dùng VN-Office";
    const next: CommentInfo = {
      id,
      parentId,
      author,
      initials: makeInitials(author),
      date: new Date().toISOString(),
      text,
      done: false,
    };
    setComments((prev) => [...prev, next]);
    setCommentsDirty(true);
    markTabDirty(tab.id, true);
  };

  const handleToggleResolveComment = (id: string) => {
    setComments((prev) =>
      prev.map((c) => (c.id === id ? { ...c, done: !c.done } : c))
    );
    setCommentsDirty(true);
    markTabDirty(tab.id, true);
  };

  const handleDeleteComment = (id: string) => {
    setComments((prev) => prev.filter((c) => c.id !== id && c.parentId !== id));
    setCommentsDirty(true);
    editor?.chain().focus().unsetDocxCommentMark(id).run();
    markTabDirty(tab.id, true);
  };

  const handleAcceptChange = (all: boolean) => {
    if (!editor) return;
    if (all) {
      const count = acceptAllTrackedChanges(editor);
      setTrackedChangesCount(0);
      addToast("success", `Đã chấp nhận ${count} thay đổi`);
    } else {
      const item = findTrackedChangeAtCursor(editor);
      if (!item) return;
      acceptTrackedChangeRange(editor, item);
      setTrackedChangesCount(collectTrackedChanges(editor).length);
      addToast("success", "Đã chấp nhận thay đổi");
    }
  };

  const handleRejectChange = (all: boolean) => {
    if (!editor) return;
    if (all) {
      const count = rejectAllTrackedChanges(editor);
      setTrackedChangesCount(0);
      addToast("info", `Đã từ chối ${count} thay đổi`);
    } else {
      const item = findTrackedChangeAtCursor(editor);
      if (!item) return;
      rejectTrackedChangeRange(editor, item);
      setTrackedChangesCount(collectTrackedChanges(editor).length);
      addToast("info", "Đã từ chối thay đổi");
    }
  };

  const handleApplyRedlineBytes = async (bytes: Uint8Array) => {
    if (!editor) return;
    const imported = await importDocxBytesToHtml(bytes, tab.id);
    editor.commands.setContent(imported.html, { emitUpdate: false });
    setMarkupView("all");
    setTrackedChangesCount(collectTrackedChanges(editor).length);
    if (imported.comments) setComments(imported.comments);
    markTabDirty(tab.id, true);
    addToast("success", "Đã nạp bản đối chiếu Redline vào trình soạn thảo");
  };

  const handleInsertAutoToc = () =>
    handleInsertOrUpdateToc({
      title: "MỤC LỤC",
      style: "classic",
      maxLevel: 3,
      showPageNumbers: true,
    });

  const syncNoteRefMarkers = (
    nextNotes: DocxNoteItem[],
    fnFmt: NoteNumberFormat,
    enFmt: NoteNumberFormat
  ) => {
    if (!editor) return;
    const markerById = new Map<string, string>();
    let fnIdx = 0;
    let enIdx = 0;
    for (const n of nextNotes) {
      if (n.kind === "footnote") markerById.set(n.id, formatNoteMarker(++fnIdx, fnFmt));
      else markerById.set(n.id, formatNoteMarker(++enIdx, enFmt));
    }
    const { tr, doc } = editor.state;
    let changed = false;
    doc.descendants((node, pos) => {
      if (node.type.name !== "docxFootnoteRef") return;
      const id = String(node.attrs.noteId ?? "");
      const m = markerById.get(id);
      if (m && m !== node.attrs.marker) {
        tr.setNodeMarkup(pos, undefined, { ...node.attrs, marker: m });
        changed = true;
      }
    });
    if (changed) editor.view.dispatch(tr);
  };

  const handleInsertNote = (
    kind: DocxNoteKind,
    text: string,
    fmtOverride?: NoteNumberFormat
  ) => {
    if (!editor) return;
    const id = `note-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`;
    const nextNotes = [...notes, { id, kind, text }];
    const fnFmt = kind === "footnote" && fmtOverride ? fmtOverride : footnoteFormat;
    const enFmt = kind === "endnote" && fmtOverride ? fmtOverride : endnoteFormat;
    const countOfKind = nextNotes.filter((n) => n.kind === kind).length;
    const marker = formatNoteMarker(countOfKind, kind === "footnote" ? fnFmt : enFmt);
    setNotes(nextNotes);
    editor.chain().focus().insertDocxNoteRef({ noteId: id, kind, marker }).run();
    markTabDirty(tab.id, true);
    addToast(
      "success",
      kind === "footnote"
        ? `Đã chèn chú thích chân trang [${marker}]`
        : `Đã chèn chú thích cuối tài liệu [${marker}]`
    );
  };

  const handleUpdateNoteText = (id: string, text: string) => {
    setNotes((prev) => prev.map((n) => (n.id === id ? { ...n, text } : n)));
    markTabDirty(tab.id, true);
  };

  const handleDeleteNote = (id: string) => {
    const nextNotes = notes.filter((n) => n.id !== id);
    setNotes(nextNotes);
    if (editor) {
      const { tr, doc } = editor.state;
      let delPos: number | null = null;
      let delSize = 0;
      doc.descendants((node, pos) => {
        if (node.type.name === "docxFootnoteRef" && node.attrs.noteId === id) {
          delPos = pos;
          delSize = node.nodeSize;
        }
      });
      if (delPos !== null) {
        tr.delete(delPos, delPos + delSize);
        editor.view.dispatch(tr);
      }
      syncNoteRefMarkers(nextNotes, footnoteFormat, endnoteFormat);
    }
    markTabDirty(tab.id, true);
  };

  const handleJumpToNoteRef = (id: string) => {
    if (!editor) return;
    let targetPos: number | null = null;
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === "docxFootnoteRef" && node.attrs.noteId === id) {
        targetPos = pos;
      }
    });
    if (targetPos !== null) {
      editor.chain().focus().setTextSelection(targetPos).scrollIntoView().run();
    }
  };

  const handleChangeCitationStyle = (nextStyle: CitationStyleId) => {
    setCitationStyle(nextStyle);
    if (!editor || !sheetRef.current) return;
    const domNodes = sheetRef.current.querySelectorAll("span[data-docx-citation]");
    domNodes.forEach((el) => {
      const tag = el.getAttribute("data-docx-citation");
      if (!tag) return;
      const formatted = formatCitation(
        citationInstruction(tag),
        sources,
        nextStyle,
        sources.map((s) => s.tag)
      );
      if (formatted) el.textContent = formatted;
    });
    addToast("info", `Đã đổi kiểu trích dẫn sang ${nextStyle.toUpperCase()}`);
  };

  const handleInsertCitation = (source: SourceInfo) => {
    if (!editor) return;
    const html = buildCitationInlineHtml(source, sources, citationStyle);
    editor.chain().focus().insertContent(html).run();
    addToast("success", `Đã chèn trích dẫn: ${source.title}`);
  };

  const handleInsertBibliography = () => {
    if (!editor) return;
    if (sources.length === 0) {
      addToast("warning", "Chưa có nguồn tham khảo", "Hãy thêm nguồn ở khung Nguồn & Trích dẫn trước.");
      setCitationsOpen(true);
      return;
    }
    const html = buildBibliographyHtml(sources, citationStyle);
    editor.chain().focus().insertContent(html).run();
    addToast("success", `Đã chèn danh mục ${sources.length} tài liệu tham khảo`);
  };

  const handleApplyDropCap = (opts: {
    position: "none" | "drop" | "margin";
    lines: number;
    fontFamily: string;
  }) => {
    if (!editor) return;
    const { $from } = editor.state.selection;
    const para = $from.parent;
    const text = para.textContent;
    if (!text.trim()) return;
    if (opts.position === "none") {
      editor.chain().focus().updateAttributes(para.type.name, { marginLeft: null }).run();
      addToast("info", "Đã bỏ chữ cái lớn đầu đoạn");
      return;
    }
    const firstIdx = text.search(/\S/);
    if (firstIdx < 0) return;
    const firstChar = text[firstIdx]!;
    const fromPos = $from.start() + firstIdx;
    const toPos = fromPos + 1;
    const sizePt = Math.round(13 * opts.lines * 0.95);
    editor
      .chain()
      .focus()
      .setTextSelection({ from: fromPos, to: toPos })
      .setFontFamily(opts.fontFamily)
      .setFontSize(`${sizePt}pt`)
      .setBold()
      .run();
    if (opts.position === "margin") {
      editor.chain().focus().updateAttributes(para.type.name, { marginLeft: "28pt" }).run();
    }
    addToast("success", `Đã áp dụng Drop Cap cho ký tự "${firstChar}"`);
  };

  const handleFitZoom = (mode: "width" | "page" | "reset") => {
    if (mode === "reset") {
      setZoomPercent(100);
      return;
    }
    const paperPx = getPaperDimensionsPx(
      config.paperSize,
      config.orientation,
      config.customPaperMm
    );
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

  const paperMm = getPaperDimensionsMm(
    config.paperSize,
    config.orientation,
    config.customPaperMm
  );
  const paperPx = getPaperDimensionsPx(
    config.paperSize,
    config.orientation,
    config.customPaperMm
  );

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
        commentsCount={comments.length}
        commentsOpen={commentsOpen}
        onToggleCollapsed={() => setRibbonCollapsed((v) => !v)}
        onChangeConfig={handleChangeConfig}
        onChangeViewMode={setViewMode}
        onToggleRuler={() => setShowRuler((v) => !v)}
        onToggleGridlines={() => setShowGridlines((v) => !v)}
        onToggleNavPane={() => setShowNavPane((v) => !v)}
        onToggleInvisibles={() => {
          setShowInvisibles((prev) => {
            const next = !prev;
            if (editor && !editor.isDestroyed) {
              editor.commands.showInvisibleCharacters(next);
            }
            return next;
          });
        }}
        onToggleFormatPainter={handleToggleFormatPainter}
        onToggleComments={() => setCommentsOpen((v) => !v)}
        onOpenFind={(sr) => {
          setFindOpen(true);
          setShowReplace(sr);
        }}
        onOpenFontDialog={() => setFontDialogOpen(true)}
        onOpenParagraphDialog={() => setParagraphDialogOpen(true)}
        onOpenPageSetup={() => setPageSetupOpen(true)}
        onOpenHeaderFooter={() => setHeaderFooterOpen(true)}
        onOpenProperties={() => setPropertiesOpen(true)}
        onOpenSaveTemplate={() => setSaveTemplateOpen(true)}
        onOpenWatermark={() => setWatermarkOpen(true)}
        onOpenPageBorder={() => setPageBorderOpen(true)}
        onOpenBordersShading={() => setBordersShadingOpen(true)}
        onOpenDropCap={() => setDropCapOpen(true)}
        onOpenDateTime={() => setDateTimeOpen(true)}
        onOpenIcons={() => setIconsOpen(true)}
        onOpenTabsModal={() => setTabsModalOpen(true)}
        onOpenEquation={() => {
          setEquationEditTarget(null);
          setEquationOpen(true);
        }}
        onOpenAutoToc={() => setAutoTocOpen(true)}
        onUpdateAutoToc={handleInsertAutoToc}
        onOpenFootnote={() => setFootnoteDialogOpen(true)}
        onInsertQuickFootnote={() => handleInsertNote("footnote", "Chú thích chân trang")}
        onInsertQuickEndnote={() => handleInsertNote("endnote", "Chú thích cuối tài liệu")}
        onOpenBookmark={() => setBookmarkOpen(true)}
        onOpenCrossRef={() => setCrossRefOpen(true)}
        onOpenCaption={() => setCaptionOpen(true)}
        onToggleCitations={() => setCitationsOpen((v) => !v)}
        citationsOpen={citationsOpen}
        citationsCount={sources.length}
        onInsertBibliography={handleInsertBibliography}
        onOpenBulletsNumbering={() => setBulletsNumberingOpen(true)}
        onOpenTableSort={() => setTableSortOpen(true)}
        onOpenTableFormula={() => setTableFormulaOpen(true)}
        trackChanges={trackChanges}
        trackChangesLocked={Boolean(protection?.enforced && protection.edit === "trackedChanges")}
        markupView={markupView}
        trackedChangesCount={trackedChangesCount}
        protectionActive={Boolean(protection?.enforced)}
        onToggleTrackChanges={() => {
          if (protection?.enforced && protection.edit === "trackedChanges" && trackChanges) {
            setProtectOpen(true);
            return;
          }
          setTrackChanges((v) => !v);
        }}
        onChangeMarkupView={setMarkupView}
        onAcceptChange={handleAcceptChange}
        onRejectChange={handleRejectChange}
        onAddQuickComment={() => {
          setCommentsOpen(true);
        }}
        onOpenCompare={() => setCompareOpen(true)}
        onOpenProtect={() => setProtectOpen(true)}
        inkTool={inkTool}
        inkColor={inkColor}
        inkWidth={inkWidth}
        inkStrokeCount={inkStrokes.length}
        onChangeInkTool={setInkTool}
        onChangeInkColor={setInkColor}
        onChangeInkWidth={setInkWidth}
        onUndoInk={() => setInkStrokes((prev) => prev.slice(0, -1))}
        onClearInk={() => setInkStrokes([])}
        drawingShapeType={drawingShapeType}
        onStartDrawShape={setDrawingShapeType}
        mailMergeOpen={mailMergeOpen}
        mailMergeCount={mergeData.records.length}
        hfEditing={hfEditing}
        onToggleMailMerge={() => setMailMergeOpen((v) => !v)}
        onToggleHfEditing={() => setHfEditing((v) => !v)}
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

      {protection?.enforced && (
        <div className="no-print shrink-0 px-4 py-1.5 bg-amber-50 border-b border-amber-200 text-xs text-amber-900 flex items-center justify-between gap-2">
          <span>
            Tài liệu đang được bảo vệ ở chế độ:{" "}
            <strong>
              {protection.edit === "readOnly"
                ? "Chỉ đọc"
                : protection.edit === "comments"
                  ? "Chỉ cho phép Bình luận"
                  : "Bắt buộc Theo dõi thay đổi"}
            </strong>
          </span>
          <button
            type="button"
            onClick={() => setProtectOpen(true)}
            className="text-xs font-semibold text-amber-800 hover:underline"
          >
            Ngừng bảo vệ...
          </button>
        </div>
      )}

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
          <div ref={scrollContainerRef} className="flex-1 overflow-auto bg-workspace-bg">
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
                ref={sheetRef}
                onContextMenu={handleContextMenu}
                style={{
                  ...(buildThemeCssVars(config) as React.CSSProperties),
                  zoom: zoomPercent / 100,
                  width: viewMode === "print" ? `${paperPx.width}px` : "100%",
                  maxWidth: viewMode === "print" ? `${paperPx.width}px` : "1180px",
                  minHeight: viewMode === "print" ? `${paperPx.height}px` : "720px",
                  paddingTop: `${Math.round(config.margins.top * MM_TO_PX)}px`,
                  paddingBottom: `${Math.round(config.margins.bottom * MM_TO_PX)}px`,
                  paddingLeft: `${Math.round(config.margins.left * MM_TO_PX)}px`,
                  paddingRight: `${Math.round(config.margins.right * MM_TO_PX)}px`,
                  backgroundColor: config.pageColor || "#FFFFFF",
                  columnCount: viewMode === "wide" ? config.columns : undefined,
                  columnGap: config.columns > 1 ? "28px" : undefined,
                }}
                className={`vn-docx-print-sheet vn-docx-editor vn-markup-${markupView} relative mx-auto mb-10 h-auto border border-workspace-border rounded-sm shadow-sheet transition-[padding] duration-150 ${
                  showGridlines ? "vn-show-gridlines" : "vn-hide-gridlines"
                } ${
                  formatPainter ? "cursor-crosshair" : ""
                }`}
              >
                {/* Page Border Overlay */}
                {config.pageBorder && (
                  <div
                    aria-hidden="true"
                    style={{
                      position: "absolute",
                      inset: `${config.pageBorder.insetPx}px`,
                      border: `${config.pageBorder.widthPx}px ${config.pageBorder.style} ${config.pageBorder.color}`,
                      boxShadow: config.pageBorder.shadow
                        ? "4px 4px 0 rgba(15, 23, 42, 0.25)"
                        : undefined,
                      pointerEvents: "none",
                      zIndex: 1,
                    }}
                  />
                )}

                {/* Watermark Overlay */}
                {config.watermark?.text && (
                  <div className="vn-docx-watermark" aria-hidden="true">
                    <span
                      style={{
                        fontFamily: config.watermark.fontFamily,
                        fontSize: `${config.watermark.fontSizePt}pt`,
                        color: config.watermark.color,
                        opacity: config.watermark.opacity,
                        transform: config.watermark.diagonal ? "rotate(-35deg)" : undefined,
                      }}
                    >
                      {config.watermark.text}
                    </span>
                  </div>
                )}
                {/* Direct editable Header Area (First / Default / Even) */}
                {viewMode === "print" && (
                  <HeaderFooterArea
                    kind="header"
                    config={config}
                    pageCount={pageStats.pageCount}
                    active={hfEditing}
                    activeVariant={hfVariant}
                    onActivate={() => setHfEditing(true)}
                    onDeactivate={() => setHfEditing(false)}
                    onChangeVariant={setHfVariant}
                    onChangeConfig={handleChangeConfig}
                  />
                )}

                <div
                  style={{
                    columnCount: viewMode === "print" && config.columns > 1 ? config.columns : undefined,
                    columnGap: config.columns > 1 ? "24px" : undefined,
                  }}
                >
                  <EditorContent editor={editor} />
                </div>

                {/* Phase 2B — Footnotes & Endnotes */}
                <PageNoteAreas
                  notes={notes}
                  footnoteFormat={footnoteFormat}
                  endnoteFormat={endnoteFormat}
                  onUpdateText={handleUpdateNoteText}
                  onDelete={handleDeleteNote}
                  onJumpToRef={handleJumpToNoteRef}
                />

                {/* Phase 2C — Freehand Ink Drawing Overlay */}
                <InkOverlay
                  tool={inkTool}
                  color={inkColor}
                  width={inkWidth}
                  zoomPercent={zoomPercent}
                  strokes={inkStrokes}
                  onAddStroke={(stroke) => setInkStrokes((prev) => [...prev, stroke])}
                  onRemoveStrokes={(ids) => {
                    const drop = new Set(ids);
                    setInkStrokes((prev) => prev.filter((s) => !drop.has(s.id)));
                  }}
                />

                {/* Drag-to-draw Shape Overlay (GenOffice shape-draw.ts parity) */}
                <ShapeDrawOverlay
                  shapeType={drawingShapeType}
                  zoomPercent={zoomPercent}
                  contentPaddingLeftPx={Math.round(config.margins.left * MM_TO_PX)}
                  contentPaddingTopPx={Math.round(config.margins.top * MM_TO_PX)}
                  onCancel={() => setDrawingShapeType(null)}
                  onCommit={(shapeType, overrides) => {
                    editor?.chain().focus().insertDocxShape(shapeType, overrides).run();
                  }}
                />

                {/* Direct editable Footer Area (First / Default / Even) */}
                {viewMode === "print" && (
                  <HeaderFooterArea
                    kind="footer"
                    config={config}
                    pageCount={pageStats.pageCount}
                    active={hfEditing}
                    activeVariant={hfVariant}
                    onActivate={() => setHfEditing(true)}
                    onDeactivate={() => setHfEditing(false)}
                    onChangeVariant={setHfVariant}
                    onChangeConfig={handleChangeConfig}
                  />
                )}
              </div>
            </div>
          </div>
        )}

        <DocxCommentsPane
          open={commentsOpen}
          comments={comments}
          authorName={trackAuthor}
          onChangeAuthorName={setTrackAuthor}
          onAddComment={handleAddComment}
          onReplyComment={handleReplyComment}
          onToggleResolve={handleToggleResolveComment}
          onDeleteComment={handleDeleteComment}
          onClose={() => setCommentsOpen(false)}
        />
        <CitationsPane
          open={citationsOpen}
          sources={sources}
          style={citationStyle}
          onClose={() => setCitationsOpen(false)}
          onChangeStyle={handleChangeCitationStyle}
          onAddSource={(src) => {
            setSources((prev) => [...prev, src]);
            addToast("success", `Đã thêm nguồn: ${src.title}`);
          }}
          onUpdateSource={(src) => {
            setSources((prev) => prev.map((s) => (s.tag === src.tag ? src : s)));
            addToast("info", `Đã cập nhật nguồn: ${src.title}`);
          }}
          onDeleteSource={(tag) => {
            setSources((prev) => prev.filter((s) => s.tag !== tag));
            addToast("info", "Đã xóa nguồn tham khảo");
          }}
          onInsertCitation={handleInsertCitation}
          onInsertBibliography={handleInsertBibliography}
        />
        <MailMergePanel
          open={mailMergeOpen}
          data={mergeData}
          getTemplateHtml={() => editor?.getHTML() ?? ""}
          onChangeData={setMergeData}
          onInsertField={(fieldName) => {
            editor?.chain().focus().insertMergeField(fieldName).run();
          }}
          onExportCombinedDocx={handleExportCombinedMerge}
          onExportBatchZip={handleExportBatchZipMerge}
          onClose={() => setMailMergeOpen(false)}
        />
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
        engineLabel={engineLabel}
        commentsCount={comments.length}
        commentsOpen={commentsOpen}
        onToggleComments={() => setCommentsOpen((v) => !v)}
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
        onOpenTableSort={() => setTableSortOpen(true)}
        onOpenTableFormula={() => setTableFormulaOpen(true)}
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
      <PageSetupModal
        open={pageSetupOpen}
        config={config}
        onClose={() => setPageSetupOpen(false)}
        onApply={(partial) => {
          handleChangeConfig(partial);
          addToast("info", "Đã cập nhật thiết lập trang");
        }}
      />

      {/* Phase 2A Dialogs */}
      <SaveTemplateModal
        open={saveTemplateOpen}
        defaultName={tab.title}
        onClose={() => setSaveTemplateOpen(false)}
        onSave={({ name, category, description }) => {
          const html = editor?.getHTML() ?? "";
          saveUserTemplate({
            name,
            category,
            description,
            moduleType: "docx",
            htmlContent: html,
          });
        }}
      />
      <WatermarkDialog
        open={watermarkOpen}
        initial={config.watermark}
        onClose={() => setWatermarkOpen(false)}
        onApply={(watermark) => {
          handleChangeConfig({ watermark });
          addToast("info", watermark ? "Đã áp dụng hình mờ (Watermark)" : "Đã gỡ hình mờ");
        }}
      />
      <PageBorderDialog
        open={pageBorderOpen}
        initial={config.pageBorder}
        onClose={() => setPageBorderOpen(false)}
        onApply={(pageBorder) => {
          handleChangeConfig({ pageBorder });
          addToast("info", pageBorder ? "Đã áp dụng viền trang" : "Đã gỡ viền trang");
        }}
      />
      <BordersShadingDialog
        open={bordersShadingOpen}
        onClose={() => setBordersShadingOpen(false)}
        onApply={({ borderPreset, shadingColor }) => {
          editor
            ?.chain()
            .focus()
            .setParagraphBorder(borderPreset)
            .setParagraphShading(shadingColor)
            .run();
        }}
      />
      <DropCapDialog
        open={dropCapOpen}
        onClose={() => setDropCapOpen(false)}
        onApply={handleApplyDropCap}
      />
      <DateTimeDialog
        open={dateTimeOpen}
        onClose={() => setDateTimeOpen(false)}
        onInsert={(text) => editor?.chain().focus().insertContent(text).run()}
      />
      <IconsDialog
        open={iconsOpen}
        onClose={() => setIconsOpen(false)}
        onInsert={(dataUrl, label, size) => {
          editor
            ?.chain()
            .focus()
            .insertContent(
              `<img src="${dataUrl}" alt="${label}" style="width: ${size}px; height: ${size}px; display: inline-block; vertical-align: middle;" />`
            )
            .run();
        }}
      />

      {/* Phase 2B Dialogs */}
      <EquationModal
        open={equationOpen}
        editTarget={equationEditTarget}
        onClose={() => {
          setEquationOpen(false);
          setEquationEditTarget(null);
        }}
        onSubmit={handleInsertOrUpdateEquation}
      />
      <AutoTocDialog
        open={autoTocOpen}
        editor={editor}
        onClose={() => setAutoTocOpen(false)}
        onApply={handleInsertOrUpdateToc}
      />
      <FootnoteDialog
        open={footnoteDialogOpen}
        footnoteFormat={footnoteFormat}
        endnoteFormat={endnoteFormat}
        onClose={() => setFootnoteDialogOpen(false)}
        onInsertNote={(kind, text, fmt) => handleInsertNote(kind, text, fmt)}
        onChangeFormats={(fnFmt, enFmt) => {
          setFootnoteFormat(fnFmt);
          setEndnoteFormat(enFmt);
          syncNoteRefMarkers(notes, fnFmt, enFmt);
        }}
      />
      <BookmarkDialog
        open={bookmarkOpen}
        editor={editor}
        onClose={() => setBookmarkOpen(false)}
        onNotify={(msg) => addToast("info", msg)}
      />
      <CrossReferenceDialog
        open={crossRefOpen}
        editor={editor}
        notes={notes}
        onClose={() => setCrossRefOpen(false)}
        onInsert={(text) => {
          editor?.chain().focus().insertContent(text).run();
          addToast("success", "Đã chèn tham chiếu chéo");
        }}
      />
      <CaptionDialog
        open={captionOpen}
        editor={editor}
        onClose={() => setCaptionOpen(false)}
        onInsert={(html) => {
          editor?.chain().focus().insertContent(html).run();
          addToast("success", "Đã chèn chú thích đối tượng");
        }}
      />
      <BulletsNumberingDialog
        open={bulletsNumberingOpen}
        editor={editor}
        onClose={() => setBulletsNumberingOpen(false)}
      />
      <TableSortDialog
        open={tableSortOpen}
        editor={editor}
        onClose={() => setTableSortOpen(false)}
        onDone={(msg, isError) =>
          addToast(isError ? "warning" : "success", msg)
        }
      />
      <TableFormulaDialog
        open={tableFormulaOpen}
        editor={editor}
        onClose={() => setTableFormulaOpen(false)}
        onInsertResult={(formatted) => {
          editor?.chain().focus().insertContent(formatted).run();
          addToast("success", `Đã chèn kết quả: ${formatted}`);
        }}
      />

      {/* Phase 2C Dialogs */}
      <CompareDocumentsDialog
        open={compareOpen}
        tabId={tab.id}
        currentText={editor?.getText() ?? ""}
        defaultAuthor={trackAuthor}
        onClose={() => setCompareOpen(false)}
        onApplyRedlineBytes={handleApplyRedlineBytes}
      />
      <ProtectDocumentDialog
        open={protectOpen}
        protection={protection}
        onClose={() => setProtectOpen(false)}
        onChangeProtection={(next) => {
          setProtection(next);
          markTabDirty(tab.id, true);
          addToast(
            "info",
            next ? "Đã bật bảo vệ tài liệu" : "Đã gỡ bỏ bảo vệ tài liệu"
          );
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
          {docProperties && (
            <>
              {docProperties.core.title && (
                <div>
                  <div className="text-workspace-muted">Tiêu đề gốc</div>
                  <div className="font-medium text-workspace-ink break-words">
                    {docProperties.core.title}
                  </div>
                </div>
              )}
              {docProperties.core.creator && (
                <div>
                  <div className="text-workspace-muted">Tác giả</div>
                  <div className="font-medium text-workspace-ink break-words">
                    {docProperties.core.creator}
                  </div>
                </div>
              )}
              {docProperties.core.lastModifiedBy && (
                <div>
                  <div className="text-workspace-muted">Người sửa cuối</div>
                  <div className="font-medium text-workspace-ink break-words">
                    {docProperties.core.lastModifiedBy}
                  </div>
                </div>
              )}
              {docProperties.core.subject && (
                <div>
                  <div className="text-workspace-muted">Chủ đề</div>
                  <div className="font-medium text-workspace-ink break-words">
                    {docProperties.core.subject}
                  </div>
                </div>
              )}
              {docProperties.core.created && (
                <div>
                  <div className="text-workspace-muted">Ngày tạo (Word)</div>
                  <div className="font-medium text-workspace-ink tabular-nums">
                    {new Date(docProperties.core.created).toLocaleString("vi-VN")}
                  </div>
                </div>
              )}
              {docProperties.app.application && (
                <div>
                  <div className="text-workspace-muted">Ứng dụng tạo</div>
                  <div className="font-medium text-workspace-ink break-words">
                    {docProperties.app.application}
                  </div>
                </div>
              )}
            </>
          )}
        </div>
      </Modal>
    </div>
  );
}

export default function DocxModule() {
  const openTabs = useAppStore((s) => s.openTabs);
  const activeTabId = useAppStore((s) => s.activeTabId);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const setActiveView = useAppStore((s) => s.setActiveView);

  const version = useAppStore((s) => activeTabId ? s.tabBufferVersions[activeTabId] ?? 0 : 0);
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
          description="Mở tệp .docx từ máy tính hoặc tạo văn bản mới với giao diện Ribbon 8 tab chuẩn MS Word và Kho mẫu của tôi."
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
                Kho mẫu của tôi
              </Button>
            </>
          }
        />
      </div>
    );
  }

  return <DocxEditorPane key={`${activeTab.id}:${version}`} tab={activeTab} />;
}
