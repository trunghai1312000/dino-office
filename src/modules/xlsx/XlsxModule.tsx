import { useCallback, useEffect, useRef, useState } from "react";
import { CommandType, type IWorkbookData, type Univer } from "@univerjs/core";
import type { FUniver } from "@univerjs/core/lib/facade";
import {
  AlertTriangle,
  BookOpen,
  Download,
  FolderOpen,
  Loader2,
  Lock,
  Minus,
  Plus,
  Table2,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import {
  bootUniverSheets,
  type UniverSheetsRuntime,
} from "@/modules/xlsx/createUniver";
import { ChartCustomizePanel } from "@/modules/xlsx/features/ChartPanels";
import { PivotFieldPane } from "@/modules/xlsx/features/PivotDialogs";
import {
  OutlineToolbar,
  PageLayoutView,
} from "@/modules/xlsx/features/ReviewLayoutDialogs";
import { ThreadedCommentsPane } from "@/modules/xlsx/features/ThreadedCommentsPane";
import {
  VisualPropertiesDialog,
  WorkbookVisualsOverlay,
  type WorkbookShapeItem,
} from "@/modules/xlsx/features/VisualDialogs";
import {
  CHART_KIND_LABELS,
  readChartDataFromSheet,
  type ChartKind,
  type WorkbookChartItem,
} from "@/modules/xlsx/features/chartEngine";
import {
  traceDependentsAction,
  tracePrecedentsAction,
  type TraceDisposable,
} from "@/modules/xlsx/features/formulaTools";
import {
  applyOutlineLevel,
  clearOutline,
  createOutlineState,
  groupOutlineSelection,
  ungroupOutlineSelection,
  type SheetOutlineState,
} from "@/modules/xlsx/features/outlineModel";
import type { PivotConfig } from "@/modules/xlsx/features/pivotEngine";
import {
  DEFAULT_PAGE_SETUP,
  type PageSetupConfig,
} from "@/modules/xlsx/features/printEngine";
import { isSheetProtected } from "@/modules/xlsx/features/sheetProtection";
import {
  extractThreadedCommentsFromXlsx,
  type CellThread,
} from "@/modules/xlsx/features/threadedComments";
import { patchXlsxBytesPreservingStyles } from "@/modules/xlsx/features/xlsxPatchSaver";
import {
  SheetsRibbon,
  type WorkbookViewMode,
} from "@/modules/xlsx/ribbon/SheetsRibbon";
import { blockToA1, clampZoomPercent } from "@/modules/xlsx/ribbon/ribbonUtils";
import {
  getCtx,
  primaryBlock,
  setZoomPercent,
} from "@/modules/xlsx/ribbon/sheetCommands";
import { useSheetState } from "@/modules/xlsx/ribbon/useSheetState";
import {
  createBlankUniverWorkbook,
  createStarterUniverWorkbook,
  exportUniverDataToXlsxBytes,
  exportUniverSheetToCsv,
  importSpreadsheetForUniver,
} from "@/modules/xlsx/univerBridge";
import "@/modules/xlsx/univerOverrides.css";
import {
  registerTabSerializer,
  unregisterTabSerializer,
} from "@/services/documentBufferStore";
import { buildErrorMessage, readBytesFromDisk } from "@/services/fileService";
import {
  registerAiModuleBridge,
  unregisterAiModuleBridge,
} from "@/services/aiWorkspaceBridge";
import { saveAutosaveDraft } from "@/services/tauriBridge";
import { useAppStore } from "@/store/useAppStore";
import type { DocumentTab } from "@/types";

const statFormatter = new Intl.NumberFormat("vi-VN", {
  maximumFractionDigits: 4,
});

function formatStat(value: number): string {
  return statFormatter.format(value);
}

type DialogRequest = {
  type: "goto" | "zoom" | "format-cells" | "paste-special" | "print" | "header-footer";
  seq: number;
};

type SidePane =
  | { kind: "chart"; chartId: string }
  | { kind: "pivot"; pivotId: string }
  | { kind: "comments" }
  | null;

function XlsxEditorPane({ tab }: { tab: DocumentTab }) {
  const settings = useAppStore((s) => s.settings);
  const markTabDirty = useAppStore((s) => s.markTabDirty);
  const addToast = useAppStore((s) => s.addToast);

  const containerRef = useRef<HTMLDivElement | null>(null);
  const runtimeRef = useRef<UniverSheetsRuntime | null>(null);
  const traceDisposablesRef = useRef<TraceDisposable[]>([]);
  const outlineRef = useRef<SheetOutlineState>(createOutlineState());
  const originalBytesRef = useRef<Uint8Array | null>(null);
  const initialSnapshotRef = useRef<Partial<IWorkbookData> | null>(null);
  const isHydratingRef = useRef(true);
  const isDirtyRef = useRef(tab.isDirty);
  isDirtyRef.current = tab.isDirty;

  const [api, setApi] = useState<FUniver | null>(null);
  const [univer, setUniver] = useState<Univer | null>(null);
  const [saveModeLabel, setSaveModeLabel] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(true);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [formulaBarVisible, setFormulaBarVisible] = useState(true);
  const [viewMode, setViewMode] = useState<WorkbookViewMode>("normal");
  const [pageSetup, setPageSetup] = useState<PageSetupConfig>(DEFAULT_PAGE_SETUP);
  const [hasTraceArrows, setHasTraceArrows] = useState(false);
  const [, setOutlineTick] = useState(0);
  const [, setProtectionTick] = useState(0);
  const [dialogRequest, setDialogRequest] = useState<DialogRequest | null>(null);

  // Phase 1C state
  const [charts, setCharts] = useState<WorkbookChartItem[]>([]);
  const [shapes, setShapes] = useState<WorkbookShapeItem[]>([]);
  const [pivots, setPivots] = useState<PivotConfig[]>([]);
  const [threads, setThreads] = useState<CellThread[]>([]);
  const [sidePane, setSidePane] = useState<SidePane>(null);
  const [editingShape, setEditingShape] = useState<WorkbookShapeItem | null>(null);

  const sheetState = useSheetState(api);
  const protectedNow = isSheetProtected(api);
  const activeSheetId = (api && getCtx(api)?.ws.getSheetId()) || "sheet-1";

  const requestDialog = useCallback((type: DialogRequest["type"]) => {
    setDialogRequest((prev) => ({ type, seq: (prev?.seq ?? 0) + 1 }));
  }, []);

  const handleNotify = useCallback(
    (message: string) => {
      addToast("info", message);
    },
    [addToast]
  );

  const clearTraceArrows = useCallback(() => {
    for (const d of traceDisposablesRef.current) {
      try {
        d.dispose();
      } catch {
        // ignore dispose errors
      }
    }
    traceDisposablesRef.current = [];
    setHasTraceArrows(false);
  }, []);

  const handleTracePrecedents = useCallback(() => {
    if (!api) return;
    clearTraceArrows();
    const res = tracePrecedentsAction(api);
    traceDisposablesRef.current = res.disposables;
    setHasTraceArrows(res.disposables.length > 0);
    addToast("info", res.message);
  }, [api, clearTraceArrows, addToast]);

  const handleTraceDependents = useCallback(() => {
    if (!api) return;
    clearTraceArrows();
    const res = traceDependentsAction(api);
    traceDisposablesRef.current = res.disposables;
    setHasTraceArrows(res.disposables.length > 0);
    addToast("info", res.message);
  }, [api, clearTraceArrows, addToast]);

  const handleOutlineAction = useCallback(
    (action: "group-row" | "group-col" | "ungroup-row" | "ungroup-col" | "clear") => {
      if (!api) return;
      const st = outlineRef.current;
      let err: string | null = null;
      if (action === "group-row") err = groupOutlineSelection(api, st, "row");
      else if (action === "group-col") err = groupOutlineSelection(api, st, "col");
      else if (action === "ungroup-row") err = ungroupOutlineSelection(api, st, "row");
      else if (action === "ungroup-col") err = ungroupOutlineSelection(api, st, "col");
      else clearOutline(api, st);
      setOutlineTick((t) => t + 1);
      if (err) addToast("warning", err);
      else if (action === "clear") addToast("info", "Đã xóa dàn bài.");
    },
    [api, addToast]
  );

  // Phase 1C visual handlers
  const handleInsertChart = useCallback(
    (spec: Omit<WorkbookChartItem, "id" | "sheetId" | "x" | "y" | "width" | "height">) => {
      const sheetId = (api && getCtx(api)?.ws.getSheetId()) || "sheet-1";
      const id = `ch-${Date.now().toString(36)}`;
      const offset = (charts.length % 4) * 24;
      setCharts((prev) => [
        ...prev,
        {
          ...spec,
          id,
          sheetId,
          x: 120 + offset,
          y: 60 + offset,
          width: 440,
          height: 260,
        },
      ]);
      setSidePane({ kind: "chart", chartId: id });
      markTabDirty(tab.id, true);
      addToast("success", `Đã chèn ${spec.title}`);
    },
    [api, charts.length, markTabDirty, tab.id, addToast]
  );

  const handleQuickInsertChart = useCallback(
    (kind: ChartKind) => {
      if (!api) return;
      const block = primaryBlock(api);
      if (!block) {
        addToast("warning", "Hãy chọn vùng dữ liệu trước khi chèn biểu đồ.");
        return;
      }
      handleInsertChart({
        kind,
        title: `Biểu đồ ${CHART_KIND_LABELS[kind]}`,
        sourceRange: blockToA1(block),
        paletteId: "office",
        legendPos: "bottom",
        showLabels: false,
        showGridlines: true,
      });
    },
    [api, addToast, handleInsertChart]
  );

  const handleInsertShape = useCallback(
    (spec: Omit<WorkbookShapeItem, "id" | "sheetId" | "x" | "y" | "width" | "height">) => {
      const sheetId = (api && getCtx(api)?.ws.getSheetId()) || "sheet-1";
      const id = `sh-${Date.now().toString(36)}`;
      const offset = (shapes.length % 4) * 20;
      setShapes((prev) => [
        ...prev,
        {
          ...spec,
          id,
          sheetId,
          x: 160 + offset,
          y: 90 + offset,
          width: spec.kind === "line" ? 200 : 180,
          height: spec.kind === "line" ? 32 : 84,
        },
      ]);
      markTabDirty(tab.id, true);
    },
    [api, shapes.length, markTabDirty, tab.id]
  );

  const handlePivotCreated = useCallback(
    (config: PivotConfig) => {
      setPivots((prev) => [...prev, config]);
      setSidePane({ kind: "pivot", pivotId: config.id });
      markTabDirty(tab.id, true);
      addToast("success", "Đã tạo bảng PivotTable.");
    },
    [markTabDirty, tab.id, addToast]
  );

  // Register byte-preserving XLSX serializer for Ctrl+S / Save / Save As
  useEffect(() => {
    registerTabSerializer(tab.id, async () => {
      const wb = runtimeRef.current?.univerAPI.getActiveWorkbook();
      if (!wb) {
        return exportUniverDataToXlsxBytes(createBlankUniverWorkbook(tab.id, tab.title));
      }
      const currentSnap = wb.save();
      const origBytes = originalBytesRef.current;
      const initSnap = initialSnapshotRef.current;
      const isXlsx = (tab.filePath ?? tab.title).toLowerCase().endsWith(".xlsx");
      if (origBytes && initSnap && isXlsx) {
        const res = await patchXlsxBytesPreservingStyles(origBytes, initSnap, currentSnap);
        if (res.mode === "patched") {
          originalBytesRef.current = res.bytes;
          initialSnapshotRef.current = structuredClone(currentSnap);
          setSaveModeLabel(`Giữ style gốc (${res.patchedCells} ô vá)`);
          return res.bytes;
        }
        setSaveModeLabel("Xuất đầy đủ");
      }
      return exportUniverDataToXlsxBytes(currentSnap);
    });
    return () => unregisterTabSerializer(tab.id);
  }, [tab.id, tab.title, tab.filePath]);

  // Boot Univer runtime & hydrate workbook from disk or template
  useEffect(() => {
    let cancelled = false;
    let disposeCommandListener: (() => void) | undefined;
    let settleTimer: number | undefined;

    const mount = async () => {
      setLoadError(null);
      setIsLoading(true);
      isHydratingRef.current = true;
      originalBytesRef.current = null;
      initialSnapshotRef.current = null;
      setSaveModeLabel(null);
      setApi(null);
      setUniver(null);

      try {
        let initialData = createStarterUniverWorkbook(tab.templateId, tab.id);
        let diskBytes: Uint8Array | null = null;

        if (tab.isExistingDiskFile && tab.filePath) {
          const bytes = await readBytesFromDisk(tab.filePath);
          if (cancelled) return;
          diskBytes = bytes;
          const loaded = await importSpreadsheetForUniver(
            tab.filePath,
            bytes,
            tab.title
          );
          if (cancelled) return;
          initialData = loaded.workbookData;
        }

        if (cancelled || !containerRef.current) return;

        containerRef.current.innerHTML = "";
        const runtime = bootUniverSheets(containerRef.current);
        runtimeRef.current = runtime;

        const sub = runtime.univerAPI.onCommandExecuted((command) => {
          if (isHydratingRef.current) return;
          if (command.type !== CommandType.MUTATION) return;
          if (
            command.id.startsWith("sheet.mutation.") ||
            command.id.startsWith("doc.mutation.")
          ) {
            markTabDirty(tab.id, true);
          }
        });
        disposeCommandListener = () => sub.dispose();

        const wb = runtime.univerAPI.createWorkbook({
          ...initialData,
          id: tab.id,
          name: tab.title,
        });

        if (diskBytes && tab.filePath?.toLowerCase().endsWith(".xlsx")) {
          originalBytesRef.current = diskBytes;
          const firstSheetId = wb.getActiveSheet()?.getSheetId() ?? "sheet-1";
          void extractThreadedCommentsFromXlsx(diskBytes, firstSheetId).then((loadedThreads) => {
            if (!cancelled && loadedThreads.length > 0) setThreads(loadedThreads);
          });
        }

        setUniver(runtime.univer);
        setApi(runtime.univerAPI);
        setIsLoading(false);

        settleTimer = window.setTimeout(() => {
          isHydratingRef.current = false;
          if (originalBytesRef.current && runtimeRef.current) {
            const settledWb = runtimeRef.current.univerAPI.getActiveWorkbook();
            if (settledWb) {
              try {
                initialSnapshotRef.current = structuredClone(settledWb.save());
              } catch {
                initialSnapshotRef.current = settledWb.save();
              }
            }
          }
        }, 400);
      } catch (err) {
        if (cancelled) return;
        setLoadError(
          buildErrorMessage(
            err,
            "Không thể khởi tạo bảng tính (.xlsx / .xls / .ods)."
          )
        );
        setIsLoading(false);
      }
    };

    void mount();

    return () => {
      cancelled = true;
      clearTraceArrows();
      setApi(null);
      setUniver(null);
      if (settleTimer !== undefined) {
        window.clearTimeout(settleTimer);
      }
      try {
        disposeCommandListener?.();
      } catch {
        // Ignore listener dispose errors during teardown
      }
      const rt = runtimeRef.current;
      runtimeRef.current = null;
      if (rt) {
        try {
          rt.univer.dispose();
        } catch {
          // Ignore Univer teardown errors in React StrictMode double-mount
        }
      }
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tab.id]);

  // Scoped Excel keyboard shortcuts (Ctrl+1, Ctrl+G, Ctrl+Alt+V, Ctrl+P)
  useEffect(() => {
    if (!api) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const key = e.key.toLowerCase();
      if (!e.altKey && !e.shiftKey && key === "1") {
        e.preventDefault();
        requestDialog("format-cells");
      } else if (!e.altKey && !e.shiftKey && key === "g") {
        e.preventDefault();
        requestDialog("goto");
      } else if (e.altKey && !e.shiftKey && key === "v") {
        e.preventDefault();
        requestDialog("paste-special");
      } else if (!e.altKey && !e.shiftKey && key === "p") {
        e.preventDefault();
        requestDialog("print");
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [api, requestDialog]);

  // Periodic local auto-save draft (never overwrites original disk file)
  useEffect(() => {
    if (!settings.autoSaveEnabled) return;
    const ms = Math.max(1, settings.autoSaveIntervalMinutes) * 60 * 1000;
    const timer = window.setInterval(() => {
      if (!isDirtyRef.current) return;
      const wb = runtimeRef.current?.univerAPI.getActiveWorkbook();
      if (!wb) return;
      const payload = JSON.stringify({
        title: tab.title,
        workbook: wb.save(),
        savedAt: new Date().toISOString(),
      });
      void saveAutosaveDraft(tab.id, payload).catch(() => undefined);
    }, ms);
    return () => window.clearInterval(timer);
  }, [settings.autoSaveEnabled, settings.autoSaveIntervalMinutes, tab.id, tab.title]);

  // Register live Local AI bridge for XLSX (reads sheet preview + writes formulas/tables safely)
  useEffect(() => {
    if (!api) return;
    const colLetter = (idx: number) => {
      let n = idx + 1;
      let s = "";
      while (n > 0) {
        const r = (n - 1) % 26;
        s = String.fromCharCode(65 + r) + s;
        n = Math.floor((n - 1) / 26);
      }
      return s;
    };
    const parseA1 = (ref: string): { row: number; col: number } | null => {
      const m = ref.trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
      if (!m) return null;
      let col = 0;
      for (const ch of m[1]!) col = col * 26 + (ch.charCodeAt(0) - 64);
      const row = Number(m[2]) - 1;
      return row >= 0 && col >= 1 ? { row, col: col - 1 } : null;
    };

    registerAiModuleBridge({
      moduleType: "xlsx",
      getContext: () => {
        const wb = runtimeRef.current?.univerAPI.getActiveWorkbook();
        const ws = wb?.getActiveSheet();
        if (!wb || !ws) {
          return { moduleType: "xlsx", title: tab.title, summary: "" };
        }
        const activeRng = ws.getSelection()?.getActiveRangeList()?.[0]?.getRange();
        const selText = activeRng
          ? `${colLetter(activeRng.startColumn)}${activeRng.startRow + 1}:${colLetter(activeRng.endColumn)}${activeRng.endRow + 1}`
          : "";
        let preview = "";
        try {
          const grid = ws.getRange(0, 0, 25, 12).getValues() as unknown[][];
          const header = Array.from({ length: 12 }, (_, c) => colLetter(c)).join("\t");
          const lines = grid
            .map((row, rIdx) => {
              const cells = row.map((v) => (v == null ? "" : String(v)));
              return cells.some(Boolean) ? `R${rIdx + 1}: ${cells.join("\t")}` : "";
            })
            .filter(Boolean);
          preview = `Sheet: ${ws.getSheetName()}\nCột: ${header}\n${lines.join("\n")}`;
        } catch {
          preview = `Sheet: ${ws.getSheetName()}`;
        }
        return {
          moduleType: "xlsx",
          title: tab.title,
          selection: selText,
          summary: preview.slice(0, 3500),
        };
      },
      executeAction: async (action) => {
        const wb = runtimeRef.current?.univerAPI.getActiveWorkbook();
        const ws = wb?.getActiveSheet();
        if (!wb || !ws) {
          return { ok: false, message: "Chưa có trang tính đang hoạt động." };
        }
        if (action.type === "xlsx_set_formula") {
          const pos = parseA1(action.cell);
          if (!pos) return { ok: false, message: `Địa chỉ ô không hợp lệ: ${action.cell}` };
          const rng = ws.getRange(pos.row, pos.col);
          if (action.formula.startsWith("=")) {
            rng.setFormula(action.formula);
          } else {
            rng.setValue(action.formula);
          }
          markTabDirty(tab.id, true);
          return { ok: true, message: `Đã ghi ${action.formula} vào ô ${action.cell}.` };
        }
        if (action.type === "xlsx_fill_table") {
          const start = parseA1(action.startCell);
          if (!start) return { ok: false, message: `Ô bắt đầu không hợp lệ: ${action.startCell}` };
          for (let r = 0; r < action.rows.length; r++) {
            const row = action.rows[r]!;
            for (let c = 0; c < row.length; c++) {
              const val = row[c]!;
              const cellRange = ws.getRange(start.row + r, start.col + c);
              if (typeof val === "string" && val.startsWith("=")) {
                cellRange.setFormula(val);
              } else {
                cellRange.setValue(val);
              }
            }
          }
          markTabDirty(tab.id, true);
          return {
            ok: true,
            message: `Đã điền bảng ${action.rows.length} dòng từ ô ${action.startCell}.`,
          };
        }
        return { ok: false, message: "Thao tác không phù hợp với module Excel." };
      },
    });
    return () => unregisterAiModuleBridge("xlsx");
  }, [api, tab.id, tab.title, markTabDirty]);

  const handleExportCsv = useCallback(() => {
    const wb = runtimeRef.current?.univerAPI.getActiveWorkbook();
    if (!wb) {
      addToast("warning", "Chưa có dữ liệu bảng tính để xuất CSV");
      return;
    }
    try {
      const snapshot = wb.save();
      const sheetId = wb.getActiveSheet()?.getSheetId();
      const csv = exportUniverSheetToCsv(snapshot, sheetId);
      const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      const baseName = tab.title.replace(/\.(xlsx|xls|ods)$/i, "") || "bang-tinh";
      link.href = url;
      link.download = `${baseName}.csv`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
      addToast("success", "Đã xuất tệp CSV (UTF-8)", `${baseName}.csv`);
    } catch (err) {
      addToast(
        "danger",
        "Không thể xuất CSV",
        buildErrorMessage(err, "Đã xảy ra lỗi khi xuất tệp CSV.")
      );
    }
  }, [addToast, tab.title]);

  const { stats } = sheetState;
  const isFrozen = sheetState.frozenRows > 0 || sheetState.frozenColumns > 0;
  const activeChart =
    sidePane?.kind === "chart"
      ? charts.find((c) => c.id === sidePane.chartId) ?? null
      : null;
  const activePivot =
    sidePane?.kind === "pivot"
      ? pivots.find((p) => p.id === sidePane.pivotId) ?? null
      : null;

  return (
    <div className="flex-1 flex flex-col min-h-0 min-w-0 bg-white relative">
      {/* 7-tab Vietnamese Excel Ribbon */}
      <SheetsRibbon
        api={api}
        univer={univer}
        fileName={tab.title}
        state={sheetState}
        formulaBarVisible={formulaBarVisible}
        onToggleFormulaBar={() => setFormulaBarVisible((v) => !v)}
        onExportCsv={handleExportCsv}
        onNotify={handleNotify}
        pageSetup={pageSetup}
        onPageSetupChange={setPageSetup}
        viewMode={viewMode}
        onViewModeChange={setViewMode}
        isSheetProtected={protectedNow}
        onProtectionChange={() => setProtectionTick((t) => t + 1)}
        onOutlineAction={handleOutlineAction}
        hasTraceArrows={hasTraceArrows}
        onTracePrecedents={handleTracePrecedents}
        onTraceDependents={handleTraceDependents}
        onClearTraceArrows={() => {
          clearTraceArrows();
          addToast("info", "Đã xóa các mũi tên dò tìm.");
        }}
        onInsertChart={handleInsertChart}
        onQuickInsertChart={handleQuickInsertChart}
        onInsertShape={handleInsertShape}
        onPivotCreated={handlePivotCreated}
        commentCount={threads.length}
        commentsOpen={sidePane?.kind === "comments"}
        onToggleComments={() =>
          setSidePane((prev) => (prev?.kind === "comments" ? null : { kind: "comments" }))
        }
        dialogRequest={dialogRequest}
      />

      {/* Contextual Outline Level Strip */}
      {api && viewMode === "normal" && (
        <OutlineToolbar
          api={api}
          state={outlineRef.current}
          onApplyLevel={(axis, level) => {
            applyOutlineLevel(api, outlineRef.current, axis, level);
            setOutlineTick((t) => t + 1);
          }}
          onCleared={() => {
            setOutlineTick((t) => t + 1);
            addToast("info", "Đã xóa dàn bài.");
          }}
        />
      )}

      {/* Main workspace row: grid + optional right drawer */}
      <div className="flex-1 flex min-h-0 min-w-0 relative">
        <div
          className={
            viewMode === "page-layout"
              ? "hidden"
              : "flex-1 min-h-0 min-w-0 relative"
          }
        >
          <div
            ref={containerRef}
            className="vn-univer-host"
            data-hide-formula-bar={!formulaBarVisible ? "true" : undefined}
          />

          {api && (
            <WorkbookVisualsOverlay
              api={api}
              activeSheetId={activeSheetId}
              charts={charts}
              shapes={shapes}
              onUpdateChart={(next) =>
                setCharts((prev) => prev.map((c) => (c.id === next.id ? next : c)))
              }
              onDeleteChart={(id) => {
                setCharts((prev) => prev.filter((c) => c.id !== id));
                if (sidePane?.kind === "chart" && sidePane.chartId === id) setSidePane(null);
              }}
              onCustomizeChart={(chartId) => setSidePane({ kind: "chart", chartId })}
              onUpdateShape={(next) =>
                setShapes((prev) => prev.map((s) => (s.id === next.id ? next : s)))
              }
              onDeleteShape={(id) => setShapes((prev) => prev.filter((s) => s.id !== id))}
              onEditShapeProps={(shape) => setEditingShape(shape)}
            />
          )}

          {isLoading && (
            <div className="absolute inset-0 z-20 bg-white/90 flex flex-col items-center justify-center gap-2.5">
              <Loader2 className="w-6 h-6 text-emerald-600 animate-spin" />
              <p className="text-[13px] font-medium text-slate-700">
                Đang tải bảng tính…
              </p>
            </div>
          )}

          {loadError && (
            <div className="absolute inset-0 z-30 bg-white flex flex-col items-center justify-center p-8 text-center">
              <div className="w-11 h-11 rounded-full bg-red-50 flex items-center justify-center mb-3">
                <AlertTriangle className="w-5 h-5 text-red-600" />
              </div>
              <h3 className="text-[15px] font-semibold text-slate-900 mb-1">
                Không mở được bảng tính
              </h3>
              <p className="text-[13px] text-slate-600 max-w-md">{loadError}</p>
            </div>
          )}
        </div>

        {viewMode === "page-layout" && api && (
          <PageLayoutView
            api={api}
            fileName={tab.title}
            setup={pageSetup}
            onOpenHeaderFooter={() => requestDialog("header-footer")}
            onOpenPrint={() => requestDialog("print")}
            onExit={() => setViewMode("normal")}
          />
        )}

        {/* Side Panels */}
        {activeChart && api && (
          <ChartCustomizePanel
            chart={activeChart}
            data={readChartDataFromSheet(api, activeChart.sourceRange)}
            onChange={(next) =>
              setCharts((prev) => prev.map((c) => (c.id === next.id ? next : c)))
            }
            onDelete={() => {
              setCharts((prev) => prev.filter((c) => c.id !== activeChart.id));
              setSidePane(null);
            }}
            onClose={() => setSidePane(null)}
          />
        )}

        {activePivot && api && (
          <PivotFieldPane
            api={api}
            config={activePivot}
            onChange={(next) =>
              setPivots((prev) => prev.map((p) => (p.id === next.id ? next : p)))
            }
            onNotify={handleNotify}
            onClose={() => setSidePane(null)}
          />
        )}

        {sidePane?.kind === "comments" && (
          <ThreadedCommentsPane
            api={api}
            activeSheetId={activeSheetId}
            activeCellRef={sheetState.address}
            threads={threads}
            onThreadsChange={setThreads}
            onClose={() => setSidePane(null)}
          />
        )}
      </div>

      {/* Shape Properties Modal */}
      {editingShape && (
        <VisualPropertiesDialog
          shape={editingShape}
          onSave={(next) => {
            setShapes((prev) => prev.map((s) => (s.id === next.id ? next : s)));
            markTabDirty(tab.id, true);
          }}
          onClose={() => setEditingShape(null)}
        />
      )}

      {/* VN-Office Status Bar */}
      <div className="no-print h-7 shrink-0 border-t border-slate-200 bg-slate-50 px-3 flex items-center justify-between gap-3 text-[11px] text-slate-600">
        <div className="flex items-center gap-2 min-w-0">
          <span className="inline-flex items-center gap-1.5 px-2 py-0.5 rounded bg-emerald-50 text-emerald-700 border border-emerald-200 font-medium shrink-0">
            <span className="w-1.5 h-1.5 rounded-full bg-emerald-500" />
            Bảng tính
          </span>
          <span className="font-semibold text-slate-700 tabular-nums shrink-0">
            {sheetState.address}
          </span>
          {saveModeLabel && (
            <span className="hidden lg:inline px-1.5 py-0.5 rounded bg-slate-200/70 text-slate-600 font-medium shrink-0">
              {saveModeLabel}
            </span>
          )}
          {isFrozen && (
            <span className="px-1.5 py-0.5 rounded bg-sky-50 text-sky-700 border border-sky-200 font-medium shrink-0">
              Cố định {sheetState.frozenRows}H/{sheetState.frozenColumns}C
            </span>
          )}
          {protectedNow && (
            <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-amber-50 text-amber-700 border border-amber-200 font-medium shrink-0">
              <Lock className="w-3 h-3" />
              Đã bảo vệ
            </span>
          )}
        </div>

        <div className="flex items-center gap-2.5 min-w-0 shrink-0">
          {stats.count > 1 && (
            <div
              className="hidden md:flex items-center gap-2.5 text-[11px] text-slate-700 tabular-nums pr-2 border-r border-slate-200"
              aria-live="polite"
            >
              <span>
                Đếm: <strong>{formatStat(stats.count)}</strong>
              </span>
              {stats.numericCount > 0 && (
                <>
                  <span>
                    Tổng: <strong>{formatStat(stats.sum)}</strong>
                  </span>
                  <span>
                    TB: <strong>{formatStat(stats.average)}</strong>
                  </span>
                  <span>
                    Min: <strong>{formatStat(stats.min)}</strong>
                  </span>
                  <span>
                    Max: <strong>{formatStat(stats.max)}</strong>
                  </span>
                </>
              )}
            </div>
          )}

          <div className="flex items-center gap-0.5 border-r border-slate-200 pr-2">
            <button
              type="button"
              disabled={!api}
              onClick={() => setViewMode("normal")}
              className={`w-5 h-5 inline-flex items-center justify-center rounded ${
                viewMode === "normal" ? "bg-emerald-100 text-emerald-800" : "hover:bg-slate-200"
              }`}
              title="Chế độ Bình thường"
              aria-label="Chế độ Bình thường"
            >
              <Table2 className="w-3 h-3" />
            </button>
            <button
              type="button"
              disabled={!api}
              onClick={() => setViewMode("page-layout")}
              className={`w-5 h-5 inline-flex items-center justify-center rounded ${
                viewMode === "page-layout" ? "bg-emerald-100 text-emerald-800" : "hover:bg-slate-200"
              }`}
              title="Chế độ Bố trí trang"
              aria-label="Chế độ Bố trí trang"
            >
              <BookOpen className="w-3 h-3" />
            </button>
          </div>

          <div className="flex items-center gap-1">
            <button
              type="button"
              disabled={!api}
              onClick={() => api && setZoomPercent(api, clampZoomPercent(sheetState.zoomPercent - 15))}
              className="w-5 h-5 inline-flex items-center justify-center rounded hover:bg-slate-200 disabled:opacity-40"
              title="Thu nhỏ"
              aria-label="Thu nhỏ"
            >
              <Minus className="w-3 h-3" />
            </button>
            <button
              type="button"
              disabled={!api}
              onClick={() => requestDialog("zoom")}
              className="px-1.5 h-5 inline-flex items-center justify-center rounded hover:bg-slate-200 text-slate-700 font-medium tabular-nums disabled:opacity-40"
              title="Chọn tỷ lệ thu phóng"
            >
              {sheetState.zoomPercent}%
            </button>
            <button
              type="button"
              disabled={!api}
              onClick={() => api && setZoomPercent(api, clampZoomPercent(sheetState.zoomPercent + 15))}
              className="w-5 h-5 inline-flex items-center justify-center rounded hover:bg-slate-200 disabled:opacity-40"
              title="Phóng to"
              aria-label="Phóng to"
            >
              <Plus className="w-3 h-3" />
            </button>
          </div>

          <button
            type="button"
            onClick={handleExportCsv}
            className="inline-flex items-center gap-1 px-2 py-0.5 rounded hover:bg-slate-200/80 text-slate-700 font-medium transition-colors shrink-0"
            title="Xuất trang tính hiện tại ra CSV (UTF-8)"
          >
            <Download className="w-3 h-3" />
            Xuất CSV
          </button>
        </div>
      </div>
    </div>
  );
}

export default function XlsxModule() {
  const openTabs = useAppStore((s) => s.openTabs);
  const activeTabId = useAppStore((s) => s.activeTabId);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);

  const activeTab =
    openTabs.find((t) => t.id === activeTabId && t.moduleType === "xlsx") ??
    openTabs.find((t) => t.moduleType === "xlsx") ??
    null;

  if (!activeTab) {
    return (
      <div className="flex-1 flex items-center justify-center p-8">
        <EmptyState
          className="max-w-lg w-full"
          icon={<Table2 className="w-6 h-6 text-emerald-600" />}
          title="Chưa có bảng tính nào đang mở"
          description="Mở tệp .xlsx, .xls, .ods từ máy tính hoặc tạo bảng tính mới để bắt đầu."
          action={
            <>
              <Button
                variant="primary"
                size="sm"
                icon={<FolderOpen className="w-4 h-4" />}
                onClick={() => void openFromDisk()}
              >
                Mở bảng tính
              </Button>
              <Button
                variant="secondary"
                size="sm"
                icon={<Plus className="w-4 h-4" />}
                onClick={() => createNewDocument("xlsx")}
              >
                Tạo bảng tính mới
              </Button>
            </>
          }
        />
      </div>
    );
  }

  return <XlsxEditorPane key={activeTab.id} tab={activeTab} />;
}
