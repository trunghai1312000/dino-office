import { useEffect, useMemo, useRef, useState, type ChangeEvent } from "react";
import type { Univer } from "@univerjs/core";
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd,
  AlignVerticalJustifyStart,
  ArrowDownAZ,
  ArrowDownToLine,
  ArrowUpAZ,
  ArrowUpDown,
  BarChart3,
  Baseline,
  Bold,
  BookOpen,
  Calculator,
  CheckSquare,
  ChevronDown,
  ChevronUp,
  Clipboard,
  Columns3,
  Copy,
  CopyX,
  Download,
  Eraser,
  EyeOff,
  FileSpreadsheet,
  Filter,
  FilterX,
  FolderTree,
  GitBranch,
  Grid2x2,
  Grid3x3,
  Hash,
  Heading,
  ImagePlus,
  Italic,
  Layers,
  LayoutGrid,
  ListTree,
  Lock,
  LockOpen,
  Maximize2,
  Merge,
  MessageSquare,
  MessageSquarePlus,
  MessageSquareX,
  Minus,
  PaintBucket,
  Paintbrush,
  Palette,
  Percent,
  PieChart,
  Plus,
  Printer,
  Redo2,
  RefreshCw,
  RotateCw,
  Rows3,
  Scissors,
  Search,
  SearchCode,
  Shapes,
  ShieldCheck,
  Sigma,
  SlidersHorizontal,
  Snowflake,
  Sparkles,
  Strikethrough,
  Table2,
  TableProperties,
  Tag,
  Target,
  Trash2,
  Type,
  Underline,
  Undo2,
  Ungroup,
  WrapText,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import "@/modules/xlsx/ribbon/ribbon.css";
import { RecommendedChartsDialog } from "@/modules/xlsx/features/ChartPanels";
import {
  CHART_KIND_LABELS,
  type ChartKind,
  type WorkbookChartItem,
} from "@/modules/xlsx/features/chartEngine";
import { PivotDialog } from "@/modules/xlsx/features/PivotDialogs";
import type { PivotConfig } from "@/modules/xlsx/features/pivotEngine";
import {
  InsertShapeDialog,
  type WorkbookShapeItem,
} from "@/modules/xlsx/features/VisualDialogs";
import {
  ConsolidateDialog,
  DataTableDialog,
  FillSeriesDialog,
  GoalSeekDialog,
  RemoveDuplicatesDialog,
  SubtotalDialog,
} from "@/modules/xlsx/features/DataDialogs";
import {
  FunctionArgumentsDialog,
  InsertFunctionDialog,
  NameManagerDialog,
} from "@/modules/xlsx/features/FormulaDialogs";
import {
  HeaderFooterDialog,
  PrintDialog,
  ProtectSheetDialog,
} from "@/modules/xlsx/features/ReviewLayoutDialogs";
import type { FunctionSpec } from "@/modules/xlsx/features/formulaTools";
import type { PageSetupConfig, PaperSizeId } from "@/modules/xlsx/features/printEngine";
import {
  AxisSizeDialog,
  FormatCellsDialog,
  GoToDialog,
  PasteSpecialDialog,
  ZoomDialog,
} from "@/modules/xlsx/ribbon/dialogs";
import {
  CELL_STYLE_PRESETS,
  FONT_FAMILIES,
  FONT_SIZES,
  FUNCTION_CATEGORIES,
  NUMBER_FORMAT_PRESETS,
  PERCENT_PATTERN,
  SHEET_THEMES,
  THOUSANDS_PATTERN,
  VN_CURRENCY_PATTERN,
  clampZoomPercent,
  numberFormatId,
  stepFontSize,
} from "@/modules/xlsx/ribbon/ribbonUtils";
import {
  addNote,
  applyCellStyle,
  applySheetTheme,
  autoFitColumns,
  autoFitRows,
  autoSum,
  calculateNow,
  changeDecimals,
  clearConditionalFormatting,
  clearFilterCriteria,
  clearRange,
  copy,
  cut,
  deleteCells,
  deleteNote,
  fill,
  formatAsTable,
  formatPainter,
  freeze,
  hideActiveSheet,
  insertCells,
  insertFunctionTemplate,
  insertPicture,
  insertShiftingCells,
  mergeCells,
  openConditionalFormatting,
  openDataValidation,
  openFind,
  openReplace,
  paste,
  reapplyFilter,
  redo,
  setBorders,
  setFill,
  setFontColor,
  setFontFamily,
  setFontSize,
  setGridlinesHidden,
  setHorizontalAlign,
  setNumberFormat,
  setRotation,
  setTabColor,
  setVerticalAlign,
  setWrap,
  setZoomPercent,
  sortAscending,
  sortCustom,
  sortDescending,
  splitTextToColumns,
  textToNumber,
  toggleBold,
  toggleCheckbox,
  toggleFilter,
  toggleItalic,
  toggleStrike,
  toggleUnderline,
  undo,
  type BorderKind,
  type SheetsApi,
} from "@/modules/xlsx/ribbon/sheetCommands";
import type { SheetState } from "@/modules/xlsx/ribbon/useSheetState";
import { t } from "@/modules/xlsx/ribbon/vi";
import {
  ColorButton,
  Combo,
  MenuButton,
  RibbonGroup,
  Row,
  Rows,
  Sep,
  ToolButton,
  type MenuItem,
} from "@/modules/xlsx/ribbon/widgets";

export type RibbonTabId =
  | "home"
  | "insert"
  | "layout"
  | "formulas"
  | "data"
  | "review"
  | "view";

type ActiveDialog =
  | { kind: "goto" }
  | { kind: "zoom" }
  | { kind: "axis"; axis: "row" | "col" }
  | { kind: "format-cells"; tab?: "number" | "alignment" | "font" | "border" | "fill" }
  | { kind: "paste-special" }
  | { kind: "name-manager" }
  | { kind: "insert-function" }
  | { kind: "function-args"; spec: FunctionSpec }
  | { kind: "dedupe" }
  | { kind: "fill-series" }
  | { kind: "goal-seek" }
  | { kind: "data-table" }
  | { kind: "subtotal" }
  | { kind: "consolidate" }
  | { kind: "protect"; mode: "protect" | "unprotect" }
  | { kind: "header-footer" }
  | { kind: "print" }
  | { kind: "recommended-charts" }
  | { kind: "pivot-create" }
  | { kind: "insert-shape" }
  | null;

export type WorkbookViewMode = "normal" | "page-layout";

export interface SheetsRibbonProps {
  api: SheetsApi | null;
  univer: Univer | null;
  fileName: string;
  state: SheetState;
  formulaBarVisible: boolean;
  onToggleFormulaBar: () => void;
  onExportCsv: () => void;
  onNotify: (message: string) => void;
  pageSetup: PageSetupConfig;
  onPageSetupChange: (next: PageSetupConfig) => void;
  viewMode: WorkbookViewMode;
  onViewModeChange: (mode: WorkbookViewMode) => void;
  isSheetProtected: boolean;
  onProtectionChange: () => void;
  onOutlineAction: (action: "group-row" | "group-col" | "ungroup-row" | "ungroup-col" | "clear") => void;
  hasTraceArrows: boolean;
  onTracePrecedents: () => void;
  onTraceDependents: () => void;
  onClearTraceArrows: () => void;
  onInsertChart: (chart: Omit<WorkbookChartItem, "id" | "sheetId" | "x" | "y" | "width" | "height">) => void;
  onQuickInsertChart: (kind: ChartKind) => void;
  onInsertShape: (shape: Omit<WorkbookShapeItem, "id" | "sheetId" | "x" | "y" | "width" | "height">) => void;
  onPivotCreated: (config: PivotConfig) => void;
  commentCount: number;
  commentsOpen: boolean;
  onToggleComments: () => void;
  dialogRequest?: {
    type: "goto" | "zoom" | "format-cells" | "paste-special" | "print" | "header-footer";
    seq: number;
  } | null;
}

const FONT_SIZE_OPTIONS = FONT_SIZES.map(String);

const RIBBON_TABS: readonly { id: RibbonTabId; label: string }[] = [
  { id: "home", label: "Trang đầu" },
  { id: "insert", label: "Chèn" },
  { id: "layout", label: "Bố cục trang" },
  { id: "formulas", label: "Công thức" },
  { id: "data", label: "Dữ liệu" },
  { id: "review", label: "Xem lại" },
  { id: "view", label: "Xem" },
];

export function SheetsRibbon({
  api,
  univer,
  fileName,
  state,
  formulaBarVisible,
  onToggleFormulaBar,
  onExportCsv,
  onNotify,
  pageSetup,
  onPageSetupChange,
  viewMode,
  onViewModeChange,
  isSheetProtected,
  onProtectionChange,
  onOutlineAction,
  hasTraceArrows,
  onTracePrecedents,
  onTraceDependents,
  onClearTraceArrows,
  onInsertChart,
  onQuickInsertChart,
  onInsertShape,
  onPivotCreated,
  commentCount,
  commentsOpen,
  onToggleComments,
  dialogRequest,
}: SheetsRibbonProps) {
  const [activeTab, setActiveTab] = useState<RibbonTabId>("home");
  const [collapsed, setCollapsed] = useState(false);
  const [dialog, setDialog] = useState<ActiveDialog>(null);
  const imageInputRef = useRef<HTMLInputElement | null>(null);

  const disabled = !api || !state.canEdit;

  useEffect(() => {
    if (!dialogRequest || !api) return;
    if (dialogRequest.type === "format-cells") {
      setDialog({ kind: "format-cells", tab: "number" });
    } else if (dialogRequest.type === "goto") {
      setDialog({ kind: "goto" });
    } else if (dialogRequest.type === "zoom") {
      setDialog({ kind: "zoom" });
    } else if (dialogRequest.type === "paste-special") {
      setDialog({ kind: "paste-special" });
    } else if (dialogRequest.type === "print") {
      setDialog({ kind: "print" });
    } else if (dialogRequest.type === "header-footer") {
      setDialog({ kind: "header-footer" });
    }
  }, [dialogRequest, api]);

  const runWithApi = (fn: (a: SheetsApi) => unknown) => {
    if (!api) return;
    fn(api);
  };

  const handleFormatAsTable = async () => {
    if (!api) return;
    const res = await formatAsTable(api);
    if (res === "ok") onNotify("Đã định dạng vùng chọn thành bảng");
    else if (res === "no-selection") onNotify("Hãy chọn vùng ô dữ liệu trước khi tạo bảng");
    else onNotify("Không thể tạo bảng ở vùng chọn hiện tại (có thể trùng bảng khác)");
  };

  const handleInsertImage = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file || !api) return;
    try {
      const ok = await insertPicture(api, file);
      if (ok) onNotify(`Đã chèn hình ảnh: ${file.name}`);
      else onNotify("Không thể chèn hình ảnh vào trang tính");
    } catch {
      onNotify("Tệp hình ảnh không hợp lệ hoặc không đọc được");
    }
  };

  const currentNumberFmtId = useMemo(
    () => numberFormatId(state.numberFormat),
    [state.numberFormat]
  );

  const currentNumberFmtLabel = useMemo(() => {
    const hit = NUMBER_FORMAT_PRESETS.find((p) => p.id === currentNumberFmtId);
    return hit ? t(hit.key, hit.fallback) : "Tùy chỉnh";
  }, [currentNumberFmtId]);

  const pasteItems: MenuItem[] = [
    { id: "all", label: "Dán tất cả", hint: "Ctrl+V", onSelect: () => runWithApi((a) => void paste(a, "all")) },
    { id: "value", label: "Chỉ giá trị", onSelect: () => runWithApi((a) => void paste(a, "value")) },
    { id: "formula", label: "Chỉ công thức", onSelect: () => runWithApi((a) => void paste(a, "formula")) },
    { id: "format", label: "Chỉ định dạng", onSelect: () => runWithApi((a) => void paste(a, "format")) },
    { id: "col-width", label: "Độ rộng cột", onSelect: () => runWithApi((a) => void paste(a, "col-width")) },
    { id: "besides-border", label: "Tất cả trừ viền", onSelect: () => runWithApi((a) => void paste(a, "besides-border")) },
    { id: "sep1", separator: true },
    {
      id: "special",
      label: "Dán đặc biệt…",
      hint: "Ctrl+Alt+V",
      onSelect: () => setDialog({ kind: "paste-special" }),
    },
  ];

  const borderItems: MenuItem[] = [
    ...(
      [
        ["bottom", "Viền dưới"],
        ["top", "Viền trên"],
        ["left", "Viền trái"],
        ["right", "Viền phải"],
        ["sep1", ""],
        ["none", "Không viền"],
        ["all", "Tất cả viền"],
        ["outer", "Viền ngoài"],
        ["thick-outer", "Viền ngoài đậm"],
      ] as [BorderKind | "sep1", string][]
    ).map(([id, label]): MenuItem =>
      id === "sep1"
        ? { id, separator: true }
        : {
            id,
            label,
            onSelect: () => runWithApi((a) => setBorders(a, id)),
          }
    ),
    { id: "sep2", separator: true },
    {
      id: "more",
      label: "Tùy chỉnh viền…",
      onSelect: () => setDialog({ kind: "format-cells", tab: "border" }),
    },
  ];

  const orientationItems: MenuItem[] = [
    { id: "0", label: "Ngang (0°)", onSelect: () => runWithApi((a) => setRotation(a, 0)) },
    { id: "45", label: "Nghiêng lên (45°)", onSelect: () => runWithApi((a) => setRotation(a, 45)) },
    { id: "-45", label: "Nghiêng xuống (−45°)", onSelect: () => runWithApi((a) => setRotation(a, -45)) },
    { id: "90", label: "Xoay dọc lên (90°)", onSelect: () => runWithApi((a) => setRotation(a, 90)) },
    { id: "-90", label: "Xoay dọc xuống (−90°)", onSelect: () => runWithApi((a) => setRotation(a, -90)) },
  ];

  const mergeItems: MenuItem[] = [
    { id: "center", label: "Gộp & căn giữa", onSelect: () => runWithApi((a) => mergeCells(a, "center")) },
    { id: "across", label: "Gộp theo hàng ngang", onSelect: () => runWithApi((a) => mergeCells(a, "across")) },
    { id: "all", label: "Gộp tất cả ô", onSelect: () => runWithApi((a) => mergeCells(a, "all")) },
    { id: "sep", separator: true },
    { id: "unmerge", label: "Bỏ gộp ô", onSelect: () => runWithApi((a) => mergeCells(a, "unmerge")) },
  ];

  const numberFormatItems: MenuItem[] = [
    ...NUMBER_FORMAT_PRESETS.map(
      (p): MenuItem => ({
        id: p.id,
        label: t(p.key, p.fallback),
        checked: currentNumberFmtId === p.id,
        onSelect: () => runWithApi((a) => setNumberFormat(a, p.pattern)),
      })
    ),
    { id: "sep-num", separator: true },
    {
      id: "more-num",
      label: "Định dạng số khác…",
      onSelect: () => setDialog({ kind: "format-cells", tab: "number" }),
    },
  ];

  const cellStyleItems: MenuItem[] = CELL_STYLE_PRESETS.map((p) => ({
    id: p.id,
    label: t(p.key, p.fallback),
    icon: (
      <span
        style={{
          display: "inline-block",
          width: 12,
          height: 12,
          borderRadius: 2,
          background: p.background ?? "#ffffff",
          border: "1px solid #cbd5e1",
        }}
      />
    ),
    onSelect: () => runWithApi((a) => applyCellStyle(a, p.id)),
  }));

  const cfItems: MenuItem[] = [
    {
      id: "open",
      label: "Quản lý quy tắc…",
      onSelect: () => runWithApi((a) => void openConditionalFormatting(a)),
    },
    { id: "sep-cf", separator: true },
    {
      id: "clear-range",
      label: "Xóa quy tắc ở vùng chọn",
      onSelect: () => runWithApi((a) => void clearConditionalFormatting(a, "range")),
    },
    {
      id: "clear-sheet",
      label: "Xóa quy tắc toàn trang tính",
      onSelect: () => runWithApi((a) => void clearConditionalFormatting(a, "sheet")),
    },
  ];

  const insertCellItems: MenuItem[] = [
    { id: "row", label: "Chèn hàng", onSelect: () => runWithApi((a) => insertCells(a, "row")) },
    { id: "col", label: "Chèn cột", onSelect: () => runWithApi((a) => insertCells(a, "col")) },
    { id: "sep-ins", separator: true },
    {
      id: "shift-down",
      label: "Chèn ô (dịch xuống)",
      onSelect: () => runWithApi((a) => insertShiftingCells(a, "rows")),
    },
    {
      id: "shift-right",
      label: "Chèn ô (dịch phải)",
      onSelect: () => runWithApi((a) => insertShiftingCells(a, "columns")),
    },
  ];

  const deleteCellItems: MenuItem[] = [
    { id: "row", label: "Xóa hàng", onSelect: () => runWithApi((a) => deleteCells(a, "row")) },
    { id: "col", label: "Xóa cột", onSelect: () => runWithApi((a) => deleteCells(a, "col")) },
  ];

  const formatCellMenuItems: MenuItem[] = [
    { id: "rh", label: "Chiều cao hàng…", onSelect: () => setDialog({ kind: "axis", axis: "row" }) },
    { id: "rh-auto", label: "Tự khớp chiều cao hàng", onSelect: () => runWithApi(autoFitRows) },
    { id: "sep-fc1", separator: true },
    { id: "cw", label: "Độ rộng cột…", onSelect: () => setDialog({ kind: "axis", axis: "col" }) },
    { id: "cw-auto", label: "Tự khớp độ rộng cột", onSelect: () => runWithApi(autoFitColumns) },
    { id: "sep-fc2", separator: true },
    {
      id: "fc-dialog",
      label: "Định dạng ô…",
      hint: "Ctrl+1",
      onSelect: () => setDialog({ kind: "format-cells", tab: "number" }),
    },
  ];

  const autoSumItems: MenuItem[] = [
    { id: "SUM", label: "Tổng (SUM)", onSelect: () => runWithApi((a) => autoSum(a, "SUM")) },
    { id: "AVERAGE", label: "Trung bình (AVERAGE)", onSelect: () => runWithApi((a) => autoSum(a, "AVERAGE")) },
    { id: "COUNT", label: "Đếm số (COUNT)", onSelect: () => runWithApi((a) => autoSum(a, "COUNT")) },
    { id: "MAX", label: "Lớn nhất (MAX)", onSelect: () => runWithApi((a) => autoSum(a, "MAX")) },
    { id: "MIN", label: "Nhỏ nhất (MIN)", onSelect: () => runWithApi((a) => autoSum(a, "MIN")) },
  ];

  const fillItems: MenuItem[] = [
    { id: "down", label: "Điền xuống", onSelect: () => runWithApi((a) => void fill(a, "down")) },
    { id: "right", label: "Điền sang phải", onSelect: () => runWithApi((a) => void fill(a, "right")) },
    { id: "sep-fill", separator: true },
    { id: "series", label: "Điền chuỗi…", onSelect: () => setDialog({ kind: "fill-series" }) },
  ];

  const clearItems: MenuItem[] = [
    { id: "all", label: "Xóa tất cả", onSelect: () => runWithApi((a) => clearRange(a, "all")) },
    { id: "formats", label: "Xóa định dạng", onSelect: () => runWithApi((a) => clearRange(a, "formats")) },
    { id: "contents", label: "Xóa nội dung", onSelect: () => runWithApi((a) => clearRange(a, "contents")) },
  ];

  const sortFilterItems: MenuItem[] = [
    { id: "asc", label: "Sắp xếp A → Z", icon: <ArrowUpAZ className="w-3.5 h-3.5" />, onSelect: () => runWithApi((a) => void sortAscending(a)) },
    { id: "desc", label: "Sắp xếp Z → A", icon: <ArrowDownAZ className="w-3.5 h-3.5" />, onSelect: () => runWithApi((a) => void sortDescending(a)) },
    { id: "custom", label: "Sắp xếp tùy chỉnh…", icon: <ArrowUpDown className="w-3.5 h-3.5" />, onSelect: () => runWithApi((a) => void sortCustom(a)) },
    { id: "sep-sf", separator: true },
    {
      id: "filter",
      label: state.filterOn ? "Tắt bộ lọc" : "Bật bộ lọc",
      checked: state.filterOn,
      icon: <Filter className="w-3.5 h-3.5" />,
      onSelect: () => runWithApi((a) => void toggleFilter(a)),
    },
    { id: "clear-filter", label: "Xóa điều kiện lọc", icon: <FilterX className="w-3.5 h-3.5" />, onSelect: () => runWithApi((a) => void clearFilterCriteria(a)) },
    { id: "reapply-filter", label: "Áp dụng lại bộ lọc", icon: <RefreshCw className="w-3.5 h-3.5" />, onSelect: () => runWithApi((a) => void reapplyFilter(a)) },
  ];

  const findItems: MenuItem[] = [
    { id: "find", label: "Tìm kiếm…", hint: "Ctrl+F", icon: <Search className="w-3.5 h-3.5" />, onSelect: () => runWithApi((a) => void openFind(a)) },
    { id: "replace", label: "Thay thế…", hint: "Ctrl+H", icon: <SearchCode className="w-3.5 h-3.5" />, onSelect: () => runWithApi((a) => void openReplace(a)) },
    { id: "sep-f", separator: true },
    { id: "goto", label: "Đi tới…", hint: "Ctrl+G", onSelect: () => setDialog({ kind: "goto" }) },
  ];

  const freezeItems: MenuItem[] = [
    {
      id: "selection",
      label: "Cố định tại ô đang chọn",
      onSelect: () => runWithApi((a) => void freeze(a, "selection")),
    },
    {
      id: "top-row",
      label: "Cố định hàng đầu tiên",
      checked: state.frozenRows === 1 && state.frozenColumns === 0,
      onSelect: () => runWithApi((a) => void freeze(a, "top-row")),
    },
    {
      id: "first-col",
      label: "Cố định cột đầu tiên",
      checked: state.frozenColumns === 1 && state.frozenRows === 0,
      onSelect: () => runWithApi((a) => void freeze(a, "first-column")),
    },
    { id: "sep-fr", separator: true },
    {
      id: "none",
      label: "Bỏ cố định khung",
      disabled: state.frozenRows === 0 && state.frozenColumns === 0,
      onSelect: () => runWithApi((a) => void freeze(a, "none")),
    },
  ];

  const themeItems: MenuItem[] = SHEET_THEMES.map((theme) => ({
    id: theme.id,
    label: theme.label,
    icon: (
      <span
        style={{
          display: "inline-block",
          width: 12,
          height: 12,
          borderRadius: 2,
          background: theme.headerBg,
          border: "1px solid rgba(15,23,42,0.18)",
        }}
      />
    ),
    hint: theme.fontFamily,
    onSelect: () =>
      runWithApi((a) => {
        if (applySheetTheme(a, theme.id)) {
          onNotify(`Đã áp dụng chủ đề: ${theme.label}`);
        }
      }),
  }));

  const isFrozen = state.frozenRows > 0 || state.frozenColumns > 0;

  return (
    <div className="vn-xr-root no-print" role="region" aria-label="Thanh công cụ bảng tính">
      <input
        ref={imageInputRef}
        type="file"
        accept="image/*"
        className="hidden"
        onChange={(e) => void handleInsertImage(e)}
      />

      {/* Tab Bar */}
      <div className="vn-xr-tabbar">
        <div className="vn-xr-quick">
          <ToolButton
            icon={<Undo2 className="w-3.5 h-3.5" />}
            title="Hoàn tác (Ctrl+Z)"
            disabled={disabled}
            onClick={() => runWithApi(undo)}
          />
          <ToolButton
            icon={<Redo2 className="w-3.5 h-3.5" />}
            title="Làm lại (Ctrl+Y)"
            disabled={disabled}
            onClick={() => runWithApi(redo)}
          />
        </div>

        <div className="vn-xr-tabs" role="tablist" aria-label="Thẻ lệnh bảng tính">
          {RIBBON_TABS.map((tab) => (
            <button
              key={tab.id}
              type="button"
              role="tab"
              aria-selected={activeTab === tab.id}
              className={`vn-xr-tab${activeTab === tab.id && !collapsed ? " is-active" : ""}`}
              onClick={() => {
                if (activeTab === tab.id && collapsed) setCollapsed(false);
                else setActiveTab(tab.id);
              }}
              onDoubleClick={() => {
                if (activeTab === tab.id) setCollapsed((v) => !v);
              }}
            >
              {tab.label}
            </button>
          ))}
        </div>

        <div className="vn-xr-tabbar-meta">
          <span className="vn-xr-pill" title="Ô đang chọn">
            {state.address}
          </span>
          <button
            type="button"
            className="vn-xr-zoom-chip"
            title="Mở hộp thoại Thu phóng"
            disabled={disabled}
            onClick={() => setDialog({ kind: "zoom" })}
          >
            {state.zoomPercent}%
          </button>
          <button
            type="button"
            className="vn-xr-collapse-btn"
            title={collapsed ? "Mở rộng thanh công cụ" : "Thu gọn thanh công cụ"}
            aria-label={collapsed ? "Mở rộng thanh công cụ" : "Thu gọn thanh công cụ"}
            onClick={() => setCollapsed((v) => !v)}
          >
            {collapsed ? <ChevronDown className="w-3.5 h-3.5" /> : <ChevronUp className="w-3.5 h-3.5" />}
          </button>
        </div>
      </div>

      {/* Ribbon Content Strip */}
      {!collapsed && (
        <div className="vn-xr-strip" role="tabpanel">
          {activeTab === "home" && (
            <>
              <RibbonGroup label="Bảng tạm">
                <MenuButton
                  large
                  icon={<Clipboard className="w-4 h-4 text-emerald-700" />}
                  label="Dán"
                  title="Dán (Ctrl+V)"
                  disabled={disabled}
                  onMain={() => runWithApi((a) => void paste(a, "all"))}
                  items={pasteItems}
                />
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<Scissors className="w-3.5 h-3.5" />}
                      title="Cắt (Ctrl+X)"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void cut(a))}
                    />
                    <ToolButton
                      icon={<Copy className="w-3.5 h-3.5" />}
                      title="Sao chép (Ctrl+C)"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void copy(a))}
                    />
                  </Row>
                  <Row>
                    <MenuButton
                      icon={<Paintbrush className="w-3.5 h-3.5 text-amber-600" />}
                      title="Chép định dạng (một lần / liên tục)"
                      disabled={disabled}
                      onMain={() => runWithApi((a) => void formatPainter(a, false))}
                      items={[
                        {
                          id: "once",
                          label: "Chép định dạng 1 lần",
                          onSelect: () => runWithApi((a) => void formatPainter(a, false)),
                        },
                        {
                          id: "infinite",
                          label: "Chép định dạng liên tục",
                          onSelect: () => runWithApi((a) => void formatPainter(a, true)),
                        },
                      ]}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Phông chữ">
                <Rows>
                  <Row>
                    <Combo
                      value={state.fontFamily}
                      options={FONT_FAMILIES}
                      title="Phông chữ"
                      width={122}
                      onCommit={(f) => runWithApi((a) => setFontFamily(a, f))}
                    />
                    <Combo
                      value={String(state.fontSize)}
                      options={FONT_SIZE_OPTIONS}
                      title="Cỡ chữ"
                      width={52}
                      onCommit={(s) => {
                        const n = Number(s.replace(",", "."));
                        if (Number.isFinite(n)) runWithApi((a) => setFontSize(a, n));
                      }}
                    />
                    <ToolButton
                      icon={<span className="font-semibold text-[11px]">A▲</span>}
                      title="Tăng cỡ chữ"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setFontSize(a, stepFontSize(state.fontSize, 1)))}
                    />
                    <ToolButton
                      icon={<span className="font-semibold text-[10px]">A▼</span>}
                      title="Giảm cỡ chữ"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setFontSize(a, stepFontSize(state.fontSize, -1)))}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<Bold className="w-3.5 h-3.5" />}
                      title="Đậm (Ctrl+B)"
                      active={state.bold}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => toggleBold(a, state.bold))}
                    />
                    <ToolButton
                      icon={<Italic className="w-3.5 h-3.5" />}
                      title="Nghiêng (Ctrl+I)"
                      active={state.italic}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => toggleItalic(a, state.italic))}
                    />
                    <ToolButton
                      icon={<Underline className="w-3.5 h-3.5" />}
                      title="Gạch chân (Ctrl+U)"
                      active={state.underline}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => toggleUnderline(a, state.underline))}
                    />
                    <ToolButton
                      icon={<Strikethrough className="w-3.5 h-3.5" />}
                      title="Gạch ngang"
                      active={state.strike}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => toggleStrike(a, state.strike))}
                    />
                    <Sep />
                    <MenuButton
                      icon={<Grid2x2 className="w-3.5 h-3.5" />}
                      title="Đường viền ô"
                      disabled={disabled}
                      items={borderItems}
                    />
                    <ColorButton
                      icon={<PaintBucket className="w-3.5 h-3.5" />}
                      title="Màu nền ô"
                      color={state.fill}
                      noneLabel="Không tô nền"
                      customLabel="Màu khác…"
                      onPick={(hex) => runWithApi((a) => setFill(a, hex))}
                    />
                    <ColorButton
                      icon={<Baseline className="w-3.5 h-3.5" />}
                      title="Màu chữ"
                      color={state.fontColor}
                      noneLabel="Màu tự động"
                      customLabel="Màu khác…"
                      onPick={(hex) => runWithApi((a) => setFontColor(a, hex))}
                    />
                    <Sep />
                    <ToolButton
                      icon={<SlidersHorizontal className="w-3.5 h-3.5" />}
                      title="Mở hộp thoại Định dạng ô (Ctrl+1)"
                      disabled={disabled}
                      onClick={() => setDialog({ kind: "format-cells", tab: "font" })}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Căn chỉnh">
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<AlignVerticalJustifyStart className="w-3.5 h-3.5" />}
                      title="Căn trên cùng"
                      active={state.vAlign === "top"}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void setVerticalAlign(a, "top"))}
                    />
                    <ToolButton
                      icon={<AlignVerticalJustifyCenter className="w-3.5 h-3.5" />}
                      title="Căn giữa dọc"
                      active={state.vAlign === "middle"}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void setVerticalAlign(a, "middle"))}
                    />
                    <ToolButton
                      icon={<AlignVerticalJustifyEnd className="w-3.5 h-3.5" />}
                      title="Căn dưới cùng"
                      active={state.vAlign === "bottom"}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void setVerticalAlign(a, "bottom"))}
                    />
                    <Sep />
                    <MenuButton
                      icon={<AlignJustify className="w-3.5 h-3.5" />}
                      title="Hướng chữ"
                      disabled={disabled}
                      items={orientationItems}
                    />
                    <ToolButton
                      icon={<WrapText className="w-3.5 h-3.5" />}
                      title="Tự động xuống dòng"
                      active={state.wrap}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setWrap(a, !state.wrap))}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<AlignLeft className="w-3.5 h-3.5" />}
                      title="Căn trái"
                      active={state.hAlign === "left"}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void setHorizontalAlign(a, "left"))}
                    />
                    <ToolButton
                      icon={<AlignCenter className="w-3.5 h-3.5" />}
                      title="Căn giữa"
                      active={state.hAlign === "center"}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void setHorizontalAlign(a, "center"))}
                    />
                    <ToolButton
                      icon={<AlignRight className="w-3.5 h-3.5" />}
                      title="Căn phải"
                      active={state.hAlign === "right"}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void setHorizontalAlign(a, "right"))}
                    />
                    <Sep />
                    <MenuButton
                      icon={<Merge className="w-3.5 h-3.5" />}
                      label="Gộp ô"
                      title="Gộp & căn giữa ô"
                      active={state.merged}
                      disabled={disabled}
                      onMain={() =>
                        runWithApi((a) => mergeCells(a, state.merged ? "unmerge" : "center"))
                      }
                      items={mergeItems}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Số">
                <Rows>
                  <Row>
                    <MenuButton
                      icon={<Hash className="w-3.5 h-3.5 text-slate-500" />}
                      label={currentNumberFmtLabel}
                      title="Định dạng số"
                      disabled={disabled}
                      items={numberFormatItems}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<span className="font-semibold text-[11px]">₫</span>}
                      title="Tiền tệ VNĐ (#,##0 ₫)"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setNumberFormat(a, VN_CURRENCY_PATTERN))}
                    />
                    <ToolButton
                      icon={<Percent className="w-3.5 h-3.5" />}
                      title="Phần trăm (0%)"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setNumberFormat(a, PERCENT_PATTERN))}
                    />
                    <ToolButton
                      icon={<span className="font-bold text-[12px]">,</span>}
                      title="Phân cách hàng nghìn (#,##0)"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setNumberFormat(a, THOUSANDS_PATTERN))}
                    />
                    <Sep />
                    <ToolButton
                      icon={<span className="font-mono text-[10.5px]">.0+</span>}
                      title="Tăng chữ số thập phân"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void changeDecimals(a, 1))}
                    />
                    <ToolButton
                      icon={<span className="font-mono text-[10.5px]">.0−</span>}
                      title="Giảm chữ số thập phân"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void changeDecimals(a, -1))}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Kiểu">
                <Rows>
                  <Row>
                    <MenuButton
                      icon={<Sparkles className="w-3.5 h-3.5 text-amber-600" />}
                      label="Định dạng ĐK"
                      title="Định dạng có điều kiện"
                      disabled={disabled}
                      items={cfItems}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<Table2 className="w-3.5 h-3.5 text-emerald-700" />}
                      label="Tạo bảng"
                      title="Định dạng vùng chọn thành bảng"
                      disabled={disabled}
                      onClick={() => void handleFormatAsTable()}
                    />
                    <MenuButton
                      icon={<LayoutGrid className="w-3.5 h-3.5 text-blue-600" />}
                      label="Kiểu ô"
                      title="Áp dụng kiểu ô dựng sẵn"
                      disabled={disabled}
                      items={cellStyleItems}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Ô">
                <Rows>
                  <Row>
                    <MenuButton
                      icon={<Plus className="w-3.5 h-3.5 text-emerald-700" />}
                      label="Chèn"
                      title="Chèn hàng, cột hoặc ô"
                      disabled={disabled}
                      items={insertCellItems}
                    />
                    <MenuButton
                      icon={<Trash2 className="w-3.5 h-3.5 text-red-600" />}
                      label="Xóa"
                      title="Xóa hàng hoặc cột"
                      disabled={disabled}
                      items={deleteCellItems}
                    />
                  </Row>
                  <Row>
                    <MenuButton
                      icon={<Rows3 className="w-3.5 h-3.5" />}
                      label="Định dạng"
                      title="Chiều cao hàng, độ rộng cột, định dạng ô"
                      disabled={disabled}
                      items={formatCellMenuItems}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Chỉnh sửa">
                <MenuButton
                  large
                  icon={<Sigma className="w-4 h-4 text-emerald-700" />}
                  label="Tính tổng"
                  title="Tự động tính tổng (SUM)"
                  disabled={disabled}
                  onMain={() => runWithApi((a) => autoSum(a, "SUM"))}
                  items={autoSumItems}
                />
                <Rows>
                  <Row>
                    <MenuButton
                      icon={<ArrowDownToLine className="w-3.5 h-3.5" />}
                      label="Điền"
                      title="Điền công thức/giá trị"
                      disabled={disabled}
                      items={fillItems}
                    />
                    <MenuButton
                      icon={<Eraser className="w-3.5 h-3.5" />}
                      label="Xóa"
                      title="Xóa nội dung hoặc định dạng"
                      disabled={disabled}
                      items={clearItems}
                    />
                  </Row>
                  <Row>
                    <MenuButton
                      icon={<ArrowUpDown className="w-3.5 h-3.5" />}
                      label="Lọc"
                      title="Sắp xếp & Lọc"
                      active={state.filterOn}
                      disabled={disabled}
                      items={sortFilterItems}
                    />
                    <MenuButton
                      icon={<Search className="w-3.5 h-3.5" />}
                      label="Tìm"
                      title="Tìm kiếm, thay thế & đi tới"
                      disabled={disabled}
                      items={findItems}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>
            </>
          )}

          {activeTab === "insert" && (
            <>
              <RibbonGroup label="Bảng">
                <ToolButton
                  large
                  icon={<Table2 className="w-4 h-4 text-emerald-700" />}
                  label="Bảng"
                  title="Định dạng vùng chọn thành bảng"
                  disabled={disabled}
                  onClick={() => void handleFormatAsTable()}
                />
                <ToolButton
                  large
                  icon={<TableProperties className="w-4 h-4 text-indigo-600" />}
                  label="PivotTable"
                  title="Tạo bảng tổng hợp PivotTable từ vùng chọn"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "pivot-create" })}
                />
              </RibbonGroup>

              <RibbonGroup label="Biểu đồ">
                <ToolButton
                  large
                  icon={<PieChart className="w-4 h-4 text-blue-600" />}
                  label="Gợi ý biểu đồ"
                  title="Phân tích vùng chọn và gợi ý biểu đồ phù hợp"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "recommended-charts" })}
                />
                <MenuButton
                  large
                  icon={<BarChart3 className="w-4 h-4 text-emerald-700" />}
                  label="Biểu đồ"
                  title="Chèn nhanh biểu đồ từ vùng chọn"
                  disabled={disabled}
                  items={(Object.keys(CHART_KIND_LABELS) as ChartKind[]).map((k) => ({
                    id: k,
                    label: CHART_KIND_LABELS[k],
                    onSelect: () => onQuickInsertChart(k),
                  }))}
                />
              </RibbonGroup>

              <RibbonGroup label="Minh họa">
                <ToolButton
                  large
                  icon={<ImagePlus className="w-4 h-4 text-blue-600" />}
                  label="Hình ảnh"
                  title="Chèn hình ảnh từ máy tính"
                  disabled={disabled}
                  onClick={() => imageInputRef.current?.click()}
                />
                <ToolButton
                  large
                  icon={<Shapes className="w-4 h-4 text-amber-600" />}
                  label="Hình khối"
                  title="Chèn hình khối hoặc hộp văn bản"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "insert-shape" })}
                />
              </RibbonGroup>

              <RibbonGroup label="Điều khiển">
                <ToolButton
                  large
                  icon={<CheckSquare className="w-4 h-4 text-emerald-700" />}
                  label="Hộp kiểm"
                  title="Chèn / bật tắt hộp kiểm trong ô"
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void toggleCheckbox(a))}
                />
              </RibbonGroup>

              <RibbonGroup label="Ghi chú & Bình luận">
                <ToolButton
                  large
                  icon={<MessageSquarePlus className="w-4 h-4 text-amber-600" />}
                  label="Ghi chú"
                  title="Thêm hoặc sửa ghi chú tại ô đang chọn"
                  disabled={disabled}
                  onClick={() => runWithApi(addNote)}
                />
                <ToolButton
                  large
                  icon={<MessageSquare className="w-4 h-4 text-emerald-700" />}
                  label={commentCount > 0 ? `Bình luận (${commentCount})` : "Bình luận"}
                  title="Mở ngăn Bình luận theo luồng"
                  active={commentsOpen}
                  disabled={disabled}
                  onClick={onToggleComments}
                />
                <ToolButton
                  large
                  icon={<MessageSquareX className="w-4 h-4 text-slate-600" />}
                  label="Xóa ghi chú"
                  title="Xóa ghi chú ở vùng đang chọn"
                  disabled={disabled}
                  onClick={() => runWithApi(deleteNote)}
                />
              </RibbonGroup>

              <RibbonGroup label="Hàm nhanh">
                <ToolButton
                  large
                  icon={<Calculator className="w-4 h-4 text-emerald-700" />}
                  label="Chèn hàm"
                  title="Mở hộp thoại chèn hàm (fx)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "insert-function" })}
                />
                <MenuButton
                  large
                  icon={<Sigma className="w-4 h-4 text-emerald-700" />}
                  label="Tính tổng"
                  title="Tự động chèn công thức tổng hợp"
                  disabled={disabled}
                  onMain={() => runWithApi((a) => autoSum(a, "SUM"))}
                  items={autoSumItems}
                />
              </RibbonGroup>

              <RibbonGroup label="Văn bản">
                <ToolButton
                  large
                  icon={<Heading className="w-4 h-4 text-slate-700" />}
                  label="Đầu / Chân trang"
                  title="Thiết lập đầu trang và chân trang khi in"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "header-footer" })}
                />
              </RibbonGroup>
            </>
          )}

          {activeTab === "layout" && (
            <>
              <RibbonGroup label="Chủ đề">
                <MenuButton
                  large
                  icon={<Palette className="w-4 h-4 text-indigo-600" />}
                  label="Chủ đề"
                  title="Áp dụng chủ đề màu sắc & phông chữ cho bảng/vùng chọn"
                  disabled={disabled}
                  items={themeItems}
                />
              </RibbonGroup>

              <RibbonGroup label="Thiết lập trang & In">
                <ToolButton
                  large
                  icon={<Printer className="w-4 h-4 text-emerald-700" />}
                  label="Xem trước & In"
                  title="Thiết lập trang và xem trước khi in (Ctrl+P)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "print" })}
                />
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<RotateCw className="w-3.5 h-3.5" />}
                      label={pageSetup.orientation === "landscape" ? "Ngang" : "Dọc"}
                      title="Chuyển hướng giấy Dọc / Ngang"
                      disabled={disabled}
                      onClick={() =>
                        onPageSetupChange({
                          ...pageSetup,
                          orientation: pageSetup.orientation === "portrait" ? "landscape" : "portrait",
                        })
                      }
                    />
                    <MenuButton
                      icon={<FileSpreadsheet className="w-3.5 h-3.5" />}
                      label={pageSetup.paperSize}
                      title="Chọn khổ giấy in"
                      disabled={disabled}
                      items={(["A4", "A5", "Letter", "Legal"] as PaperSizeId[]).map((p) => ({
                        id: p,
                        label: p,
                        checked: pageSetup.paperSize === p,
                        onSelect: () => onPageSetupChange({ ...pageSetup, paperSize: p }),
                      }))}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<Heading className="w-3.5 h-3.5" />}
                      label="Đầu/Chân trang…"
                      title="Chỉnh đầu trang và chân trang"
                      disabled={disabled}
                      onClick={() => setDialog({ kind: "header-footer" })}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Tùy chọn trang tính">
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<Grid3x3 className="w-3.5 h-3.5" />}
                      label="Đường lưới"
                      title="Hiện / ẩn đường lưới bảng tính"
                      active={!state.gridlinesHidden}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setGridlinesHidden(a, !state.gridlinesHidden))}
                    />
                    <ToolButton
                      icon={<Type className="w-3.5 h-3.5" />}
                      label="Thanh công thức"
                      title="Hiện / ẩn thanh công thức"
                      active={formulaBarVisible}
                      disabled={disabled}
                      onClick={onToggleFormulaBar}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<TableProperties className="w-3.5 h-3.5" />}
                      label="In tiêu đề"
                      title="In tiêu đề cột A,B và hàng 1,2"
                      active={pageSetup.showHeadings}
                      disabled={disabled}
                      onClick={() =>
                        onPageSetupChange({ ...pageSetup, showHeadings: !pageSetup.showHeadings })
                      }
                    />
                    <ColorButton
                      icon={<FileSpreadsheet className="w-3.5 h-3.5" />}
                      title="Màu thẻ trang tính (Tab color)"
                      color={null}
                      noneLabel="Màu mặc định"
                      customLabel="Màu khác…"
                      onPick={(hex) => runWithApi((a) => setTabColor(a, hex))}
                    />
                    <ToolButton
                      icon={<EyeOff className="w-3.5 h-3.5" />}
                      title="Ẩn trang tính hiện tại"
                      disabled={disabled}
                      onClick={() =>
                        runWithApi((a) => {
                          if (!hideActiveSheet(a)) {
                            onNotify("Không thể ẩn trang tính cuối cùng trong sổ làm việc");
                          }
                        })
                      }
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Xuất">
                <ToolButton
                  large
                  icon={<Download className="w-4 h-4 text-emerald-700" />}
                  label="Xuất CSV"
                  title="Xuất trang tính hiện tại ra tệp CSV (UTF-8)"
                  disabled={disabled}
                  onClick={onExportCsv}
                />
              </RibbonGroup>
            </>
          )}

          {activeTab === "formulas" && (
            <>
              <RibbonGroup label="Thư viện hàm">
                <ToolButton
                  large
                  icon={<Calculator className="w-4 h-4 text-emerald-700" />}
                  label="Chèn hàm"
                  title="Mở hộp thoại Chèn hàm & nhập đối số (fx)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "insert-function" })}
                />
                <MenuButton
                  large
                  icon={<Sigma className="w-4 h-4 text-emerald-700" />}
                  label="Tự động tổng"
                  title="Tự động tính tổng / trung bình / đếm / lớn nhất / nhỏ nhất"
                  disabled={disabled}
                  onMain={() => runWithApi((a) => autoSum(a, "SUM"))}
                  items={autoSumItems}
                />
                <Rows>
                  <Row>
                    {FUNCTION_CATEGORIES.slice(0, 3).map((cat) => (
                      <MenuButton
                        key={cat.id}
                        icon={<span className="font-mono text-[10px] font-bold text-emerald-700">fx</span>}
                        label={cat.label}
                        title={`Hàm ${cat.label}`}
                        disabled={disabled}
                        items={cat.functions.map((fn) => ({
                          id: fn,
                          label: `=${fn}()`,
                          onSelect: () =>
                            runWithApi((a) => {
                              if (insertFunctionTemplate(a, fn)) {
                                onNotify(`Đã chèn mẫu hàm =${fn}() vào ô ${state.address}`);
                              }
                            }),
                        }))}
                      />
                    ))}
                  </Row>
                  <Row>
                    {FUNCTION_CATEGORIES.slice(3, 6).map((cat) => (
                      <MenuButton
                        key={cat.id}
                        icon={<span className="font-mono text-[10px] font-bold text-emerald-700">fx</span>}
                        label={cat.label}
                        title={`Hàm ${cat.label}`}
                        disabled={disabled}
                        items={cat.functions.map((fn) => ({
                          id: fn,
                          label: `=${fn}()`,
                          onSelect: () =>
                            runWithApi((a) => {
                              if (insertFunctionTemplate(a, fn)) {
                                onNotify(`Đã chèn mẫu hàm =${fn}() vào ô ${state.address}`);
                              }
                            }),
                        }))}
                      />
                    ))}
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Tên đã xác định">
                <ToolButton
                  large
                  icon={<Tag className="w-4 h-4 text-blue-600" />}
                  label="Quản lý tên"
                  title="Thêm, sửa, xóa vùng tên (Name Manager)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "name-manager" })}
                />
              </RibbonGroup>

              <RibbonGroup label="Kiểm tra công thức">
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<GitBranch className="w-3.5 h-3.5 text-blue-700" />}
                      label="Dò tiền nhiệm"
                      title="Vẽ mũi tên từ các ô mà công thức đang đọc"
                      disabled={disabled}
                      onClick={onTracePrecedents}
                    />
                    <ToolButton
                      icon={<GitBranch className="w-3.5 h-3.5 text-indigo-600 rotate-180" />}
                      label="Dò phụ thuộc"
                      title="Vẽ mũi tên tới các công thức đang đọc ô này"
                      disabled={disabled}
                      onClick={onTraceDependents}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<Eraser className="w-3.5 h-3.5" />}
                      label="Xóa mũi tên"
                      title="Xóa tất cả mũi tên dò tìm công thức"
                      disabled={disabled || !hasTraceArrows}
                      onClick={onClearTraceArrows}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Tính toán">
                <ToolButton
                  large
                  icon={<RefreshCw className="w-4 h-4 text-blue-600" />}
                  label="Tính ngay"
                  title="Chạy lại toàn bộ công thức trong sổ làm việc"
                  disabled={disabled}
                  onClick={() =>
                    runWithApi((a) => {
                      calculateNow(a);
                      onNotify("Đã tính toán lại toàn bộ công thức");
                    })
                  }
                />
              </RibbonGroup>
            </>
          )}

          {activeTab === "data" && (
            <>
              <RibbonGroup label="Sắp xếp & Lọc">
                <ToolButton
                  large
                  icon={<ArrowUpAZ className="w-4 h-4 text-slate-700" />}
                  label="A → Z"
                  title="Sắp xếp tăng dần"
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void sortAscending(a))}
                />
                <ToolButton
                  large
                  icon={<ArrowDownAZ className="w-4 h-4 text-slate-700" />}
                  label="Z → A"
                  title="Sắp xếp giảm dần"
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void sortDescending(a))}
                />
                <ToolButton
                  large
                  icon={<ArrowUpDown className="w-4 h-4 text-slate-700" />}
                  label="Tùy chỉnh"
                  title="Sắp xếp tùy chỉnh theo nhiều cột"
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void sortCustom(a))}
                />
                <Sep />
                <ToolButton
                  large
                  icon={<Filter className="w-4 h-4 text-emerald-700" />}
                  label="Bộ lọc"
                  title="Bật / tắt bộ lọc tự động"
                  active={state.filterOn}
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void toggleFilter(a))}
                />
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<FilterX className="w-3.5 h-3.5" />}
                      label="Xóa lọc"
                      title="Xóa tất cả điều kiện lọc"
                      disabled={disabled || !state.filterOn}
                      onClick={() => runWithApi((a) => void clearFilterCriteria(a))}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<RefreshCw className="w-3.5 h-3.5" />}
                      label="Áp dụng lại"
                      title="Tính toán lại bộ lọc"
                      disabled={disabled || !state.filterOn}
                      onClick={() => runWithApi((a) => void reapplyFilter(a))}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Công cụ dữ liệu">
                <ToolButton
                  large
                  icon={<Columns3 className="w-4 h-4 text-blue-600" />}
                  label="Tách cột"
                  title="Chuyển văn bản thành nhiều cột"
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void splitTextToColumns(a))}
                />
                <ToolButton
                  large
                  icon={<CopyX className="w-4 h-4 text-red-600" />}
                  label="Xóa trùng"
                  title="Xóa các hàng trùng lặp trong vùng chọn"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "dedupe" })}
                />
                <ToolButton
                  large
                  icon={<Layers className="w-4 h-4 text-indigo-600" />}
                  label="Hợp nhất"
                  title="Hợp nhất nhiều vùng dữ liệu (Consolidate)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "consolidate" })}
                />
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<Hash className="w-3.5 h-3.5" />}
                      label="Chữ → Số"
                      title="Chuyển giá trị dạng văn bản sang số"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void textToNumber(a))}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<ShieldCheck className="w-3.5 h-3.5 text-emerald-700" />}
                      label="Xác thực"
                      title="Thiết lập quy tắc xác thực dữ liệu (Data Validation)"
                      disabled={disabled}
                      onClick={() => runWithApi((a) => void openDataValidation(a))}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Phân tích giả định">
                <ToolButton
                  large
                  icon={<Target className="w-4 h-4 text-amber-600" />}
                  label="Mục tiêu"
                  title="Dò tìm mục tiêu (Goal Seek)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "goal-seek" })}
                />
                <ToolButton
                  large
                  icon={<TableProperties className="w-4 h-4 text-blue-600" />}
                  label="Bảng DL"
                  title="Bảng dữ liệu độ nhạy (Data Table)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "data-table" })}
                />
              </RibbonGroup>

              <RibbonGroup label="Dàn bài (Outline)">
                <Rows>
                  <Row>
                    <MenuButton
                      icon={<FolderTree className="w-3.5 h-3.5 text-emerald-700" />}
                      label="Nhóm"
                      title="Nhóm hàng hoặc cột vào dàn bài"
                      disabled={disabled}
                      items={[
                        { id: "gr", label: "Nhóm hàng đang chọn", onSelect: () => onOutlineAction("group-row") },
                        { id: "gc", label: "Nhóm cột đang chọn", onSelect: () => onOutlineAction("group-col") },
                      ]}
                    />
                    <MenuButton
                      icon={<Ungroup className="w-3.5 h-3.5" />}
                      label="Bỏ nhóm"
                      title="Bỏ nhóm dàn bài"
                      disabled={disabled}
                      items={[
                        { id: "ur", label: "Bỏ nhóm hàng", onSelect: () => onOutlineAction("ungroup-row") },
                        { id: "uc", label: "Bỏ nhóm cột", onSelect: () => onOutlineAction("ungroup-col") },
                        { id: "sep-o", separator: true },
                        { id: "clr", label: "Xóa toàn bộ dàn bài", onSelect: () => onOutlineAction("clear") },
                      ]}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<ListTree className="w-3.5 h-3.5 text-emerald-700" />}
                      label="Tổng phụ…"
                      title="Chèn hàng Tổng phụ (SUBTOTAL) theo nhóm"
                      disabled={disabled}
                      onClick={() => setDialog({ kind: "subtotal" })}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Xuất dữ liệu">
                <ToolButton
                  large
                  icon={<Download className="w-4 h-4 text-emerald-700" />}
                  label="Xuất CSV"
                  title="Xuất trang tính hiện tại ra tệp CSV (UTF-8)"
                  disabled={disabled}
                  onClick={onExportCsv}
                />
              </RibbonGroup>
            </>
          )}

          {activeTab === "review" && (
            <>
              <RibbonGroup label="Bình luận luồng">
                <ToolButton
                  large
                  icon={<MessageSquare className="w-4 h-4 text-emerald-700" />}
                  label={commentCount > 0 ? `Hiện (${commentCount})` : "Bình luận"}
                  title="Bật / tắt ngăn bình luận theo luồng"
                  active={commentsOpen}
                  disabled={disabled}
                  onClick={onToggleComments}
                />
              </RibbonGroup>

              <RibbonGroup label="Ghi chú">
                <ToolButton
                  large
                  icon={<MessageSquarePlus className="w-4 h-4 text-amber-600" />}
                  label="Ghi chú mới"
                  title="Thêm hoặc chỉnh sửa ghi chú tại ô đang chọn"
                  disabled={disabled}
                  onClick={() => runWithApi(addNote)}
                />
                <ToolButton
                  large
                  icon={<MessageSquareX className="w-4 h-4 text-slate-600" />}
                  label="Xóa ghi chú"
                  title="Xóa ghi chú trong vùng đang chọn"
                  disabled={disabled}
                  onClick={() => runWithApi(deleteNote)}
                />
              </RibbonGroup>

              <RibbonGroup label="Kiểm tra & Điều hướng">
                <ToolButton
                  large
                  icon={<Search className="w-4 h-4 text-blue-600" />}
                  label="Tìm kiếm"
                  title="Tìm kiếm trong bảng tính (Ctrl+F)"
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void openFind(a))}
                />
                <ToolButton
                  large
                  icon={<SearchCode className="w-4 h-4 text-blue-600" />}
                  label="Thay thế"
                  title="Tìm và thay thế (Ctrl+H)"
                  disabled={disabled}
                  onClick={() => runWithApi((a) => void openReplace(a))}
                />
                <ToolButton
                  large
                  icon={<ArrowDownToLine className="w-4 h-4 text-slate-700" />}
                  label="Đi tới…"
                  title="Đi tới địa chỉ ô hoặc vùng (Ctrl+G)"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "goto" })}
                />
              </RibbonGroup>
              <RibbonGroup label="Bảo vệ">
                <ToolButton
                  large
                  icon={
                    isSheetProtected ? (
                      <LockOpen className="w-4 h-4 text-amber-600" />
                    ) : (
                      <Lock className="w-4 h-4 text-emerald-700" />
                    )
                  }
                  label={isSheetProtected ? "Bỏ bảo vệ" : "Bảo vệ trang"}
                  title={
                    isSheetProtected
                      ? "Gỡ bỏ bảo vệ trang tính hiện tại"
                      : "Bảo vệ trang tính (tùy chọn mật khẩu & quyền)"
                  }
                  active={isSheetProtected}
                  disabled={disabled}
                  onClick={() =>
                    setDialog({
                      kind: "protect",
                      mode: isSheetProtected ? "unprotect" : "protect",
                    })
                  }
                />
              </RibbonGroup>
            </>
          )}

          {activeTab === "view" && (
            <>
              <RibbonGroup label="Chế độ xem">
                <ToolButton
                  large
                  icon={<Table2 className="w-4 h-4 text-emerald-700" />}
                  label="Bình thường"
                  title="Xem lưới bảng tính bình thường"
                  active={viewMode === "normal"}
                  disabled={disabled}
                  onClick={() => onViewModeChange("normal")}
                />
                <ToolButton
                  large
                  icon={<BookOpen className="w-4 h-4 text-blue-600" />}
                  label="Bố trí trang"
                  title="Xem theo từng trang như khi in, chỉnh đầu/chân trang"
                  active={viewMode === "page-layout"}
                  disabled={disabled}
                  onClick={() => onViewModeChange("page-layout")}
                />
              </RibbonGroup>

              <RibbonGroup label="Hiển thị">
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<Grid3x3 className="w-3.5 h-3.5" />}
                      label="Đường lưới"
                      title="Hiện / ẩn đường lưới bảng tính"
                      active={!state.gridlinesHidden}
                      disabled={disabled}
                      onClick={() => runWithApi((a) => setGridlinesHidden(a, !state.gridlinesHidden))}
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<Type className="w-3.5 h-3.5" />}
                      label="Thanh công thức"
                      title="Hiện / ẩn thanh công thức"
                      active={formulaBarVisible}
                      disabled={disabled}
                      onClick={onToggleFormulaBar}
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Thu phóng">
                <ToolButton
                  large
                  icon={<Maximize2 className="w-4 h-4 text-blue-600" />}
                  label="Thu phóng…"
                  title="Mở hộp thoại chọn tỷ lệ thu phóng"
                  disabled={disabled}
                  onClick={() => setDialog({ kind: "zoom" })}
                />
                <ToolButton
                  large
                  icon={<span className="font-bold text-[12px] text-slate-700">100%</span>}
                  label="Mặc định"
                  title="Đưa thu phóng về 100%"
                  active={state.zoomPercent === 100}
                  disabled={disabled}
                  onClick={() => runWithApi((a) => setZoomPercent(a, 100))}
                />
                <Rows>
                  <Row>
                    <ToolButton
                      icon={<ZoomIn className="w-3.5 h-3.5" />}
                      label="Phóng to"
                      title="Phóng to (+15%)"
                      disabled={disabled}
                      onClick={() =>
                        runWithApi((a) => setZoomPercent(a, clampZoomPercent(state.zoomPercent + 15)))
                      }
                    />
                  </Row>
                  <Row>
                    <ToolButton
                      icon={<ZoomOut className="w-3.5 h-3.5" />}
                      label="Thu nhỏ"
                      title="Thu nhỏ (−15%)"
                      disabled={disabled}
                      onClick={() =>
                        runWithApi((a) => setZoomPercent(a, clampZoomPercent(state.zoomPercent - 15)))
                      }
                    />
                  </Row>
                </Rows>
              </RibbonGroup>

              <RibbonGroup label="Cửa sổ">
                <MenuButton
                  large
                  icon={<Snowflake className="w-4 h-4 text-sky-600" />}
                  label="Cố định khung"
                  title="Cố định hàng / cột khi cuộn"
                  active={isFrozen}
                  disabled={disabled}
                  items={freezeItems}
                />
                <ToolButton
                  large
                  icon={<Minus className="w-4 h-4 text-slate-600" />}
                  label="Bỏ cố định"
                  title="Hủy cố định hàng và cột"
                  disabled={disabled || !isFrozen}
                  onClick={() => runWithApi((a) => void freeze(a, "none"))}
                />
              </RibbonGroup>
            </>
          )}
        </div>
      )}

      {/* Dialogs */}
      {dialog && api && dialog.kind === "goto" && (
        <GoToDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "zoom" && (
        <ZoomDialog
          current={state.zoomPercent}
          onApply={(percent) => setZoomPercent(api, percent)}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "axis" && (
        <AxisSizeDialog api={api} axis={dialog.axis} onClose={() => setDialog(null)} />
      )}
      {dialog && api && dialog.kind === "format-cells" && (
        <FormatCellsDialog
          api={api}
          state={state}
          initialTab={dialog.tab}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "paste-special" && (
        <PasteSpecialDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "name-manager" && (
        <NameManagerDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "insert-function" && (
        <InsertFunctionDialog
          univer={univer}
          onPick={(spec) => setDialog({ kind: "function-args", spec })}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "function-args" && (
        <FunctionArgumentsDialog
          api={api}
          spec={dialog.spec}
          onBack={() => setDialog({ kind: "insert-function" })}
          onClose={() => setDialog(null)}
          onMessage={onNotify}
        />
      )}
      {dialog && api && dialog.kind === "dedupe" && (
        <RemoveDuplicatesDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "fill-series" && (
        <FillSeriesDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "goal-seek" && (
        <GoalSeekDialog api={api} onClose={() => setDialog(null)} />
      )}
      {dialog && api && dialog.kind === "data-table" && (
        <DataTableDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "subtotal" && (
        <SubtotalDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "consolidate" && (
        <ConsolidateDialog api={api} onClose={() => setDialog(null)} onMessage={onNotify} />
      )}
      {dialog && api && dialog.kind === "protect" && (
        <ProtectSheetDialog
          api={api}
          mode={dialog.mode}
          onDone={(msg) => {
            onProtectionChange();
            onNotify(msg);
          }}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "header-footer" && (
        <HeaderFooterDialog
          initialHeader={pageSetup.header}
          initialFooter={pageSetup.footer}
          onApply={(header, footer) => {
            onPageSetupChange({ ...pageSetup, header, footer });
            onNotify("Đã cập nhật Đầu trang & Chân trang.");
          }}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "print" && (
        <PrintDialog
          api={api}
          fileName={fileName}
          setup={pageSetup}
          onSetupChange={onPageSetupChange}
          onOpenHeaderFooter={() => setDialog({ kind: "header-footer" })}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "recommended-charts" && (
        <RecommendedChartsDialog
          api={api}
          onInsert={onInsertChart}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "pivot-create" && (
        <PivotDialog
          api={api}
          onCreated={onPivotCreated}
          onClose={() => setDialog(null)}
        />
      )}
      {dialog && api && dialog.kind === "insert-shape" && (
        <InsertShapeDialog
          onInsert={onInsertShape}
          onClose={() => setDialog(null)}
        />
      )}
    </div>
  );
}
