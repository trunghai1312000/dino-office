import type { Editor } from "@tiptap/react";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownToLine,
  ArrowUpDown,
  ArrowUpToLine,
  Calculator,
  Clipboard,
  Columns3,
  Copy,
  FileText,
  Grid,
  Hash,
  ImagePlus,
  Link2,
  List,
  ListOrdered,
  Merge,
  Palette,
  PanelBottom,
  RemoveFormatting,
  Scissors,
  Settings2,
  SplitSquareVertical,
  Table2,
  Trash2,
  Type,
} from "lucide-react";
import { ContextMenu, type ContextMenuEntry } from "@/components/ui/ContextMenu";

export type ContextTargetKind = "text" | "table" | "image" | "headerFooter";

export interface DocxContextMenuState {
  open: boolean;
  x: number;
  y: number;
  kind: ContextTargetKind;
}

interface DocxContextMenuProps {
  state: DocxContextMenuState;
  editor: Editor | null;
  onClose: () => void;
  onPastePlainText: () => void;
  onOpenFontDialog: () => void;
  onOpenParagraphDialog: () => void;
  onOpenTableProperties: () => void;
  onOpenTableSort: () => void;
  onOpenTableFormula: () => void;
  onOpenImageProperties: () => void;
  onOpenHeaderFooter: () => void;
  onOpenPageSetup: () => void;
  onInsertLink: () => void;
}

export function DocxContextMenu({
  state,
  editor,
  onClose,
  onPastePlainText,
  onOpenFontDialog,
  onOpenParagraphDialog,
  onOpenTableProperties,
  onOpenTableSort,
  onOpenTableFormula,
  onOpenImageProperties,
  onOpenHeaderFooter,
  onOpenPageSetup,
  onInsertLink,
}: DocxContextMenuProps) {
  if (!state.open || !editor) return null;

  let items: ContextMenuEntry[] = [];

  if (state.kind === "headerFooter") {
    items = [
      { id: "hf-h", header: "Đầu trang / Chân trang" },
      {
        id: "edit-hf",
        label: "Chỉnh sửa Đầu trang / Chân trang...",
        icon: <PanelBottom className="w-3.5 h-3.5" />,
        onClick: onOpenHeaderFooter,
      },
      {
        id: "page-num",
        label: "Cấu hình đánh số trang...",
        icon: <Hash className="w-3.5 h-3.5" />,
        onClick: onOpenHeaderFooter,
      },
      { id: "div-1", divider: true },
      {
        id: "page-setup",
        label: "Thiết lập trang (Page Setup)...",
        icon: <FileText className="w-3.5 h-3.5" />,
        onClick: onOpenPageSetup,
      },
    ];
  } else if (state.kind === "image") {
    items = [
      { id: "img-h", header: "Hình ảnh / Hình khối" },
      {
        id: "img-props",
        label: "Kích thước, Căn lề & Chú thích...",
        icon: <ImagePlus className="w-3.5 h-3.5" />,
        onClick: onOpenImageProperties,
      },
      { id: "div-img-1", divider: true },
      {
        id: "img-left",
        label: "Căn trái",
        icon: <AlignLeft className="w-3.5 h-3.5" />,
        onClick: () =>
          editor.chain().focus().updateAttributes("image", { align: "left" }).run(),
      },
      {
        id: "img-center",
        label: "Căn giữa",
        icon: <AlignCenter className="w-3.5 h-3.5" />,
        onClick: () =>
          editor.chain().focus().updateAttributes("image", { align: "center" }).run(),
      },
      {
        id: "img-right",
        label: "Căn phải",
        icon: <AlignRight className="w-3.5 h-3.5" />,
        onClick: () =>
          editor.chain().focus().updateAttributes("image", { align: "right" }).run(),
      },
      { id: "div-img-2", divider: true },
      {
        id: "img-del",
        label: "Xóa hình ảnh / hình khối",
        danger: true,
        icon: <Trash2 className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().deleteSelection().run(),
      },
    ];
  } else if (state.kind === "table") {
    items = [
      { id: "tbl-h", header: "Thao tác bảng" },
      {
        id: "row-above",
        label: "Chèn hàng lên trên",
        icon: <ArrowUpToLine className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().addRowBefore().run(),
      },
      {
        id: "row-below",
        label: "Chèn hàng xuống dưới",
        icon: <ArrowDownToLine className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().addRowAfter().run(),
      },
      {
        id: "col-left",
        label: "Chèn cột sang trái",
        icon: <Columns3 className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().addColumnBefore().run(),
      },
      {
        id: "col-right",
        label: "Chèn cột sang phải",
        icon: <Columns3 className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().addColumnAfter().run(),
      },
      { id: "div-tbl-1", divider: true },
      {
        id: "merge",
        label: "Gộp ô (Merge Cells)",
        icon: <Merge className="w-3.5 h-3.5" />,
        disabled: !editor.can().mergeCells(),
        onClick: () => editor.chain().focus().mergeCells().run(),
      },
      {
        id: "split",
        label: "Tách ô (Split Cell)",
        icon: <SplitSquareVertical className="w-3.5 h-3.5" />,
        disabled: !editor.can().splitCell(),
        onClick: () => editor.chain().focus().splitCell().run(),
      },
      {
        id: "equalize",
        label: "Chia đều độ rộng cột",
        icon: <Grid className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().equalizeColumnWidths().run(),
      },
      { id: "div-tbl-2", divider: true },
      { id: "tbl-bdr-h", header: "Đường viền & Căn lề ô" },
      {
        id: "bdr-all",
        label: "Tất cả viền",
        icon: <Grid className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().applyTableBorderPreset("all").run(),
      },
      {
        id: "bdr-none",
        label: "Không viền (No Border)",
        icon: <Table2 className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().applyTableBorderPreset("none").run(),
      },
      {
        id: "bdr-outer",
        label: "Chỉ viền ngoài",
        icon: <Table2 className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().applyTableBorderPreset("outer").run(),
      },
      {
        id: "valign-top",
        label: "Căn dọc trong ô: Trên",
        onClick: () => editor.chain().focus().setCellVerticalAlign("top").run(),
      },
      {
        id: "valign-mid",
        label: "Căn dọc trong ô: Giữa",
        onClick: () => editor.chain().focus().setCellVerticalAlign("middle").run(),
      },
      {
        id: "valign-bot",
        label: "Căn dọc trong ô: Dưới",
        onClick: () => editor.chain().focus().setCellVerticalAlign("bottom").run(),
      },
      {
        id: "cell-bg-soft",
        label: "Tô nền ô xám nhạt (#F1F5F9)",
        icon: <Palette className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().setCellBackground("#F1F5F9").run(),
      },
      {
        id: "tbl-sort",
        label: "Sắp xếp bảng...",
        icon: <ArrowUpDown className="w-3.5 h-3.5" />,
        onClick: onOpenTableSort,
      },
      {
        id: "tbl-formula",
        label: "Công thức trong bảng (=SUM)...",
        icon: <Calculator className="w-3.5 h-3.5" />,
        onClick: onOpenTableFormula,
      },
      {
        id: "tbl-props",
        label: "Thuộc tính bảng...",
        icon: <Settings2 className="w-3.5 h-3.5" />,
        onClick: onOpenTableProperties,
      },
      { id: "div-tbl-3", divider: true },
      {
        id: "del-row",
        label: "Xóa hàng hiện tại",
        danger: true,
        onClick: () => editor.chain().focus().deleteRow().run(),
      },
      {
        id: "del-col",
        label: "Xóa cột hiện tại",
        danger: true,
        onClick: () => editor.chain().focus().deleteColumn().run(),
      },
      {
        id: "del-tbl",
        label: "Xóa toàn bộ bảng",
        danger: true,
        icon: <Trash2 className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().deleteTable().run(),
      },
    ];
  } else {
    items = [
      {
        id: "cut",
        label: "Cắt",
        shortcut: "Ctrl+X",
        icon: <Scissors className="w-3.5 h-3.5" />,
        onClick: () => document.execCommand("cut"),
      },
      {
        id: "copy",
        label: "Sao chép",
        shortcut: "Ctrl+C",
        icon: <Copy className="w-3.5 h-3.5" />,
        onClick: () => document.execCommand("copy"),
      },
      {
        id: "paste-plain",
        label: "Dán văn bản thuần",
        shortcut: "Ctrl+Shift+V",
        icon: <Clipboard className="w-3.5 h-3.5" />,
        onClick: onPastePlainText,
      },
      {
        id: "select-all",
        label: "Chọn tất cả",
        shortcut: "Ctrl+A",
        onClick: () => editor.chain().focus().selectAll().run(),
      },
      { id: "div-txt-1", divider: true },
      {
        id: "font-dlg",
        label: "Phông chữ...",
        icon: <Type className="w-3.5 h-3.5" />,
        onClick: onOpenFontDialog,
      },
      {
        id: "para-dlg",
        label: "Đoạn văn & Tab Stops...",
        icon: <AlignLeft className="w-3.5 h-3.5" />,
        onClick: onOpenParagraphDialog,
      },
      {
        id: "upper",
        label: "Đổi sang IN HOA",
        onClick: () => editor.chain().focus().transformSelectionCase("upper").run(),
      },
      {
        id: "lower",
        label: "Đổi sang chữ thường",
        onClick: () => editor.chain().focus().transformSelectionCase("lower").run(),
      },
      { id: "div-txt-2", divider: true },
      {
        id: "bullet",
        label: "Danh sách dấu đầu dòng",
        icon: <List className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().toggleBulletList().run(),
      },
      {
        id: "ordered",
        label: "Danh sách đánh số",
        icon: <ListOrdered className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().toggleOrderedList().run(),
      },
      {
        id: "link",
        label: "Chèn liên kết...",
        icon: <Link2 className="w-3.5 h-3.5" />,
        onClick: onInsertLink,
      },
      {
        id: "clear-fmt",
        label: "Xóa định dạng",
        icon: <RemoveFormatting className="w-3.5 h-3.5" />,
        onClick: () => editor.chain().focus().clearNodes().unsetAllMarks().run(),
      },
    ];
  }

  return (
    <ContextMenu
      open={state.open}
      x={state.x}
      y={state.y}
      items={items}
      onClose={onClose}
    />
  );
}
