import { useMemo, useState } from "react";
import { RefreshCw, Trash2, X } from "lucide-react";
import { Dialog, btnGhost, btnPrimary, inputCls } from "@/modules/xlsx/ribbon/dialogs";
import { blockToA1 } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, primaryBlock, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";
import {
  PIVOT_AGG_LABELS,
  readPivotSourceFields,
  writePivotToSheet,
  type PivotAgg,
  type PivotConfig,
} from "@/modules/xlsx/features/pivotEngine";

/* ---------------------------- Create PivotTable --------------------------- */

export function PivotDialog({
  api,
  onCreated,
  onClose,
}: {
  api: SheetsApi;
  onCreated: (config: PivotConfig) => void;
  onClose: () => void;
}) {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  const sourceRange = block ? blockToA1(block) : "";
  const sourceSheetName = ctx?.ws.getSheetName() ?? "";
  const fields = useMemo(
    () => (sourceRange ? readPivotSourceFields(api, sourceSheetName, sourceRange) : []),
    [api, sourceSheetName, sourceRange]
  );

  const [destMode, setDestMode] = useState<"new" | "existing">("new");
  const [targetCell, setTargetCell] = useState("F2");
  const [error, setError] = useState<string | null>(null);

  const create = () => {
    if (!ctx || fields.length === 0) {
      setError("Hãy chọn bảng dữ liệu có hàng tiêu đề trước khi tạo PivotTable.");
      return;
    }
    const config: PivotConfig = {
      id: `pv-${Date.now().toString(36)}`,
      sourceSheetName,
      sourceRange,
      targetSheetId: ctx.ws.getSheetId(),
      targetCell: destMode === "new" ? "NEW_SHEET" : targetCell.trim().toUpperCase() || "A1",
      rowFields: [fields[0]!.colIndex],
      colFields: [],
      valueFields: [
        fields.length > 1
          ? { colIndex: fields[fields.length - 1]!.colIndex, label: fields[fields.length - 1]!.label, agg: "sum" }
          : { colIndex: fields[0]!.colIndex, label: fields[0]!.label, agg: "count" },
      ],
      filters: [],
      showRowTotals: true,
      showColTotals: true,
    };
    const err = writePivotToSheet(api, config);
    if (err) {
      setError(err);
      return;
    }
    onCreated(config);
    onClose();
  };

  return (
    <Dialog
      title="Tạo PivotTable"
      width={420}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button type="button" className={btnPrimary} disabled={fields.length === 0} onClick={create}>
            Tạo PivotTable
          </button>
        </>
      }
    >
      {fields.length === 0 ? (
        <p className="text-slate-500 py-2">
          Hãy chọn vùng bảng dữ liệu (có ít nhất 1 hàng tiêu đề) trên trang tính trước khi tạo PivotTable.
        </p>
      ) : (
        <div className="space-y-3">
          <label className="block">
            <span className="block mb-1 font-medium">Vùng dữ liệu nguồn</span>
            <input
              readOnly
              className={`${inputCls} w-full font-mono bg-slate-50`}
              value={`${sourceSheetName}!${sourceRange}`}
            />
          </label>

          <fieldset className="border border-slate-200 rounded-lg p-2.5 space-y-2">
            <legend className="text-[11px] font-semibold px-1 text-slate-600">Vị trí đặt PivotTable</legend>
            <label className="flex items-center gap-2 cursor-pointer">
              <input
                type="radio"
                name="pv-dest"
                checked={destMode === "new"}
                onChange={() => setDestMode("new")}
              />
              Trang tính mới
            </label>
            <label className="flex items-center gap-2 cursor-pointer">
              <input
                type="radio"
                name="pv-dest"
                checked={destMode === "existing"}
                onChange={() => setDestMode("existing")}
              />
              Ô trên trang tính hiện tại:
              <input
                disabled={destMode !== "existing"}
                className={`${inputCls} w-20 font-mono h-7 disabled:opacity-50`}
                value={targetCell}
                onChange={(e) => setTargetCell(e.target.value.toUpperCase())}
              />
            </label>
          </fieldset>
        </div>
      )}
      {error && (
        <p className="mt-2 text-red-600" role="alert">
          {error}
        </p>
      )}
    </Dialog>
  );
}

/* --------------------------- Pivot Fields Pane ---------------------------- */

export function PivotFieldPane({
  api,
  config,
  onChange,
  onNotify,
  onClose,
}: {
  api: SheetsApi;
  config: PivotConfig;
  onChange: (next: PivotConfig) => void;
  onNotify: (msg: string) => void;
  onClose: () => void;
}) {
  const fields = useMemo(
    () => readPivotSourceFields(api, config.sourceSheetName, config.sourceRange),
    [api, config.sourceSheetName, config.sourceRange]
  );

  const commit = (next: PivotConfig) => {
    const cloned: PivotConfig = { ...next };
    const err = writePivotToSheet(api, cloned);
    onChange(cloned);
    if (err) onNotify(err);
    else onNotify("Đã cập nhật bảng PivotTable.");
  };

  const toggleRow = (colIndex: number) => {
    const nextRows = config.rowFields.includes(colIndex)
      ? config.rowFields.filter((c) => c !== colIndex)
      : [...config.rowFields, colIndex];
    commit({ ...config, rowFields: nextRows });
  };

  const toggleCol = (colIndex: number) => {
    const nextCols = config.colFields.includes(colIndex)
      ? config.colFields.filter((c) => c !== colIndex)
      : [...config.colFields, colIndex];
    commit({ ...config, colFields: nextCols });
  };

  const addValue = (colIndex: number, label: string) => {
    if (config.valueFields.some((v) => v.colIndex === colIndex)) return;
    commit({
      ...config,
      valueFields: [...config.valueFields, { colIndex, label, agg: "sum" }],
    });
  };

  return (
    <aside className="w-72 shrink-0 border-l border-slate-200 bg-white flex flex-col min-h-0">
      <div className="flex items-center justify-between px-3 py-2 border-b border-slate-200 bg-slate-50">
        <h3 className="text-xs font-semibold text-slate-900">Trường PivotTable</h3>
        <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-200" aria-label="Đóng">
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-3 space-y-3 text-xs">
        <div>
          <div className="text-[11px] font-semibold text-slate-600 mb-1.5">Danh sách cột nguồn</div>
          <ul className="border border-slate-200 rounded-lg divide-y divide-slate-100 max-h-[180px] overflow-y-auto">
            {fields.map((f) => (
              <li key={f.colIndex} className="p-1.5 flex items-center justify-between gap-1">
                <span className="truncate font-medium text-slate-800">{f.label}</span>
                <div className="flex items-center gap-0.5 shrink-0 text-[10px]">
                  <button
                    type="button"
                    onClick={() => toggleRow(f.colIndex)}
                    className={`px-1.5 py-0.5 rounded border ${
                      config.rowFields.includes(f.colIndex)
                        ? "bg-emerald-100 border-emerald-400 text-emerald-800 font-semibold"
                        : "border-slate-200 hover:bg-slate-100"
                    }`}
                    title="Thêm/bỏ khỏi Hàng"
                  >
                    Hàng
                  </button>
                  <button
                    type="button"
                    onClick={() => toggleCol(f.colIndex)}
                    className={`px-1.5 py-0.5 rounded border ${
                      config.colFields.includes(f.colIndex)
                        ? "bg-blue-100 border-blue-400 text-blue-800 font-semibold"
                        : "border-slate-200 hover:bg-slate-100"
                    }`}
                    title="Thêm/bỏ khỏi Cột"
                  >
                    Cột
                  </button>
                  <button
                    type="button"
                    onClick={() => addValue(f.colIndex, f.label)}
                    className="px-1.5 py-0.5 rounded border border-slate-200 hover:bg-amber-50 hover:border-amber-300"
                    title="Thêm vào Giá trị"
                  >
                    +GT
                  </button>
                </div>
              </li>
            ))}
          </ul>
        </div>

        <div>
          <div className="text-[11px] font-semibold text-slate-600 mb-1.5">Giá trị (Values)</div>
          {config.valueFields.length === 0 ? (
            <p className="text-slate-400 text-[11px]">Chọn +GT ở trên để thêm chỉ số tổng hợp.</p>
          ) : (
            <div className="space-y-1.5">
              {config.valueFields.map((vf, i) => (
                <div key={`${vf.colIndex}-${i}`} className="p-2 rounded-lg border border-slate-200 bg-slate-50 space-y-1">
                  <div className="flex items-center justify-between">
                    <span className="font-medium truncate">{vf.label}</span>
                    <button
                      type="button"
                      onClick={() =>
                        commit({
                          ...config,
                          valueFields: config.valueFields.filter((_, idx) => idx !== i),
                        })
                      }
                      className="p-0.5 text-slate-400 hover:text-red-600"
                      aria-label="Xóa trường giá trị"
                    >
                      <Trash2 className="w-3 h-3" />
                    </button>
                  </div>
                  <select
                    className={`${inputCls} w-full h-7 text-[11px]`}
                    value={vf.agg}
                    onChange={(e) => {
                      const nextVals = config.valueFields.map((item, idx) =>
                        idx === i ? { ...item, agg: e.target.value as PivotAgg } : item
                      );
                      commit({ ...config, valueFields: nextVals });
                    }}
                  >
                    {(Object.keys(PIVOT_AGG_LABELS) as PivotAgg[]).map((agg) => (
                      <option key={agg} value={agg}>
                        {PIVOT_AGG_LABELS[agg]}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
            </div>
          )}
        </div>

        <div className="space-y-1.5 pt-2 border-t border-slate-100">
          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={config.showRowTotals}
              onChange={(e) => commit({ ...config, showRowTotals: e.target.checked })}
            />
            Hiện tổng theo hàng
          </label>
          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={config.showColTotals}
              onChange={(e) => commit({ ...config, showColTotals: e.target.checked })}
            />
            Hiện hàng Tổng cộng
          </label>
        </div>
      </div>

      <div className="p-3 border-t border-slate-200 bg-slate-50">
        <button
          type="button"
          className={`${btnPrimary} w-full inline-flex items-center justify-center gap-1.5 bg-emerald-700 hover:bg-emerald-800`}
          onClick={() => commit(config)}
        >
          <RefreshCw className="w-3.5 h-3.5" />
          Làm mới PivotTable
        </button>
      </div>
    </aside>
  );
}
