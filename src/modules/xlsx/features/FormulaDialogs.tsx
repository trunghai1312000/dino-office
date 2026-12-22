import { useMemo, useState } from "react";
import type { Univer } from "@univerjs/core";
import { Trash2 } from "lucide-react";
import { Dialog, btnGhost, btnPrimary, inputCls } from "@/modules/xlsx/ribbon/dialogs";
import { getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";
import {
  activeSelectionAbsoluteRef,
  applyDefinedNameAction,
  listDefinedNames,
  readLiveFunctionCatalog,
  type DefinedNameAction,
  type DefinedNameRow,
  type FunctionSpec,
} from "@/modules/xlsx/features/formulaTools";

/* ----------------------------- Name Manager ------------------------------- */

export function NameManagerDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage?: (msg: string) => void;
}) {
  const [rows, setRows] = useState<DefinedNameRow[]>(() => listDefinedNames(api));
  const sheets = useMemo(() => {
    const ctx = getCtx(api);
    return ctx ? ctx.wb.getSheets().map((s) => ({ id: s.getSheetId(), name: s.getSheetName() })) : [];
  }, [api]);

  const [selected, setSelected] = useState<DefinedNameRow | null>(null);
  const [name, setName] = useState("");
  const [ref, setRef] = useState(() => activeSelectionAbsoluteRef(api));
  const [scope, setScope] = useState("");
  const [error, setError] = useState<string | null>(null);

  const pick = (row: DefinedNameRow) => {
    setSelected(row);
    setName(row.name);
    setRef(row.ref);
    setError(null);
  };

  const run = (action: DefinedNameAction) => {
    const failure = applyDefinedNameAction(api, action);
    if (failure) {
      setError(failure);
      return;
    }
    setRows(listDefinedNames(api));
    setSelected(null);
    setName("");
    setRef(activeSelectionAbsoluteRef(api));
    setError(null);
    if (action.kind === "add") onMessage?.(`Đã thêm tên "${action.name}"`);
    else if (action.kind === "update") onMessage?.(`Đã cập nhật tên "${action.name}"`);
    else onMessage?.(`Đã xóa tên "${action.name}"`);
  };

  return (
    <Dialog
      title="Trình quản lý tên (Name Manager)"
      width={620}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Đóng
          </button>
          {selected !== null && (
            <button
              type="button"
              className={btnGhost}
              onClick={() => {
                setSelected(null);
                setName("");
                setRef(activeSelectionAbsoluteRef(api));
                setError(null);
              }}
            >
              Tạo mới
            </button>
          )}
          <button
            type="button"
            className={btnPrimary}
            disabled={!name.trim() || !ref.trim()}
            onClick={() =>
              run(
                selected === null
                  ? { kind: "add", name: name.trim(), ref: ref.trim(), sheetId: scope || null }
                  : {
                      kind: "update",
                      originalName: selected.name,
                      scopeSheetId: selected.scopeSheetId,
                      name: name.trim(),
                      ref: ref.trim(),
                    }
              )
            }
          >
            {selected === null ? "Thêm tên" : "Cập nhật"}
          </button>
        </>
      }
    >
      <div className="border border-slate-200 rounded-lg overflow-hidden mb-3 max-h-[200px] overflow-y-auto">
        <table className="w-full text-left border-collapse text-xs">
          <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
            <tr>
              <th className="py-1.5 px-2.5 font-semibold">Tên</th>
              <th className="py-1.5 px-2.5 font-semibold">Tham chiếu tới</th>
              <th className="py-1.5 px-2.5 font-semibold">Phạm vi</th>
              <th className="py-1.5 px-2 w-8" />
            </tr>
          </thead>
          <tbody>
            {rows.length === 0 && (
              <tr>
                <td colSpan={4} className="py-6 text-center text-slate-400">
                  Chưa có tên đã xác định nào trong sổ làm việc.
                </td>
              </tr>
            )}
            {rows.map((row) => {
              const active =
                selected?.name === row.name && selected.scopeSheetId === row.scopeSheetId;
              return (
                <tr
                  key={`${row.scopeSheetId ?? "wb"}!${row.name}`}
                  onClick={() => pick(row)}
                  className={`border-b border-slate-100 cursor-pointer ${
                    active ? "bg-emerald-50 text-emerald-900" : "hover:bg-slate-50"
                  }`}
                >
                  <td className="py-1.5 px-2.5 font-medium">{row.name}</td>
                  <td className="py-1.5 px-2.5 font-mono text-[11px] truncate max-w-[220px]">
                    {row.ref}
                  </td>
                  <td className="py-1.5 px-2.5 text-slate-600">{row.scopeLabel}</td>
                  <td className="py-1.5 px-2 text-right">
                    <button
                      type="button"
                      title="Xóa tên"
                      aria-label="Xóa tên"
                      className="p-1 rounded hover:bg-red-50 text-slate-400 hover:text-red-600"
                      onClick={(e) => {
                        e.stopPropagation();
                        run({ kind: "remove", name: row.name, scopeSheetId: row.scopeSheetId });
                      }}
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      <div className="grid grid-cols-2 gap-3">
        <label className="block">
          <span className="block mb-1 font-medium text-slate-700">Tên</span>
          <input
            className={`${inputCls} w-full`}
            value={name}
            placeholder="VD: DoanhThu2026"
            onChange={(e) => setName(e.target.value)}
          />
        </label>
        <label className="block">
          <span className="block mb-1 font-medium text-slate-700">Tham chiếu tới</span>
          <input
            className={`${inputCls} w-full font-mono`}
            value={ref}
            placeholder="=Sheet1!$A$1:$B$10"
            onChange={(e) => setRef(e.target.value)}
          />
        </label>
        {selected === null && (
          <label className="block col-span-2">
            <span className="block mb-1 font-medium text-slate-700">Phạm vi</span>
            <select
              className={`${inputCls} w-full`}
              value={scope}
              onChange={(e) => setScope(e.target.value)}
            >
              <option value="">Toàn bộ sổ làm việc (Workbook)</option>
              {sheets.map((s) => (
                <option key={s.id} value={s.id}>
                  Trang tính: {s.name}
                </option>
              ))}
            </select>
          </label>
        )}
      </div>
      {error && (
        <p className="mt-2 text-red-600" role="alert">
          {error}
        </p>
      )}
    </Dialog>
  );
}

/* ---------------------------- Insert Function ----------------------------- */

export function InsertFunctionDialog({
  univer,
  onPick,
  onClose,
}: {
  univer: Univer | null;
  onPick: (spec: FunctionSpec) => void;
  onClose: () => void;
}) {
  const catalog = useMemo(() => readLiveFunctionCatalog(univer), [univer]);
  const categories = useMemo(() => {
    const set = new Set(catalog.map((c) => c.category));
    return ["Tất cả", ...Array.from(set).sort((a, b) => a.localeCompare(b, "vi"))];
  }, [catalog]);

  const [query, setQuery] = useState("");
  const [category, setCategory] = useState("Tất cả");
  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return catalog.filter((item) => {
      if (category !== "Tất cả" && item.category !== category) return false;
      if (!q) return true;
      return (
        item.name.toLowerCase().includes(q) ||
        item.abstract.toLowerCase().includes(q) ||
        item.description.toLowerCase().includes(q)
      );
    });
  }, [catalog, category, query]);

  const [selectedName, setSelectedName] = useState<string>(() => filtered[0]?.name ?? "SUM");
  const activeSpec =
    filtered.find((f) => f.name === selectedName) ?? filtered[0] ?? null;

  return (
    <Dialog
      title="Chèn hàm (Insert Function)"
      width={540}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button
            type="button"
            className={btnPrimary}
            disabled={!activeSpec}
            onClick={() => activeSpec && onPick(activeSpec)}
          >
            Chọn & nhập đối số…
          </button>
        </>
      }
    >
      <div className="grid grid-cols-2 gap-3 mb-2.5">
        <label className="block">
          <span className="block mb-1 font-medium">Tìm kiếm hàm</span>
          <input
            autoFocus
            className={`${inputCls} w-full`}
            value={query}
            placeholder="VD: SUM, VLOOKUP, IF…"
            onChange={(e) => setQuery(e.target.value)}
          />
        </label>
        <label className="block">
          <span className="block mb-1 font-medium">Nhóm hàm</span>
          <select
            className={`${inputCls} w-full`}
            value={category}
            onChange={(e) => setCategory(e.target.value)}
          >
            {categories.map((cat) => (
              <option key={cat} value={cat}>
                {cat}
              </option>
            ))}
          </select>
        </label>
      </div>

      <div className="border border-slate-200 rounded-lg max-h-[210px] overflow-y-auto mb-3">
        {filtered.length === 0 ? (
          <div className="py-8 text-center text-slate-400">Không tìm thấy hàm phù hợp.</div>
        ) : (
          <ul className="divide-y divide-slate-100">
            {filtered.map((item) => {
              const isSelected = activeSpec?.name === item.name;
              return (
                <li key={item.name}>
                  <button
                    type="button"
                    onClick={() => setSelectedName(item.name)}
                    onDoubleClick={() => onPick(item)}
                    className={`w-full text-left px-3 py-1.5 flex items-center justify-between gap-2 ${
                      isSelected ? "bg-emerald-50 text-emerald-900" : "hover:bg-slate-50"
                    }`}
                  >
                    <span className="font-mono font-semibold text-xs">{item.name}</span>
                    <span className="text-[11px] text-slate-500 truncate">{item.category}</span>
                  </button>
                </li>
              );
            })}
          </ul>
        )}
      </div>

      {activeSpec && (
        <div className="rounded-lg bg-slate-50 border border-slate-200 p-2.5 space-y-1">
          <div className="font-mono text-xs font-semibold text-slate-900">
            {activeSpec.syntax}
          </div>
          <p className="text-[11.5px] text-slate-600">
            {activeSpec.description || activeSpec.abstract}
          </p>
        </div>
      )}
    </Dialog>
  );
}

/* -------------------------- Function Arguments ---------------------------- */

export function FunctionArgumentsDialog({
  api,
  spec,
  onBack,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  spec: FunctionSpec;
  onBack: () => void;
  onClose: () => void;
  onMessage?: (msg: string) => void;
}) {
  const baseParams = spec.params.length > 0 ? spec.params : [{ name: "value1", detail: "", require: true, repeat: true }];
  const [values, setValues] = useState<string[]>(() => baseParams.map(() => ""));

  const hasRepeatable = baseParams.some((p) => p.repeat);
  const formulaPreview = useMemo(() => {
    const trimmed = [...values];
    while (trimmed.length > 0 && trimmed[trimmed.length - 1]?.trim() === "") {
      trimmed.pop();
    }
    return `=${spec.name}(${trimmed.join(", ")})`;
  }, [spec.name, values]);

  const apply = () => {
    const ctx = getCtx(api);
    const cell = ctx?.ws.getActiveCell();
    if (!cell) {
      onClose();
      return;
    }
    cell.setFormula(formulaPreview);
    onMessage?.(`Đã chèn công thức ${formulaPreview} vào ô ${cell.getA1Notation()}`);
    onClose();
  };

  return (
    <Dialog
      title={`Đối số hàm — ${spec.name}`}
      width={500}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onBack}>
            ← Quay lại
          </button>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button type="button" className={btnPrimary} onClick={apply}>
            Chèn công thức
          </button>
        </>
      }
    >
      <p className="text-[11.5px] text-slate-600 mb-3">
        {spec.description || spec.abstract}
      </p>

      <div className="space-y-2 max-h-[220px] overflow-y-auto pr-1">
        {values.map((val, idx) => {
          const meta = baseParams[Math.min(idx, baseParams.length - 1)]!;
          const label =
            idx < baseParams.length ? meta.name : `${meta.name.replace(/\d+$/, "")}${idx + 1}`;
          const required = idx < baseParams.length && meta.require;
          return (
            <label key={idx} className="grid grid-cols-[130px_1fr] items-center gap-2">
              <span className={`truncate ${required ? "font-semibold text-slate-900" : "text-slate-600"}`}>
                {label}
                {required && <span className="text-red-500 ml-0.5">*</span>}
              </span>
              <input
                autoFocus={idx === 0}
                className={`${inputCls} w-full font-mono`}
                value={val}
                placeholder={meta.detail || "Ô hoặc giá trị…"}
                onChange={(e) => {
                  const nextVal = e.target.value;
                  setValues((prev) => {
                    const copy = [...prev];
                    copy[idx] = nextVal;
                    if (
                      hasRepeatable &&
                      idx === copy.length - 1 &&
                      nextVal.trim() !== "" &&
                      copy.length < 16
                    ) {
                      copy.push("");
                    }
                    return copy;
                  });
                }}
              />
            </label>
          );
        })}
      </div>

      <div className="mt-3 p-2.5 rounded-lg bg-slate-50 border border-slate-200">
        <div className="text-[10.5px] font-medium text-slate-500 mb-0.5">Xem trước công thức</div>
        <div className="font-mono text-xs text-emerald-800 break-all">{formulaPreview}</div>
      </div>
    </Dialog>
  );
}
