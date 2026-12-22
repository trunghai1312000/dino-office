import { useMemo, useState } from "react";
import { Plus, Trash2 } from "lucide-react";
import { Dialog, btnGhost, btnPrimary, inputCls } from "@/modules/xlsx/ribbon/dialogs";
import { blockToA1 } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, primaryBlock, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";
import {
  applyConsolidate,
  applyDataTable,
  applyFillSeries,
  applyRemoveDuplicates,
  applySubtotals,
  isValidConsolidateReference,
  parseSeriesNumber,
  readSelectionHeaderFields,
  solveGoalSeek,
  type ConsolidateFn,
  type FillSeriesDateUnit,
  type FillSeriesDirection,
  type FillSeriesType,
  type SubtotalConfig,
} from "@/modules/xlsx/features/dataTools";

/* --------------------------- Remove Duplicates ---------------------------- */

export function RemoveDuplicatesDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage: (msg: string) => void;
}) {
  const fields = useMemo(() => readSelectionHeaderFields(api), [api]);
  const [hasHeader, setHasHeader] = useState(true);
  const [checkedCols, setCheckedCols] = useState<number[]>(() =>
    fields.map((f) => f.colIndex)
  );
  const [error, setError] = useState<string | null>(null);

  const toggleCol = (idx: number) => {
    setCheckedCols((prev) =>
      prev.includes(idx) ? prev.filter((c) => c !== idx) : [...prev, idx].sort((a, b) => a - b)
    );
  };

  const apply = () => {
    if (fields.length > 0 && checkedCols.length === 0) {
      setError("Hãy chọn ít nhất một cột để kiểm tra trùng lặp.");
      return;
    }
    const res = applyRemoveDuplicates(api, hasHeader, checkedCols);
    if (res.error) {
      setError(res.error);
      return;
    }
    onMessage(
      res.removed > 0
        ? `Đã xóa ${res.removed} hàng trùng lặp (còn lại ${res.remaining} hàng).`
        : "Không tìm thấy hàng trùng lặp nào."
    );
    onClose();
  };

  return (
    <Dialog
      title="Xóa dữ liệu trùng lặp"
      width={400}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button type="button" className={btnPrimary} onClick={apply}>
            Xóa trùng lặp
          </button>
        </>
      }
    >
      <label className="flex items-center gap-2 mb-3 font-medium">
        <input
          type="checkbox"
          checked={hasHeader}
          onChange={(e) => setHasHeader(e.target.checked)}
        />
        Dữ liệu có hàng tiêu đề
      </label>

      <div className="flex items-center justify-between mb-1.5">
        <span className="font-medium text-slate-700">Các cột dùng để đối chiếu</span>
        <div className="flex gap-2 text-[11px]">
          <button
            type="button"
            className="text-blue-600 hover:underline"
            onClick={() => setCheckedCols(fields.map((f) => f.colIndex))}
          >
            Chọn tất cả
          </button>
          <button
            type="button"
            className="text-slate-500 hover:underline"
            onClick={() => setCheckedCols([])}
          >
            Bỏ chọn
          </button>
        </div>
      </div>

      <div className="border border-slate-200 rounded-lg p-2 max-h-[180px] overflow-y-auto space-y-1.5">
        {fields.length === 0 ? (
          <p className="text-slate-400 text-center py-3">Chưa chọn vùng dữ liệu.</p>
        ) : (
          fields.map((f) => (
            <label key={f.colIndex} className="flex items-center gap-2 cursor-pointer">
              <input
                type="checkbox"
                checked={checkedCols.includes(f.colIndex)}
                onChange={() => toggleCol(f.colIndex)}
              />
              <span className="truncate">{f.label}</span>
            </label>
          ))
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

/* ------------------------------ Fill Series ------------------------------- */

export function FillSeriesDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage: (msg: string) => void;
}) {
  const defaultDir = useMemo<FillSeriesDirection>(() => {
    const b = primaryBlock(api);
    if (!b) return "columns";
    return b.endColumn - b.startColumn > b.endRow - b.startRow ? "rows" : "columns";
  }, [api]);

  const [direction, setDirection] = useState<FillSeriesDirection>(defaultDir);
  const [type, setType] = useState<FillSeriesType>("linear");
  const [dateUnit, setDateUnit] = useState<FillSeriesDateUnit>("day");
  const [trend, setTrend] = useState(false);
  const [step, setStep] = useState("1");
  const [stop, setStop] = useState("");
  const [error, setError] = useState<string | null>(null);

  const trendable = type === "linear" || type === "growth";
  const stepVal = parseSeriesNumber(step, false);
  const stopVal = parseSeriesNumber(stop, type === "date", false);
  const valid =
    (trend && trendable) || (stepVal !== null && (stop.trim() === "" || stopVal !== null));

  const apply = () => {
    const err = applyFillSeries(api, {
      direction,
      type,
      dateUnit,
      trend: trend && trendable,
      step: stepVal ?? 1,
      stop: trend && trendable ? null : stopVal,
    });
    if (err) {
      setError(err);
      return;
    }
    onMessage("Đã điền chuỗi giá trị.");
    onClose();
  };

  return (
    <Dialog
      title="Điền chuỗi (Fill Series)"
      width={460}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button type="button" className={btnPrimary} disabled={!valid} onClick={apply}>
            OK
          </button>
        </>
      }
    >
      <div className="grid grid-cols-3 gap-2.5 mb-3">
        <fieldset className="border border-slate-200 rounded-lg p-2 space-y-1">
          <legend className="text-[11px] font-semibold px-1 text-slate-600">Hướng điền</legend>
          {(
            [
              ["rows", "Theo hàng"],
              ["columns", "Theo cột"],
            ] as const
          ).map(([id, label]) => (
            <label key={id} className="flex items-center gap-1.5 cursor-pointer">
              <input
                type="radio"
                name="fs-dir"
                checked={direction === id}
                onChange={() => setDirection(id)}
              />
              {label}
            </label>
          ))}
        </fieldset>

        <fieldset className="border border-slate-200 rounded-lg p-2 space-y-1">
          <legend className="text-[11px] font-semibold px-1 text-slate-600">Loại chuỗi</legend>
          {(
            [
              ["linear", "Tuyến tính"],
              ["growth", "Cấp số nhân"],
              ["date", "Ngày tháng"],
              ["autofill", "Tự động"],
            ] as const
          ).map(([id, label]) => (
            <label key={id} className="flex items-center gap-1.5 cursor-pointer">
              <input
                type="radio"
                name="fs-type"
                checked={type === id}
                onChange={() => setType(id)}
              />
              {label}
            </label>
          ))}
        </fieldset>

        <fieldset
          className="border border-slate-200 rounded-lg p-2 space-y-1 disabled:opacity-50"
          disabled={type !== "date"}
        >
          <legend className="text-[11px] font-semibold px-1 text-slate-600">Đơn vị ngày</legend>
          {(
            [
              ["day", "Ngày"],
              ["weekday", "Ngày làm việc"],
              ["month", "Tháng"],
              ["year", "Năm"],
            ] as const
          ).map(([id, label]) => (
            <label key={id} className="flex items-center gap-1.5 cursor-pointer">
              <input
                type="radio"
                name="fs-unit"
                checked={dateUnit === id}
                onChange={() => setDateUnit(id)}
              />
              {label}
            </label>
          ))}
        </fieldset>
      </div>

      <div className="grid grid-cols-2 gap-3">
        <label className="col-span-2 flex items-center gap-2">
          <input
            type="checkbox"
            checked={trend && trendable}
            disabled={!trendable}
            onChange={(e) => setTrend(e.target.checked)}
          />
          Khớp xu hướng (Trend)
        </label>
        <label className="block">
          <span className="block mb-1 font-medium">Bước nhảy (Step)</span>
          <input
            autoFocus
            className={`${inputCls} w-full`}
            value={step}
            disabled={trend && trendable}
            onChange={(e) => setStep(e.target.value)}
          />
        </label>
        <label className="block">
          <span className="block mb-1 font-medium">Giá trị dừng (Stop)</span>
          <input
            className={`${inputCls} w-full`}
            value={stop}
            disabled={trend && trendable}
            placeholder="Tùy chọn"
            onChange={(e) => setStop(e.target.value)}
          />
        </label>
      </div>
      {error && (
        <p className="mt-2 text-red-600" role="alert">
          {error}
        </p>
      )}
    </Dialog>
  );
}

/* ------------------------------- Goal Seek -------------------------------- */

export function GoalSeekDialog({
  api,
  onClose,
}: {
  api: SheetsApi;
  onClose: () => void;
}) {
  const initialSetCell = useMemo(() => {
    const ctx = getCtx(api);
    return ctx?.ws.getActiveCell()?.getA1Notation() ?? "";
  }, [api]);

  const [setCell, setSetCell] = useState(initialSetCell);
  const [toValue, setToValue] = useState("");
  const [byCell, setByCell] = useState("");
  const [busy, setBusy] = useState(false);
  const [outcome, setOutcome] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const cellRe = /^\$?[A-Za-z]{1,3}\$?\d{1,7}$/;
  const valid = cellRe.test(setCell.trim()) && cellRe.test(byCell.trim()) && toValue.trim() !== "";

  const solve = async () => {
    const target = Number(toValue.replace(",", "."));
    if (!Number.isFinite(target)) {
      setError("Giá trị cần đạt phải là một số.");
      return;
    }
    setBusy(true);
    setError(null);
    setOutcome(null);
    try {
      const res = await solveGoalSeek(api, {
        setCell: setCell.replaceAll("$", "").trim(),
        toValue: target,
        byCell: byCell.replaceAll("$", "").trim(),
      });
      const fmt = (n: number) => (Number.isFinite(n) ? String(Number(n.toFixed(6))) : "—");
      setOutcome(
        res.found
          ? `Đã tìm thấy nghiệm (${res.iterations} bước): ô thay đổi = ${fmt(res.solution)} (đạt ${fmt(res.reached)}).`
          : `Không hội tụ sau ${res.iterations} bước; đã khôi phục giá trị ban đầu (gần nhất: ${fmt(res.reached)}).`
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog
      title="Dò tìm mục tiêu (Goal Seek)"
      width={400}
      onClose={() => {
        if (!busy) onClose();
      }}
      footer={
        <>
          <button type="button" className={btnGhost} disabled={busy} onClick={onClose}>
            Đóng
          </button>
          <button
            type="button"
            className={btnPrimary}
            disabled={!valid || busy}
            onClick={() => void solve()}
          >
            {busy ? "Đang giải…" : "Giải"}
          </button>
        </>
      }
    >
      <div className="space-y-2.5">
        <label className="grid grid-cols-[140px_1fr] items-center gap-2">
          <span className="font-medium">Ô mục tiêu</span>
          <input
            autoFocus
            className={`${inputCls} w-full font-mono`}
            value={setCell}
            placeholder="B5"
            disabled={busy}
            onChange={(e) => setSetCell(e.target.value)}
          />
        </label>
        <label className="grid grid-cols-[140px_1fr] items-center gap-2">
          <span className="font-medium">Giá trị cần đạt</span>
          <input
            className={`${inputCls} w-full`}
            value={toValue}
            placeholder="1000"
            disabled={busy}
            onChange={(e) => setToValue(e.target.value)}
          />
        </label>
        <label className="grid grid-cols-[140px_1fr] items-center gap-2">
          <span className="font-medium">Bằng cách thay đổi ô</span>
          <input
            className={`${inputCls} w-full font-mono`}
            value={byCell}
            placeholder="B2"
            disabled={busy}
            onChange={(e) => setByCell(e.target.value)}
          />
        </label>
      </div>
      <p className="mt-3 text-[11px] text-slate-500">
        Sử dụng phương pháp cát tuyến (tối đa 100 bước, sai số ≤ 0.001). Có thể hoàn tác bằng Ctrl+Z.
      </p>
      {outcome && (
        <p className="mt-2 p-2 rounded-md bg-emerald-50 border border-emerald-200 text-emerald-800">
          {outcome}
        </p>
      )}
      {error && (
        <p className="mt-2 p-2 rounded-md bg-red-50 border border-red-200 text-red-700" role="alert">
          {error}
        </p>
      )}
    </Dialog>
  );
}

/* ------------------------------- Data Table ------------------------------- */

export function DataTableDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage: (msg: string) => void;
}) {
  const initialRange = useMemo(() => {
    const b = primaryBlock(api);
    return b ? blockToA1(b) : "";
  }, [api]);

  const [tableRange, setTableRange] = useState(initialRange);
  const [rowInput, setRowInput] = useState("");
  const [colInput, setColInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const run = async () => {
    setBusy(true);
    setError(null);
    setProgress(null);
    try {
      const outcome = await applyDataTable(api, {
        tableRange,
        rowInputCell: rowInput.trim() || null,
        columnInputCell: colInput.trim() || null,
        onProgress: (done, total) => setProgress(`Đang tính ${done} / ${total} ô…`),
      });
      onMessage(`Đã tạo Bảng dữ liệu (${outcome.cells} ô kết quả).`);
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog
      title="Bảng dữ liệu (Data Table)"
      width={420}
      onClose={() => {
        if (!busy) onClose();
      }}
      footer={
        <>
          <button type="button" className={btnGhost} disabled={busy} onClick={onClose}>
            Hủy
          </button>
          <button
            type="button"
            className={btnPrimary}
            disabled={busy || !tableRange.trim() || (!rowInput.trim() && !colInput.trim())}
            onClick={() => void run()}
          >
            {busy ? "Đang tính…" : "Tính bảng"}
          </button>
        </>
      }
    >
      <div className="space-y-2.5">
        <label className="grid grid-cols-[150px_1fr] items-center gap-2">
          <span className="font-medium">Vùng bảng dữ liệu</span>
          <input
            autoFocus
            className={`${inputCls} w-full font-mono`}
            value={tableRange}
            placeholder="B4:D8"
            disabled={busy}
            onChange={(e) => setTableRange(e.target.value)}
          />
        </label>
        <label className="grid grid-cols-[150px_1fr] items-center gap-2">
          <span className="font-medium">Ô đầu vào hàng</span>
          <input
            className={`${inputCls} w-full font-mono`}
            value={rowInput}
            placeholder="B1 (tùy chọn)"
            disabled={busy}
            onChange={(e) => setRowInput(e.target.value)}
          />
        </label>
        <label className="grid grid-cols-[150px_1fr] items-center gap-2">
          <span className="font-medium">Ô đầu vào cột</span>
          <input
            className={`${inputCls} w-full font-mono`}
            value={colInput}
            placeholder="B2 (tùy chọn)"
            disabled={busy}
            onChange={(e) => setColInput(e.target.value)}
          />
        </label>
      </div>
      <p className="mt-3 text-[11px] text-slate-500">
        Kết quả được ghi dưới dạng giá trị tĩnh (tối đa 2.000 ô) và các ô đầu vào luôn được khôi phục nguyên trạng.
      </p>
      {progress && <p className="mt-2 text-emerald-700 font-medium">{progress}</p>}
      {error && (
        <p className="mt-2 text-red-600" role="alert">
          {error}
        </p>
      )}
    </Dialog>
  );
}

/* -------------------------------- Subtotal -------------------------------- */

export function SubtotalDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage: (msg: string) => void;
}) {
  const fields = useMemo(() => readSelectionHeaderFields(api), [api]);
  const [groupCol, setGroupCol] = useState(fields[0]?.colIndex ?? 0);
  const [valueCol, setValueCol] = useState(fields[1]?.colIndex ?? fields[0]?.colIndex ?? 0);
  const [agg, setAgg] = useState<SubtotalConfig["agg"]>("sum");
  const [error, setError] = useState<string | null>(null);

  const apply = () => {
    const err = applySubtotals(api, { groupCol, valueCol, agg });
    if (err) {
      setError(err);
      return;
    }
    onMessage("Đã chèn các hàng Tổng phụ (SUBTOTAL) và Tổng cộng.");
    onClose();
  };

  return (
    <Dialog
      title="Tổng phụ (Subtotal)"
      width={400}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          {fields.length > 0 && (
            <button type="button" className={btnPrimary} onClick={apply}>
              Áp dụng
            </button>
          )}
        </>
      }
    >
      {fields.length === 0 ? (
        <p className="text-slate-500 py-2">
          Hãy chọn một bảng dữ liệu (có hàng tiêu đề ở trên cùng) trước khi mở Tổng phụ.
        </p>
      ) : (
        <div className="space-y-2.5">
          <label className="block">
            <span className="block mb-1 font-medium">Tại mỗi thay đổi trong cột</span>
            <select
              className={`${inputCls} w-full`}
              value={groupCol}
              onChange={(e) => setGroupCol(Number(e.target.value))}
            >
              {fields.map((f) => (
                <option key={f.colIndex} value={f.colIndex}>
                  {f.label}
                </option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="block mb-1 font-medium">Sử dụng hàm</span>
            <select
              className={`${inputCls} w-full`}
              value={agg}
              onChange={(e) => setAgg(e.target.value as SubtotalConfig["agg"])}
            >
              <option value="sum">Tổng (SUM)</option>
              <option value="count">Đếm (COUNTA)</option>
              <option value="average">Trung bình (AVERAGE)</option>
            </select>
          </label>
          <label className="block">
            <span className="block mb-1 font-medium">Thêm tổng phụ vào cột</span>
            <select
              className={`${inputCls} w-full`}
              value={valueCol}
              onChange={(e) => setValueCol(Number(e.target.value))}
            >
              {fields.map((f) => (
                <option key={f.colIndex} value={f.colIndex}>
                  {f.label}
                </option>
              ))}
            </select>
          </label>
          <p className="text-[11px] text-slate-500">
            Mẹo: hãy sắp xếp bảng theo cột phân nhóm trước khi chạy Tổng phụ.
          </p>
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

/* ------------------------------ Consolidate ------------------------------- */

export function ConsolidateDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage: (msg: string) => void;
}) {
  const [fn, setFn] = useState<ConsolidateFn>("sum");
  const [draft, setDraft] = useState("");
  const [refs, setRefs] = useState<string[]>([]);
  const [leftLabels, setLeftLabels] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const addRef = () => {
    const trimmed = draft.trim();
    if (!isValidConsolidateReference(trimmed)) {
      setError("Tham chiếu không hợp lệ (ví dụ: Sheet1!B2:D9 hoặc B2:D9).");
      return;
    }
    if (!refs.includes(trimmed)) setRefs((prev) => [...prev, trimmed]);
    setDraft("");
    setError(null);
  };

  const apply = () => {
    const err = applyConsolidate(api, { fn, references: refs, leftLabels });
    if (err) {
      setError(err);
      return;
    }
    onMessage(`Đã hợp nhất ${refs.length} vùng dữ liệu bằng công thức động.`);
    onClose();
  };

  return (
    <Dialog
      title="Hợp nhất dữ liệu (Consolidate)"
      width={440}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button type="button" className={btnPrimary} disabled={refs.length === 0} onClick={apply}>
            Hợp nhất
          </button>
        </>
      }
    >
      <div className="space-y-3">
        <label className="block">
          <span className="block mb-1 font-medium">Hàm tổng hợp</span>
          <select
            className={`${inputCls} w-full`}
            value={fn}
            onChange={(e) => setFn(e.target.value as ConsolidateFn)}
          >
            <option value="sum">Tổng (SUM)</option>
            <option value="count">Đếm (COUNTA)</option>
            <option value="average">Trung bình (AVERAGE)</option>
            <option value="max">Lớn nhất (MAX)</option>
            <option value="min">Nhỏ nhất (MIN)</option>
          </select>
        </label>

        <div>
          <span className="block mb-1 font-medium">Thêm vùng tham chiếu nguồn</span>
          <div className="flex gap-2">
            <input
              autoFocus
              className={`${inputCls} flex-1 font-mono`}
              value={draft}
              placeholder="Sheet1!A1:C10"
              onChange={(e) => setDraft(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && addRef()}
            />
            <button
              type="button"
              className={`${btnGhost} inline-flex items-center gap-1`}
              onClick={addRef}
            >
              <Plus className="w-3.5 h-3.5" />
              Thêm
            </button>
          </div>
        </div>

        <div className="border border-slate-200 rounded-lg max-h-[140px] overflow-y-auto">
          {refs.length === 0 ? (
            <p className="text-slate-400 text-center py-4">Chưa có vùng nguồn nào.</p>
          ) : (
            <ul className="divide-y divide-slate-100">
              {refs.map((r) => (
                <li key={r} className="flex items-center justify-between px-2.5 py-1.5 font-mono text-[11.5px]">
                  <span className="truncate">{r}</span>
                  <button
                    type="button"
                    aria-label="Xóa vùng tham chiếu"
                    className="p-1 text-slate-400 hover:text-red-600"
                    onClick={() => setRefs((prev) => prev.filter((item) => item !== r))}
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </li>
              ))}
            </ul>
          )}
        </div>

        <label className="flex items-center gap-2">
          <input
            type="checkbox"
            checked={leftLabels}
            onChange={(e) => setLeftLabels(e.target.checked)}
          />
          Khớp dữ liệu theo nhãn ở cột đầu tiên bên trái
        </label>
      </div>
      {error && (
        <p className="mt-2 text-red-600" role="alert">
          {error}
        </p>
      )}
    </Dialog>
  );
}
