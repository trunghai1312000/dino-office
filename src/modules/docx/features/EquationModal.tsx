import { useEffect, useMemo, useState } from "react";
import { sanitizeMathml } from "../sanitizeMathml";
import { latexToOmml, ommlToMathML } from "@/engines/docx-engine/math";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";

export interface EquationEditTarget {
  pos: number;
  latex: string;
  omml?: string;
  display: "inline" | "block";
}

interface EquationModalProps {
  open: boolean;
  editTarget?: EquationEditTarget | null;
  onClose: () => void;
  onSubmit: (payload: {
    latex: string;
    omml: string;
    mathml: string;
    display: "inline" | "block";
    editPos?: number;
  }) => void;
}

const BUILTIN_EQUATIONS: Array<{ name: string; latex: string }> = [
  { name: "Diện tích hình tròn", latex: "A = \\pi r^2" },
  { name: "Định lý Pytago", latex: "a^2 + b^2 = c^2" },
  {
    name: "Nghiệm PT bậc hai",
    latex: "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}",
  },
  {
    name: "Nhị thức Newton",
    latex: "(x+a)^n = \\sum_{k=0}^{n} \\binom{n}{k} x^k a^{n-k}",
  },
  {
    name: "Khai triển tổng",
    latex: "(1+x)^n = 1 + \\frac{nx}{1!} + \\frac{n(n-1)x^2}{2!} + \\cdots",
  },
  {
    name: "Chuỗi Fourier",
    latex:
      "f(x) = a_0 + \\sum_{n=1}^{\\infty} \\left( a_n \\cos \\frac{n\\pi x}{L} + b_n \\sin \\frac{n\\pi x}{L} \\right)",
  },
  {
    name: "Khai triển Taylor",
    latex:
      "e^x = 1 + \\frac{x}{1!} + \\frac{x^2}{2!} + \\frac{x^3}{3!} + \\cdots",
  },
  {
    name: "Đồng nhất lượng giác",
    latex:
      "\\sin \\alpha \\pm \\sin \\beta = 2 \\sin \\frac{\\alpha \\pm \\beta}{2} \\cos \\frac{\\alpha \\mp \\beta}{2}",
  },
];

const QUICK_SNIPPETS: Array<{ label: string; title: string; snippet: string }> = [
  { label: "a/b", title: "Phân số", snippet: "\\frac{a}{b}" },
  { label: "√x", title: "Căn bậc hai", snippet: "\\sqrt{x}" },
  { label: "x²", title: "Số mũ", snippet: "x^{2}" },
  { label: "xᵢ", title: "Chỉ số dưới", snippet: "x_{i}" },
  { label: "∑", title: "Tổng", snippet: "\\sum_{i=1}^{n}" },
  { label: "∫", title: "Tích phân", snippet: "\\int_{a}^{b}" },
  { label: "lim", title: "Giới hạn", snippet: "\\lim_{x \\to 0}" },
  {
    label: "[ ] 2×2",
    title: "Ma trận 2×2",
    snippet: "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}",
  },
  { label: "α", title: "Alpha", snippet: "\\alpha" },
  { label: "β", title: "Beta", snippet: "\\beta" },
  { label: "π", title: "Pi", snippet: "\\pi" },
  { label: "θ", title: "Theta", snippet: "\\theta" },
  { label: "∞", title: "Vô cực", snippet: "\\infty" },
  { label: "±", title: "Cộng trừ", snippet: "\\pm" },
  { label: "≠", title: "Khác", snippet: "\\neq" },
  { label: "≤", title: "Nhỏ hơn hoặc bằng", snippet: "\\le" },
  { label: "≥", title: "Lớn hơn hoặc bằng", snippet: "\\ge" },
];

export function EquationModal({
  open,
  editTarget,
  onClose,
  onSubmit,
}: EquationModalProps) {
  const [latex, setLatex] = useState("x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}");
  const [display, setDisplay] = useState<"inline" | "block">("block");

  useEffect(() => {
    if (!open) return;
    if (editTarget) {
      setLatex(editTarget.latex || "");
      setDisplay(editTarget.display || "inline");
    } else {
      setLatex("x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}");
      setDisplay("block");
    }
  }, [open, editTarget]);

  const preview = useMemo(():
    | { ok: true; omml: string; mathml: string }
    | { ok: false; error: string }
    | null => {
    const trimmed = latex.trim();
    if (!trimmed) return null;
    try {
      const innerOmml = latexToOmml(trimmed);
      const wrapped = `<m:oMath>${innerOmml}</m:oMath>`;
      const mathml = sanitizeMathml(ommlToMathML(wrapped));
      if (!mathml) {
        return { ok: false, error: "Không thể dựng xem trước cho công thức này." };
      }
      return { ok: true, omml: wrapped, mathml };
    } catch (err) {
      return {
        ok: false,
        error: err instanceof Error ? err.message : "Cú pháp LaTeX chưa hợp lệ.",
      };
    }
  }, [latex]);

  const canSubmit = Boolean(preview && preview.ok && latex.trim());

  return (
    <Modal
      open={open}
      title={editTarget ? "Chỉnh sửa công thức toán" : "Chèn công thức toán"}
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={!canSubmit}
            onClick={() => {
              if (!preview || !preview.ok) return;
              onSubmit({
                latex: latex.trim(),
                omml: preview.omml,
                mathml: preview.mathml,
                display,
                editPos: editTarget?.pos,
              });
              onClose();
            }}
          >
            {editTarget ? "Cập nhật công thức" : "Chèn công thức"}
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="flex items-center justify-between gap-2">
          <span className="font-semibold text-workspace-ink">
            Kiểu hiển thị
          </span>
          <div className="inline-flex rounded-md border border-workspace-border overflow-hidden">
            <button
              type="button"
              onClick={() => setDisplay("inline")}
              className={`px-3 py-1 ${
                display === "inline"
                  ? "bg-workspace-primary text-white font-medium"
                  : "bg-white text-slate-600 hover:bg-slate-50"
              }`}
            >
              Nội tuyến (Inline)
            </button>
            <button
              type="button"
              onClick={() => setDisplay("block")}
              className={`px-3 py-1 border-l border-workspace-border ${
                display === "block"
                  ? "bg-workspace-primary text-white font-medium"
                  : "bg-white text-slate-600 hover:bg-slate-50"
              }`}
            >
              Khối riêng (Display)
            </button>
          </div>
        </div>

        <div>
          <div className="text-[11px] font-medium text-workspace-muted mb-1">
            Chèn nhanh cấu trúc &amp; ký hiệu LaTeX
          </div>
          <div className="flex flex-wrap gap-1">
            {QUICK_SNIPPETS.map((s) => (
              <button
                key={s.label}
                type="button"
                title={s.title}
                onClick={() => setLatex((prev) => `${prev}${prev && !prev.endsWith(" ") ? " " : ""}${s.snippet}`)}
                className="px-2 py-1 rounded border border-slate-200 bg-slate-50 hover:bg-blue-50 hover:border-blue-300 text-[11px] font-medium"
              >
                {s.label}
              </button>
            ))}
          </div>
        </div>

        <div>
          <label className="block text-[11px] font-medium text-workspace-muted mb-1">
            Biểu thức LaTeX
          </label>
          <textarea
            value={latex}
            onChange={(e) => setLatex(e.target.value)}
            rows={3}
            placeholder="Ví dụ: a^2 + b^2 = c^2"
            className="w-full px-3 py-2 rounded-lg border border-workspace-border font-mono text-xs focus:outline-none focus:ring-2 focus:ring-blue-500/30"
          />
        </div>

        <div>
          <div className="text-[11px] font-medium text-workspace-muted mb-1">
            Xem trước trực tiếp
          </div>
          <div className="min-h-[68px] rounded-lg border border-slate-200 bg-slate-50/70 px-4 py-3 flex items-center justify-center overflow-x-auto">
            {!preview ? (
              <span className="text-slate-400 italic">Nhập công thức để xem trước</span>
            ) : !preview.ok ? (
              <span className="text-status-danger text-[11px]">{preview.error}</span>
            ) : (
              <span
                className="vn-docx-equation text-base text-slate-900"
                dangerouslySetInnerHTML={{ __html: preview.mathml }}
              />
            )}
          </div>
        </div>

        <div>
          <div className="text-[11px] font-medium text-workspace-muted mb-1">
            Công thức mẫu có sẵn
          </div>
          <div className="grid grid-cols-2 gap-1.5 max-h-36 overflow-y-auto pr-1">
            {BUILTIN_EQUATIONS.map((eq) => (
              <button
                key={eq.name}
                type="button"
                onClick={() => setLatex(eq.latex)}
                className="px-2.5 py-1.5 rounded border border-slate-200 bg-white hover:bg-blue-50 hover:border-blue-300 text-left transition-colors"
              >
                <div className="text-[11px] font-medium text-workspace-ink truncate">
                  {eq.name}
                </div>
                <div className="text-[10px] font-mono text-slate-500 truncate">
                  {eq.latex}
                </div>
              </button>
            ))}
          </div>
        </div>
      </div>
    </Modal>
  );
}
