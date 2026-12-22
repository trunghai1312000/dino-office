import { useState } from "react";
import { Loader2, Lock, Unlock } from "lucide-react";
import {
  hashProtectionPassword,
  verifyProtectionPassword,
  type DocProtection,
} from "@/engines/docx-engine";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";

interface ProtectDocumentDialogProps {
  open: boolean;
  protection: DocProtection | null;
  onClose: () => void;
  onChangeProtection: (next: DocProtection | null) => void;
}

const EDIT_MODES = [
  {
    id: "readOnly",
    label: "Chỉ đọc (Read-only)",
    description: "Khóa toàn bộ chỉnh sửa nội dung văn bản.",
  },
  {
    id: "comments",
    label: "Chỉ cho phép Bình luận",
    description: "Không cho sửa nội dung, chỉ nhận xét bên lề.",
  },
  {
    id: "trackedChanges",
    label: "Bắt buộc Theo dõi thay đổi",
    description: "Mọi chỉnh sửa đều phải ghi nhận dấu vết Track Changes.",
  },
] as const;

export function ProtectDocumentDialog({
  open,
  protection,
  onClose,
  onChangeProtection,
}: ProtectDocumentDialogProps) {
  const [editMode, setEditMode] = useState<string>(
    protection?.edit || "readOnly"
  );
  const [password, setPassword] = useState("");
  const [confirmPassword, setConfirmPassword] = useState("");
  const [unlockInput, setUnlockInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const isLocked = Boolean(protection?.enforced);

  const handleProtect = async () => {
    setError(null);
    if (password && password !== confirmPassword) {
      setError("Mật khẩu xác nhận không khớp.");
      return;
    }
    setBusy(true);
    try {
      let next: DocProtection = {
        edit: editMode,
        enforced: true,
      };
      if (password) {
        const hashed = await hashProtectionPassword(password);
        next = { ...next, ...hashed };
      }
      onChangeProtection(next);
      setPassword("");
      setConfirmPassword("");
      onClose();
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "Không thể mã hóa mật khẩu."
      );
    } finally {
      setBusy(false);
    }
  };

  const handleUnprotect = async () => {
    setError(null);
    if (!protection) return;
    if (protection.hash) {
      setBusy(true);
      try {
        const ok = await verifyProtectionPassword(unlockInput, protection);
        if (!ok) {
          setError("Mật khẩu không đúng. Vui lòng thử lại.");
          setBusy(false);
          return;
        }
      } catch (err) {
        setError(
          err instanceof Error ? err.message : "Không thể kiểm tra mật khẩu."
        );
        setBusy(false);
        return;
      } finally {
        setBusy(false);
      }
    }
    onChangeProtection(null);
    setUnlockInput("");
    onClose();
  };

  return (
    <Modal
      open={open}
      title={isLocked ? "Tài liệu đang được bảo vệ" : "Bảo vệ tài liệu (Word Security)"}
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          {isLocked ? (
            <Button
              variant="primary"
              size="sm"
              disabled={busy}
              icon={
                busy ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Unlock className="w-3.5 h-3.5" />
                )
              }
              onClick={() => void handleUnprotect()}
            >
              Ngừng bảo vệ
            </Button>
          ) : (
            <Button
              variant="primary"
              size="sm"
              disabled={busy}
              icon={
                busy ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <Lock className="w-3.5 h-3.5" />
                )
              }
              onClick={() => void handleProtect()}
            >
              Bắt đầu bảo vệ
            </Button>
          )}
        </>
      }
    >
      <div className="space-y-3 text-xs">
        {isLocked && protection ? (
          <>
            <div className="rounded-lg border border-amber-200 bg-amber-50 p-3 text-amber-900">
              Chế độ hạn chế hiện tại:{" "}
              <strong>
                {EDIT_MODES.find((m) => m.id === protection.edit)?.label ??
                  protection.edit}
              </strong>
              .
            </div>
            {protection.hash ? (
              <div>
                <label className="block text-[11px] font-medium text-workspace-muted mb-1">
                  Nhập mật khẩu để ngừng bảo vệ
                </label>
                <input
                  type="password"
                  value={unlockInput}
                  onChange={(e) => setUnlockInput(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") void handleUnprotect();
                  }}
                  placeholder="Mật khẩu bảo vệ"
                  className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
                />
              </div>
            ) : (
              <p className="text-slate-600">
                Tài liệu này không đặt mật khẩu. Bấm &quot;Ngừng bảo vệ&quot; để mở khóa chỉnh sửa.
              </p>
            )}
          </>
        ) : (
          <>
            <div className="space-y-1.5">
              <div className="text-[11px] font-medium text-workspace-muted">
                Chọn giới hạn chỉnh sửa
              </div>
              {EDIT_MODES.map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => setEditMode(m.id)}
                  className={`w-full p-2.5 rounded-lg border text-left transition-colors ${
                    editMode === m.id
                      ? "border-blue-500 bg-blue-50"
                      : "border-slate-200 bg-white hover:bg-slate-50"
                  }`}
                >
                  <div className="font-semibold text-workspace-ink">{m.label}</div>
                  <div className="text-[10.5px] text-slate-500">{m.description}</div>
                </button>
              ))}
            </div>

            <div className="grid grid-cols-2 gap-3 pt-1">
              <div>
                <label className="block text-[11px] font-medium text-workspace-muted mb-1">
                  Mật khẩu (tùy chọn)
                </label>
                <input
                  type="password"
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder="Để trống nếu không cần"
                  className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-workspace-muted mb-1">
                  Xác nhận mật khẩu
                </label>
                <input
                  type="password"
                  value={confirmPassword}
                  onChange={(e) => setConfirmPassword(e.target.value)}
                  placeholder="Nhập lại mật khẩu"
                  className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
                />
              </div>
            </div>
          </>
        )}

        {error && (
          <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-[11px] text-status-danger">
            {error}
          </div>
        )}
      </div>
    </Modal>
  );
}
