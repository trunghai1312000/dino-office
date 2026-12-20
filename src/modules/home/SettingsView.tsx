import {
  Folder,
  HardDrive,
  Info,
  Save,
  ShieldCheck,
  Sliders,
} from "lucide-react";
import { Badge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { pickFolderFromDisk } from "@/services/fileService";
import { isTauriRuntime } from "@/services/tauriBridge";
import { useAppStore } from "@/store/useAppStore";

const INTERVAL_OPTIONS = [1, 3, 5, 10];

interface ToggleProps {
  checked: boolean;
  onChange: (checked: boolean) => void;
  label: string;
}

function Toggle({ checked, onChange, label }: ToggleProps) {
  return (
    <button
      type="button"
      role="switch"
      aria-checked={checked}
      aria-label={label}
      onClick={() => onChange(!checked)}
      className={`relative inline-flex h-6 w-11 shrink-0 cursor-pointer rounded-full border-2 border-transparent transition-colors duration-150 focus:outline-none focus-visible:ring-2 focus-visible:ring-workspace-primary/40 ${
        checked ? "bg-workspace-primary" : "bg-slate-300"
      }`}
    >
      <span
        className={`pointer-events-none inline-block h-5 w-5 transform rounded-full bg-white shadow transition duration-150 ${
          checked ? "translate-x-5" : "translate-x-0"
        }`}
      />
    </button>
  );
}

export function SettingsView() {
  const settings = useAppStore((s) => s.settings);
  const updateSettings = useAppStore((s) => s.updateSettings);
  const setSidebarCollapsed = useAppStore((s) => s.setSidebarCollapsed);
  const addToast = useAppStore((s) => s.addToast);

  const inTauri = isTauriRuntime();

  const handleChooseFolder = async () => {
    if (!inTauri) {
      addToast(
        "info",
        "Chỉ khả dụng trên ứng dụng Desktop",
        "Hãy chạy VN-Office bằng Tauri để chọn thư mục lưu mặc định trên Windows."
      );
      return;
    }
    try {
      const folder = await pickFolderFromDisk(settings.defaultSaveDir);
      if (folder) {
        await updateSettings({ defaultSaveDir: folder });
      }
    } catch {
      addToast("danger", "Không thể mở hộp thoại chọn thư mục");
    }
  };

  return (
    <div className="w-full max-w-4xl mx-auto px-6 py-6 flex flex-col gap-5 pb-10">
      {/* Storage & Backup */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center gap-2.5">
          <HardDrive className="w-4 h-4 text-workspace-primary" />
          <h2 className="text-sm font-semibold text-workspace-ink">
            Lưu trữ &amp; An toàn tệp tin
          </h2>
        </div>

        <div className="divide-y divide-slate-100">
          <div className="px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="min-w-0">
              <p className="text-sm font-medium text-workspace-ink">
                Thư mục lưu mặc định
              </p>
              <p className="text-xs text-workspace-muted mt-0.5 truncate max-w-md">
                {settings.defaultSaveDir || "Sử dụng thư mục Documents của hệ thống"}
              </p>
            </div>
            <Button
              variant="secondary"
              size="sm"
              icon={<Folder className="w-3.5 h-3.5" />}
              onClick={() => void handleChooseFolder()}
            >
              Chọn thư mục
            </Button>
          </div>

          <div className="px-5 py-4 flex items-center justify-between gap-4">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Tạo bản sao lưu (.bak) trước khi ghi đè
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Khuyến nghị bật để bảo vệ tệp gốc khi lưu thay đổi phức tạp.
              </p>
            </div>
            <Toggle
              checked={settings.createBackupBeforeOverwrite}
              label="Bật tạo bản sao lưu (.bak)"
              onChange={(value) =>
                void updateSettings({ createBackupBeforeOverwrite: value })
              }
            />
          </div>
        </div>
      </section>

      {/* Auto-save */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center gap-2.5">
          <Save className="w-4 h-4 text-workspace-primary" />
          <h2 className="text-sm font-semibold text-workspace-ink">
            Tự động lưu bản nháp (Auto-save)
          </h2>
        </div>

        <div className="divide-y divide-slate-100">
          <div className="px-5 py-4 flex items-center justify-between gap-4">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Bật tự động lưu nháp định kỳ
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Bản nháp được ghi nguyên tử vào thư mục dữ liệu nội bộ để phòng mất điện.
              </p>
            </div>
            <Toggle
              checked={settings.autoSaveEnabled}
              label="Bật tự động lưu"
              onChange={(value) =>
                void updateSettings({ autoSaveEnabled: value })
              }
            />
          </div>

          <div className="px-5 py-4 flex items-center justify-between gap-4">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Chu kỳ tự động lưu
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Khoảng thời gian giữa hai lần lưu bản nháp tự động.
              </p>
            </div>
            <div className="flex items-center gap-1.5">
              {INTERVAL_OPTIONS.map((mins) => (
                <button
                  key={mins}
                  type="button"
                  disabled={!settings.autoSaveEnabled}
                  onClick={() =>
                    void updateSettings({ autoSaveIntervalMinutes: mins })
                  }
                  className={`h-8 px-3 rounded-lg text-xs font-medium border transition-colors disabled:opacity-40 ${
                    settings.autoSaveIntervalMinutes === mins
                      ? "bg-workspace-primary text-white border-workspace-primary"
                      : "bg-white text-workspace-muted border-workspace-border hover:bg-slate-50"
                  }`}
                >
                  {mins} phút
                </button>
              ))}
            </div>
          </div>
        </div>
      </section>

      {/* Interface */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center gap-2.5">
          <Sliders className="w-4 h-4 text-workspace-primary" />
          <h2 className="text-sm font-semibold text-workspace-ink">
            Giao diện làm việc
          </h2>
        </div>

        <div className="px-5 py-4 flex items-center justify-between gap-4">
          <div>
            <p className="text-sm font-medium text-workspace-ink">
              Thu gọn thanh bên mặc định
            </p>
            <p className="text-xs text-workspace-muted mt-0.5">
              Tối ưu diện tích hiển thị tài liệu trên màn hình laptop nhỏ.
            </p>
          </div>
          <Toggle
            checked={settings.compactSidebarByDefault}
            label="Thu gọn thanh bên mặc định"
            onChange={(value) => {
              setSidebarCollapsed(value);
              void updateSettings({ compactSidebarByDefault: value });
            }}
          />
        </div>
      </section>

      {/* System info */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center gap-2.5">
          <Info className="w-4 h-4 text-workspace-primary" />
          <h2 className="text-sm font-semibold text-workspace-ink">
            Thông tin hệ thống
          </h2>
        </div>

        <div className="px-5 py-4 grid grid-cols-1 sm:grid-cols-2 gap-4 text-xs">
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Phiên bản ứng dụng</span>
            <span className="font-semibold text-workspace-ink">
              VN-Office v0.1.0 (Phase 1 — Foundation)
            </span>
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Môi trường thực thi</span>
            <span className="font-semibold text-workspace-ink">
              {inTauri
                ? "Tauri v2 + Rust + SQLite (bundled)"
                : "Trình duyệt xem trước (localStorage)"}
            </span>
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Chế độ kết nối</span>
            <div>
              <Badge variant="success">
                <ShieldCheck className="w-3 h-3 mr-1" />
                Full Offline 100% · Không telemetry
              </Badge>
            </div>
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Phông chữ nội bộ</span>
            <span className="font-semibold text-workspace-ink">
              Be Vietnam Pro (nhúng local)
            </span>
          </div>
        </div>
      </section>
    </div>
  );
}
