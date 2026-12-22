import {
  Bell,
  Bot,
  Check,
  Folder,
  HardDrive,
  Info,
  Moon,
  Save,
  Sliders,
  Sun,
} from "lucide-react";
import { Badge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import {
  ThemePreviewThumb,
  VISUAL_THEME_OPTIONS,
} from "@/components/ui/ThemeArtwork";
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
  const theme = useAppStore((s) => s.theme);
  const setTheme = useAppStore((s) => s.setTheme);
  const visualTheme = useAppStore((s) => s.visualTheme);
  const setVisualTheme = useAppStore((s) => s.setVisualTheme);
  const addToast = useAppStore((s) => s.addToast);

  const inTauri = isTauriRuntime();

  const handleChooseFolder = async () => {
    if (!inTauri) {
      addToast(
        "info",
        "Chỉ khả dụng trên ứng dụng máy tính",
        "Vui lòng mở phiên bản cài đặt trên Windows để chọn thư mục lưu mặc định."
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
      {/* Appearance */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center gap-2.5">
          <Sliders className="w-4 h-4 text-workspace-primary" />
          <h2 className="text-sm font-semibold text-workspace-ink">
            Giao diện làm việc
          </h2>
        </div>

        <div className="divide-y divide-slate-100">
          <div className="px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Chế độ hiển thị
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Trang tài liệu Word và PDF luôn giữ nền trắng rõ nét khi soạn thảo.
              </p>
            </div>
            <div className="inline-flex rounded-lg border border-workspace-border bg-slate-50 p-1 gap-1 shrink-0">
              <button
                type="button"
                onClick={() => setTheme("light")}
                className={`h-8 px-3 rounded-md inline-flex items-center gap-1.5 text-xs font-medium transition-colors ${
                  theme === "light"
                    ? "bg-white text-workspace-primary shadow-sm border border-workspace-border"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                <Sun className="w-3.5 h-3.5" />
                Sáng
              </button>
              <button
                type="button"
                onClick={() => setTheme("dark")}
                className={`h-8 px-3 rounded-md inline-flex items-center gap-1.5 text-xs font-medium transition-colors ${
                  theme === "dark"
                    ? "bg-workspace-primary text-white shadow-sm"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                <Moon className="w-3.5 h-3.5" />
                Tối
              </button>
            </div>
          </div>

          <div className="px-5 py-4 flex flex-col gap-3">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Chủ đề
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Tùy chỉnh phong cách họa tiết trang trí trên Trang chủ và màn hình trống.
              </p>
            </div>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              {VISUAL_THEME_OPTIONS.map((option) => {
                const active = visualTheme === option.id;
                return (
                  <button
                    key={option.id}
                    type="button"
                    onClick={() => setVisualTheme(option.id)}
                    aria-pressed={active}
                    className={`group text-left p-2.5 rounded-xl border transition-all duration-150 flex flex-col gap-2 ${
                      active
                        ? "border-workspace-primary bg-blue-50/40 ring-2 ring-workspace-primary/20"
                        : "border-workspace-border bg-white hover:border-blue-300"
                    }`}
                  >
                    <ThemePreviewThumb visualTheme={option.id} />
                    <div className="flex items-start justify-between gap-1.5">
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-workspace-ink truncate">
                          {option.label}
                        </div>
                        <div className="text-[11px] text-workspace-muted leading-snug mt-0.5">
                          {option.description}
                        </div>
                      </div>
                      {active && (
                        <span className="shrink-0 mt-0.5 w-4 h-4 rounded-full bg-workspace-primary text-white flex items-center justify-center">
                          <Check className="w-2.5 h-2.5" strokeWidth={3} />
                        </span>
                      )}
                    </div>
                  </button>
                );
              })}
            </div>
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
        </div>
      </section>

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
            Tự động lưu bản nháp
          </h2>
        </div>

        <div className="divide-y divide-slate-100">
          <div className="px-5 py-4 flex items-center justify-between gap-4">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Bật tự động lưu nháp định kỳ
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Tự động lưu lại bản nháp để tránh mất dữ liệu khi đóng ứng dụng đột ngột.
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

      {/* Reminders — UI only, disabled pending backend */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <Bell className="w-4 h-4 text-workspace-primary" />
            <h2 className="text-sm font-semibold text-workspace-ink">
              Nhắc việc
            </h2>
          </div>
          <Badge variant="neutral">Sắp có</Badge>
        </div>

        <div className="divide-y divide-slate-100 opacity-65">
          <div className="px-5 py-4 flex items-center justify-between gap-4">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Chạy nền khi đóng cửa sổ
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Thu xuống khay hệ thống để tiếp tục kiểm tra hạn báo cáo (sắp có).
              </p>
            </div>
            <button
              type="button"
              role="switch"
              aria-checked={true}
              disabled
              aria-label="Chạy nền khi đóng cửa sổ"
              className="relative inline-flex h-6 w-11 shrink-0 cursor-not-allowed rounded-full border-2 border-transparent bg-workspace-primary"
            >
              <span className="pointer-events-none inline-block h-5 w-5 translate-x-5 rounded-full bg-white shadow" />
            </button>
          </div>

          <div className="px-5 py-4 flex items-center justify-between gap-4">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Khởi động cùng máy
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Tự mở ở chế độ nền khi đăng nhập Windows (sắp có).
              </p>
            </div>
            <button
              type="button"
              role="switch"
              aria-checked={false}
              disabled
              aria-label="Khởi động cùng máy"
              className="relative inline-flex h-6 w-11 shrink-0 cursor-not-allowed rounded-full border-2 border-transparent bg-slate-300"
            >
              <span className="pointer-events-none inline-block h-5 w-5 translate-x-0 rounded-full bg-white shadow" />
            </button>
          </div>

          <div className="px-5 py-4 flex items-center justify-between gap-4">
            <div>
              <p className="text-sm font-medium text-workspace-ink">
                Thông báo hệ điều hành
              </p>
              <p className="text-xs text-workspace-muted mt-0.5">
                Hiện thông báo Windows khi tới mốc nhắc và gộp các nhắc bị lỡ (sắp có).
              </p>
            </div>
            <button
              type="button"
              role="switch"
              aria-checked={false}
              disabled
              aria-label="Thông báo hệ điều hành"
              className="relative inline-flex h-6 w-11 shrink-0 cursor-not-allowed rounded-full border-2 border-transparent bg-slate-300"
            >
              <span className="pointer-events-none inline-block h-5 w-5 translate-x-0 rounded-full bg-white shadow" />
            </button>
          </div>
        </div>
      </section>

      {/* AI Assistant — Coming Soon */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <Bot className="w-4 h-4 text-workspace-primary" />
            <h2 className="text-sm font-semibold text-workspace-ink">
              Trợ lý AI
            </h2>
          </div>
          <Badge variant="primary">Bản cập nhật sau</Badge>
        </div>

        <div className="px-5 py-4 text-xs text-workspace-muted leading-relaxed">
          Tính năng Trợ lý AI hỗ trợ lập dàn ý văn bản, viết công thức bảng tính và tóm tắt tài liệu sẽ được ra mắt trong phiên bản tiếp theo.
        </div>
      </section>

      {/* System info */}
      <section className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 flex items-center gap-2.5">
          <Info className="w-4 h-4 text-workspace-primary" />
          <h2 className="text-sm font-semibold text-workspace-ink">
            Thông tin ứng dụng
          </h2>
        </div>

        <div className="px-5 py-4 grid grid-cols-1 sm:grid-cols-2 gap-4 text-xs">
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Phiên bản</span>
            <span className="font-semibold text-workspace-ink">
              VN-Office 1.0
            </span>
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Nền tảng</span>
            <span className="font-semibold text-workspace-ink">
              Ứng dụng máy tính (Windows)
            </span>
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Định dạng hỗ trợ</span>
            <span className="font-semibold text-workspace-ink">
              .docx · .xlsx · .xls · .ods · .pdf
            </span>
          </div>
          <div className="flex flex-col gap-1">
            <span className="text-workspace-muted">Giao diện</span>
            <span className="font-semibold text-workspace-ink">
              Hỗ trợ chế độ Sáng &amp; Tối
            </span>
          </div>
        </div>
      </section>
    </div>
  );
}
