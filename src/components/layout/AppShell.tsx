import { Suspense, lazy, useEffect, useState, type ReactNode } from "react";
import { Sidebar } from "@/components/layout/Sidebar";
import { Topbar } from "@/components/layout/Topbar";
import { CommandPalette } from "@/components/ui/CommandPalette";
import { ToastContainer } from "@/components/ui/Toast";
import { ReminderBanner } from "@/modules/reports/ReminderBanner";
import { useAppStore } from "@/store/useAppStore";

const LocalAiDrawer = lazy(() => import("@/modules/ai/LocalAiDrawer"));

interface AppShellProps {
  children: ReactNode;
}

export function AppShell({ children }: AppShellProps) {
  const activeView = useAppStore((s) => s.activeView);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const saveActiveTab = useAppStore((s) => s.saveActiveTab);
  const toggleSidebar = useAppStore((s) => s.toggleSidebar);
  const aiDrawerOpen = useAppStore((s) => s.aiDrawerOpen);
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false);

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const key = e.key.toLowerCase();

      if (key === "k" && e.shiftKey) {
        e.preventDefault();
        setCommandPaletteOpen((v) => !v);
        return;
      }

      if (key === "k" && !e.shiftKey) {
        const isEditorView =
          activeView === "docx" || activeView === "xlsx" || activeView === "pdf";
        const target = e.target as HTMLElement | null;
        const isEditable =
          target &&
          (target.tagName === "INPUT" ||
            target.tagName === "TEXTAREA" ||
            target.isContentEditable);
        if (!isEditorView && !isEditable) {
          e.preventDefault();
          setCommandPaletteOpen((v) => !v);
          return;
        }
      }

      if (key === "o") {
        e.preventDefault();
        void openFromDisk();
      } else if (key === "s") {
        e.preventDefault();
        void saveActiveTab(e.shiftKey);
      } else if (key === "b") {
        // Avoid hijacking bold shortcut when user is typing inside an editable field
        const target = e.target as HTMLElement | null;
        const isEditable =
          target &&
          (target.tagName === "INPUT" ||
            target.tagName === "TEXTAREA" ||
            target.isContentEditable);
        if (!isEditable) {
          e.preventDefault();
          toggleSidebar();
        }
      }
    };

    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [activeView, openFromDisk, saveActiveTab, toggleSidebar]);

  return (
    <div className="h-screen w-screen flex overflow-hidden bg-workspace-bg text-workspace-ink">
      <Sidebar />
      <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
        <Topbar onOpenCommandPalette={() => setCommandPaletteOpen(true)} />
        <ReminderBanner />
        <div className="flex-1 flex min-h-0 overflow-hidden">
          <main className="flex-1 flex flex-col min-w-0 min-h-0 overflow-y-auto bg-workspace-bg">
            {children}
          </main>
          {aiDrawerOpen && (
            <Suspense fallback={null}>
              <LocalAiDrawer />
            </Suspense>
          )}
        </div>
      </div>
      <CommandPalette
        open={commandPaletteOpen}
        onClose={() => setCommandPaletteOpen(false)}
      />
      <ToastContainer />
    </div>
  );
}
