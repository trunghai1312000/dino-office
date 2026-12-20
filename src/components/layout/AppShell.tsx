import { useEffect, type ReactNode } from "react";
import { Sidebar } from "@/components/layout/Sidebar";
import { Topbar } from "@/components/layout/Topbar";
import { ToastContainer } from "@/components/ui/Toast";
import { useAppStore } from "@/store/useAppStore";

interface AppShellProps {
  children: ReactNode;
}

export function AppShell({ children }: AppShellProps) {
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const saveActiveTab = useAppStore((s) => s.saveActiveTab);
  const toggleSidebar = useAppStore((s) => s.toggleSidebar);

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      const key = e.key.toLowerCase();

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
  }, [openFromDisk, saveActiveTab, toggleSidebar]);

  return (
    <div className="h-screen w-screen flex overflow-hidden bg-workspace-bg text-workspace-ink">
      <Sidebar />
      <div className="flex-1 flex flex-col min-w-0 overflow-hidden">
        <Topbar />
        <main className="flex-1 flex flex-col min-h-0 overflow-y-auto bg-workspace-bg">
          {children}
        </main>
      </div>
      <ToastContainer />
    </div>
  );
}
