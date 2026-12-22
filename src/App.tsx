import { Suspense, lazy, useEffect } from "react";
import { AppShell } from "@/components/layout/AppShell";
import { ErrorBoundary } from "@/components/ui/ErrorBoundary";
import { ThemeLoader } from "@/components/ui/ThemeArtwork";
import { HomeDashboard } from "@/modules/home/HomeDashboard";
import { SettingsView } from "@/modules/home/SettingsView";
import { TemplateGallery } from "@/modules/home/TemplateGallery";
import { listenForNativeFiles } from "@/services/tauriBridge";
import { useAppStore } from "@/store/useAppStore";

// Strict lazy loading per app.md Section 7.2 to minimize startup RAM
const ReportsModule = lazy(() => import("@/modules/reports/ReportsModule"));
const DocxModule = lazy(() => import("@/modules/docx/DocxModule"));
const XlsxModule = lazy(() => import("@/modules/xlsx/XlsxModule"));
const PdfModule = lazy(() => import("@/modules/pdf/PdfModule"));

function ModuleLoadingFallback({ label }: { label: string }) {
  const visualTheme = useAppStore((s) => s.visualTheme);
  return (
    <div className="flex-1 flex flex-col items-center justify-center gap-3 text-workspace-muted">
      <ThemeLoader visualTheme={visualTheme} label={label} />
      <p className="text-xs font-medium">{label}</p>
    </div>
  );
}

export function App() {
  const activeView = useAppStore((s) => s.activeView);
  const initializeApp = useAppStore((s) => s.initializeApp);

  useEffect(() => {
    void initializeApp();
  }, [initializeApp]);

  const ready = useAppStore((s) => s.isInitialized);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  useEffect(() => {
    if (!ready) return;
    const stop = listenForNativeFiles(openFromDisk);
    return () => { void stop.then((unlisten) => unlisten()); };
  }, [ready, openFromDisk]);

  const renderContent = () => {
    switch (activeView) {
      case "home":
        return <HomeDashboard />;
      case "reports":
        return (
          <Suspense
            fallback={
              <ModuleLoadingFallback label="Đang tải Lịch & Báo cáo..." />
            }
          >
            <ReportsModule />
          </Suspense>
        );
      case "templates":
        return <TemplateGallery />;
      case "settings":
        return <SettingsView />;
      case "docx":
        return (
          <Suspense
            fallback={
              <ModuleLoadingFallback label="Đang tải module soạn thảo (DOCX)..." />
            }
          >
            <DocxModule />
          </Suspense>
        );
      case "xlsx":
        return (
          <Suspense
            fallback={
              <ModuleLoadingFallback label="Đang tải module bảng tính (XLSX)..." />
            }
          >
            <XlsxModule />
          </Suspense>
        );
      case "pdf":
        return (
          <Suspense
            fallback={
              <ModuleLoadingFallback label="Đang tải module tài liệu (PDF)..." />
            }
          >
            <PdfModule />
          </Suspense>
        );
    }
  };

  return (
    <AppShell>
      <ErrorBoundary resetKey={activeView}>{renderContent()}</ErrorBoundary>
    </AppShell>
  );
}

export default App;
