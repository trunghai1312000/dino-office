import { Suspense, lazy, useEffect } from "react";
import { Loader2 } from "lucide-react";
import { AppShell } from "@/components/layout/AppShell";
import { ErrorBoundary } from "@/components/ui/ErrorBoundary";
import { HomeDashboard } from "@/modules/home/HomeDashboard";
import { SettingsView } from "@/modules/home/SettingsView";
import { TemplateGallery } from "@/modules/home/TemplateGallery";
import { useAppStore } from "@/store/useAppStore";

// Strict lazy loading per app.md Section 7.2 to minimize startup RAM
const DocxModule = lazy(() => import("@/modules/docx/DocxModule"));
const XlsxModule = lazy(() => import("@/modules/xlsx/XlsxModule"));
const PdfModule = lazy(() => import("@/modules/pdf/PdfModule"));

function ModuleLoadingFallback({ label }: { label: string }) {
  return (
    <div className="flex-1 flex flex-col items-center justify-center gap-3 text-workspace-muted">
      <Loader2 className="w-6 h-6 animate-spin text-workspace-primary" />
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

  const renderContent = () => {
    switch (activeView) {
      case "home":
        return <HomeDashboard />;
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
