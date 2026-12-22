// @vitest-environment jsdom
import { createRoot } from "react-dom/client";
import { expect, it, vi } from "vitest";
import type { PDFDocumentProxy } from "pdfjs-dist";
import { convertPdfToDocxBytes } from "@/modules/pdf/features/pdfConvertEngine";
import * as bridge from "@/services/tauriBridge";
import { useAppStore } from "@/store/useAppStore";
import DocxModule from "../DocxModule";

it("mở Word dưới dạng bản nháp sau khi chuyển PDF và chỉ ghi tệp khi xác nhận lưu", async () => {
  const pdf = {
    numPages: 1,
    getPage: async () => ({
      getViewport: () => ({ width: 595, height: 842 }),
      getTextContent: async () => ({
        items: [{ str: "Báo cáo chuyển đổi", transform: [12, 0, 0, 12, 50, 720], width: 140, height: 12 }],
      }),
    }),
  } as unknown as PDFDocumentProxy;
  const bytes = await convertPdfToDocxBytes(pdf);
  const store = useAppStore.getState;
  const title = "Báo cáo.docx";
  const choosePath = vi.spyOn(bridge, "saveNativeFileDialog").mockResolvedValueOnce(null);
  const write = vi.spyOn(bridge, "writeFileSafe").mockImplementation(async (path, data) => ({
    path, bytesWritten: data.length, backupPath: null, savedAt: new Date().toISOString(),
  }));
  await store().openBufferAsDocxTab(bytes, null, title);
  const id = store().activeTabId!;
  const draft = () => store().openTabs.find((tab) => tab.id === id);
  const container = document.createElement("div");
  document.body.append(container);
  const root = createRoot(container);
  try {
    root.render(<DocxModule />);
    await vi.waitFor(() => {
      expect(container.querySelector(".ProseMirror")?.textContent).toContain("Báo cáo chuyển đổi");
    }, { timeout: 5000 });
    expect(draft()).toMatchObject({ title, isDirty: true, filePath: null });
    expect(choosePath).not.toHaveBeenCalled();
    expect(write).not.toHaveBeenCalled();

    // Hủy chọn nơi lưu rồi lưu lại cùng bản nháp.
    await store().saveActiveTab();
    expect(choosePath).toHaveBeenCalledTimes(1);
    expect(write).not.toHaveBeenCalled();
    expect(draft()).toMatchObject({ isDirty: true, filePath: null });
    await store().saveActiveTab();
    expect(write).toHaveBeenCalledTimes(1);
    expect(write.mock.calls[0][0]).toBe(title);
    expect(draft()).toMatchObject({ isDirty: false, filePath: title });
  } finally {
    vi.restoreAllMocks();
    root.unmount();
    container.remove();
    store().closeTab(id);
  }
}, 10000);
