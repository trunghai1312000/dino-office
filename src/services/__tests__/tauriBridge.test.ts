import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { invoke } from "@tauri-apps/api/core";
import { listen } from "@tauri-apps/api/event";
import {
  listenForNativeFiles,
  openNativeFileDialog,
  openNativeMultiPdfDialog,
  revealFileInFolder,
  saveNativeFileDialog,
  writeFileSafe,
} from "../tauriBridge";

vi.mock("@tauri-apps/api/core", () => ({ invoke: vi.fn() }));
vi.mock("@tauri-apps/api/event", () => ({ listen: vi.fn() }));

describe("Quyền truy cập tệp trên desktop", () => {
  beforeEach(() => {
    vi.stubGlobal("window", { __TAURI_INTERNALS__: {} });
  });

  afterEach(() => {
    vi.resetAllMocks();
    vi.unstubAllGlobals();
  });

  it.each([true, false])("gửi nguyên vùng dữ liệu nhị phân và đường dẫn tiếng Việt, sao lưu %s", async (backup) => {
    const path = "D:\\Văn bản\\Hồ sơ 50% + #1.docx";
    const bytes = new Uint8Array([10, 0, 255, 20]).subarray(1, 3);
    await writeFileSafe(path, bytes, backup);
    const [cmd, body, opts] = vi.mocked(invoke).mock.calls[0];
    expect(cmd).toBe("write_file_safe");
    expect(body).toBe(bytes);
    expect(opts?.headers).toEqual({ "x-path": encodeURIComponent(path), "x-backup": backup ? "1" : "0" });
  });

  it("chỉ dùng kết quả hộp thoại Rust, kể cả khi hủy lưu", async () => {
    const path = "D:\\Hồ sơ\\Mẫu.docx";
    vi.mocked(invoke).mockResolvedValueOnce(path).mockResolvedValueOnce(null)
      .mockResolvedValueOnce(["D:\\a.pdf", "D:\\b.pdf"]);
    expect(await openNativeFileDialog()).toBe(path);
    expect(await saveNativeFileDialog("Mẫu.docx", "docx", "D:\\Hồ sơ")).toBeNull();
    expect(await openNativeMultiPdfDialog()).toEqual([
      { path: "D:\\a.pdf", name: "a.pdf" }, { path: "D:\\b.pdf", name: "b.pdf" },
    ]);
    await revealFileInFolder(path);
    expect(vi.mocked(invoke).mock.calls).toEqual([
      ["select_document"],
      ["select_save_path", { defaultFileName: "Mẫu.docx", moduleType: "docx", defaultDir: "D:\\Hồ sơ" }],
      ["select_pdfs"],
      ["reveal_selected_file", { path }],
    ]);
  });

  it("nhận argv và tệp thả từ hàng đợi Rust, bỏ qua đường dẫn do webview gửi", async () => {
    const stop = vi.fn();
    vi.mocked(listen).mockResolvedValue(stop);
    vi.mocked(invoke).mockResolvedValueOnce(["D:\\start.docx"]).mockResolvedValueOnce(["D:\\drop.xlsx"]);
    const open = vi.fn().mockResolvedValue(undefined);
    const cleanup = await listenForNativeFiles(open);
    const [event, callback] = vi.mocked(listen).mock.calls[0];
    await callback({ event: String(event), id: 1, payload: ["D:\\forged.pdf"] });
    expect(open.mock.calls).toEqual([["D:\\start.docx"], ["D:\\drop.xlsx"]]);
    expect(vi.mocked(invoke).mock.calls).toEqual([["take_pending_files"], ["take_pending_files"]]);
    cleanup();
    expect(stop).toHaveBeenCalledOnce();
  });
});
