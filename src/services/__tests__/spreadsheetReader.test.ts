import { describe, expect, it, vi } from "vitest";
import * as XLSX from "xlsx";
import { checkSpreadsheetSize, readSpreadsheet } from "../spreadsheetReader";
import { parseSpreadsheetFileToMergeData } from "@/modules/docx/features/mailMergeEngine";

describe("Nhập bảng tính", () => {
  it("chặn tệp quá 100 MB trước khi cấp bộ nhớ hoặc đọc nội dung", async () => {
    const limit = 100 * 1024 * 1024;
    expect(() => checkSpreadsheetSize(limit)).not.toThrow();
    const file = { size: limit + 1, name: "list.xlsx", arrayBuffer: vi.fn() };
    await expect(parseSpreadsheetFileToMergeData(file as unknown as File)).rejects.toThrow("100 MB");
    expect(file.arrayBuffer).not.toHaveBeenCalled();
    expect(() => readSpreadsheet(XLSX, { byteLength: limit + 1 } as ArrayBuffer, {})).toThrow("100 MB");
  });

  it("báo lỗi dễ hiểu khi trình đọc gặp tệp hỏng", () => {
    const reader = { read: () => { throw new Error("invalid workbook"); } };
    expect(() => readSpreadsheet(reader as unknown as typeof XLSX, new Uint8Array(), {}))
      .toThrow("Không thể đọc bảng tính");
  });

  it("đọc đủ bản ghi trộn thư trên trang tính đầu tiên", async () => {
    const wb = XLSX.utils.book_new();
    const rows = [["Tên"], ...Array.from({ length: 1001 }, (_, i) => ["Bạn " + i])];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), "Một");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([["Khác"]]), "Hai");
    const bytes = XLSX.write(wb, { type: "array", bookType: "xlsx" });
    const data = await parseSpreadsheetFileToMergeData(new File([bytes], "danh sách.xlsx"));
    expect(data.records).toHaveLength(1001);
    expect(data.records[1000]["Tên"]).toBe("Bạn 1000");
  });
});
