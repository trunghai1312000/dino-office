import type { ParsingOptions, WorkBook } from "xlsx";

const MAX_SPREADSHEET_BYTES = 100 * 1024 * 1024;

export function checkSpreadsheetSize(size: number) {
  if (size > MAX_SPREADSHEET_BYTES) {
    throw new Error("Tệp bảng tính vượt quá giới hạn 100 MB.");
  }
}

// Pass the module in so importing the mail merge panel keeps SheetJS lazy.
export function readSpreadsheet(
  XLSX: typeof import("xlsx"),
  data: ArrayBuffer | Uint8Array,
  options: ParsingOptions,
): WorkBook {
  checkSpreadsheetSize(data.byteLength);
  try {
    return XLSX.read(data, { ...options, type: "array" });
  } catch (cause) {
    throw new Error("Không thể đọc bảng tính. Vui lòng kiểm tra định dạng và nội dung tệp.", { cause });
  }
}
