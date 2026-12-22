import JSZip from "jszip";
import { checkSpreadsheetSize, readSpreadsheet } from "@/services/spreadsheetReader";
import {
  mergeDataFromRows,
  mergeOutputFileName,
  placeholderText,
  type MergeData,
  type MergeRecord,
} from "@/engines/docx-engine";

export {
  mergeDataFromRows,
  mergeOutputFileName,
  placeholderText,
  type MergeData,
  type MergeRecord,
};

/** Built-in Vietnamese sample recipient list for one-click preview. */
export const DEFAULT_SAMPLE_MERGE_DATA: MergeData = {
  fields: ["HoTen", "ChucVu", "DonVi", "Ngay"],
  records: [
    {
      HoTen: "Nguyễn Văn An",
      ChucVu: "Trưởng phòng",
      DonVi: "Phòng Kỹ thuật Nghiệp vụ",
      Ngay: "21/12/2026",
    },
    {
      HoTen: "Trần Thị Bình",
      ChucVu: "Chuyên viên",
      DonVi: "Phòng Tổng hợp",
      Ngay: "21/12/2026",
    },
    {
      HoTen: "Lê Minh Cường",
      ChucVu: "Phó Giám đốc",
      DonVi: "Trung tâm Dữ liệu",
      Ngay: "21/12/2026",
    },
  ],
};

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

/** Detect CSV delimiter among comma, semicolon, and tab from first non-empty line. */
function detectDelimiter(sampleLine: string): string {
  const counts: Array<[string, number]> = [
    [",", 0],
    [";", 0],
    ["\t", 0],
  ];
  let inQuotes = false;
  for (let i = 0; i < sampleLine.length; i++) {
    const ch = sampleLine[i]!;
    if (ch === '"') inQuotes = !inQuotes;
    else if (!inQuotes) {
      for (const pair of counts) {
        if (pair[0] === ch) pair[1] += 1;
      }
    }
  }
  counts.sort((a, b) => b[1] - a[1]);
  return counts[0]![1] > 0 ? counts[0]![0] : ",";
}

/** RFC-4180-compatible CSV/TSV parser supporting UTF-8 BOM, quoted fields, and Vietnamese text. */
export function parseCsvTextToRows(rawText: string): string[][] {
  const text = rawText.replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
  const lines = text.split("\n");
  const firstNonEmpty = lines.find((l) => l.trim().length > 0) ?? "";
  if (!firstNonEmpty) return [];

  const delim = detectDelimiter(firstNonEmpty);
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delim) {
      row.push(field);
      field = "";
    } else if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else {
      field += ch;
    }
  }

  row.push(field);
  if (row.some((cell) => cell.length > 0)) {
    rows.push(row);
  }

  // Drop trailing fully-blank rows
  while (rows.length > 0 && rows[rows.length - 1]!.every((c) => c.trim() === "")) {
    rows.pop();
  }

  return rows;
}

/** Parse CSV/TSV/XLSX recipient file offline (lazy-loads `xlsx` only for Excel files). */
export async function parseSpreadsheetFileToMergeData(
  file: File
): Promise<MergeData> {
  checkSpreadsheetSize(file.size);
  const lower = file.name.toLowerCase();
  if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) {
    const XLSX = await import("xlsx");
    const buf = await file.arrayBuffer();
    // All recipients are required for batch export, but only from the first sheet.
    const wb = readSpreadsheet(XLSX, buf, { sheets: 0 });
    const firstSheetName = wb.SheetNames[0];
    if (!firstSheetName) return { fields: [], records: [] };
    const ws = wb.Sheets[firstSheetName]!;
    const rawRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: "",
      raw: false,
    });
    const strRows = rawRows
      .map((r) => r.map((v) => String(v ?? "")))
      .filter((r) => r.some((c) => c.trim().length > 0));
    return mergeDataFromRows(strRows);
  }

  const text = await file.text();
  return mergeDataFromRows(parseCsvTextToRows(text));
}

function lookupRecordValue(record: MergeRecord, fieldName: string): string {
  const target = fieldName.trim();
  if (Object.hasOwn(record, target)) return record[target] ?? "";
  const lower = target.toLowerCase();
  for (const [k, v] of Object.entries(record)) {
    if (k.trim().toLowerCase() === lower) return v ?? "";
  }
  return "";
}

/** Replace both `<span data-merge-field="Name">…</span>` nodes and raw `«Name»` tokens. */
export function substituteMergeFieldsInHtml(
  html: string,
  record: MergeRecord
): string {
  const afterNodes = html.replace(
    /<span[^>]*data-merge-field="([^"]+)"[^>]*>[\s\S]*?<\/span>/gi,
    (_m, name: string) => escapeHtml(lookupRecordValue(record, name))
  );
  return afterNodes.replace(/«([^»]+)»/g, (_m, name: string) =>
    escapeHtml(lookupRecordValue(record, name))
  );
}

/** Join all merged records with explicit Word page breaks into a single HTML document. */
export function buildCombinedMergedHtml(
  templateHtml: string,
  data: MergeData
): string {
  if (data.records.length === 0) return templateHtml;
  return data.records
    .map((rec) => substituteMergeFieldsInHtml(templateHtml, rec))
    .join('<div data-page-break="true"></div>');
}

/** Bundle each merged record as its own `.docx` inside a downloadable ZIP archive. */
export async function buildBatchMergedZipBytes(
  templateHtml: string,
  data: MergeData,
  fileNamePattern: string,
  renderDocx: (mergedHtml: string) => Promise<Uint8Array>
): Promise<Uint8Array> {
  const zip = new JSZip();
  const usedNames = new Map<string, number>();

  for (const rec of data.records) {
    const mergedHtml = substituteMergeFieldsInHtml(templateHtml, rec);
    const bytes = await renderDocx(mergedHtml);
    const baseName = mergeOutputFileName(fileNamePattern, rec, data.fields);
    const prevCount = usedNames.get(baseName) ?? 0;
    usedNames.set(baseName, prevCount + 1);
    const finalName =
      prevCount === 0 ? `${baseName}.docx` : `${baseName}_${prevCount + 1}.docx`;
    zip.file(finalName, bytes);
  }

  return zip.generateAsync({ type: "uint8array" });
}
