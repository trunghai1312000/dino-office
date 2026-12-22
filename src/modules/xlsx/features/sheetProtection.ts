/// Offline worksheet protection wrapper around Univer 0.25.1 FWorksheetPermission.

import { getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

export type SheetProtectionPermission =
  | "selectLockedCells"
  | "selectUnlockedCells"
  | "formatCells"
  | "formatColumns"
  | "formatRows"
  | "insertColumns"
  | "insertRows"
  | "insertHyperlinks"
  | "deleteColumns"
  | "deleteRows"
  | "sort"
  | "autoFilter"
  | "pivotTables"
  | "objects"
  | "scenarios";

export const SHEET_PROTECTION_PERMISSIONS: readonly SheetProtectionPermission[] = [
  "selectLockedCells",
  "selectUnlockedCells",
  "formatCells",
  "formatColumns",
  "formatRows",
  "insertColumns",
  "insertRows",
  "insertHyperlinks",
  "deleteColumns",
  "deleteRows",
  "sort",
  "autoFilter",
  "pivotTables",
  "objects",
  "scenarios",
];

export type SheetProtectionAllow = Record<SheetProtectionPermission, boolean>;

export const DEFAULT_SHEET_PROTECTION_ALLOW: SheetProtectionAllow = {
  selectLockedCells: true,
  selectUnlockedCells: true,
  formatCells: false,
  formatColumns: false,
  formatRows: false,
  insertColumns: false,
  insertRows: false,
  insertHyperlinks: false,
  deleteColumns: false,
  deleteRows: false,
  sort: false,
  autoFilter: false,
  pivotTables: false,
  objects: false,
  scenarios: false,
};

export interface SheetProtectionRecord {
  readonly passwordHash: string | null;
  readonly allow: SheetProtectionAllow;
}

const protectionRegistry = new Map<string, SheetProtectionRecord>();

async function hashPassword(password: string): Promise<string> {
  if (typeof crypto !== "undefined" && crypto.subtle) {
    const encoded = new TextEncoder().encode(`vn-office:${password}`);
    const digest = await crypto.subtle.digest("SHA-256", encoded);
    return Array.from(new Uint8Array(digest))
      .map((b) => b.toString(16).padStart(2, "0"))
      .join("");
  }
  // Deterministic offline fallback if Web Crypto subtle is unavailable
  let h = 2166136261;
  for (let i = 0; i < password.length; i++) {
    h ^= password.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `fnv-${(h >>> 0).toString(16)}`;
}

function sheetKey(api: SheetsApi): string | null {
  const ctx = getCtx(api);
  if (!ctx) return null;
  return `${ctx.wb.getId()}::${ctx.ws.getSheetId()}`;
}

export function isSheetProtected(api: SheetsApi | null): boolean {
  if (!api) return false;
  const key = sheetKey(api);
  if (key && protectionRegistry.has(key)) return true;
  try {
    const ctx = getCtx(api);
    return ctx?.ws.getWorksheetPermission().isProtected() ?? false;
  } catch {
    return false;
  }
}

export async function protectActiveSheet(
  api: SheetsApi,
  request: { password: string | null; allow: SheetProtectionAllow }
): Promise<string | null> {
  const ctx = getCtx(api);
  const key = sheetKey(api);
  if (!ctx || !key) return "Chưa có trang tính đang mở.";
  const passwordHash = request.password ? await hashPassword(request.password) : null;
  try {
    const perm = ctx.ws.getWorksheetPermission();
    if (!perm.isProtected()) {
      await perm.protect({ name: "VN-Office Sheet Protection" });
    }
    const mode =
      request.allow.autoFilter && request.allow.sort ? "filterOnly" : "readOnly";
    await perm.setMode(mode);

    const pts = api.Enum.WorksheetPermissionPoint;
    if (pts) {
      await perm.setPoint(pts.SetCellStyle, request.allow.formatCells);
      await perm.setPoint(pts.InsertRow, request.allow.insertRows);
      await perm.setPoint(pts.InsertColumn, request.allow.insertColumns);
      await perm.setPoint(pts.DeleteRow, request.allow.deleteRows);
      await perm.setPoint(pts.DeleteColumn, request.allow.deleteColumns);
      await perm.setPoint(pts.Sort, request.allow.sort);
      await perm.setPoint(pts.Filter, request.allow.autoFilter);
      await perm.setPoint(pts.SetRowStyle, request.allow.formatRows);
      await perm.setPoint(pts.SetColumnStyle, request.allow.formatColumns);
    }
  } catch {
    // Keep offline protection record even if a specific permission point fails
  }
  protectionRegistry.set(key, { passwordHash, allow: { ...request.allow } });
  return null;
}

export async function unprotectActiveSheet(
  api: SheetsApi,
  password: string
): Promise<string | null> {
  const ctx = getCtx(api);
  const key = sheetKey(api);
  if (!ctx || !key) return "Chưa có trang tính đang mở.";
  const record = protectionRegistry.get(key);
  if (record?.passwordHash) {
    const entered = await hashPassword(password);
    if (entered !== record.passwordHash) {
      return "Mật khẩu không đúng. Không thể bỏ bảo vệ trang tính.";
    }
  }
  try {
    const perm = ctx.ws.getWorksheetPermission();
    if (perm.isProtected()) {
      await perm.unprotect();
    } else {
      await perm.setEditable();
    }
  } catch {
    // ignore permission teardown errors
  }
  protectionRegistry.delete(key);
  return null;
}
