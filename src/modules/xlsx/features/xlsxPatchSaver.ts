/// Byte-preserving `.xlsx` patch saver (offline, zero Node `fs` dependency).
///
/// Rewrites ONLY edited `<row>` / `<c>` nodes inside `<sheetData>` of modified
/// worksheets using JSZip, preserving `s="..."` style indices on edited cells
/// and leaving `xl/styles.xml`, `xl/theme/*`, `xl/charts/*`, `xl/drawings/*`,
/// `xl/pivotTables/*`, `xl/pivotCache/*`, `xl/media/*`, comments, and untouched
/// sheets byte-identical. Falls back safely to full SheetJS export whenever the
/// workbook structure (sheet list / order / names) changed.

import JSZip from "jszip";
import type { ICellData, IWorkbookData, Nullable } from "@univerjs/core";
import { columnIndex, columnLabel } from "@/modules/xlsx/ribbon/ribbonUtils";
import { exportUniverDataToXlsxBytes } from "@/modules/xlsx/univerBridge";

export interface CellPatch {
  readonly row: number; // 0-based
  readonly col: number; // 0-based
  readonly value?: string | number | boolean | null;
  readonly formula?: string | null;
  readonly deleted?: boolean;
}

function escapeXmlText(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;");
}

function cellComparable(cell: Nullable<ICellData> | undefined): {
  value: string | number | boolean | null;
  formula: string | null;
  empty: boolean;
} {
  if (!cell) return { value: null, formula: null, empty: true };
  const f = typeof cell.f === "string" && cell.f.trim() !== "" ? cell.f : null;
  let value: string | number | boolean | null = null;
  if (cell.v !== undefined && cell.v !== null && cell.v !== "") {
    if (typeof cell.v === "string" || typeof cell.v === "number" || typeof cell.v === "boolean") {
      value = cell.v;
    } else {
      value = String(cell.v);
    }
  }
  return { value, formula: f, empty: f === null && value === null };
}

/**
 * Computes per-sheet cell diffs keyed by sheet name.
 * Returns `null` if sheet count, order, or names changed structurally.
 */
export function diffUniverWorkbooks(
  initial: Partial<IWorkbookData>,
  current: Partial<IWorkbookData>
): Map<string, CellPatch[]> | null {
  const initOrder = initial.sheetOrder ?? Object.keys(initial.sheets ?? {});
  const curOrder = current.sheetOrder ?? Object.keys(current.sheets ?? {});
  if (initOrder.length !== curOrder.length) return null;

  const patchesByName = new Map<string, CellPatch[]>();

  for (let i = 0; i < curOrder.length; i++) {
    const initId = initOrder[i]!;
    const curId = curOrder[i]!;
    const initSheet = initial.sheets?.[initId];
    const curSheet = current.sheets?.[curId];
    if (!initSheet || !curSheet) return null;
    if ((initSheet.name || "").trim() !== (curSheet.name || "").trim()) return null;

    const initCells = initSheet.cellData ?? {};
    const curCells = curSheet.cellData ?? {};
    const rowKeys = new Set<string>([...Object.keys(initCells), ...Object.keys(curCells)]);
    const sheetPatches: CellPatch[] = [];

    for (const rk of rowKeys) {
      const r = Number(rk);
      if (!Number.isInteger(r) || r < 0) continue;
      const initRow = initCells[r] ?? {};
      const curRow = curCells[r] ?? {};
      const colKeys = new Set<string>([...Object.keys(initRow), ...Object.keys(curRow)]);

      for (const ck of colKeys) {
        const c = Number(ck);
        if (!Number.isInteger(c) || c < 0) continue;
        const before = cellComparable(initRow[c] as Nullable<ICellData>);
        const after = cellComparable(curRow[c] as Nullable<ICellData>);
        if (before.value === after.value && before.formula === after.formula) continue;

        if (after.empty) {
          sheetPatches.push({ row: r, col: c, deleted: true });
        } else {
          sheetPatches.push({
            row: r,
            col: c,
            value: after.value,
            formula: after.formula,
          });
        }
      }
    }

    if (sheetPatches.length > 0 && curSheet.name) {
      sheetPatches.sort((a, b) => a.row - b.row || a.col - b.col);
      patchesByName.set(curSheet.name, sheetPatches);
    }
  }

  return patchesByName;
}

/* ----------------------------- XML Patching ------------------------------- */

interface ParsedCellXml {
  col: number; // 0-based
  raw: string;
  styleAttr: string | null;
}

interface ParsedRowXml {
  rowNum: number; // 1-based
  openTag: string;
  inner: string;
  isSelfClosing: boolean;
}

function extractAttr(tag: string, attrName: string): string | null {
  const re = new RegExp(`\\b${attrName}\\s*=\\s*"([^"]*)"`);
  const m = re.exec(tag);
  return m ? m[1]! : null;
}

function refToCol0(ref: string | null): number {
  if (!ref) return -1;
  const m = /^([A-Za-z]+)\d+$/.exec(ref);
  return m ? columnIndex(m[1]!) : -1;
}

function buildCellXml(prefix: string, patch: CellPatch, existingStyle: string | null): string | null {
  const ref = `${columnLabel(patch.col)}${patch.row + 1}`;
  const sAttr = existingStyle !== null ? ` s="${existingStyle}"` : "";

  if (patch.deleted) {
    return existingStyle !== null ? `<${prefix}c r="${ref}"${sAttr}/>` : null;
  }

  if (patch.formula && patch.formula.trim() !== "") {
    const fBody = patch.formula.startsWith("=") ? patch.formula.slice(1) : patch.formula;
    const fXml = `<${prefix}f>${escapeXmlText(fBody)}</${prefix}f>`;
    if (typeof patch.value === "number" && Number.isFinite(patch.value)) {
      return `<${prefix}c r="${ref}"${sAttr}>${fXml}<${prefix}v>${patch.value}</${prefix}v></${prefix}c>`;
    }
    if (typeof patch.value === "boolean") {
      return `<${prefix}c r="${ref}"${sAttr} t="b">${fXml}<${prefix}v>${patch.value ? 1 : 0}</${prefix}v></${prefix}c>`;
    }
    if (typeof patch.value === "string" && patch.value !== "") {
      return `<${prefix}c r="${ref}"${sAttr} t="str">${fXml}<${prefix}v>${escapeXmlText(patch.value)}</${prefix}v></${prefix}c>`;
    }
    return `<${prefix}c r="${ref}"${sAttr}>${fXml}</${prefix}c>`;
  }

  if (typeof patch.value === "number" && Number.isFinite(patch.value)) {
    return `<${prefix}c r="${ref}"${sAttr}><${prefix}v>${patch.value}</${prefix}v></${prefix}c>`;
  }

  if (typeof patch.value === "boolean") {
    return `<${prefix}c r="${ref}"${sAttr} t="b"><${prefix}v>${patch.value ? 1 : 0}</${prefix}v></${prefix}c>`;
  }

  if (typeof patch.value === "string") {
    const preserve = /^\s|\s$|\s{2,}|\n/.test(patch.value) ? ' xml:space="preserve"' : "";
    return `<${prefix}c r="${ref}"${sAttr} t="inlineStr"><${prefix}is><${prefix}t${preserve}>${escapeXmlText(patch.value)}</${prefix}t></${prefix}is></${prefix}c>`;
  }

  return existingStyle !== null ? `<${prefix}c r="${ref}"${sAttr}/>` : null;
}

function parseCellsFromRowInner(inner: string, prefix: string): ParsedCellXml[] {
  const escPrefix = prefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`<${escPrefix}c\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/${escPrefix}c>)`, "g");
  const out: ParsedCellXml[] = [];
  let match: RegExpExecArray | null;
  while ((match = re.exec(inner)) !== null) {
    const attrs = match[1] ?? "";
    const ref = extractAttr(attrs, "r");
    const col = refToCol0(ref);
    const styleAttr = extractAttr(attrs, "s");
    out.push({ col, raw: match[0], styleAttr });
  }
  return out;
}

function patchRowInner(inner: string, prefix: string, rowPatches: readonly CellPatch[]): string {
  const existing = parseCellsFromRowInner(inner, prefix);
  const byCol = new Map<number, ParsedCellXml>();
  const unindexed: ParsedCellXml[] = [];
  for (const c of existing) {
    if (c.col >= 0) byCol.set(c.col, c);
    else unindexed.push(c);
  }

  for (const p of rowPatches) {
    const prev = byCol.get(p.col);
    const built = buildCellXml(prefix, p, prev?.styleAttr ?? null);
    if (built === null) {
      byCol.delete(p.col);
    } else {
      byCol.set(p.col, { col: p.col, raw: built, styleAttr: prev?.styleAttr ?? null });
    }
  }

  const ordered = [...byCol.values()].sort((a, b) => a.col - b.col);
  return [...ordered, ...unindexed].map((c) => c.raw).join("");
}

/**
 * Patches `<sheetData>` inside a worksheet XML string without touching any
 * surrounding metadata, styles, drawings, charts, conditional formats, or
 * page setup nodes.
 */
export function patchWorksheetXml(xml: string, patches: readonly CellPatch[]): string {
  if (patches.length === 0) return xml;

  // Detect optional namespace prefix on <sheetData> (e.g. "x:")
  const selfClosingRe = /<([A-Za-z0-9_-]+:)?sheetData\b[^>]*\/>/;
  const pairedRe = /<([A-Za-z0-9_-]+:)?sheetData\b([^>]*)>([\s\S]*?)<\/\1?sheetData>/;

  let prefix = "";
  let openTag = "";
  let body = "";
  let startIdx = -1;
  let endIdx = -1;

  const pairedMatch = pairedRe.exec(xml);
  if (pairedMatch) {
    prefix = pairedMatch[1] ?? "";
    openTag = `<${prefix}sheetData${pairedMatch[2] ?? ""}>`;
    body = pairedMatch[3] ?? "";
    startIdx = pairedMatch.index;
    endIdx = pairedMatch.index + pairedMatch[0].length;
  } else {
    const selfMatch = selfClosingRe.exec(xml);
    if (!selfMatch) return xml;
    prefix = selfMatch[1] ?? "";
    const tagAttrs = selfMatch[0].slice(`<${prefix}sheetData`.length, -2);
    openTag = `<${prefix}sheetData${tagAttrs}>`;
    body = "";
    startIdx = selfMatch.index;
    endIdx = selfMatch.index + selfMatch[0].length;
  }

  // Group patches by 1-based Excel row number
  const patchesByRow = new Map<number, CellPatch[]>();
  for (const p of patches) {
    const r1 = p.row + 1;
    const list = patchesByRow.get(r1);
    if (list) list.push(p);
    else patchesByRow.set(r1, [p]);
  }

  // Parse existing <row> elements
  const escPrefix = prefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const rowRe = new RegExp(
    `<${escPrefix}row\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/${escPrefix}row>)`,
    "g"
  );
  const rowsByNum = new Map<number, ParsedRowXml>();
  let rMatch: RegExpExecArray | null;
  while ((rMatch = rowRe.exec(body)) !== null) {
    const attrs = rMatch[1] ?? "";
    const rStr = extractAttr(attrs, "r");
    const rowNum = rStr ? Number(rStr) : NaN;
    if (!Number.isInteger(rowNum) || rowNum <= 0) continue;
    rowsByNum.set(rowNum, {
      rowNum,
      openTag: `<${prefix}row${attrs}>`,
      inner: rMatch[2] ?? "",
      isSelfClosing: rMatch[0].endsWith("/>"),
    });
  }

  // Apply patches
  for (const [rowNum, rowPatches] of patchesByRow.entries()) {
    const existingRow = rowsByNum.get(rowNum);
    if (existingRow) {
      const nextInner = patchRowInner(existingRow.inner, prefix, rowPatches);
      rowsByNum.set(rowNum, {
        ...existingRow,
        inner: nextInner,
        isSelfClosing: nextInner.length === 0,
      });
    } else {
      const nextInner = patchRowInner("", prefix, rowPatches);
      if (nextInner.length === 0) continue;
      rowsByNum.set(rowNum, {
        rowNum,
        openTag: `<${prefix}row r="${rowNum}">`,
        inner: nextInner,
        isSelfClosing: false,
      });
    }
  }

  const rebuiltBody = [...rowsByNum.values()]
    .sort((a, b) => a.rowNum - b.rowNum)
    .map((r) =>
      r.isSelfClosing && r.inner.length === 0
        ? `${r.openTag.slice(0, -1)}/>`
        : `${r.openTag}${r.inner}</${prefix}row>`
    )
    .join("");

  const newSheetData =
    rebuiltBody.length === 0
      ? `${openTag.slice(0, -1)}/>`
      : `${openTag}${rebuiltBody}</${prefix}sheetData>`;

  return xml.slice(0, startIdx) + newSheetData + xml.slice(endIdx);
}

/* -------------------------- Workbook Zip Mapping -------------------------- */

function unescapeXmlAttr(s: string): string {
  return s
    .replaceAll("&amp;", "&")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'");
}

function resolveZipTarget(target: string): string {
  const clean = target.replace(/^\/+/, "");
  if (clean.startsWith("xl/")) return clean;
  return `xl/${clean.replace(/^\.\//, "")}`;
}

async function mapSheetNamesToZipPaths(zip: JSZip): Promise<Map<string, string>> {
  const result = new Map<string, string>();
  const wbXml = await zip.file("xl/workbook.xml")?.async("string");
  const relsXml = await zip.file("xl/_rels/workbook.xml.rels")?.async("string");
  if (!wbXml || !relsXml) return result;

  const ridToPath = new Map<string, string>();
  const relRe = /<(?:\w+:)?Relationship\b([^>]*?)\/?>/g;
  let m: RegExpExecArray | null;
  while ((m = relRe.exec(relsXml)) !== null) {
    const attrs = m[1] ?? "";
    const id = extractAttr(attrs, "Id");
    const target = extractAttr(attrs, "Target");
    if (id && target) {
      ridToPath.set(id, resolveZipTarget(target));
    }
  }

  const sheetRe = /<(?:\w+:)?sheet\b([^>]*?)\/?>/g;
  while ((m = sheetRe.exec(wbXml)) !== null) {
    const attrs = m[1] ?? "";
    const name = extractAttr(attrs, "name");
    const rId = extractAttr(attrs, "r:id") ?? extractAttr(attrs, "id");
    if (name && rId) {
      const path = ridToPath.get(rId);
      if (path) result.set(unescapeXmlAttr(name), path);
    }
  }

  return result;
}

/**
 * Patches `originalBytes` in place (producing new bytes) keeping untouched XML
 * parts (`styles.xml`, `charts/*`, `pivotTables/*`, `drawings/*`, `media/*`)
 * byte-identical. Falls back to full SheetJS export when structural changes
 * occur or required archive entries are missing.
 */
export async function patchXlsxBytesPreservingStyles(
  originalBytes: Uint8Array,
  initialSnapshot: Partial<IWorkbookData>,
  currentSnapshot: Partial<IWorkbookData>
): Promise<{ bytes: Uint8Array; mode: "patched" | "fallback"; patchedCells: number }> {
  const diffs = diffUniverWorkbooks(initialSnapshot, currentSnapshot);
  if (diffs === null) {
    return {
      bytes: exportUniverDataToXlsxBytes(currentSnapshot),
      mode: "fallback",
      patchedCells: 0,
    };
  }

  if (diffs.size === 0) {
    return {
      bytes: new Uint8Array(originalBytes),
      mode: "patched",
      patchedCells: 0,
    };
  }

  try {
    const zip = await JSZip.loadAsync(originalBytes);
    const sheetPaths = await mapSheetNamesToZipPaths(zip);
    if (sheetPaths.size === 0) {
      return {
        bytes: exportUniverDataToXlsxBytes(currentSnapshot),
        mode: "fallback",
        patchedCells: 0,
      };
    }

    let patchedCells = 0;
    for (const [sheetName, patches] of diffs.entries()) {
      const zipPath = sheetPaths.get(sheetName);
      if (!zipPath) {
        return {
          bytes: exportUniverDataToXlsxBytes(currentSnapshot),
          mode: "fallback",
          patchedCells: 0,
        };
      }
      const entry = zip.file(zipPath);
      if (!entry) {
        return {
          bytes: exportUniverDataToXlsxBytes(currentSnapshot),
          mode: "fallback",
          patchedCells: 0,
        };
      }
      const xml = await entry.async("string");
      const nextXml = patchWorksheetXml(xml, patches);
      zip.file(zipPath, nextXml);
      patchedCells += patches.length;
    }

    const out = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    return { bytes: out, mode: "patched", patchedCells };
  } catch {
    return {
      bytes: exportUniverDataToXlsxBytes(currentSnapshot),
      mode: "fallback",
      patchedCells: 0,
    };
  }
}
