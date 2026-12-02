import * as XLSX from 'xlsx';
import { SheetData } from '../types/converter';
import { findFormulaColumnIndex, findItemTypeColumnIndex } from './itemClassifier';
import { detectWeightColumns, parseNumericCell } from './categoryTotals';
import { findIngredientNameColumnIndex } from './sadatControlCalculator';
import { extractMatrixFromPdfLocal } from './localPdfExtractor';

/**
 * Batch corrections ("تعديل الباتش").
 * When the system reports a wrong consumption for one batch (one formula run), the plant sends a small
 * correction sheet: batch title + items with Target / old Actual / NEW Actual.
 * A correction replaces the Actual of those items in that batch, and every report is then computed from
 * the corrected data. Corrections can come from an Excel / CSV / PDF file or be typed by hand.
 */

export interface BatchCorrectionItem {
  name: string;
  /** NEW actual quantity (same unit as the report, kg). Leave undefined to keep the report's actual. */
  actual?: number;
  oldActual?: number;
  /** Target as shown in the correction file (information only, it is NOT applied) */
  target?: number;
  /** NEW target quantity typed by hand: this one IS applied to the report's Target column */
  newTarget?: number;
}

export interface BatchCorrection {
  id: string;
  /** batch / formula name exactly as it appears in the report, e.g. "Adult Cat 11-8/1" */
  formula: string;
  items: BatchCorrectionItem[];
  source: 'file' | 'manual';
  fileName?: string;
  createdAt: number;
}

export interface AppliedBatchChange {
  formula: string;
  item: string;
  /** which column was changed */
  field: 'actual' | 'target';
  from: number | null;
  to: number;
  added: boolean;
}

export interface BatchCorrectionResult {
  sheet: SheetData;
  applied: AppliedBatchChange[];
  unmatchedFormulas: string[];
}

export const BATCH_CORRECTIONS_STORAGE_KEY = 'batch_corrections_v1';

/** letters + digits only, lower-case: "Adult Cat 11-8/1" == "adultcat1181" */
export function compactKey(s: any): string {
  return (s ?? '')
    .toString()
    .toLowerCase()
    .replace(/[^a-z0-9\u0600-\u06ff]+/g, '');
}

export function loadBatchCorrections(): BatchCorrection[] {
  try {
    const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(BATCH_CORRECTIONS_STORAGE_KEY) : null;
    const parsed = raw ? JSON.parse(raw) : [];
    return Array.isArray(parsed)
      ? parsed.filter((c) => c && typeof c.formula === 'string' && Array.isArray(c.items))
      : [];
  } catch {
    return [];
  }
}

export function saveBatchCorrections(list: BatchCorrection[]): void {
  try {
    localStorage.setItem(BATCH_CORRECTIONS_STORAGE_KEY, JSON.stringify(list));
  } catch {
    // storage unavailable: corrections still apply for this session
  }
}

let idCounter = 0;
export function newCorrectionId(): string {
  idCounter += 1;
  return `bc_${Date.now().toString(36)}_${idCounter}`;
}

/** Adds a correction; a later correction of the same batch overrides the same items of the earlier one. */
export function mergeBatchCorrection(list: BatchCorrection[], incoming: BatchCorrection): BatchCorrection[] {
  const key = compactKey(incoming.formula);
  const existing = list.find((c) => compactKey(c.formula) === key);
  if (!existing) return [...list, incoming];
  const byName = new Map<string, BatchCorrectionItem>();
  existing.items.forEach((i) => byName.set(compactKey(i.name), i));
  incoming.items.forEach((i) => {
    const prev = byName.get(compactKey(i.name));
    byName.set(compactKey(i.name), prev ? { ...prev, ...i, actual: i.actual ?? prev.actual, newTarget: i.newTarget ?? prev.newTarget } : i);
  });
  const merged: BatchCorrection = {
    ...existing,
    formula: incoming.formula,
    items: Array.from(byName.values()),
    source: incoming.source,
    fileName: incoming.fileName ?? existing.fileName,
    createdAt: Date.now(),
  };
  return list.map((c) => (c.id === existing.id ? merged : c));
}

// ---------------------------------------------------------------------------------------------
// Reading a correction file
// ---------------------------------------------------------------------------------------------

const cellText = (v: any): string => (v === null || v === undefined ? '' : String(v).replace(/\s+/g, ' ').trim());

function cellNumber(v: any): number | null {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const t = cellText(v).replace(/,/g, '');
  if (!t || t === '-' || t === '–') return null;
  if (!/^[+-]?\d*\.?\d+$/.test(t)) return null;
  const n = parseFloat(t);
  return Number.isFinite(n) ? n : null;
}

const ITEM_HEADER = /(^|\s)(الاصناف|الأصناف|الصنف|اسم الصنف|الخامة|الخامات|items?|ingredients?|ingredient name|material|name)(\s|$)/i;
const ACTUAL_HEADER = /actual|فعلي/i;
const TARGET_HEADER = /target|مستهدف/i;
const OLD_HEADER = /قديم|القديم|old|previous|سابق|before/i;
const NEW_HEADER = /جديد|الجديد|new|معدل|المعدل|after|corrected/i;

/**
 * Parses a table like:
 *   [ note lines... ]
 *   Adult Cat 11-8/1                    <- batch title
 *   الاصناف | Target [kg] | Actual [kg] القديم | Actual [kg] جديد
 *   Digest  | 100         | 317.6               | 0
 * Several batches in one file are supported (each block gets its own title).
 */
export function parseBatchCorrectionMatrix(matrix: any[][], fileName: string): BatchCorrection[] {
  const result: BatchCorrection[] = [];
  const rows = matrix.map((r) => (Array.isArray(r) ? r : []));

  const isHeaderRow = (r: any[]): boolean => {
    const texts = r.map(cellText).filter(Boolean);
    return (
      texts.some((t) => ITEM_HEADER.test(t) && !/\d/.test(t)) &&
      texts.some((t) => ACTUAL_HEADER.test(t))
    );
  };

  for (let r = 0; r < rows.length; r++) {
    if (!isHeaderRow(rows[r])) continue;
    const header = rows[r].map(cellText);

    const itemCol = header.findIndex((t) => ITEM_HEADER.test(t) && !/\d/.test(t));
    const targetCol = header.findIndex((t) => TARGET_HEADER.test(t));
    const actualCols = header.map((t, i) => (ACTUAL_HEADER.test(t) ? i : -1)).filter((i) => i !== -1);
    if (itemCol === -1 || actualCols.length === 0) continue;

    // Which Actual column holds the NEW value?
    let newCol = actualCols.find((i) => NEW_HEADER.test(header[i]));
    let oldCol = actualCols.find((i) => OLD_HEADER.test(header[i]));
    if (newCol === undefined && oldCol !== undefined && actualCols.length > 1) {
      newCol = actualCols.find((i) => i !== oldCol);
    }
    if (newCol === undefined) newCol = actualCols[actualCols.length - 1];
    if (oldCol === undefined && actualCols.length > 1) oldCol = actualCols.find((i) => i !== newCol);

    // Batch title = the closest non-empty line above the header
    let formula = '';
    for (let k = r - 1; k >= 0; k--) {
      const first = rows[k].map(cellText).find(Boolean);
      if (first) {
        formula = first;
        break;
      }
    }
    // A long sentence is a note, not a title: try to pull a formula-like token out of it
    if (formula.length > 60 || /[\u0600-\u06ff]{3,}\s+[\u0600-\u06ff]{3,}/.test(formula)) {
      const noteText = rows.slice(0, r).map((x) => x.map(cellText).join(' ')).join(' ');
      const m = noteText.match(/[A-Za-z][A-Za-z ]{1,30}\s\d[\d\-\/A-Za-z.]*/);
      formula = m ? m[0].trim() : fileName.replace(/\.[^/.]+$/, '');
    }

    const items: BatchCorrectionItem[] = [];
    for (let k = r + 1; k < rows.length; k++) {
      const row = rows[k];
      const texts = row.map(cellText);
      if (texts.every((t) => !t)) {
        if (items.length > 0) break;
        continue;
      }
      if (isHeaderRow(row)) break;
      const name = texts[itemCol];
      if (!name || /^(total|الإجمالي|الاجمالي|اجمالي|المجموع)/i.test(name)) {
        if (items.length > 0 && /^(total|الإجمالي|الاجمالي|اجمالي|المجموع)/i.test(name || '')) break;
        continue;
      }
      if (cellNumber(name) !== null) continue;
      const actual = cellNumber(row[newCol]);
      if (actual === null) continue;
      const item: BatchCorrectionItem = { name, actual };
      if (oldCol !== undefined) {
        const o = cellNumber(row[oldCol]);
        if (o !== null) item.oldActual = o;
      }
      if (targetCol !== -1) {
        const t = cellNumber(row[targetCol]);
        if (t !== null) item.target = t;
      }
      items.push(item);
    }

    if (items.length > 0) {
      result.push({
        id: newCorrectionId(),
        formula: formula || fileName.replace(/\.[^/.]+$/, ''),
        items,
        source: 'file',
        fileName,
        createdAt: Date.now(),
      });
    }
  }
  return result;
}

/** Reads an Excel / CSV / PDF correction file and returns the corrections found in it. */
export async function readBatchCorrectionFile(file: File): Promise<BatchCorrection[]> {
  const lower = file.name.toLowerCase();
  let matrices: any[][][] = [];

  if (lower.endsWith('.pdf')) {
    matrices = [await extractMatrixFromPdfLocal(file)];
  } else {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(buffer, { type: 'array' });
    matrices = wb.SheetNames.map((n) => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '' }) as any[][]);
  }

  const all: BatchCorrection[] = [];
  for (const m of matrices) all.push(...parseBatchCorrectionMatrix(m, file.name));
  return all;
}

// ---------------------------------------------------------------------------------------------
// Applying corrections to a sheet
// ---------------------------------------------------------------------------------------------

function columnsOf(sheet: SheetData) {
  const formulaCol = findFormulaColumnIndex(sheet.headers);
  const typeCol = findItemTypeColumnIndex(sheet.headers);
  const nameCol = findIngredientNameColumnIndex(sheet.headers, formulaCol, typeCol);
  const { targetColIndex, actualColIndex } = detectWeightColumns(sheet.headers, sheet.rows);
  return { formulaCol, nameCol, targetCol: targetColIndex, actualCol: actualColIndex };
}

/** Distinct batch / formula names in the sheet, in order of appearance. */
export function listSheetFormulas(sheet: SheetData): string[] {
  const { formulaCol } = columnsOf(sheet);
  if (formulaCol === -1) return [];
  const seen: string[] = [];
  for (const row of sheet.rows) {
    const f = (row[formulaCol] ?? '').toString().trim();
    if (f && !seen.includes(f)) seen.push(f);
  }
  return seen;
}

export interface BatchRowInfo {
  name: string;
  target: number;
  actual: number;
}

/** The ORIGINAL rows of one batch (name / target / actual) as read from the report. */
export function getBatchRows(sheet: SheetData, formula: string): BatchRowInfo[] {
  const { formulaCol, nameCol, targetCol, actualCol } = columnsOf(sheet);
  if (formulaCol === -1 || nameCol === -1) return [];
  const key = compactKey(formula);
  return sheet.rows
    .filter((row) => compactKey(row[formulaCol]) === key)
    .map((row) => ({
      name: (row[nameCol] ?? '').toString().trim(),
      target: targetCol !== -1 ? parseNumericCell(row[targetCol]) : 0,
      actual: actualCol !== -1 ? parseNumericCell(row[actualCol]) : 0,
    }));
}

function formatLike(original: any, value: number): string | number {
  if (typeof original === 'number') return value;
  const o = (original ?? '').toString();
  if (/[.,]/.test(o) || o === '') {
    return value.toLocaleString('en-US', { minimumFractionDigits: 3, maximumFractionDigits: 3 });
  }
  return String(value);
}

function findBatchKey(sheetFormulaKeys: Map<string, string>, wanted: string): string | undefined {
  const key = compactKey(wanted);
  if (sheetFormulaKeys.has(key)) return key;
  return undefined;
}

/** Returns a corrected copy of the sheet (the original is never modified). */
export function applyBatchCorrections(sheet: SheetData, corrections: BatchCorrection[]): BatchCorrectionResult {
  const applied: AppliedBatchChange[] = [];
  const unmatchedFormulas: string[] = [];
  if (!sheet || !corrections || corrections.length === 0) return { sheet, applied, unmatchedFormulas };

  const { formulaCol, nameCol, actualCol, targetCol } = columnsOf(sheet);
  if (formulaCol === -1 || nameCol === -1 || (actualCol === -1 && targetCol === -1)) return { sheet, applied, unmatchedFormulas };

  const rows = sheet.rows.map((r) => [...r]);
  const formulaKeys = new Map<string, string>();
  rows.forEach((r) => {
    const f = (r[formulaCol] ?? '').toString().trim();
    if (f) formulaKeys.set(compactKey(f), f);
  });

  let actualDelta = 0;
  let targetDelta = 0;

  for (const corr of corrections) {
    const batchKey = findBatchKey(formulaKeys, corr.formula);
    if (!batchKey) {
      unmatchedFormulas.push(corr.formula);
      continue;
    }
    const batchLabel = formulaKeys.get(batchKey) || corr.formula;

    for (const item of corr.items) {
      const wantedName = compactKey(item.name);
      let lastRowIdx = -1;
      let matchIdx = -1;
      let looseIdx = -1;
      for (let i = 0; i < rows.length; i++) {
        if (compactKey(rows[i][formulaCol]) !== batchKey) continue;
        lastRowIdx = i;
        const rowKey = compactKey(rows[i][nameCol]);
        if (matchIdx === -1 && rowKey === wantedName) matchIdx = i;
        // "Choline Chloride 60%" (correction) vs "Choline Chloride" (report): same item when only a number/percent differs
        if (looseIdx === -1 && rowKey.length >= 4 && wantedName.length >= 4 && rowKey !== wantedName) {
          const [shorter, longer] = rowKey.length < wantedName.length ? [rowKey, wantedName] : [wantedName, rowKey];
          if (longer.startsWith(shorter) && /^\d+$/.test(longer.slice(shorter.length))) looseIdx = i;
        }
      }
      if (matchIdx === -1) matchIdx = looseIdx;

      if (matchIdx !== -1) {
        if (item.actual !== undefined && actualCol !== -1) {
          const before = parseNumericCell(rows[matchIdx][actualCol]);
          if (Math.abs(before - item.actual) >= 1e-9) {
            rows[matchIdx][actualCol] = formatLike(rows[matchIdx][actualCol], item.actual);
            actualDelta += item.actual - before;
            applied.push({ formula: batchLabel, item: item.name, field: 'actual', from: before, to: item.actual, added: false });
          }
        }
        if (item.newTarget !== undefined && targetCol !== -1) {
          const beforeT = parseNumericCell(rows[matchIdx][targetCol]);
          if (Math.abs(beforeT - item.newTarget) >= 1e-9) {
            rows[matchIdx][targetCol] = formatLike(rows[matchIdx][targetCol], item.newTarget);
            targetDelta += item.newTarget - beforeT;
            applied.push({ formula: batchLabel, item: item.name, field: 'target', from: beforeT, to: item.newTarget, added: false });
          }
        }
      } else if (lastRowIdx !== -1 && ((item.actual ?? 0) !== 0 || (item.newTarget ?? 0) !== 0)) {
        // Item is missing from the batch in the report: add it right after the batch's last row
        const clone = rows[lastRowIdx].map((v) => (typeof v === 'number' ? 0 : ''));
        clone[formulaCol] = rows[lastRowIdx][formulaCol];
        for (let c = 0; c < clone.length; c++) {
          // keep descriptive columns such as the item type and the batch number
          if (c !== nameCol && c !== actualCol && c !== targetCol && /نوع|supledger|subledger/i.test(sheet.headers[c] || '')) {
            clone[c] = rows[lastRowIdx][c];
          }
        }
        clone[nameCol] = item.name;
        if (actualCol !== -1) clone[actualCol] = formatLike('0.000', item.actual ?? 0);
        if (targetCol !== -1) clone[targetCol] = formatLike('0.000', item.newTarget ?? 0);
        rows.splice(lastRowIdx + 1, 0, clone);
        actualDelta += item.actual ?? 0;
        targetDelta += item.newTarget ?? 0;
        applied.push({ formula: batchLabel, item: item.name, field: 'actual', from: null, to: item.actual ?? 0, added: true });
      }
    }
  }

  let totalsRow = sheet.totalsRow;
  if (totalsRow) {
    totalsRow = [...totalsRow];
    if (actualDelta !== 0 && actualCol !== -1 && actualCol < totalsRow.length) {
      const current = parseNumericCell(totalsRow[actualCol]);
      totalsRow[actualCol] = formatLike(totalsRow[actualCol], Number((current + actualDelta).toFixed(6)));
    }
    if (targetDelta !== 0 && targetCol !== -1 && targetCol < totalsRow.length) {
      const currentT = parseNumericCell(totalsRow[targetCol]);
      totalsRow[targetCol] = formatLike(totalsRow[targetCol], Number((currentT + targetDelta).toFixed(6)));
    }
  }

  return { sheet: { ...sheet, rows, totalsRow }, applied, unmatchedFormulas };
}
