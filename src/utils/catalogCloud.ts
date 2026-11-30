import * as XLSX from 'xlsx';
import {
  collection,
  deleteDoc,
  doc,
  onSnapshot,
  serverTimestamp,
  setDoc,
  writeBatch,
} from 'firebase/firestore';
import { useSyncExternalStore } from 'react';
import { db } from './firebase';
import {
  DriveCodeEntry,
  DRIVE_CUSTOM_CATALOG_STORAGE_KEY,
  DRIVE_OVERRIDES_STORAGE_KEY,
  normalizeItemText,
} from './driveCodesCatalog';
import {
  DAILY_SPEND_CUSTOM_ITEMS_KEY,
  DAILY_SPEND_CODE_OVERRIDES_KEY,
} from './dailySpendCalculator';

/**
 * Cloud database layer (Firebase / Firestore).
 *
 * - `catalogItems` collection  : the items the user added (كود الصنف | كود درايف | اسم الصنف)
 * - `settings/<id>` documents  : manual drive-code edits and the daily-report custom items / code edits
 *
 * The rest of the app keeps reading from localStorage (fast, synchronous). This module keeps localStorage
 * identical to the cloud copy, so every report picks the data up automatically.
 */

export interface CloudCatalogItem extends DriveCodeEntry {
  id: string;
  createdAt?: number;
}

export type CloudStatus = 'connecting' | 'online' | 'error';

interface CloudState {
  status: CloudStatus;
  error: string;
  items: CloudCatalogItem[];
  /** bumps whenever cloud data CHANGED what the reports read from localStorage */
  version: number;
}

let state: CloudState = { status: 'connecting', error: '', items: [], version: 0 };
const listeners = new Set<() => void>();

function setState(patch: Partial<CloudState>) {
  state = { ...state, ...patch };
  listeners.forEach((l) => l());
}

function subscribe(l: () => void) {
  listeners.add(l);
  return () => listeners.delete(l);
}

/** React hook: live cloud state (status, items, version) */
export function useCloudCatalog(): CloudState {
  return useSyncExternalStore(subscribe, () => state, () => state);
}

const CATALOG_COLLECTION = 'catalogItems';
const SETTINGS_COLLECTION = 'settings';
const MIGRATED_FLAG = 'catalog_cloud_migrated_v1';

const SETTINGS: { id: string; storageKey: string }[] = [
  { id: 'driveOverrides', storageKey: DRIVE_OVERRIDES_STORAGE_KEY },
  { id: 'dailySpendCustomItems', storageKey: DAILY_SPEND_CUSTOM_ITEMS_KEY },
  { id: 'dailySpendCodeOverrides', storageKey: DAILY_SPEND_CODE_OVERRIDES_KEY },
];

/* ------------------------------ helpers ------------------------------ */

function readLocal(key: string): string | null {
  try {
    return typeof localStorage !== 'undefined' ? localStorage.getItem(key) : null;
  } catch {
    return null;
  }
}

/** Writes localStorage only if the value really changed. Returns true when it changed. */
function writeLocalIfChanged(key: string, value: string): boolean {
  try {
    if (readLocal(key) === value) return false;
    localStorage.setItem(key, value);
    return true;
  } catch {
    return false;
  }
}

function isEmptyJson(raw: string | null): boolean {
  if (!raw) return true;
  try {
    const v = JSON.parse(raw);
    if (Array.isArray(v)) return v.length === 0;
    if (v && typeof v === 'object') return Object.keys(v).length === 0;
    return !v;
  } catch {
    return true;
  }
}

/** Deterministic document id so the same item (code + name) is updated instead of duplicated */
export function catalogItemId(e: { jdeCode?: string; name: string }): string {
  const name = normalizeItemText(e.name).replace(/\s+/g, '-').replace(/[\/\\.#$\[\]]/g, '_');
  const code = (e.jdeCode || '0').trim().replace(/[\/\\.#$\[\]\s]/g, '_') || '0';
  return `${code}__${name}`.slice(0, 300);
}

function cleanEntry(e: DriveCodeEntry): Record<string, unknown> {
  const out: Record<string, unknown> = {
    name: e.name.trim(),
    driveCode: (e.driveCode || '').trim(),
    jdeCode: (e.jdeCode || '').trim(),
  };
  if (e.aliases && e.aliases.length) out.aliases = e.aliases;
  if (e.shortName) out.shortName = e.shortName;
  return out;
}

/* ------------------------------ sync ------------------------------ */

let started = false;

/** Starts the realtime sync once per page load. Safe to call several times. */
export function startCloudSync(): void {
  if (started) return;
  started = true;

  let firstCatalogSnapshot = true;

  onSnapshot(
    collection(db, CATALOG_COLLECTION),
    (snap) => {
      const items: CloudCatalogItem[] = snap.docs
        .map((d) => {
          const data = d.data() as any;
          return {
            id: d.id,
            name: String(data.name ?? ''),
            driveCode: String(data.driveCode ?? ''),
            jdeCode: String(data.jdeCode ?? ''),
            aliases: Array.isArray(data.aliases) ? data.aliases : undefined,
            shortName: data.shortName ? String(data.shortName) : undefined,
            createdAt: data.createdAt?.toMillis ? data.createdAt.toMillis() : undefined,
          } as CloudCatalogItem;
        })
        .filter((i) => i.name);

      items.sort((a, b) => a.name.localeCompare(b.name, 'en'));

      // One-time migration: cloud is empty but this browser already has custom items -> upload them
      if (firstCatalogSnapshot) {
        firstCatalogSnapshot = false;
        const localRaw = readLocal(DRIVE_CUSTOM_CATALOG_STORAGE_KEY);
        if (items.length === 0 && !isEmptyJson(localRaw) && !readLocal(MIGRATED_FLAG)) {
          try {
            localStorage.setItem(MIGRATED_FLAG, '1');
          } catch {
            // ignore
          }
          try {
            const localItems: DriveCodeEntry[] = JSON.parse(localRaw as string);
            void addCatalogItems(localItems);
          } catch {
            // ignore malformed local data
          }
          setState({ status: 'online', error: '', items });
          return;
        }
      }

      const asEntries: DriveCodeEntry[] = items.map(({ id, createdAt, ...rest }) => rest);
      const changed = writeLocalIfChanged(DRIVE_CUSTOM_CATALOG_STORAGE_KEY, JSON.stringify(asEntries));
      setState({
        status: 'online',
        error: '',
        items,
        version: changed ? state.version + 1 : state.version,
      });
    },
    (err) => {
      setState({ status: 'error', error: friendlyError(err) });
    }
  );

  SETTINGS.forEach(({ id, storageKey }) => {
    let first = true;
    onSnapshot(
      doc(db, SETTINGS_COLLECTION, id),
      (snap) => {
        const data = snap.exists() ? (snap.data() as any) : null;
        const cloudValue: string | null = data && typeof data.value === 'string' ? data.value : null;

        if (first) {
          first = false;
          // Nothing in the cloud yet but data exists locally -> upload it (one-time migration)
          if (cloudValue === null && !isEmptyJson(readLocal(storageKey))) {
            void pushLocalSetting(storageKey);
            return;
          }
        }
        if (cloudValue !== null && writeLocalIfChanged(storageKey, cloudValue)) {
          setState({ version: state.version + 1 });
        }
      },
      (err) => setState({ status: 'error', error: friendlyError(err) })
    );
  });
}

function friendlyError(err: unknown): string {
  const code = (err as any)?.code as string | undefined;
  if (code === 'permission-denied') {
    return 'الوصول مرفوض من Firestore: عدّل قواعد الأمان (Rules) في Firebase للسماح بالقراءة والكتابة.';
  }
  if (code === 'unavailable') return 'لا يوجد اتصال بالإنترنت أو خدمة Firebase غير متاحة حالياً.';
  if (code === 'failed-precondition' || code === 'not-found') {
    return 'قاعدة بيانات Firestore غير مفعّلة بعد في مشروع Firebase (أنشئ Firestore Database أولاً).';
  }
  return (err as any)?.message ? String((err as any).message) : 'تعذر الاتصال بقاعدة البيانات.';
}

/* ------------------------------ writes ------------------------------ */

/** Adds / updates items in the cloud database (same code + name updates the existing item). */
export async function addCatalogItems(entries: DriveCodeEntry[]): Promise<number> {
  const valid = entries.filter((e) => e && e.name && e.name.trim());
  // Firestore batches are limited to 500 operations
  for (let i = 0; i < valid.length; i += 400) {
    const batch = writeBatch(db);
    valid.slice(i, i + 400).forEach((e) => {
      batch.set(
        doc(db, CATALOG_COLLECTION, catalogItemId(e)),
        { ...cleanEntry(e), updatedAt: serverTimestamp() },
        { merge: true }
      );
    });
    await batch.commit();
  }
  return valid.length;
}

/** Edit = delete the old document (its id may change with code/name) and write the new one. */
export async function replaceCatalogItem(oldId: string, entry: DriveCodeEntry): Promise<void> {
  const newId = catalogItemId(entry);
  const batch = writeBatch(db);
  if (oldId !== newId) batch.delete(doc(db, CATALOG_COLLECTION, oldId));
  batch.set(
    doc(db, CATALOG_COLLECTION, newId),
    { ...cleanEntry(entry), updatedAt: serverTimestamp() },
    { merge: true }
  );
  await batch.commit();
}

export async function deleteCatalogItem(id: string): Promise<void> {
  await deleteDoc(doc(db, CATALOG_COLLECTION, id));
}

/** Pushes the CURRENT localStorage value of a synced setting key to the cloud. Call it after writing it locally. */
export async function pushLocalSetting(storageKey: string): Promise<void> {
  const setting = SETTINGS.find((s) => s.storageKey === storageKey);
  if (!setting) return;
  const raw = readLocal(storageKey);
  if (raw === null) return;
  try {
    await setDoc(
      doc(db, SETTINGS_COLLECTION, setting.id),
      { value: raw, updatedAt: serverTimestamp() },
      { merge: true }
    );
  } catch (err) {
    setState({ status: 'error', error: friendlyError(err) });
  }
}

/* ------------------------------ Excel import / export ------------------------------ */

export interface CatalogImportResult {
  entries: DriveCodeEntry[];
  skipped: number;
}

/**
 * Reads an Excel file with the columns:  كود الصنف | كود درايف | اسم الصنف
 * Headers are detected by name; if there is no header row the order above is assumed.
 */
export async function parseCatalogExcel(file: File): Promise<CatalogImportResult> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array' });
  const sheetName = wb.SheetNames[0];
  if (!sheetName) return { entries: [], skipped: 0 };
  const rows: any[][] = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });

  let headerRow = -1;
  let jdeIdx = 0;
  let driveIdx = 1;
  let nameIdx = 2;

  for (let r = 0; r < Math.min(rows.length, 6); r++) {
    const cells = (rows[r] || []).map((c) => String(c ?? '').trim().toLowerCase());
    const n = cells.findIndex((h) => h.includes('اسم') || h.includes('إسم') || h === 'name' || h.includes('item name'));
    const d = cells.findIndex((h) => h.includes('دريف') || h.includes('درايف') || h.includes('drive'));
    const j = cells.findIndex(
      (h, i) => i !== d && i !== n && (h.includes('كود') || h.includes('jde') || h === 'code')
    );
    if (n !== -1 && (d !== -1 || j !== -1)) {
      headerRow = r;
      nameIdx = n;
      driveIdx = d;
      jdeIdx = j;
      break;
    }
  }

  const entries: DriveCodeEntry[] = [];
  let skipped = 0;
  const seen = new Set<string>();

  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r];
    if (!Array.isArray(row) || row.every((c) => String(c ?? '').trim() === '')) continue;

    const name = nameIdx !== -1 ? String(row[nameIdx] ?? '').trim() : '';
    const driveRaw = driveIdx !== -1 ? String(row[driveIdx] ?? '').trim() : '';
    const jdeRaw = jdeIdx !== -1 ? String(row[jdeIdx] ?? '').trim() : '';
    const driveCode = driveRaw === '-' ? '' : driveRaw.replace(/\.0+$/, '');
    const jdeCode = jdeRaw === '-' ? '' : jdeRaw.replace(/\.0+$/, '');

    if (!name || (!driveCode && !jdeCode)) {
      skipped++;
      continue;
    }
    const id = catalogItemId({ name, jdeCode });
    if (seen.has(id)) {
      skipped++;
      continue;
    }
    seen.add(id);
    entries.push({ name, driveCode, jdeCode });
  }

  return { entries, skipped };
}

export function downloadCatalogTemplate(): void {
  const ws = XLSX.utils.aoa_to_sheet([
    ['كود الصنف', 'كود درايف', 'اسم الصنف'],
    ['11342', '1', 'Corn'],
    ['913686', '2', 'Local soya 46%'],
  ]);
  ws['!cols'] = [{ wch: 16 }, { wch: 14 }, { wch: 40 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'الأصناف');
  XLSX.writeFile(wb, 'catalog_template.xlsx');
}

export function exportCatalogToExcel(items: CloudCatalogItem[]): void {
  const ws = XLSX.utils.aoa_to_sheet([
    ['كود الصنف', 'كود درايف', 'اسم الصنف'],
    ...items.map((i) => [i.jdeCode, i.driveCode, i.name]),
  ]);
  ws['!cols'] = [{ wch: 16 }, { wch: 14 }, { wch: 40 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'الأصناف');
  XLSX.writeFile(wb, 'catalog_database.xlsx');
}
