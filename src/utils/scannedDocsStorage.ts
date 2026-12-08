export interface ScannedEmployeeDocument {
  id: string;
  employeeId: string;
  title: string;
  category: string;
  note: string;
  fileName: string;
  mimeType: string;
  size: number;
  dataUrl: string;
  uploadedAt: string;
}

export interface ScannedMonthlyPayrollFile {
  id: string;
  periodKey: string;
  year: number;
  month: number;
  title: string;
  category: string;
  note: string;
  fileName: string;
  mimeType: string;
  size: number;
  dataUrl: string;
  uploadedAt: string;
}

const DB_NAME = 'persian_payroll_scanned_docs_db';
const DB_VERSION = 2;
const STORE_NAME = 'scanned_docs';
const MONTHLY_SCAN_STORE_NAME = 'monthly_payroll_scans';

let memoryFallbackDocs: ScannedEmployeeDocument[] = [];
let memoryFallbackMonthlyScans: ScannedMonthlyPayrollFile[] = [];

function hasIndexedDb(): boolean {
  return typeof window !== 'undefined' && typeof window.indexedDB !== 'undefined';
}

function openDocsDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (!hasIndexedDb()) {
      reject(new Error('IndexedDB is unavailable'));
      return;
    }
    const req = window.indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        const store = db.createObjectStore(STORE_NAME, { keyPath: 'id' });
        store.createIndex('employeeId', 'employeeId', { unique: false });
      }
      if (!db.objectStoreNames.contains(MONTHLY_SCAN_STORE_NAME)) {
        const monthlyStore = db.createObjectStore(MONTHLY_SCAN_STORE_NAME, {
          keyPath: 'id',
        });
        monthlyStore.createIndex('periodKey', 'periodKey', { unique: false });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error('Failed to open IndexedDB'));
  });
}

export async function loadAllScannedDocuments(): Promise<ScannedEmployeeDocument[]> {
  if (!hasIndexedDb()) {
    return [...memoryFallbackDocs];
  }
  try {
    const db = await openDocsDatabase();
    return await new Promise<ScannedEmployeeDocument[]>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.getAll();
      req.onsuccess = () => {
        const items = Array.isArray(req.result)
          ? (req.result as ScannedEmployeeDocument[])
          : [];
        items.sort((a, b) => b.uploadedAt.localeCompare(a.uploadedAt));
        resolve(items);
      };
      req.onerror = () => reject(req.error ?? new Error('Failed to read scanned docs'));
    });
  } catch {
    return [...memoryFallbackDocs];
  }
}

export async function saveScannedDocument(
  doc: ScannedEmployeeDocument
): Promise<void> {
  memoryFallbackDocs = [
    doc,
    ...memoryFallbackDocs.filter((item) => item.id !== doc.id),
  ];
  if (!hasIndexedDb()) return;
  const db = await openDocsDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    const req = store.put(doc);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error ?? new Error('Failed to save scanned doc'));
  });
}

export async function deleteScannedDocument(docId: string): Promise<void> {
  memoryFallbackDocs = memoryFallbackDocs.filter((item) => item.id !== docId);
  if (!hasIndexedDb()) return;
  const db = await openDocsDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    const req = store.delete(docId);
    req.onsuccess = () => resolve();
    req.onerror = () => reject(req.error ?? new Error('Failed to delete scanned doc'));
  });
}

export async function deleteScannedDocumentsForEmployee(
  employeeId: string
): Promise<void> {
  const all = await loadAllScannedDocuments();
  const targets = all.filter((item) => item.employeeId === employeeId);
  for (const doc of targets) {
    await deleteScannedDocument(doc.id);
  }
}

export async function deleteAllScannedDocuments(): Promise<void> {
  memoryFallbackDocs = [];
  if (!hasIndexedDb()) return;
  try {
    const db = await openDocsDatabase();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.clear();
      req.onsuccess = () => resolve();
      req.onerror = () =>
        reject(req.error ?? new Error('Failed to clear scanned docs'));
    });
  } catch {
    // ignore storage cleanup errors
  }
}

export async function loadAllMonthlyPayrollScans(): Promise<
  ScannedMonthlyPayrollFile[]
> {
  if (!hasIndexedDb()) {
    return [...memoryFallbackMonthlyScans];
  }
  try {
    const db = await openDocsDatabase();
    return await new Promise<ScannedMonthlyPayrollFile[]>((resolve, reject) => {
      const tx = db.transaction(MONTHLY_SCAN_STORE_NAME, 'readonly');
      const store = tx.objectStore(MONTHLY_SCAN_STORE_NAME);
      const req = store.getAll();
      req.onsuccess = () => {
        const items = Array.isArray(req.result)
          ? (req.result as ScannedMonthlyPayrollFile[])
          : [];
        items.sort((a, b) => b.uploadedAt.localeCompare(a.uploadedAt));
        resolve(items);
      };
      req.onerror = () =>
        reject(req.error ?? new Error('Failed to read monthly payroll scans'));
    });
  } catch {
    return [...memoryFallbackMonthlyScans];
  }
}

export async function saveMonthlyPayrollScan(
  scan: ScannedMonthlyPayrollFile
): Promise<void> {
  memoryFallbackMonthlyScans = [
    scan,
    ...memoryFallbackMonthlyScans.filter((item) => item.id !== scan.id),
  ];
  if (!hasIndexedDb()) return;
  const db = await openDocsDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(MONTHLY_SCAN_STORE_NAME, 'readwrite');
    const store = tx.objectStore(MONTHLY_SCAN_STORE_NAME);
    const req = store.put(scan);
    req.onsuccess = () => resolve();
    req.onerror = () =>
      reject(req.error ?? new Error('Failed to save monthly payroll scan'));
  });
}

export async function deleteMonthlyPayrollScan(scanId: string): Promise<void> {
  memoryFallbackMonthlyScans = memoryFallbackMonthlyScans.filter(
    (item) => item.id !== scanId
  );
  if (!hasIndexedDb()) return;
  const db = await openDocsDatabase();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(MONTHLY_SCAN_STORE_NAME, 'readwrite');
    const store = tx.objectStore(MONTHLY_SCAN_STORE_NAME);
    const req = store.delete(scanId);
    req.onsuccess = () => resolve();
    req.onerror = () =>
      reject(req.error ?? new Error('Failed to delete monthly payroll scan'));
  });
}

export function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result ?? ''));
    reader.onerror = () => reject(reader.error ?? new Error('Failed to read file'));
    reader.readAsDataURL(file);
  });
}

export function formatFileSizeFa(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '۰ کیلوبایت';
  if (bytes < 1024) return `${bytes} بایت`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(1)} کیلوبایت`;
  return `${(kb / 1024).toFixed(2)} مگابایت`;
}
