import type { HistoryRecord, WorkbookAnalysis } from '../types/workbook';

const STORAGE_KEY = 'sheetlens_offline_history_v1';
const MAX_HISTORY = 12;

export function loadHistoryRecords(): HistoryRecord[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveHistoryRecord(wb: WorkbookAnalysis): HistoryRecord[] {
  const current = loadHistoryRecords().filter((r) => r.id !== wb.id);
  const record: HistoryRecord = {
    id: wb.id,
    name: wb.name,
    analyzedAt: wb.analyzedAt,
    sourceType: wb.sourceType,
    sheetCount: wb.sheets.length,
    formulaCount: wb.formulas.length,
    issueCount: wb.issues.length,
    snapshot: wb,
  };
  const next = [record, ...current].slice(0, MAX_HISTORY);
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
  } catch {
    // If localStorage quota exceeded for huge files, keep latest 3
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(next.slice(0, 3)));
    } catch {
      // Ignore storage quota errors gracefully
    }
  }
  return next;
}

export function deleteHistoryRecord(id: string): HistoryRecord[] {
  const next = loadHistoryRecords().filter((r) => r.id !== id);
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
  } catch {
    // ignore
  }
  return next;
}

export function clearHistoryRecords(): HistoryRecord[] {
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // ignore
  }
  return [];
}
