import { SheetData } from './types';

export interface PersistedWorkbook {
  sheets: SheetData[];
  activeSheetId: string;
  zoom?: number;
}

const memoryStore = new Map<string, PersistedWorkbook>();

function getWebStorage(): Storage | null {
  try {
    const g = globalThis as { localStorage?: Storage };
    if (g && g.localStorage) {
      return g.localStorage;
    }
  } catch {
    // Ignore restricted storage access
  }
  return null;
}

export function loadWorkbook(key: string | null | undefined): PersistedWorkbook | null {
  if (!key) return null;

  const mem = memoryStore.get(key);
  if (mem) return mem;

  const storage = getWebStorage();
  if (storage) {
    try {
      const raw = storage.getItem(key);
      if (raw) {
        const parsed = JSON.parse(raw) as PersistedWorkbook;
        if (parsed && Array.isArray(parsed.sheets) && parsed.sheets.length > 0) {
          memoryStore.set(key, parsed);
          return parsed;
        }
      }
    } catch {
      // Ignore malformed storage payload
    }
  }

  return null;
}

export function saveWorkbook(key: string | null | undefined, state: PersistedWorkbook): void {
  if (!key) return;

  memoryStore.set(key, state);

  const storage = getWebStorage();
  if (storage) {
    try {
      storage.setItem(key, JSON.stringify(state));
    } catch {
      // Ignore quota exceeded / private browsing errors
    }
  }
}
