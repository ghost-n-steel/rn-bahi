import { SheetData } from './types';

export interface PersistedWorkbook {
  sheets: SheetData[];
  activeSheetId: string;
  zoom?: number;
}

const memoryStore = new Map<string, PersistedWorkbook>();
const pendingTimers = new Map<string, ReturnType<typeof setTimeout>>();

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

function writeToWebStorage(key: string, state: PersistedWorkbook): void {
  const storage = getWebStorage();
  if (storage) {
    try {
      storage.setItem(key, JSON.stringify(state));
    } catch {
      // Ignore quota exceeded / private browsing errors
    }
  }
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

  // Instant in-memory update for navigation tab switches
  memoryStore.set(key, state);

  // Debounce JSON serialization + localStorage write so UI never stutters
  const existing = pendingTimers.get(key);
  if (existing) clearTimeout(existing);

  const timer = setTimeout(() => {
    pendingTimers.delete(key);
    writeToWebStorage(key, state);
  }, 300);
  pendingTimers.set(key, timer);
}

export function flushWorkbook(key: string | null | undefined): void {
  if (!key) return;
  const existing = pendingTimers.get(key);
  if (existing) {
    clearTimeout(existing);
    pendingTimers.delete(key);
  }
  const latest = memoryStore.get(key);
  if (latest) {
    writeToWebStorage(key, latest);
  }
}
