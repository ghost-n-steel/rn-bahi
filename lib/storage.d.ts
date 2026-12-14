import { BahiStorageAdapter, CollaboratorPresence, SheetData, ThemeMode } from './types';
export interface PersistedWorkbook {
    sheets: SheetData[];
    activeSheetId: string;
    zoom?: number;
    themeMode?: ThemeMode;
    rev?: number;
    updatedAt?: number;
    senderId?: string;
    /** Workbook-level defined names (named ranges). */
    namedRanges?: Record<string, string>;
}
export interface WorkbookSyncEvent {
    type: 'workbook' | 'presence' | 'clear';
    key: string;
    senderId: string;
    workbook?: PersistedWorkbook;
    presence?: CollaboratorPresence | null;
}
export declare function getLocalTabId(): string;
export declare function cloneWorkbook(state: PersistedWorkbook): PersistedWorkbook;
export declare function loadWorkbook(key: string | null | undefined, adapter?: BahiStorageAdapter): PersistedWorkbook | null;
export declare function loadWorkbookAsync(key: string | null | undefined, adapter?: BahiStorageAdapter): Promise<PersistedWorkbook | null>;
export declare function saveWorkbook(key: string | null | undefined, state: PersistedWorkbook, adapter?: BahiStorageAdapter, options?: {
    immediateBroadcast?: boolean;
    debounceMs?: number;
}): void;
export declare function flushWorkbook(key: string | null | undefined, adapter?: BahiStorageAdapter): void;
export declare function clearWorkbook(key: string | null | undefined, adapter?: BahiStorageAdapter): void;
export declare function broadcastTabPresence(key: string | null | undefined, presence: CollaboratorPresence | null): void;
export declare function subscribeWorkbookSync(key: string | null | undefined, listener: (event: WorkbookSyncEvent) => void): () => void;
