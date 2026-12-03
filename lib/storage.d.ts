import { SheetData, ThemeMode } from './types';
export interface PersistedWorkbook {
    sheets: SheetData[];
    activeSheetId: string;
    zoom?: number;
    themeMode?: ThemeMode;
}
export declare function loadWorkbook(key: string | null | undefined): PersistedWorkbook | null;
export declare function saveWorkbook(key: string | null | undefined, state: PersistedWorkbook): void;
export declare function flushWorkbook(key: string | null | undefined): void;
