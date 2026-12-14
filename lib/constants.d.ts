export declare const PALETTE_COLORS: string[];
export declare const ZOOM_LEVELS: readonly [75, 90, 100, 125, 150];
export declare const FORMULA_ERROR_CODES: readonly ["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#CIRCULAR!", "#ERROR!"];
export interface FormulaCatalogItem {
    name: string;
    signature: string;
    description: string;
}
export declare const FORMULA_CATALOG: FormulaCatalogItem[];
