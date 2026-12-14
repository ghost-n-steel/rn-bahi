export declare const PALETTE_COLORS: string[];
export declare const ZOOM_LEVELS: readonly [75, 90, 100, 125, 150];
export declare const FORMULA_ERROR_CODES: readonly ["#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#CIRCULAR!", "#ERROR!"];
export interface FormulaCatalogItem {
    name: string;
    signature: string;
    description: string;
}
export declare const FORMULA_CATALOG: FormulaCatalogItem[];
/**
 * Formula groups shown as filter chips in the Formulas panel.
 * Every name in FORMULA_CATALOG should appear in exactly one group;
 * unknown names fall back to 'More'.
 */
export declare const FORMULA_CATEGORY_GROUPS: Record<string, readonly string[]>;
export declare const FORMULA_CATEGORIES: string[];
export declare const FORMULA_CATEGORY_BY_NAME: Record<string, string>;
export declare function getFormulaCategory(name: string): string;
