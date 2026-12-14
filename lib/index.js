"use strict";
var __createBinding = (this && this.__createBinding) || (Object.create ? (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    var desc = Object.getOwnPropertyDescriptor(m, k);
    if (!desc || ("get" in desc ? !m.__esModule : desc.writable || desc.configurable)) {
      desc = { enumerable: true, get: function() { return m[k]; } };
    }
    Object.defineProperty(o, k2, desc);
}) : (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    o[k2] = m[k];
}));
var __setModuleDefault = (this && this.__setModuleDefault) || (Object.create ? (function(o, v) {
    Object.defineProperty(o, "default", { enumerable: true, value: v });
}) : function(o, v) {
    o["default"] = v;
});
var __importStar = (this && this.__importStar) || (function () {
    var ownKeys = function(o) {
        ownKeys = Object.getOwnPropertyNames || function (o) {
            var ar = [];
            for (var k in o) if (Object.prototype.hasOwnProperty.call(o, k)) ar[ar.length] = k;
            return ar;
        };
        return ownKeys(o);
    };
    return function (mod) {
        if (mod && mod.__esModule) return mod;
        var result = {};
        if (mod != null) for (var k = ownKeys(mod), i = 0; i < k.length; i++) if (k[i] !== "default") __createBinding(result, mod, k[i]);
        __setModuleDefault(result, mod);
        return result;
    };
})();
var __exportStar = (this && this.__exportStar) || function(m, exports) {
    for (var p in m) if (p !== "default" && !Object.prototype.hasOwnProperty.call(exports, p)) __createBinding(exports, m, p);
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.parseDelimitedText = exports.isDelimitedImportFormat = exports.getPopulatedBounds = exports.exportTSV = exports.exportCSV = exports.detectDelimiter = exports.detectAndParseSpreadsheet = exports.csvToCellGrid = exports.cellGridToRecords = exports.aoaToCellGrid = exports.sortSheetByColumn = exports.shiftFormulaReferencesInWorkbook = exports.shiftFormulaReferences = exports.shiftFormulaByOffset = exports.renameSheetInFormula = exports.remapFormulaCoordinates = exports.payloadToTSV = exports.parseTSVToGrid = exports.moveRowsInGrid = exports.moveRangeInGrid = exports.moveColsInGrid = exports.insertRowsInGrid = exports.insertColsInGrid = exports.deleteRowsInGrid = exports.deleteColsInGrid = exports.computeColumnStats = exports.computeAutofillGrid = exports.buildClipboardPayload = exports.resolveTokens = exports.parseSpreadsheetNumber = exports.parseCellRange = exports.parseCellId = exports.normalizeErrorCode = exports.MAX_EXCEL_ROWS = exports.MAX_EXCEL_COLS = exports.formatSheetPrefix = exports.formatDisplayValue = exports.extractFormulaReferences = exports.evaluateFormula = exports.computeSheetValues = exports.colLetterToIndex = exports.colIndexToLetter = exports.getFormulaCategory = exports.FORMULA_ERROR_CODES = exports.FORMULA_CATEGORY_GROUPS = exports.FORMULA_CATEGORY_BY_NAME = exports.FORMULA_CATEGORIES = exports.FORMULA_CATALOG = exports.BahiIcons = exports.BahiSpreadsheet = void 0;
exports.subscribeWorkbookSync = exports.saveWorkbook = exports.loadWorkbookAsync = exports.loadWorkbook = exports.getLocalTabId = exports.flushWorkbook = exports.cloneWorkbook = exports.clearWorkbook = exports.broadcastTabPresence = exports.tsvToCellGrid = exports.sheetToAOA = exports.serializeWorkbookXLSX = exports.serializeWorkbookPDF = exports.serializeWorkbookJSON = exports.serializeWorkbookExcelXML = exports.serializeDelimited = exports.recordsToCellGrid = exports.parseWorkbookXLSX = exports.parseWorkbookJSON = exports.parseWorkbookHTML = exports.parseWorkbookExcelXML = exports.parseSpreadsheetInput = void 0;
var BahiSpreadsheet_1 = require("./BahiSpreadsheet");
Object.defineProperty(exports, "BahiSpreadsheet", { enumerable: true, get: function () { return BahiSpreadsheet_1.BahiSpreadsheet; } });
exports.BahiIcons = __importStar(require("./icons"));
var constants_1 = require("./constants");
Object.defineProperty(exports, "FORMULA_CATALOG", { enumerable: true, get: function () { return constants_1.FORMULA_CATALOG; } });
Object.defineProperty(exports, "FORMULA_CATEGORIES", { enumerable: true, get: function () { return constants_1.FORMULA_CATEGORIES; } });
Object.defineProperty(exports, "FORMULA_CATEGORY_BY_NAME", { enumerable: true, get: function () { return constants_1.FORMULA_CATEGORY_BY_NAME; } });
Object.defineProperty(exports, "FORMULA_CATEGORY_GROUPS", { enumerable: true, get: function () { return constants_1.FORMULA_CATEGORY_GROUPS; } });
Object.defineProperty(exports, "FORMULA_ERROR_CODES", { enumerable: true, get: function () { return constants_1.FORMULA_ERROR_CODES; } });
Object.defineProperty(exports, "getFormulaCategory", { enumerable: true, get: function () { return constants_1.getFormulaCategory; } });
var formulaEngine_1 = require("./formulaEngine");
Object.defineProperty(exports, "colIndexToLetter", { enumerable: true, get: function () { return formulaEngine_1.colIndexToLetter; } });
Object.defineProperty(exports, "colLetterToIndex", { enumerable: true, get: function () { return formulaEngine_1.colLetterToIndex; } });
Object.defineProperty(exports, "computeSheetValues", { enumerable: true, get: function () { return formulaEngine_1.computeSheetValues; } });
Object.defineProperty(exports, "evaluateFormula", { enumerable: true, get: function () { return formulaEngine_1.evaluateFormula; } });
Object.defineProperty(exports, "extractFormulaReferences", { enumerable: true, get: function () { return formulaEngine_1.extractFormulaReferences; } });
Object.defineProperty(exports, "formatDisplayValue", { enumerable: true, get: function () { return formulaEngine_1.formatDisplayValue; } });
Object.defineProperty(exports, "formatSheetPrefix", { enumerable: true, get: function () { return formulaEngine_1.formatSheetPrefix; } });
Object.defineProperty(exports, "MAX_EXCEL_COLS", { enumerable: true, get: function () { return formulaEngine_1.MAX_EXCEL_COLS; } });
Object.defineProperty(exports, "MAX_EXCEL_ROWS", { enumerable: true, get: function () { return formulaEngine_1.MAX_EXCEL_ROWS; } });
Object.defineProperty(exports, "normalizeErrorCode", { enumerable: true, get: function () { return formulaEngine_1.normalizeErrorCode; } });
Object.defineProperty(exports, "parseCellId", { enumerable: true, get: function () { return formulaEngine_1.parseCellId; } });
Object.defineProperty(exports, "parseCellRange", { enumerable: true, get: function () { return formulaEngine_1.parseCellRange; } });
Object.defineProperty(exports, "parseSpreadsheetNumber", { enumerable: true, get: function () { return formulaEngine_1.parseSpreadsheetNumber; } });
Object.defineProperty(exports, "resolveTokens", { enumerable: true, get: function () { return formulaEngine_1.resolveTokens; } });
var gridOperations_1 = require("./gridOperations");
Object.defineProperty(exports, "buildClipboardPayload", { enumerable: true, get: function () { return gridOperations_1.buildClipboardPayload; } });
Object.defineProperty(exports, "computeAutofillGrid", { enumerable: true, get: function () { return gridOperations_1.computeAutofillGrid; } });
Object.defineProperty(exports, "computeColumnStats", { enumerable: true, get: function () { return gridOperations_1.computeColumnStats; } });
Object.defineProperty(exports, "deleteColsInGrid", { enumerable: true, get: function () { return gridOperations_1.deleteColsInGrid; } });
Object.defineProperty(exports, "deleteRowsInGrid", { enumerable: true, get: function () { return gridOperations_1.deleteRowsInGrid; } });
Object.defineProperty(exports, "insertColsInGrid", { enumerable: true, get: function () { return gridOperations_1.insertColsInGrid; } });
Object.defineProperty(exports, "insertRowsInGrid", { enumerable: true, get: function () { return gridOperations_1.insertRowsInGrid; } });
Object.defineProperty(exports, "moveColsInGrid", { enumerable: true, get: function () { return gridOperations_1.moveColsInGrid; } });
Object.defineProperty(exports, "moveRangeInGrid", { enumerable: true, get: function () { return gridOperations_1.moveRangeInGrid; } });
Object.defineProperty(exports, "moveRowsInGrid", { enumerable: true, get: function () { return gridOperations_1.moveRowsInGrid; } });
Object.defineProperty(exports, "parseTSVToGrid", { enumerable: true, get: function () { return gridOperations_1.parseTSVToGrid; } });
Object.defineProperty(exports, "payloadToTSV", { enumerable: true, get: function () { return gridOperations_1.payloadToTSV; } });
Object.defineProperty(exports, "remapFormulaCoordinates", { enumerable: true, get: function () { return gridOperations_1.remapFormulaCoordinates; } });
Object.defineProperty(exports, "renameSheetInFormula", { enumerable: true, get: function () { return gridOperations_1.renameSheetInFormula; } });
Object.defineProperty(exports, "shiftFormulaByOffset", { enumerable: true, get: function () { return gridOperations_1.shiftFormulaByOffset; } });
Object.defineProperty(exports, "shiftFormulaReferences", { enumerable: true, get: function () { return gridOperations_1.shiftFormulaReferences; } });
Object.defineProperty(exports, "shiftFormulaReferencesInWorkbook", { enumerable: true, get: function () { return gridOperations_1.shiftFormulaReferencesInWorkbook; } });
Object.defineProperty(exports, "sortSheetByColumn", { enumerable: true, get: function () { return gridOperations_1.sortSheetByColumn; } });
var interop_1 = require("./interop");
Object.defineProperty(exports, "aoaToCellGrid", { enumerable: true, get: function () { return interop_1.aoaToCellGrid; } });
Object.defineProperty(exports, "cellGridToRecords", { enumerable: true, get: function () { return interop_1.cellGridToRecords; } });
Object.defineProperty(exports, "csvToCellGrid", { enumerable: true, get: function () { return interop_1.csvToCellGrid; } });
Object.defineProperty(exports, "detectAndParseSpreadsheet", { enumerable: true, get: function () { return interop_1.detectAndParseSpreadsheet; } });
Object.defineProperty(exports, "detectDelimiter", { enumerable: true, get: function () { return interop_1.detectDelimiter; } });
Object.defineProperty(exports, "exportCSV", { enumerable: true, get: function () { return interop_1.exportCSV; } });
Object.defineProperty(exports, "exportTSV", { enumerable: true, get: function () { return interop_1.exportTSV; } });
Object.defineProperty(exports, "getPopulatedBounds", { enumerable: true, get: function () { return interop_1.getPopulatedBounds; } });
Object.defineProperty(exports, "isDelimitedImportFormat", { enumerable: true, get: function () { return interop_1.isDelimitedImportFormat; } });
Object.defineProperty(exports, "parseDelimitedText", { enumerable: true, get: function () { return interop_1.parseDelimitedText; } });
Object.defineProperty(exports, "parseSpreadsheetInput", { enumerable: true, get: function () { return interop_1.parseSpreadsheetInput; } });
Object.defineProperty(exports, "parseWorkbookExcelXML", { enumerable: true, get: function () { return interop_1.parseWorkbookExcelXML; } });
Object.defineProperty(exports, "parseWorkbookHTML", { enumerable: true, get: function () { return interop_1.parseWorkbookHTML; } });
Object.defineProperty(exports, "parseWorkbookJSON", { enumerable: true, get: function () { return interop_1.parseWorkbookJSON; } });
Object.defineProperty(exports, "parseWorkbookXLSX", { enumerable: true, get: function () { return interop_1.parseWorkbookXLSX; } });
Object.defineProperty(exports, "recordsToCellGrid", { enumerable: true, get: function () { return interop_1.recordsToCellGrid; } });
Object.defineProperty(exports, "serializeDelimited", { enumerable: true, get: function () { return interop_1.serializeDelimited; } });
Object.defineProperty(exports, "serializeWorkbookExcelXML", { enumerable: true, get: function () { return interop_1.serializeWorkbookExcelXML; } });
Object.defineProperty(exports, "serializeWorkbookJSON", { enumerable: true, get: function () { return interop_1.serializeWorkbookJSON; } });
Object.defineProperty(exports, "serializeWorkbookPDF", { enumerable: true, get: function () { return interop_1.serializeWorkbookPDF; } });
Object.defineProperty(exports, "serializeWorkbookXLSX", { enumerable: true, get: function () { return interop_1.serializeWorkbookXLSX; } });
Object.defineProperty(exports, "sheetToAOA", { enumerable: true, get: function () { return interop_1.sheetToAOA; } });
Object.defineProperty(exports, "tsvToCellGrid", { enumerable: true, get: function () { return interop_1.tsvToCellGrid; } });
var storage_1 = require("./storage");
Object.defineProperty(exports, "broadcastTabPresence", { enumerable: true, get: function () { return storage_1.broadcastTabPresence; } });
Object.defineProperty(exports, "clearWorkbook", { enumerable: true, get: function () { return storage_1.clearWorkbook; } });
Object.defineProperty(exports, "cloneWorkbook", { enumerable: true, get: function () { return storage_1.cloneWorkbook; } });
Object.defineProperty(exports, "flushWorkbook", { enumerable: true, get: function () { return storage_1.flushWorkbook; } });
Object.defineProperty(exports, "getLocalTabId", { enumerable: true, get: function () { return storage_1.getLocalTabId; } });
Object.defineProperty(exports, "loadWorkbook", { enumerable: true, get: function () { return storage_1.loadWorkbook; } });
Object.defineProperty(exports, "loadWorkbookAsync", { enumerable: true, get: function () { return storage_1.loadWorkbookAsync; } });
Object.defineProperty(exports, "saveWorkbook", { enumerable: true, get: function () { return storage_1.saveWorkbook; } });
Object.defineProperty(exports, "subscribeWorkbookSync", { enumerable: true, get: function () { return storage_1.subscribeWorkbookSync; } });
__exportStar(require("./types"), exports);
