export const PALETTE_COLORS = [
  '#000000', '#434343', '#666666', '#999999', '#cccccc', '#efefef', '#f3f3f3', '#ffffff',
  '#980000', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#0000ff',
  '#9900ff', '#ff00ff', '#e6b8af', '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3',
  '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc', '#dd7e6b', '#ea9999', '#f9cb9c', '#ffe599',
  '#b6d7a8', '#a2c4c9', '#a4c2f4', '#9fc5e8', '#b4a7d6', '#d5a6bd', '#cc4125', '#e06666',
];

export const ZOOM_LEVELS = [75, 90, 100, 125, 150] as const;

export interface FormulaCatalogItem {
  name: string;
  signature: string;
  description: string;
}

export const FORMULA_CATALOG: FormulaCatalogItem[] = [
  { name: 'SUM', signature: 'SUM(value1, [value2, ...])', description: 'Sum of a series of numbers and/or cells' },
  { name: 'AVERAGE', signature: 'AVERAGE(value1, [value2, ...])', description: 'Numerical average value in a dataset' },
  { name: 'COUNT', signature: 'COUNT(value1, [value2, ...])', description: 'Count of numeric values in a dataset' },
  { name: 'COUNTA', signature: 'COUNTA(value1, [value2, ...])', description: 'Count of non-empty values in a dataset' },
  { name: 'MAX', signature: 'MAX(value1, [value2, ...])', description: 'Maximum value in a numeric dataset' },
  { name: 'MIN', signature: 'MIN(value1, [value2, ...])', description: 'Minimum value in a numeric dataset' },
  { name: 'MEDIAN', signature: 'MEDIAN(value1, [value2, ...])', description: 'Median value in a numeric dataset' },
  { name: 'IF', signature: 'IF(logical_expr, value_if_true, value_if_false)', description: 'Returns one value if TRUE and another if FALSE' },
  { name: 'SUMIF', signature: 'SUMIF(range, criterion, [sum_range])', description: 'Conditional sum across a range' },
  { name: 'COUNTIF', signature: 'COUNTIF(range, criterion)', description: 'Conditional count across a range' },
  { name: 'ROUND', signature: 'ROUND(value, [places])', description: 'Rounds a number to a certain number of decimal places' },
  { name: 'CONCAT', signature: 'CONCAT(value1, value2, ...)', description: 'Concatenates strings or cell values together' },
  { name: 'TODAY', signature: 'TODAY()', description: 'Current date as YYYY-MM-DD' },
];
