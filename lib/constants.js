"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.FORMULA_CATEGORY_BY_NAME = exports.FORMULA_CATEGORIES = exports.FORMULA_CATEGORY_GROUPS = exports.FORMULA_CATALOG = exports.FORMULA_ERROR_CODES = exports.ZOOM_LEVELS = exports.PALETTE_COLORS = void 0;
exports.getFormulaCategory = getFormulaCategory;
exports.PALETTE_COLORS = [
    '#000000', '#434343', '#666666', '#999999', '#cccccc', '#efefef', '#f3f3f3', '#ffffff',
    '#980000', '#ff0000', '#ff9900', '#ffff00', '#00ff00', '#00ffff', '#4a86e8', '#0000ff',
    '#9900ff', '#ff00ff', '#e6b8af', '#f4cccc', '#fce5cd', '#fff2cc', '#d9ead3', '#d0e0e3',
    '#c9daf8', '#cfe2f3', '#d9d2e9', '#ead1dc', '#dd7e6b', '#ea9999', '#f9cb9c', '#ffe599',
    '#b6d7a8', '#a2c4c9', '#a4c2f4', '#9fc5e8', '#b4a7d6', '#d5a6bd', '#cc4125', '#e06666',
];
exports.ZOOM_LEVELS = [75, 90, 100, 125, 150];
exports.FORMULA_ERROR_CODES = [
    '#REF!',
    '#DIV/0!',
    '#VALUE!',
    '#NAME?',
    '#N/A',
    '#NUM!',
    '#NULL!',
    '#CIRCULAR!',
    '#ERROR!',
];
exports.FORMULA_CATALOG = [
    // Core Math & Aggregation
    { name: 'SUM', signature: 'SUM(value1, [value2, ...])', description: 'Sum of a series of numbers and/or cells' },
    { name: 'AVERAGE', signature: 'AVERAGE(value1, [value2, ...])', description: 'Numerical average value in a dataset' },
    { name: 'COUNT', signature: 'COUNT(value1, [value2, ...])', description: 'Count of numeric values in a dataset' },
    { name: 'COUNTA', signature: 'COUNTA(value1, [value2, ...])', description: 'Count of non-empty values in a dataset' },
    { name: 'COUNTBLANK', signature: 'COUNTBLANK(range)', description: 'Count of empty cells in a range' },
    { name: 'MAX', signature: 'MAX(value1, [value2, ...])', description: 'Maximum value in a numeric dataset' },
    { name: 'MIN', signature: 'MIN(value1, [value2, ...])', description: 'Minimum value in a numeric dataset' },
    { name: 'MEDIAN', signature: 'MEDIAN(value1, [value2, ...])', description: 'Median value in a numeric dataset' },
    { name: 'PRODUCT', signature: 'PRODUCT(value1, [value2, ...])', description: 'Multiplies a series of numbers together' },
    { name: 'SUMPRODUCT', signature: 'SUMPRODUCT(array1, [array2, ...])', description: 'Sum of products of corresponding array components' },
    { name: 'STDEV', signature: 'STDEV(value1, [value2, ...])', description: 'Sample standard deviation of a dataset' },
    { name: 'VAR', signature: 'VAR(value1, [value2, ...])', description: 'Sample variance of a dataset' },
    // Conditional Aggregation
    { name: 'SUMIF', signature: 'SUMIF(range, criterion, [sum_range])', description: 'Conditional sum across a range' },
    { name: 'SUMIFS', signature: 'SUMIFS(sum_range, criteria_range1, criterion1, ...)', description: 'Sum cells matching multiple criteria' },
    { name: 'COUNTIF', signature: 'COUNTIF(range, criterion)', description: 'Conditional count across a range' },
    { name: 'COUNTIFS', signature: 'COUNTIFS(criteria_range1, criterion1, ...)', description: 'Count cells matching multiple criteria' },
    { name: 'AVERAGEIF', signature: 'AVERAGEIF(range, criterion, [average_range])', description: 'Conditional average across a range' },
    { name: 'AVERAGEIFS', signature: 'AVERAGEIFS(average_range, criteria_range1, criterion1, ...)', description: 'Average cells matching multiple criteria' },
    { name: 'MINIFS', signature: 'MINIFS(min_range, criteria_range1, criterion1, ...)', description: 'Minimum value among cells matching multiple criteria' },
    { name: 'MAXIFS', signature: 'MAXIFS(max_range, criteria_range1, criterion1, ...)', description: 'Maximum value among cells matching multiple criteria' },
    // Logical & Error Handling
    { name: 'IF', signature: 'IF(logical_expr, value_if_true, [value_if_false])', description: 'Returns one value if TRUE and another if FALSE' },
    { name: 'IFS', signature: 'IFS(condition1, value1, [condition2, value2, ...])', description: 'Evaluates multiple conditions and returns first match' },
    { name: 'IFERROR', signature: 'IFERROR(value, value_if_error)', description: 'Returns fallback value when expression is an error' },
    { name: 'IFNA', signature: 'IFNA(value, value_if_na)', description: 'Returns fallback value when expression evaluates to #N/A' },
    { name: 'SWITCH', signature: 'SWITCH(expression, case1, value1, ..., [default])', description: 'Matches an expression against a list of cases' },
    { name: 'CHOOSE', signature: 'CHOOSE(index, choice1, [choice2, ...])', description: 'Returns an element from a list of choices by 1-based index' },
    { name: 'AND', signature: 'AND(logical1, [logical2, ...])', description: 'TRUE if all provided arguments are logically true' },
    { name: 'OR', signature: 'OR(logical1, [logical2, ...])', description: 'TRUE if any provided argument is logically true' },
    { name: 'NOT', signature: 'NOT(logical_expr)', description: 'Returns the opposite of a logical value' },
    { name: 'XOR', signature: 'XOR(logical1, [logical2, ...])', description: 'Logical exclusive OR across arguments' },
    // Lookup & Reference
    { name: 'VLOOKUP', signature: 'VLOOKUP(search_key, range, index, [is_sorted])', description: 'Vertical lookup down the first column of a range' },
    { name: 'HLOOKUP', signature: 'HLOOKUP(search_key, range, index, [is_sorted])', description: 'Horizontal lookup across the first row of a range' },
    { name: 'XLOOKUP', signature: 'XLOOKUP(search_key, lookup_range, result_range, [missing_value], [match_mode], [search_mode])', description: 'Flexible lookup across a row or column range' },
    { name: 'INDEX', signature: 'INDEX(reference, row, [column])', description: 'Returns the content of a cell at row and column offset' },
    { name: 'MATCH', signature: 'MATCH(search_key, range, [search_type])', description: 'Returns the 1-based relative position of an item in a range' },
    // Rounding & Numeric Math
    { name: 'ROUND', signature: 'ROUND(value, [places])', description: 'Rounds a number to a certain number of decimal places' },
    { name: 'ROUNDUP', signature: 'ROUNDUP(value, [places])', description: 'Rounds a number away from zero to specified places' },
    { name: 'ROUNDDOWN', signature: 'ROUNDDOWN(value, [places])', description: 'Rounds a number toward zero to specified places' },
    { name: 'TRUNC', signature: 'TRUNC(value, [places])', description: 'Truncates a number to significant digits toward zero' },
    { name: 'INT', signature: 'INT(value)', description: 'Rounds a number down to the nearest integer' },
    { name: 'FLOOR', signature: 'FLOOR(value, [factor])', description: 'Rounds a number down to the nearest integer multiple of factor' },
    { name: 'CEILING', signature: 'CEILING(value, [factor])', description: 'Rounds a number up to the nearest integer multiple of factor' },
    { name: 'ABS', signature: 'ABS(value)', description: 'Absolute magnitude of a number' },
    { name: 'SIGN', signature: 'SIGN(value)', description: 'Sign of a number (-1, 0, or 1)' },
    { name: 'MOD', signature: 'MOD(dividend, divisor)', description: 'Modulo remainder after division' },
    { name: 'POWER', signature: 'POWER(base, exponent)', description: 'Number raised to a power' },
    { name: 'SQRT', signature: 'SQRT(value)', description: 'Positive square root of a positive number' },
    { name: 'EXP', signature: 'EXP(exponent)', description: 'Euler number e (~2.718) raised to a power' },
    { name: 'LN', signature: 'LN(value)', description: 'Natural logarithm of a number, base e' },
    { name: 'LOG', signature: 'LOG(value, [base])', description: 'Logarithm of a number given a base (default 10)' },
    { name: 'LOG10', signature: 'LOG10(value)', description: 'Base-10 logarithm of a number' },
    { name: 'PI', signature: 'PI()', description: 'Value of Pi to 15 decimal places' },
    { name: 'RAND', signature: 'RAND()', description: 'Random number between 0 inclusive and 1 exclusive' },
    { name: 'RANDBETWEEN', signature: 'RANDBETWEEN(low, high)', description: 'Uniformly random integer between two values, inclusive' },
    // Financial
    { name: 'PMT', signature: 'PMT(rate, number_of_periods, present_value, [future_value], [end_or_beginning])', description: 'Periodic payment for an annuity investment or loan' },
    { name: 'NPV', signature: 'NPV(discount, cashflow1, [cashflow2, ...])', description: 'Net present value of an investment based on periodic cash flows' },
    // Text
    { name: 'CONCAT', signature: 'CONCAT(value1, [value2, ...])', description: 'Concatenates strings or cell values together' },
    { name: 'CONCATENATE', signature: 'CONCATENATE(string1, [string2, ...])', description: 'Appends strings to one another' },
    { name: 'TEXTJOIN', signature: 'TEXTJOIN(delimiter, ignore_empty, text1, [text2, ...])', description: 'Combines text from multiple strings/ranges with a delimiter' },
    { name: 'TEXT', signature: 'TEXT(number, format)', description: 'Converts a number into text according to a specified format' },
    { name: 'VALUE', signature: 'VALUE(text)', description: 'Converts a formatted number, currency, or percentage string to a number' },
    { name: 'LEFT', signature: 'LEFT(string, [number_of_characters])', description: 'Substring from the beginning of a specified string' },
    { name: 'RIGHT', signature: 'RIGHT(string, [number_of_characters])', description: 'Substring from the end of a specified string' },
    { name: 'MID', signature: 'MID(string, starting_at, extract_length)', description: 'Segment of a string starting at a 1-based position' },
    { name: 'LEN', signature: 'LEN(text)', description: 'Length of a string' },
    { name: 'TRIM', signature: 'TRIM(text)', description: 'Removes leading, trailing, and repeated spaces in text' },
    { name: 'UPPER', signature: 'UPPER(text)', description: 'Converts a specified string to uppercase' },
    { name: 'LOWER', signature: 'LOWER(text)', description: 'Converts a specified string to lowercase' },
    { name: 'PROPER', signature: 'PROPER(text_to_capitalize)', description: 'Capitalizes each word in a specified string' },
    { name: 'SUBSTITUTE', signature: 'SUBSTITUTE(text_to_search, search_for, replace_with, [occurrence_number])', description: 'Replaces existing text with new text in a string' },
    { name: 'REPLACE', signature: 'REPLACE(text, position, length, new_text)', description: 'Replaces part of a text string with a different text string' },
    { name: 'FIND', signature: 'FIND(search_for, text_to_search, [starting_at])', description: 'Case-sensitive 1-based position of a string within text' },
    { name: 'SEARCH', signature: 'SEARCH(search_for, text_to_search, [starting_at])', description: 'Case-insensitive wildcard search position within text' },
    { name: 'EXACT', signature: 'EXACT(string1, string2)', description: 'Tests whether two strings are case-sensitively identical' },
    { name: 'REPT', signature: 'REPT(text_to_repeat, number_of_repetitions)', description: 'Returns specified text repeated a number of times' },
    // Date & Time
    { name: 'TODAY', signature: 'TODAY()', description: 'Current local date as YYYY-MM-DD' },
    { name: 'NOW', signature: 'NOW()', description: 'Current local date and time as YYYY-MM-DD HH:MM' },
    { name: 'DATE', signature: 'DATE(year, month, day)', description: 'Converts year, month, and day into a YYYY-MM-DD date' },
    { name: 'YEAR', signature: 'YEAR(date)', description: 'Year specified by a given date' },
    { name: 'MONTH', signature: 'MONTH(date)', description: 'Month of the year (1-12) a specific date falls in' },
    { name: 'DAY', signature: 'DAY(date)', description: 'Day of the month (1-31) that a specific date falls on' },
    // Information
    { name: 'ISBLANK', signature: 'ISBLANK(value)', description: 'Checks whether the referenced cell is empty' },
    { name: 'ISNUMBER', signature: 'ISNUMBER(value)', description: 'Checks whether a value is a number' },
    { name: 'ISTEXT', signature: 'ISTEXT(value)', description: 'Checks whether a value is text' },
    { name: 'ISLOGICAL', signature: 'ISLOGICAL(value)', description: 'Checks whether a value is TRUE or FALSE' },
    { name: 'ISERROR', signature: 'ISERROR(value)', description: 'Checks whether a value is any error value' },
    { name: 'ISERR', signature: 'ISERR(value)', description: 'Checks whether a value is an error other than #N/A' },
    { name: 'ISNA', signature: 'ISNA(value)', description: 'Checks whether a value is the error #N/A' },
];
/**
 * Formula groups shown as filter chips in the Formulas panel.
 * Every name in FORMULA_CATALOG should appear in exactly one group;
 * unknown names fall back to 'More'.
 */
exports.FORMULA_CATEGORY_GROUPS = {
    'Math & Trig': [
        'SUM', 'PRODUCT', 'SUMPRODUCT', 'ABS', 'SIGN', 'MOD', 'POWER', 'SQRT', 'EXP', 'LN', 'LOG', 'LOG10',
        'PI', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'TRUNC', 'INT', 'FLOOR', 'CEILING', 'RAND', 'RANDBETWEEN',
    ],
    Statistical: [
        'AVERAGE', 'COUNT', 'COUNTA', 'COUNTBLANK', 'MAX', 'MIN', 'MEDIAN', 'STDEV', 'VAR',
    ],
    Conditional: [
        'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MINIFS', 'MAXIFS',
    ],
    Logical: [
        'IF', 'IFS', 'IFERROR', 'IFNA', 'SWITCH', 'CHOOSE', 'AND', 'OR', 'NOT', 'XOR',
    ],
    'Lookup & Reference': ['VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'INDEX', 'MATCH'],
    Text: [
        'CONCAT', 'CONCATENATE', 'TEXTJOIN', 'TEXT', 'VALUE', 'LEFT', 'RIGHT', 'MID', 'LEN', 'TRIM',
        'UPPER', 'LOWER', 'PROPER', 'SUBSTITUTE', 'REPLACE', 'FIND', 'SEARCH', 'EXACT', 'REPT',
    ],
    'Date & Time': ['TODAY', 'NOW', 'DATE', 'YEAR', 'MONTH', 'DAY'],
    Financial: ['PMT', 'NPV'],
    Information: [
        'ISBLANK', 'ISNUMBER', 'ISTEXT', 'ISLOGICAL', 'ISERROR', 'ISERR', 'ISNA',
    ],
};
exports.FORMULA_CATEGORIES = Object.keys(exports.FORMULA_CATEGORY_GROUPS);
exports.FORMULA_CATEGORY_BY_NAME = (() => {
    const map = {};
    for (const [category, names] of Object.entries(exports.FORMULA_CATEGORY_GROUPS)) {
        for (const name of names)
            map[name.toUpperCase()] = category;
    }
    return map;
})();
function getFormulaCategory(name) {
    return exports.FORMULA_CATEGORY_BY_NAME[name.toUpperCase()] ?? 'More';
}
