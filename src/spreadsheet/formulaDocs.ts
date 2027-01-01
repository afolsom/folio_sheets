export type FormulaCategory =
  | 'Dynamic Array'
  | 'Logical'
  | 'Math'
  | 'Stats'
  | 'Text'
  | 'Date'
  | 'Lookup';

export interface FormulaParam {
  name: string;
  desc: string;
  optional?: boolean;
  /** True if this parameter repeats (e.g. number1, number2, ...) */
  repeatable?: boolean;
}

export interface FormulaDoc {
  name: string;
  category: FormulaCategory;
  summary: string;
  example: string;
  params: FormulaParam[];
  /**
   * For functions with repeating trailing pairs like SUMIFS/IFS/SWITCH:
   * number of trailing params that cycle together when argIndex passes params.length - 1.
   */
  repeatGroupSize?: number;
  /** True for user-defined workbook Named Functions */
  isCustom?: boolean;
}

export const FORMULA_DOCS: FormulaDoc[] = [
  // --- Logical & Conditional ---
  {
    name: 'IF',
    category: 'Logical',
    summary: 'Returns one value if a condition is TRUE and another if FALSE. Supports arrays.',
    example: '=IF(A1>0, "Yes", "No")',
    params: [
      { name: 'condition', desc: 'Test that evaluates to TRUE or FALSE (e.g. A1>10)' },
      { name: 'value_if_true', desc: 'Value returned when the condition is TRUE' },
      { name: 'value_if_false', desc: 'Value returned when the condition is FALSE', optional: true },
    ],
  },
  {
    name: 'IFS',
    category: 'Logical',
    summary: 'Checks multiple conditions in order and returns the value for the first TRUE match.',
    example: '=IFS(A1>=90, "A", A1>=80, "B", TRUE, "C")',
    repeatGroupSize: 2,
    params: [
      { name: 'condition1', desc: 'First logical test to evaluate' },
      { name: 'value1', desc: 'Result returned if condition1 is TRUE' },
      { name: 'condition2, value2', desc: 'Additional condition/result pairs (use TRUE as final fallback)', optional: true, repeatable: true },
    ],
  },
  {
    name: 'SWITCH',
    category: 'Logical',
    summary: 'Matches an expression against a list of values and returns the corresponding result.',
    example: '=SWITCH(A1, "US", "USD", "UK", "GBP", "Other")',
    repeatGroupSize: 2,
    params: [
      { name: 'expression', desc: 'Cell or value to match against the cases below' },
      { name: 'value1', desc: 'First value to compare with expression' },
      { name: 'result1', desc: 'Result returned when expression equals value1' },
      { name: 'default_or_pairs', desc: 'More value, result pairs, or a final default value', optional: true, repeatable: true },
    ],
  },
  {
    name: 'IFERROR',
    category: 'Logical',
    summary: 'Returns a fallback value if a formula evaluates to any error.',
    example: '=IFERROR(A1/B1, 0)',
    params: [
      { name: 'value', desc: 'Formula or cell to check for errors' },
      { name: 'value_if_error', desc: 'Fallback value to return if an error occurs', optional: true },
    ],
  },
  {
    name: 'IFNA',
    category: 'Logical',
    summary: 'Returns a fallback value only when a formula produces a #N/A error.',
    example: '=IFNA(XLOOKUP(A1, B1:B9, C1:C9), "Not found")',
    params: [
      { name: 'value', desc: 'Formula or lookup to check for #N/A' },
      { name: 'value_if_na', desc: 'Fallback value returned when result is #N/A', optional: true },
    ],
  },
  {
    name: 'AND',
    category: 'Logical',
    summary: 'Returns TRUE only if all arguments evaluate to TRUE.',
    example: '=AND(A1>0, B1<100)',
    repeatGroupSize: 1,
    params: [
      { name: 'logical1', desc: 'First condition or range to test' },
      { name: 'logical2', desc: 'Additional conditions to require', optional: true, repeatable: true },
    ],
  },
  {
    name: 'OR',
    category: 'Logical',
    summary: 'Returns TRUE if at least one argument evaluates to TRUE.',
    example: '=OR(A1="Yes", B1="Yes")',
    repeatGroupSize: 1,
    params: [
      { name: 'logical1', desc: 'First condition or range to test' },
      { name: 'logical2', desc: 'Additional conditions to check', optional: true, repeatable: true },
    ],
  },
  {
    name: 'NOT',
    category: 'Logical',
    summary: 'Reverses a TRUE/FALSE value.',
    example: '=NOT(A1="Done")',
    params: [{ name: 'logical', desc: 'Condition or value to invert' }],
  },
  {
    name: 'ISBLANK',
    category: 'Logical',
    summary: 'Returns TRUE if a cell is empty.',
    example: '=ISBLANK(A1)',
    params: [{ name: 'value', desc: 'Cell or range to check' }],
  },
  {
    name: 'ISNUMBER',
    category: 'Logical',
    summary: 'Returns TRUE if a value is a number.',
    example: '=ISNUMBER(A1)',
    params: [{ name: 'value', desc: 'Cell or range to check' }],
  },

  // --- Conditional & Core Aggregates ---
  {
    name: 'SUM',
    category: 'Math',
    summary: 'Adds all numeric values in the provided cells or ranges.',
    example: '=SUM(A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'number1', desc: 'First number, cell, or range to add' },
      { name: 'number2', desc: 'Additional numbers or ranges to add', optional: true, repeatable: true },
    ],
  },
  {
    name: 'SUMIF',
    category: 'Math',
    summary: 'Sums cells that meet a single condition.',
    example: '=SUMIF(A2:A10, "Food", B2:B10)',
    params: [
      { name: 'range', desc: 'Cells to test against criteria' },
      { name: 'criteria', desc: 'Condition to match (e.g. "Food", ">20", "A*")' },
      { name: 'sum_range', desc: 'Cells to sum (defaults to range if omitted)', optional: true },
    ],
  },
  {
    name: 'SUMIFS',
    category: 'Math',
    summary: 'Sums cells that meet all provided conditions.',
    example: '=SUMIFS(C2:C10, A2:A10, "Food", B2:B10, ">20")',
    repeatGroupSize: 2,
    params: [
      { name: 'sum_range', desc: 'Range of numbers to add together' },
      { name: 'criteria_range1', desc: 'First range to test' },
      { name: 'criteria1', desc: 'Condition to match in criteria_range1' },
      { name: 'criteria_range2', desc: 'Second range to test', optional: true, repeatable: true },
      { name: 'criteria2', desc: 'Condition to match in criteria_range2', optional: true, repeatable: true },
    ],
  },
  {
    name: 'AVERAGE',
    category: 'Stats',
    summary: 'Returns the arithmetic mean of numeric values.',
    example: '=AVERAGE(A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'number1', desc: 'First number, cell, or range' },
      { name: 'number2', desc: 'Additional numbers or ranges', optional: true, repeatable: true },
    ],
  },
  {
    name: 'AVERAGEIF',
    category: 'Stats',
    summary: 'Averages cells that meet a single condition.',
    example: '=AVERAGEIF(A2:A10, "Tech", B2:B10)',
    params: [
      { name: 'range', desc: 'Cells to test against criteria' },
      { name: 'criteria', desc: 'Condition to match (e.g. "Tech", ">50")' },
      { name: 'average_range', desc: 'Cells to average (defaults to range)', optional: true },
    ],
  },
  {
    name: 'AVERAGEIFS',
    category: 'Stats',
    summary: 'Averages cells that meet all provided conditions.',
    example: '=AVERAGEIFS(C2:C10, A2:A10, "Food", B2:B10, ">20")',
    repeatGroupSize: 2,
    params: [
      { name: 'average_range', desc: 'Range of numbers to average' },
      { name: 'criteria_range1', desc: 'First range to test' },
      { name: 'criteria1', desc: 'Condition to match in criteria_range1' },
      { name: 'criteria_range2', desc: 'Second range to test', optional: true, repeatable: true },
      { name: 'criteria2', desc: 'Condition to match in criteria_range2', optional: true, repeatable: true },
    ],
  },
  {
    name: 'COUNT',
    category: 'Stats',
    summary: 'Counts how many cells contain numeric values.',
    example: '=COUNT(A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'value1', desc: 'First cell or range to inspect' },
      { name: 'value2', desc: 'Additional ranges to count', optional: true, repeatable: true },
    ],
  },
  {
    name: 'COUNTA',
    category: 'Stats',
    summary: 'Counts how many cells are not empty.',
    example: '=COUNTA(A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'value1', desc: 'First cell or range to inspect' },
      { name: 'value2', desc: 'Additional ranges to count', optional: true, repeatable: true },
    ],
  },
  {
    name: 'COUNTBLANK',
    category: 'Stats',
    summary: 'Counts empty cells in a range.',
    example: '=COUNTBLANK(A1:A10)',
    params: [{ name: 'range', desc: 'Range to count blank cells in' }],
  },
  {
    name: 'COUNTIF',
    category: 'Stats',
    summary: 'Counts cells in a range that match a condition.',
    example: '=COUNTIF(A1:A10, ">100")',
    params: [
      { name: 'range', desc: 'Cells to evaluate' },
      { name: 'criteria', desc: 'Condition to match (e.g. ">100", "Apple")' },
    ],
  },
  {
    name: 'COUNTIFS',
    category: 'Stats',
    summary: 'Counts rows that satisfy all provided criteria.',
    example: '=COUNTIFS(A2:A10, "Food", B2:B10, ">20")',
    repeatGroupSize: 2,
    params: [
      { name: 'criteria_range1', desc: 'First range to test' },
      { name: 'criteria1', desc: 'Condition to match in criteria_range1' },
      { name: 'criteria_range2', desc: 'Second range to test', optional: true, repeatable: true },
      { name: 'criteria2', desc: 'Condition to match in criteria_range2', optional: true, repeatable: true },
    ],
  },
  {
    name: 'MIN',
    category: 'Stats',
    summary: 'Returns the smallest number in a set of values.',
    example: '=MIN(A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'number1', desc: 'First number or range' },
      { name: 'number2', desc: 'Additional numbers or ranges', optional: true, repeatable: true },
    ],
  },
  {
    name: 'MINIFS',
    category: 'Stats',
    summary: 'Returns the smallest value among cells matching all criteria.',
    example: '=MINIFS(C2:C10, A2:A10, "Food")',
    repeatGroupSize: 2,
    params: [
      { name: 'min_range', desc: 'Range of numbers to check for minimum' },
      { name: 'criteria_range1', desc: 'First range to test' },
      { name: 'criteria1', desc: 'Condition to match in criteria_range1' },
      { name: 'criteria_range2', desc: 'Second range to test', optional: true, repeatable: true },
      { name: 'criteria2', desc: 'Condition to match in criteria_range2', optional: true, repeatable: true },
    ],
  },
  {
    name: 'MAX',
    category: 'Stats',
    summary: 'Returns the largest number in a set of values.',
    example: '=MAX(A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'number1', desc: 'First number or range' },
      { name: 'number2', desc: 'Additional numbers or ranges', optional: true, repeatable: true },
    ],
  },
  {
    name: 'MAXIFS',
    category: 'Stats',
    summary: 'Returns the largest value among cells matching all criteria.',
    example: '=MAXIFS(C2:C10, A2:A10, "Tech")',
    repeatGroupSize: 2,
    params: [
      { name: 'max_range', desc: 'Range of numbers to check for maximum' },
      { name: 'criteria_range1', desc: 'First range to test' },
      { name: 'criteria1', desc: 'Condition to match in criteria_range1' },
      { name: 'criteria_range2', desc: 'Second range to test', optional: true, repeatable: true },
      { name: 'criteria2', desc: 'Condition to match in criteria_range2', optional: true, repeatable: true },
    ],
  },
  {
    name: 'MEDIAN',
    category: 'Stats',
    summary: 'Returns the middle number in a sorted list of numbers.',
    example: '=MEDIAN(A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'number1', desc: 'First number or range' },
      { name: 'number2', desc: 'Additional numbers or ranges', optional: true, repeatable: true },
    ],
  },
  {
    name: 'PRODUCT',
    category: 'Math',
    summary: 'Multiplies all numeric values together.',
    example: '=PRODUCT(A1:A5)',
    repeatGroupSize: 1,
    params: [
      { name: 'number1', desc: 'First number or range' },
      { name: 'number2', desc: 'Additional numbers or ranges', optional: true, repeatable: true },
    ],
  },
  {
    name: 'SUMPRODUCT',
    category: 'Math',
    summary: 'Multiplies corresponding values in arrays and returns their sum.',
    example: '=SUMPRODUCT(A2:A10, B2:B10)',
    repeatGroupSize: 1,
    params: [
      { name: 'array1', desc: 'First array or range' },
      { name: 'array2', desc: 'Additional arrays to multiply element-wise', optional: true, repeatable: true },
    ],
  },

  // --- Dynamic Array Functions ---
  {
    name: 'FILTER',
    category: 'Dynamic Array',
    summary: 'Spills rows or columns that match a TRUE/FALSE condition.',
    example: '=FILTER(A2:C10, C2:C10>100, "No matches")',
    params: [
      { name: 'array', desc: 'Range or array to filter' },
      { name: 'include', desc: 'Boolean array matching row/column size (e.g. C2:C10>100)' },
      { name: 'if_empty', desc: 'Value returned if nothing matches', optional: true },
    ],
  },
  {
    name: 'SORT',
    category: 'Dynamic Array',
    summary: 'Spills a sorted version of a range or array.',
    example: '=SORT(A2:C10, 2, -1)',
    params: [
      { name: 'array', desc: 'Range or array to sort' },
      { name: 'sort_index', desc: '1-based column (or row) number to sort by', optional: true },
      { name: 'sort_order', desc: '1 for ascending (default), -1 for descending', optional: true },
      { name: 'by_col', desc: 'TRUE to sort columns, FALSE to sort rows (default)', optional: true },
    ],
  },
  {
    name: 'SORTBY',
    category: 'Dynamic Array',
    summary: 'Sorts an array based on values in one or more parallel ranges.',
    example: '=SORTBY(A2:B10, B2:B10, -1)',
    repeatGroupSize: 2,
    params: [
      { name: 'array', desc: 'Range or array to sort' },
      { name: 'by_array1', desc: 'Range whose values determine the sort order' },
      { name: 'sort_order1', desc: '1 for ascending, -1 for descending', optional: true },
      { name: 'by_array2, order2', desc: 'Additional tie-breaker range and order pairs', optional: true, repeatable: true },
    ],
  },
  {
    name: 'UNIQUE',
    category: 'Dynamic Array',
    summary: 'Returns distinct rows or columns from a range.',
    example: '=UNIQUE(A2:A10)',
    params: [
      { name: 'array', desc: 'Range or array to deduplicate' },
      { name: 'by_col', desc: 'TRUE to compare columns, FALSE for rows (default)', optional: true },
      { name: 'exactly_once', desc: 'TRUE to return items appearing only once', optional: true },
    ],
  },
  {
    name: 'PIVOTBY',
    category: 'Dynamic Array',
    summary: 'Groups and aggregates values into a two-dimensional pivot table.',
    example: '=PIVOTBY(A1:A20, B1:B20, C1:C20, SUM, 3)',
    params: [
      { name: 'row_fields', desc: 'One or more columns to group down the rows' },
      { name: 'col_fields', desc: 'One or more columns to pivot across columns' },
      { name: 'values', desc: 'One or more columns of values to aggregate' },
      { name: 'function', desc: 'Aggregation: SUM, AVERAGE, COUNT, COUNTA, MAX, MIN, MEDIAN, PRODUCT, STDEV.S, STDEV.P, VAR.S, VAR.P, MODE.SNGL, CONCAT, ARRAYTOTEXT, or PERCENTOF' },
      { name: 'field_headers', desc: '0 none, 1 has/hide, 2 none/generate, 3 has/show (auto if omitted)', optional: true },
      { name: 'row_total_depth', desc: '0 none, 1 grand total (default), 2 +subtotals; negative puts totals on top', optional: true },
      { name: 'row_sort_order', desc: '1-based column index to sort rows (negative = descending)', optional: true },
      { name: 'col_total_depth', desc: '0 none, 1 grand total (default), 2 +subtotals; negative puts totals on left', optional: true },
      { name: 'col_sort_order', desc: '1-based field/total index to sort columns (negative = descending)', optional: true },
      { name: 'filter_array', desc: 'Boolean array matching rows to include', optional: true },
      { name: 'relative_to', desc: 'For PERCENTOF: 0 col total (default), 1 row total, 2 grand total, 3 parent col, 4 parent row', optional: true },
    ],
  },
  {
    name: 'SEQUENCE',
    category: 'Dynamic Array',
    summary: 'Generates a grid of sequential numbers.',
    example: '=SEQUENCE(10, 1, 1, 1)',
    params: [
      { name: 'rows', desc: 'Number of rows to generate' },
      { name: 'columns', desc: 'Number of columns (default 1)', optional: true },
      { name: 'start', desc: 'Starting number (default 1)', optional: true },
      { name: 'step', desc: 'Increment between values (default 1)', optional: true },
    ],
  },
  {
    name: 'TRANSPOSE',
    category: 'Dynamic Array',
    summary: 'Swaps rows and columns of a range or array.',
    example: '=TRANSPOSE(A1:C3)',
    params: [{ name: 'array', desc: 'Range or array to flip' }],
  },
  {
    name: 'HSTACK',
    category: 'Dynamic Array',
    summary: 'Combines arrays side by side horizontally (uneven heights pad with #N/A).',
    example: '=HSTACK(A1:A5, B1:B5)',
    repeatGroupSize: 1,
    params: [
      { name: 'array1', desc: 'First array, range, or {...} literal' },
      { name: 'array2', desc: 'Additional arrays appended to the right', optional: true, repeatable: true },
    ],
  },
  {
    name: 'VSTACK',
    category: 'Dynamic Array',
    summary: 'Stacks arrays vertically top to bottom (uneven widths pad with #N/A).',
    example: '=VSTACK(A1:B3, A6:B8)',
    repeatGroupSize: 1,
    params: [
      { name: 'array1', desc: 'First array, range, or {...} literal' },
      { name: 'array2', desc: 'Additional arrays appended below', optional: true, repeatable: true },
    ],
  },
  {
    name: 'TAKE',
    category: 'Dynamic Array',
    summary: 'Extracts the first or last N rows and/or columns.',
    example: '=TAKE(A1:C10, 5)',
    params: [
      { name: 'array', desc: 'Source range or array' },
      { name: 'rows', desc: 'Positive for first N rows, negative for last N rows' },
      { name: 'columns', desc: 'Positive for first N cols, negative for last N cols', optional: true },
    ],
  },
  {
    name: 'DROP',
    category: 'Dynamic Array',
    summary: 'Removes the first or last N rows and/or columns.',
    example: '=DROP(A1:C10, 1)',
    params: [
      { name: 'array', desc: 'Source range or array' },
      { name: 'rows', desc: 'Positive drops top N rows, negative drops bottom N rows' },
      { name: 'columns', desc: 'Positive drops left N cols, negative drops right N cols', optional: true },
    ],
  },
  {
    name: 'CHOOSECOLS',
    category: 'Dynamic Array',
    summary: 'Selects specific columns from an array (supports negative indices).',
    example: '=CHOOSECOLS(A1:D10, 1, 3)',
    repeatGroupSize: 1,
    params: [
      { name: 'array', desc: 'Source range or array' },
      { name: 'col_num1', desc: '1-based column index (negative counts from end)' },
      { name: 'col_num2', desc: 'Additional column numbers to include', optional: true, repeatable: true },
    ],
  },
  {
    name: 'CHOOSEROWS',
    category: 'Dynamic Array',
    summary: 'Selects specific rows from an array (supports negative indices).',
    example: '=CHOOSEROWS(A1:C10, 1, -1)',
    repeatGroupSize: 1,
    params: [
      { name: 'array', desc: 'Source range or array' },
      { name: 'row_num1', desc: '1-based row index (negative counts from end)' },
      { name: 'row_num2', desc: 'Additional row numbers to include', optional: true, repeatable: true },
    ],
  },
  {
    name: 'TOCOL',
    category: 'Dynamic Array',
    summary: 'Flattens a 2D array into a single vertical column.',
    example: '=TOCOL(A1:C3, 1)',
    params: [
      { name: 'array', desc: 'Range or array to flatten' },
      { name: 'ignore', desc: '0 keep all, 1 skip blanks, 2 skip errors, 3 skip both', optional: true },
    ],
  },
  {
    name: 'TOROW',
    category: 'Dynamic Array',
    summary: 'Flattens a 2D array into a single horizontal row.',
    example: '=TOROW(A1:C3, 1)',
    params: [
      { name: 'array', desc: 'Range or array to flatten' },
      { name: 'ignore', desc: '0 keep all, 1 skip blanks, 2 skip errors, 3 skip both', optional: true },
    ],
  },
  {
    name: 'FLATTEN',
    category: 'Dynamic Array',
    summary: 'Stacks all values from one or more ranges or nested {...} array literals into a single column (uneven rows inside {...} pad with #N/A).',
    example: '=FLATTEN({{1, 2}, {3, 4}}, A1:B3)',
    repeatGroupSize: 1,
    params: [
      { name: 'range1', desc: 'First range or array literal to flatten' },
      { name: 'range2', desc: 'Additional ranges or array literals to append', optional: true, repeatable: true },
    ],
  },
  {
    name: 'WRAPROWS',
    category: 'Dynamic Array',
    summary: 'Wraps a 1D list into rows of fixed width.',
    example: '=WRAPROWS(A1:A10, 3, "")',
    params: [
      { name: 'vector', desc: '1D range or array to wrap' },
      { name: 'wrap_count', desc: 'Maximum number of values per row' },
      { name: 'pad_with', desc: 'Value to fill trailing empty slots (default #N/A)', optional: true },
    ],
  },
  {
    name: 'WRAPCOLS',
    category: 'Dynamic Array',
    summary: 'Wraps a 1D list into columns of fixed height.',
    example: '=WRAPCOLS(A1:A10, 3, "")',
    params: [
      { name: 'vector', desc: '1D range or array to wrap' },
      { name: 'wrap_count', desc: 'Maximum number of values per column' },
      { name: 'pad_with', desc: 'Value to fill trailing empty slots (default #N/A)', optional: true },
    ],
  },
  {
    name: 'RANDARRAY',
    category: 'Dynamic Array',
    summary: 'Generates an array filled with random numbers.',
    example: '=RANDARRAY(5, 2, 1, 100, TRUE)',
    params: [
      { name: 'rows', desc: 'Number of rows (default 1)', optional: true },
      { name: 'columns', desc: 'Number of columns (default 1)', optional: true },
      { name: 'min', desc: 'Minimum value (default 0)', optional: true },
      { name: 'max', desc: 'Maximum value (default 1)', optional: true },
      { name: 'whole_number', desc: 'TRUE for integers, FALSE for decimals', optional: true },
    ],
  },

  // --- Lookup ---
  {
    name: 'INDEX',
    category: 'Lookup',
    summary: 'Returns a single cell, full row (col=0), or full column (row=0) from an array.',
    example: '=INDEX(A1:C10, 2, 0)',
    params: [
      { name: 'array', desc: 'Source range or array' },
      { name: 'row_num', desc: '1-based row number (0 returns entire column)' },
      { name: 'col_num', desc: '1-based column number (0 returns entire row)', optional: true },
    ],
  },
  {
    name: 'XLOOKUP',
    category: 'Lookup',
    summary: 'Searches for a match and returns the corresponding cell, row, or column.',
    example: '=XLOOKUP("Key", A2:A10, B2:C10, "Missing")',
    params: [
      { name: 'lookup_value', desc: 'Value or range to search for' },
      { name: 'lookup_array', desc: 'Range to search in' },
      { name: 'return_array', desc: 'Range containing values to return (can be multi-column)' },
      { name: 'if_not_found', desc: 'Value returned if no match exists (default #N/A)', optional: true },
    ],
  },
  {
    name: 'XMATCH',
    category: 'Lookup',
    summary: 'Returns the 1-based position of an item in a row or column. Defaults to exact match and supports next smaller/larger, wildcards, reverse search, and binary search.',
    example: '=XMATCH("Apples", A2:A10)',
    params: [
      { name: 'lookup_value', desc: 'Value (or wildcard pattern when match_mode=2) to find' },
      { name: 'lookup_array', desc: 'Single row or single column range to search' },
      { name: 'match_mode', desc: '0 = exact (default), -1 = exact or next smaller, 1 = exact or next larger, 2 = wildcard (*, ?, ~)', optional: true },
      { name: 'search_mode', desc: '1 = first-to-last (default), -1 = last-to-first, 2 = binary ascending, -2 = binary descending', optional: true },
    ],
  },
  {
    name: 'HYPERLINK',
    category: 'Lookup',
    summary: 'Creates a clickable link inside a cell pointing to a safe web URL, mailto: email, or tel: phone number with optional custom display text.',
    example: '=HYPERLINK("https://example.com", "Open site")',
    params: [
      { name: 'url', desc: 'Target address (http://, https://, mailto:, or tel:)' },
      { name: 'link_label', desc: 'Display text shown in the cell (defaults to url if omitted or blank)', optional: true },
    ],
  },

  // --- Math Helpers ---
  {
    name: 'ROUND',
    category: 'Math',
    summary: 'Rounds a number to a specified number of decimal places.',
    example: '=ROUND(A1, 2)',
    params: [
      { name: 'number', desc: 'Value or range to round' },
      { name: 'num_digits', desc: 'Decimal places (default 0)', optional: true },
    ],
  },
  {
    name: 'ROUNDUP',
    category: 'Math',
    summary: 'Rounds a number away from zero.',
    example: '=ROUNDUP(A1, 1)',
    params: [
      { name: 'number', desc: 'Value or range to round up' },
      { name: 'num_digits', desc: 'Decimal places (default 0)', optional: true },
    ],
  },
  {
    name: 'ROUNDDOWN',
    category: 'Math',
    summary: 'Rounds a number toward zero.',
    example: '=ROUNDDOWN(A1, 1)',
    params: [
      { name: 'number', desc: 'Value or range to round down' },
      { name: 'num_digits', desc: 'Decimal places (default 0)', optional: true },
    ],
  },
  {
    name: 'ABS',
    category: 'Math',
    summary: 'Returns the absolute (non-negative) value.',
    example: '=ABS(A1)',
    params: [{ name: 'number', desc: 'Value or range' }],
  },
  {
    name: 'SQRT',
    category: 'Math',
    summary: 'Returns the square root of a positive number.',
    example: '=SQRT(A1)',
    params: [{ name: 'number', desc: 'Non-negative value or range' }],
  },
  {
    name: 'POWER',
    category: 'Math',
    summary: 'Raises a number to a power.',
    example: '=POWER(A1, 3)',
    params: [
      { name: 'number', desc: 'Base value' },
      { name: 'power', desc: 'Exponent to raise to' },
    ],
  },
  {
    name: 'MOD',
    category: 'Math',
    summary: 'Returns the remainder after division.',
    example: '=MOD(A1, 2)',
    params: [
      { name: 'number', desc: 'Dividend' },
      { name: 'divisor', desc: 'Number to divide by' },
    ],
  },
  {
    name: 'INT',
    category: 'Math',
    summary: 'Rounds a number down to the nearest integer.',
    example: '=INT(A1)',
    params: [{ name: 'number', desc: 'Value or range' }],
  },
  {
    name: 'FLOOR',
    category: 'Math',
    summary: 'Rounds a number down to the nearest multiple.',
    example: '=FLOOR(A1, 5)',
    params: [
      { name: 'number', desc: 'Value to round down' },
      { name: 'significance', desc: 'Multiple to round to (default 1)', optional: true },
    ],
  },
  {
    name: 'CEILING',
    category: 'Math',
    summary: 'Rounds a number up to the nearest multiple.',
    example: '=CEILING(A1, 5)',
    params: [
      { name: 'number', desc: 'Value to round up' },
      { name: 'significance', desc: 'Multiple to round to (default 1)', optional: true },
    ],
  },

  // --- Text ---
  {
    name: 'CONCAT',
    category: 'Text',
    summary: 'Joins multiple text strings or ranges together.',
    example: '=CONCAT(A1, " ", B1)',
    repeatGroupSize: 1,
    params: [
      { name: 'text1', desc: 'First text value or range' },
      { name: 'text2', desc: 'Additional text values to join', optional: true, repeatable: true },
    ],
  },
  {
    name: 'TEXTJOIN',
    category: 'Text',
    summary: 'Joins text from multiple values or ranges using a delimiter, optionally skipping empty cells.',
    example: '=TEXTJOIN(", ", TRUE, A1:A10)',
    repeatGroupSize: 1,
    params: [
      { name: 'delimiter', desc: 'Text separator placed between values (e.g. ", " or " - ")' },
      { name: 'ignore_empty', desc: 'TRUE to skip blank cells, FALSE to include them' },
      { name: 'text1', desc: 'First text value or range to join' },
      { name: 'text2', desc: 'Additional text values or ranges', optional: true, repeatable: true },
    ],
  },
  {
    name: 'UPPER',
    category: 'Text',
    summary: 'Converts text to uppercase.',
    example: '=UPPER(A1)',
    params: [{ name: 'text', desc: 'Text or range to uppercase' }],
  },
  {
    name: 'LOWER',
    category: 'Text',
    summary: 'Converts text to lowercase.',
    example: '=LOWER(A1)',
    params: [{ name: 'text', desc: 'Text or range to lowercase' }],
  },
  {
    name: 'PROPER',
    category: 'Text',
    summary: 'Capitalizes the first letter of each word.',
    example: '=PROPER(A1)',
    params: [{ name: 'text', desc: 'Text or range to capitalize' }],
  },
  {
    name: 'TRIM',
    category: 'Text',
    summary: 'Removes extra leading, trailing, and repeated spaces.',
    example: '=TRIM(A1)',
    params: [{ name: 'text', desc: 'Text or range to clean' }],
  },
  {
    name: 'LEN',
    category: 'Text',
    summary: 'Returns the number of characters in text.',
    example: '=LEN(A1)',
    params: [{ name: 'text', desc: 'Text or range to measure' }],
  },
  {
    name: 'LEFT',
    category: 'Text',
    summary: 'Extracts characters from the start of text.',
    example: '=LEFT(A1, 4)',
    params: [
      { name: 'text', desc: 'Source text or range' },
      { name: 'num_chars', desc: 'Number of characters (default 1)', optional: true },
    ],
  },
  {
    name: 'RIGHT',
    category: 'Text',
    summary: 'Extracts characters from the end of text.',
    example: '=RIGHT(A1, 4)',
    params: [
      { name: 'text', desc: 'Source text or range' },
      { name: 'num_chars', desc: 'Number of characters (default 1)', optional: true },
    ],
  },
  {
    name: 'MID',
    category: 'Text',
    summary: 'Extracts characters from the middle of text.',
    example: '=MID(A1, 2, 5)',
    params: [
      { name: 'text', desc: 'Source text or range' },
      { name: 'start_num', desc: '1-based starting character position' },
      { name: 'num_chars', desc: 'Number of characters to extract' },
    ],
  },
  {
    name: 'TEXT',
    category: 'Text',
    summary: 'Formats a number or date as text using a pattern like "mmm d, yyyy", "$#,##0.00", or "0.0%".',
    example: '=TEXT(A1, "mmm d, yyyy")',
    params: [
      { name: 'value', desc: 'Number, date, cell, or range to format' },
      { name: 'format_text', desc: 'Format pattern (e.g. "yyyy-mm-dd", "h:mm AM/PM", "$#,##0.00", "0.0%", "00000")' },
    ],
  },
  {
    name: 'SEARCH',
    category: 'Text',
    summary: 'Returns the 1-based starting position of one text string inside another (case-insensitive, supports * and ? wildcards).',
    example: '=SEARCH("sheet", A1, 1)',
    params: [
      { name: 'find_text', desc: 'Text or wildcard pattern (*, ?, ~) to find' },
      { name: 'within_text', desc: 'Text string or range to search inside' },
      { name: 'start_num', desc: '1-based character position to begin searching (default 1)', optional: true },
    ],
  },

  // --- Date ---
  {
    name: 'TODAY',
    category: 'Date',
    summary: 'Returns the current local date (YYYY-MM-DD).',
    example: '=TODAY()',
    params: [],
  },
  {
    name: 'NOW',
    category: 'Date',
    summary: 'Returns the current local date and time.',
    example: '=NOW()',
    params: [],
  },
  {
    name: 'DATE',
    category: 'Date',
    summary: 'Creates a date (YYYY-MM-DD) from separate year, month, and day numbers.',
    example: '=DATE(2026, 12, 21)',
    params: [
      { name: 'year', desc: '4-digit year (0–1899 adds 1900)' },
      { name: 'month', desc: 'Month number (1–12, rolls over automatically)' },
      { name: 'day', desc: 'Day of month (rolls over automatically)' },
    ],
  },
  {
    name: 'YEAR',
    category: 'Date',
    summary: 'Returns the 4-digit year from a date.',
    example: '=YEAR(A1)',
    params: [{ name: 'date', desc: 'Date string, serial number, or cell reference' }],
  },
  {
    name: 'MONTH',
    category: 'Date',
    summary: 'Returns the month number (1–12) from a date.',
    example: '=MONTH(A1)',
    params: [{ name: 'date', desc: 'Date string, serial number, or cell reference' }],
  },
  {
    name: 'DAY',
    category: 'Date',
    summary: 'Returns the day of the month (1–31) from a date.',
    example: '=DAY(A1)',
    params: [{ name: 'date', desc: 'Date string, serial number, or cell reference' }],
  },
  {
    name: 'HOUR',
    category: 'Date',
    summary: 'Returns the hour (0–23) from a time or datetime.',
    example: '=HOUR(A1)',
    params: [{ name: 'time', desc: 'Time, datetime string, serial number, or cell reference' }],
  },
  {
    name: 'MINUTE',
    category: 'Date',
    summary: 'Returns the minute (0–59) from a time or datetime.',
    example: '=MINUTE(A1)',
    params: [{ name: 'time', desc: 'Time, datetime string, serial number, or cell reference' }],
  },
  {
    name: 'SECOND',
    category: 'Date',
    summary: 'Returns the second (0–59) from a time or datetime.',
    example: '=SECOND(A1)',
    params: [{ name: 'time', desc: 'Time, datetime string, serial number, or cell reference' }],
  },
  {
    name: 'TIME',
    category: 'Date',
    summary: 'Creates a time string (HH:MM:SS) from hour, minute, and second numbers.',
    example: '=TIME(14, 30, 0)',
    params: [
      { name: 'hour', desc: 'Hour number (rolls over every 24 hours)' },
      { name: 'minute', desc: 'Minute number' },
      { name: 'second', desc: 'Second number' },
    ],
  },
  {
    name: 'WEEKDAY',
    category: 'Date',
    summary: 'Returns a number representing the day of the week.',
    example: '=WEEKDAY(A1, 2)',
    params: [
      { name: 'date', desc: 'Date string, serial number, or cell reference' },
      { name: 'return_type', desc: '1: Sun=1..Sat=7 (default), 2: Mon=1..Sun=7, 3: Mon=0..Sun=6', optional: true },
    ],
  },
  {
    name: 'WEEKNUM',
    category: 'Date',
    summary: 'Returns the week number of the year for a date.',
    example: '=WEEKNUM(A1, 1)',
    params: [
      { name: 'date', desc: 'Date string, serial number, or cell reference' },
      { name: 'return_type', desc: '1: Sun-start (default), 2: Mon-start, 21: ISO week', optional: true },
    ],
  },
  {
    name: 'ISOWEEKNUM',
    category: 'Date',
    summary: 'Returns the ISO 8601 week number (1–53) of the year.',
    example: '=ISOWEEKNUM(A1)',
    params: [{ name: 'date', desc: 'Date string, serial number, or cell reference' }],
  },
  {
    name: 'DAYS',
    category: 'Date',
    summary: 'Returns the number of days between two dates (end minus start).',
    example: '=DAYS(B1, A1)',
    params: [
      { name: 'end_date', desc: 'Later date' },
      { name: 'start_date', desc: 'Earlier date' },
    ],
  },
  {
    name: 'DAYS360',
    category: 'Date',
    summary: 'Returns the days between two dates using a 360-day year (12 months of 30 days).',
    example: '=DAYS360(A1, B1)',
    params: [
      { name: 'start_date', desc: 'Start date' },
      { name: 'end_date', desc: 'End date' },
      { name: 'method', desc: 'FALSE for US/NASD (default), TRUE for European', optional: true },
    ],
  },
  {
    name: 'DATEDIF',
    category: 'Date',
    summary: 'Calculates complete years, months, or days between two dates.',
    example: '=DATEDIF(A1, B1, "Y")',
    params: [
      { name: 'start_date', desc: 'Start date (must be on or before end_date)' },
      { name: 'end_date', desc: 'End date' },
      { name: 'unit', desc: '"Y", "M", "D", "YM", "YD", or "MD"' },
    ],
  },
  {
    name: 'EDATE',
    category: 'Date',
    summary: 'Shifts a date forward or backward by a number of months.',
    example: '=EDATE(A1, 3)',
    params: [
      { name: 'start_date', desc: 'Starting date' },
      { name: 'months', desc: 'Months to add (negative to subtract)' },
    ],
  },
  {
    name: 'EOMONTH',
    category: 'Date',
    summary: 'Returns the last day of the month shifted by a number of months.',
    example: '=EOMONTH(A1, 0)',
    params: [
      { name: 'start_date', desc: 'Starting date' },
      { name: 'months', desc: 'Months before or after start_date (0 for current month)' },
    ],
  },
  {
    name: 'WORKDAY',
    category: 'Date',
    summary: 'Returns a date a given number of business days (Mon–Fri) away.',
    example: '=WORKDAY(A1, 10)',
    params: [
      { name: 'start_date', desc: 'Starting date' },
      { name: 'days', desc: 'Business days to add (negative to go backward)' },
      { name: 'holidays', desc: 'Optional range or date(s) to exclude', optional: true },
    ],
  },
  {
    name: 'NETWORKDAYS',
    category: 'Date',
    summary: 'Counts inclusive business days (Mon–Fri) between two dates.',
    example: '=NETWORKDAYS(A1, B1)',
    params: [
      { name: 'start_date', desc: 'Start date' },
      { name: 'end_date', desc: 'End date' },
      { name: 'holidays', desc: 'Optional range or date(s) to exclude', optional: true },
    ],
  },
  {
    name: 'YEARFRAC',
    category: 'Date',
    summary: 'Calculates the fraction of a year between two dates.',
    example: '=YEARFRAC(A1, B1, 1)',
    params: [
      { name: 'start_date', desc: 'Start date' },
      { name: 'end_date', desc: 'End date' },
      { name: 'basis', desc: '0: US 30/360 (default), 1: actual/actual, 2: actual/360, 3: actual/365, 4: Euro 30/360', optional: true },
    ],
  },
  {
    name: 'DATEVALUE',
    category: 'Date',
    summary: 'Converts a date text string into a standard spreadsheet serial number.',
    example: '=DATEVALUE("2026-12-21")',
    params: [{ name: 'date_text', desc: 'Date formatted as text (e.g. "2026-12-21" or "12/21/2026")' }],
  },
  {
    name: 'TIMEVALUE',
    category: 'Date',
    summary: 'Converts a time text string into a decimal fraction of a day (0 to 1).',
    example: '=TIMEVALUE("14:30")',
    params: [{ name: 'time_text', desc: 'Time formatted as text (e.g. "14:30" or "2:30 PM")' }],
  },
  // --- Lambda, Variables & Higher-Order Array Helpers ---
  {
    name: 'LET',
    category: 'Logical',
    summary: 'Assigns names to calculation results so you can reuse variables inside a formula.',
    example: '=LET(x, A1*2, y, x+10, y/2)',
    params: [
      { name: 'name1', desc: 'Variable name (starts with a letter or underscore)' },
      { name: 'value1', desc: 'Expression assigned to name1' },
      { name: 'calculation', desc: 'Final formula expression using the assigned names' },
    ],
    repeatGroupSize: 2,
  },
  {
    name: 'LAMBDA',
    category: 'Logical',
    summary: 'Creates a reusable custom function with parameters for immediate use or helpers like MAP/BYROW.',
    example: '=LAMBDA(x, y, x*y)(4, 5)',
    params: [
      { name: 'parameter', desc: 'Input argument name (repeat for multiple inputs)', repeatable: true },
      { name: 'calculation', desc: 'Formula expression returned when the lambda is called' },
    ],
  },
  {
    name: 'ISOMITTED',
    category: 'Logical',
    summary: 'Returns TRUE if an optional argument was left blank when calling a LAMBDA or named function.',
    example: '=IF(ISOMITTED(rate), 0.1, rate)',
    params: [{ name: 'argument', desc: 'Parameter name to check inside a LAMBDA or named function' }],
  },
  {
    name: 'MAP',
    category: 'Dynamic Array',
    summary: 'Applies a LAMBDA or function to each element across one or more arrays and returns the results.',
    example: '=MAP(A1:A5, LAMBDA(x, x*2))',
    params: [
      { name: 'array1', desc: 'Input range or array (add more arrays as needed)', repeatable: true },
      { name: 'lambda_or_fn', desc: 'LAMBDA or function name taking one argument per array' },
    ],
  },
  {
    name: 'REDUCE',
    category: 'Dynamic Array',
    summary: 'Folds an array down to a single value by repeatedly applying a LAMBDA accumulator.',
    example: '=REDUCE(0, A1:A5, LAMBDA(acc, v, acc + v))',
    params: [
      { name: 'initial_value', desc: 'Optional starting value for the accumulator', optional: true },
      { name: 'array', desc: 'Range or array to iterate through' },
      { name: 'lambda_or_fn', desc: 'LAMBDA(accumulator, value, next_accumulator)' },
    ],
  },
  {
    name: 'SCAN',
    category: 'Dynamic Array',
    summary: 'Returns an array of intermediate accumulator values while folding across an array.',
    example: '=SCAN(0, A1:A5, LAMBDA(acc, v, acc + v))',
    params: [
      { name: 'initial_value', desc: 'Optional starting value for the accumulator', optional: true },
      { name: 'array', desc: 'Range or array to scan through' },
      { name: 'lambda_or_fn', desc: 'LAMBDA(accumulator, value, next_accumulator)' },
    ],
  },
  {
    name: 'BYROW',
    category: 'Dynamic Array',
    summary: 'Applies a LAMBDA or function to each row of an array and returns one result per row.',
    example: '=BYROW(A1:C5, LAMBDA(r, SUM(r)))',
    params: [
      { name: 'array', desc: 'Input 2D range or array' },
      { name: 'lambda_or_fn', desc: 'LAMBDA(row, result) or bare function name like SUM' },
    ],
  },
  {
    name: 'BYCOL',
    category: 'Dynamic Array',
    summary: 'Applies a LAMBDA or function to each column of an array and returns one result per column.',
    example: '=BYCOL(A1:C5, AVERAGE)',
    params: [
      { name: 'array', desc: 'Input 2D range or array' },
      { name: 'lambda_or_fn', desc: 'LAMBDA(col, result) or bare function name like AVERAGE' },
    ],
  },
  {
    name: 'MAKEARRAY',
    category: 'Dynamic Array',
    summary: 'Builds a rows × cols array by calling a LAMBDA(row, col) for each position.',
    example: '=MAKEARRAY(3, 3, LAMBDA(r, c, r * c))',
    params: [
      { name: 'rows', desc: 'Number of rows to create' },
      { name: 'cols', desc: 'Number of columns to create' },
      { name: 'lambda_or_fn', desc: 'LAMBDA(row, col, value) using 1-based row and col indices' },
    ],
  },
];

const DOC_MAP = new Map<string, FormulaDoc>();
for (const d of FORMULA_DOCS) {
  DOC_MAP.set(d.name, d);
}
// Helpful aliases
DOC_MAP.set('AVG', DOC_MAP.get('AVERAGE')!);
DOC_MAP.set('CEIL', DOC_MAP.get('CEILING')!);
DOC_MAP.set('CONCATENATE', DOC_MAP.get('CONCAT')!);

export function getFormulaDoc(name: string): FormulaDoc | undefined {
  return DOC_MAP.get(name.toUpperCase());
}

export interface FormulaAutocompleteTableItem {
  kind: 'table';
  tableName: string;
  sheetName: string;
  fieldCount: number;
  dataRowCount: number;
  insertText: string;
}

export interface FormulaAutocompleteFieldItem {
  kind: 'field';
  tableName: string;
  label: string;
  desc: string;
  insertText: string;
  isSpecifier?: boolean;
}

export interface FormulaAutocompleteNamedRangeItem {
  kind: 'named-range';
  name: string;
  sheetName: string;
  rangeLabel: string;
  comment?: string;
  insertText: string;
}

export interface FormulaAutocompleteNamedFunctionItem {
  kind: 'named-function';
  name: string;
  signature: string;
  description?: string;
  body: string;
  insertText: string;
}

export type FormulaAutocompleteItem =
  | { kind: 'function'; fn: FormulaDoc }
  | FormulaAutocompleteTableItem
  | FormulaAutocompleteFieldItem
  | FormulaAutocompleteNamedRangeItem
  | FormulaAutocompleteNamedFunctionItem;

export interface FormulaAutocompleteState {
  prefix: string;
  replaceStart: number;
  replaceEnd: number;
  matches: FormulaDoc[];
  items: FormulaAutocompleteItem[];
  mode: 'default' | 'table-field';
  tableContextName?: string;
}

export interface FormulaSignatureState {
  fn: FormulaDoc;
  argIndex: number; // 0-based argument slot currently being typed
  activeParamIndex: number; // clamped / wrapped index into fn.params
  openParenPos: number;
}

export interface FormulaHelperAnalysis {
  autocomplete: FormulaAutocompleteState | null;
  signature: FormulaSignatureState | null;
}

export interface TableHintInfo {
  name: string;
  sheetName: string;
  dataRowCount: number;
  fields: string[];
  hasTotalsRow?: boolean;
}

export interface NamedRangeHintInfo {
  name: string;
  sheetName: string;
  rangeLabel: string;
  comment?: string;
}

export interface NamedFunctionHintInfo {
  name: string;
  params: Array<{ name: string; description?: string; optional?: boolean }>;
  body: string;
  description?: string;
}

function isInsideStringLiteral(text: string, limit: number): boolean {
  let inStr = false;
  for (let i = 0; i < limit; i++) {
    if (text[i] === '"') {
      if (inStr && text[i + 1] === '"') {
        i++;
      } else {
        inStr = !inStr;
      }
    }
  }
  return inStr;
}

export function resolveActiveParamIndex(fn: FormulaDoc, argIndex: number): number {
  if (fn.params.length === 0) return -1;
  if (argIndex < fn.params.length) return argIndex;
  const g = fn.repeatGroupSize;
  if (!g || g <= 0) return fn.params.length - 1;
  const groupStart = Math.max(0, fn.params.length - g);
  return groupStart + ((argIndex - groupStart) % g);
}

function escapeFieldForInsert(field: string): string {
  return field.replace(/([\[\]#'@])/g, "'$1");
}

function detectTableFieldContext(
  formula: string,
  pos: number,
  tables: TableHintInfo[],
  activeTable?: TableHintInfo | null,
): FormulaAutocompleteState | null {
  if (tables.length === 0 && !activeTable) return null;

  // Walk left from caret tracking bracket depth to find outermost unclosed '['
  let depth = 0;
  let openOuter = -1;
  for (let i = pos - 1; i >= 1; i--) {
    const ch = formula[i];
    if (formula[i - 1] === "'" && "[]#'@".includes(ch)) {
      i--;
      continue;
    }
    if (ch === ']') {
      depth++;
    } else if (ch === '[') {
      if (depth === 0) {
        openOuter = i;
        break;
      }
      depth--;
    } else if (ch === '"') {
      // Bail if we crossed a string quote
      return null;
    }
  }
  if (openOuter < 0) return null;

  // Check if there is another enclosing '[' immediately before (e.g. `Sales[[#Headers],[Am`)
  let outermostOpen = openOuter;
  while (outermostOpen > 1) {
    let d = 0;
    let foundPrev = -1;
    for (let i = outermostOpen - 1; i >= 1; i--) {
      const ch = formula[i];
      if (formula[i - 1] === "'" && "[]#'@".includes(ch)) {
        i--;
        continue;
      }
      if (ch === ']') d++;
      else if (ch === '[') {
        if (d === 0) {
          foundPrev = i;
          break;
        }
        d--;
      } else if (ch === '(' || ch === ',' || ch === ';') {
        break;
      }
    }
    if (foundPrev < 0) break;
    outermostOpen = foundPrev;
  }

  // Extract identifier right before outermostOpen
  let nameEnd = outermostOpen;
  let nameStart = nameEnd;
  while (nameStart > 1 && /[A-Za-z0-9_.]/.test(formula[nameStart - 1])) {
    nameStart--;
  }
  const tableIdent = formula.slice(nameStart, nameEnd);
  if (!tableIdent) {
    // Standalone implicit row reference inside a table formula: [, [@, or [@[field...
    if (!activeTable) return null;
    const beforeOuter = outermostOpen > 0 ? formula[outermostOpen - 1] : '';
    const validOuterBoundary =
      beforeOuter === '=' ||
      beforeOuter === '(' ||
      beforeOuter === ',' ||
      beforeOuter === ';' ||
      beforeOuter === '{' ||
      /[\s+\-*/^&<>]/.test(beforeOuter);
    if (!validOuterBoundary) return null;

    const typedInner = formula.slice(outermostOpen + 1, pos);
    const cleanedPrefix = typedInner
      .replace(/^@/, '')
      .replace(/^\[/, '')
      .trim()
      .toLowerCase();

    // Avoid corrupting multi-column ranges like [@[Qty]:[Price]]
    if (typedInner.includes(':')) return null;

    // Find end of any partial bracket/token so replacing from outermostOpen leaves balanced brackets
    let segEnd = pos;
    while (segEnd < formula.length && !'[],:)'.includes(formula[segEnd])) {
      segEnd++;
    }
    if (formula[segEnd] === ':') return null;
    while (segEnd < formula.length && formula[segEnd] === ']') {
      segEnd++;
    }
    if (formula[segEnd] === ':') return null;

    const rowItems: FormulaAutocompleteFieldItem[] = activeTable.fields
      .filter((f) => !cleanedPrefix || f.toLowerCase().includes(cleanedPrefix))
      .sort((a, b) => {
        const aStarts = a.toLowerCase().startsWith(cleanedPrefix) ? 0 : 1;
        const bStarts = b.toLowerCase().startsWith(cleanedPrefix) ? 0 : 1;
        return aStarts - bStarts || a.localeCompare(b);
      })
      .map((fieldName) => {
        const formatted = `[@[${escapeFieldForInsert(fieldName)}]]`;
        return {
          kind: 'field',
          tableName: activeTable.name,
          label: formatted,
          desc: `Current row · ${activeTable.name}`,
          insertText: formatted,
        };
      });

    if (rowItems.length === 0) return null;
    return {
      prefix: typedInner,
      replaceStart: outermostOpen,
      replaceEnd: segEnd,
      matches: [],
      items: rowItems,
      mode: 'table-field',
      tableContextName: activeTable.name,
    };
  }

  const table = tables.find((t) => t.name.toLowerCase() === tableIdent.toLowerCase());
  if (!table) return null;

  // Count how many unclosed '[' brackets exist between outermostOpen and pos
  let unclosedBrackets = 0;
  for (let i = outermostOpen; i < pos; i++) {
    const ch = formula[i];
    if (ch === "'" && i + 1 < pos && "[]#'@".includes(formula[i + 1])) {
      i++;
      continue;
    }
    if (ch === '[') unclosedBrackets++;
    else if (ch === ']') unclosedBrackets = Math.max(0, unclosedBrackets - 1);
  }

  // Segment typed inside the current bracket slot (after last `[`, `,`, `:`, or `@`)
  let segStart = pos;
  while (segStart > outermostOpen + 1) {
    const prev = formula[segStart - 1];
    if (prev === '[' || prev === ',' || prev === ':' || prev === '@') break;
    segStart--;
  }
  const isAfterAt = segStart > outermostOpen && formula[segStart - 1] === '@';
  const isNestedBracket = unclosedBrackets >= 2;
  const rawPrefix = formula.slice(segStart, pos);
  const prefixLower = rawPrefix.toLowerCase();

  // Compute end of partial token to replace (stop at `]`, `,`, `:`, `)`)
  let segEnd = pos;
  while (segEnd < formula.length && !'[],:)'.includes(formula[segEnd])) {
    segEnd++;
  }

  const alreadyHasClosing = formula[segEnd] === ']';
  const closingSuffix = alreadyHasClosing
    ? ''
    : isNestedBracket
      ? ']]'
      : ']';

  const fieldItems: FormulaAutocompleteFieldItem[] = table.fields
    .filter((f) => !prefixLower || f.toLowerCase().includes(prefixLower))
    .sort((a, b) => {
      const aStarts = a.toLowerCase().startsWith(prefixLower) ? 0 : 1;
      const bStarts = b.toLowerCase().startsWith(prefixLower) ? 0 : 1;
      return aStarts - bStarts || a.localeCompare(b);
    })
    .map((fieldName) => ({
      kind: 'field',
      tableName: table.name,
      label: fieldName,
      desc: isAfterAt ? `Current row · ${table.name}` : `Column in ${table.name}`,
      insertText: `${escapeFieldForInsert(fieldName)}${closingSuffix}`,
    }));

  const specifierItems: FormulaAutocompleteFieldItem[] = [];
  if (!isAfterAt && (!prefixLower || prefixLower.startsWith('#') || prefixLower.startsWith('@'))) {
    const specs: Array<{ label: string; desc: string; insert: string }> = [
      { label: '@', desc: 'Current row value (same row as formula)', insert: '@' },
      { label: '#All', desc: 'Entire table (headers, data, and totals)', insert: `#All${closingSuffix}` },
      { label: '#Data', desc: 'Data rows only (no headers or totals)', insert: `#Data${closingSuffix}` },
      { label: '#Headers', desc: 'Header row only', insert: `#Headers${closingSuffix}` },
    ];
    if (table.hasTotalsRow) {
      specs.push({
        label: '#Totals',
        desc: 'Totals row only',
        insert: `#Totals${closingSuffix}`,
      });
    }
    specs.push({
      label: '#This Row',
      desc: 'Entire current row within table',
      insert: `#This Row${closingSuffix}`,
    });
    for (const s of specs) {
      if (!prefixLower || s.label.toLowerCase().startsWith(prefixLower)) {
        specifierItems.push({
          kind: 'field',
          tableName: table.name,
          label: s.label,
          desc: s.desc,
          insertText: s.insert,
          isSpecifier: true,
        });
      }
    }
  }

  const items = [...fieldItems, ...specifierItems];
  if (items.length === 0) return null;

  return {
    prefix: rawPrefix,
    replaceStart: segStart,
    replaceEnd: segEnd,
    matches: [],
    items,
    mode: 'table-field',
    tableContextName: table.name,
  };
}

/**
 * Inspects the active formula string and caret position to decide whether to show
 * autocomplete suggestions (functions, workbook tables, and table field names),
 * active function parameter guidance, or both.
 */
export function analyzeFormulaAtCaret(
  formula: string,
  caret: number,
  tables: TableHintInfo[] = [],
  activeTable?: TableHintInfo | null,
  namedRanges: NamedRangeHintInfo[] = [],
  namedFunctions: NamedFunctionHintInfo[] = [],
): FormulaHelperAnalysis {
  if (!formula.startsWith('=')) {
    return { autocomplete: null, signature: null };
  }

  const pos = Math.max(1, Math.min(caret, formula.length));
  if (isInsideStringLiteral(formula, pos)) {
    return { autocomplete: null, signature: null };
  }

  // 1) Find enclosing function call and active argument index by scanning left-to-right up to caret
  const stack: Array<{ name: string | null; openParenPos: number; commaCount: number; braceDepth: number; bracketDepth: number }> = [];
  let inStr = false;
  for (let i = 1; i < pos; i++) {
    const ch = formula[i];
    if (ch === '"') {
      if (inStr && formula[i + 1] === '"') {
        i++;
      } else {
        inStr = !inStr;
      }
      continue;
    }
    if (inStr) continue;

    if (ch === "'" && i + 1 < pos && "[]#'@".includes(formula[i + 1])) {
      i++;
      continue;
    }

    if (ch === '[') {
      if (stack.length > 0) stack[stack.length - 1].bracketDepth++;
      continue;
    }
    if (ch === ']') {
      if (stack.length > 0 && stack[stack.length - 1].bracketDepth > 0) {
        stack[stack.length - 1].bracketDepth--;
      }
      continue;
    }
    if (stack.length > 0 && stack[stack.length - 1].bracketDepth > 0) {
      continue;
    }

    if (ch === '{') {
      if (stack.length > 0) stack[stack.length - 1].braceDepth++;
      continue;
    }
    if (ch === '}') {
      if (stack.length > 0 && stack[stack.length - 1].braceDepth > 0) {
        stack[stack.length - 1].braceDepth--;
      }
      continue;
    }
    if (ch === '(') {
      // Look immediately left for an identifier
      let j = i - 1;
      while (j >= 1 && /\s/.test(formula[j])) j--;
      const end = j + 1;
      while (j >= 1 && /[A-Za-z0-9_.]/.test(formula[j])) j--;
      const ident = formula.slice(j + 1, end).toUpperCase();
      stack.push({
        name: ident || null,
        openParenPos: i,
        commaCount: 0,
        braceDepth: 0,
        bracketDepth: 0,
      });
    } else if (ch === ')') {
      stack.pop();
    } else if (ch === ',' && stack.length > 0 && stack[stack.length - 1].braceDepth === 0) {
      stack[stack.length - 1].commaCount++;
    }
  }

  let signature: FormulaSignatureState | null = null;
  for (let s = stack.length - 1; s >= 0; s--) {
    const entry = stack[s];
    if (entry.name) {
      let fn = getFormulaDoc(entry.name);
      if (!fn && namedFunctions.length > 0) {
        const nf = namedFunctions.find((item) => item.name.toUpperCase() === entry.name);
        if (nf) {
          fn = {
            name: nf.name,
            category: 'Logical',
            summary: nf.description || `Custom function: =${nf.body}`,
            example: `=${nf.name}(${nf.params.map((p) => p.name).join(', ')})`,
            params: nf.params.map((p) => ({
              name: p.name,
              desc: p.description || (p.optional ? 'Optional argument' : 'Argument'),
              optional: p.optional,
            })),
            isCustom: true,
          };
        }
      }
      if (fn) {
        signature = {
          fn,
          argIndex: entry.commaCount,
          activeParamIndex: resolveActiveParamIndex(fn, entry.commaCount),
          openParenPos: entry.openParenPos,
        };
        break;
      }
    }
  }

  // 2) Prioritize Table Field autocomplete when inside `TableName[...` or standalone `[@[...`
  const fieldAutocomplete = detectTableFieldContext(formula, pos, tables, activeTable);
  if (fieldAutocomplete) {
    return { autocomplete: fieldAutocomplete, signature };
  }

  // 3) Detect function-name or table-name prefix at caret for autocomplete
  let start = pos;
  while (start > 1 && /[A-Za-z0-9_.]/.test(formula[start - 1])) {
    start--;
  }
  const before = start > 0 ? formula[start - 1] : '';
  const prefixRaw = formula.slice(start, pos);
  const prefix = prefixRaw.toUpperCase();

  let end = pos;
  while (end < formula.length && /[A-Za-z0-9_.]/.test(formula[end])) {
    end++;
  }
  // If already immediately followed by '(', user is editing an existing function call name
  const charAfter = formula[end] ?? '';
  const validBoundary =
    before === '=' ||
    before === '(' ||
    before === ',' ||
    before === ';' ||
    before === '{' ||
    /[\s+\-*/^&<>]/.test(before);

  let autocomplete: FormulaAutocompleteState | null = null;
  if (validBoundary && charAfter !== '(' && charAfter !== '[') {
    const toNamedRangeItem = (nr: NamedRangeHintInfo): FormulaAutocompleteNamedRangeItem => ({
      kind: 'named-range',
      name: nr.name,
      sheetName: nr.sheetName,
      rangeLabel: nr.rangeLabel,
      ...(nr.comment ? { comment: nr.comment } : {}),
      insertText: nr.name,
    });
    const toNamedFunctionItem = (
      nf: NamedFunctionHintInfo,
    ): FormulaAutocompleteNamedFunctionItem => ({
      kind: 'named-function',
      name: nf.name,
      signature: `${nf.name}(${nf.params.map((p) => (p.optional ? `[${p.name}]` : p.name)).join(', ')})`,
      ...(nf.description ? { description: nf.description } : {}),
      body: nf.body,
      insertText: `${nf.name}(`,
    });

    if (prefix.length > 0) {
      const tableStarts = tables.filter((t) => t.name.toUpperCase().startsWith(prefix));
      const tableContains = tables.filter(
        (t) =>
          !t.name.toUpperCase().startsWith(prefix) && t.name.toUpperCase().includes(prefix),
      );
      const tableItems: FormulaAutocompleteTableItem[] = [...tableStarts, ...tableContains]
        .slice(0, 6)
        .map((t) => ({
          kind: 'table',
          tableName: t.name,
          sheetName: t.sheetName,
          fieldCount: t.fields.length,
          dataRowCount: t.dataRowCount,
          insertText: t.name,
        }));

      const nrStarts = namedRanges.filter((n) => n.name.toUpperCase().startsWith(prefix));
      const nrContains = namedRanges.filter(
        (n) =>
          !n.name.toUpperCase().startsWith(prefix) && n.name.toUpperCase().includes(prefix),
      );
      const namedRangeItems: FormulaAutocompleteNamedRangeItem[] = [...nrStarts, ...nrContains]
        .slice(0, 6)
        .map(toNamedRangeItem);

      const nfStarts = namedFunctions.filter((n) => n.name.toUpperCase().startsWith(prefix));
      const nfContains = namedFunctions.filter(
        (n) =>
          !n.name.toUpperCase().startsWith(prefix) && n.name.toUpperCase().includes(prefix),
      );
      const namedFunctionItems: FormulaAutocompleteNamedFunctionItem[] = [
        ...nfStarts,
        ...nfContains,
      ]
        .slice(0, 6)
        .map(toNamedFunctionItem);

      const fnStarts = FORMULA_DOCS.filter((d) => d.name.startsWith(prefix));
      const fnContains = FORMULA_DOCS.filter(
        (d) => !d.name.startsWith(prefix) && d.name.includes(prefix),
      );
      const matches = [...fnStarts, ...fnContains].slice(0, 12);

      const items: FormulaAutocompleteItem[] = [
        ...namedFunctionItems,
        ...namedRangeItems,
        ...tableItems,
        ...matches.map((fn): FormulaAutocompleteItem => ({ kind: 'function', fn })),
      ];

      // Avoid distracting popup when typing a plain cell ref like A1 (no table/name matched)
      const looksLikePureCellRef = /^[A-Z]{1,3}\d+$/.test(prefix);
      if (
        items.length > 0 &&
        (!looksLikePureCellRef ||
          tableItems.length > 0 ||
          namedRangeItems.length > 0 ||
          namedFunctionItems.length > 0)
      ) {
        autocomplete = {
          prefix: prefixRaw,
          replaceStart: start,
          replaceEnd: end,
          matches,
          items,
          mode: 'default',
        };
      }
    } else if (before === '=' && !signature) {
      // Just typed "=" — show named functions, named ranges, workbook tables + popular starter formulas
      const namedFunctionItems: FormulaAutocompleteNamedFunctionItem[] = namedFunctions
        .slice(0, 5)
        .map(toNamedFunctionItem);
      const namedRangeItems: FormulaAutocompleteNamedRangeItem[] = namedRanges
        .slice(0, 5)
        .map(toNamedRangeItem);
      const tableItems: FormulaAutocompleteTableItem[] = tables.slice(0, 5).map((t) => ({
        kind: 'table',
        tableName: t.name,
        sheetName: t.sheetName,
        fieldCount: t.fields.length,
        dataRowCount: t.dataRowCount,
        insertText: t.name,
      }));
      const popularNames = [
        'SUM',
        'SUMIFS',
        'AVERAGE',
        'COUNTIFS',
        'IF',
        'IFS',
        'FILTER',
        'SORT',
        'UNIQUE',
        'XLOOKUP',
        'SEQUENCE',
        'IFERROR',
      ];
      const popular = popularNames
        .map((n) => getFormulaDoc(n))
        .filter((d): d is FormulaDoc => Boolean(d));
      const items: FormulaAutocompleteItem[] = [
        ...namedFunctionItems,
        ...namedRangeItems,
        ...tableItems,
        ...popular.map((fn): FormulaAutocompleteItem => ({ kind: 'function', fn })),
      ];
      autocomplete = {
        prefix: '',
        replaceStart: start,
        replaceEnd: end,
        matches: popular,
        items,
        mode: 'default',
      };
    } else if (
      signature &&
      (tables.length > 0 || namedRanges.length > 0) &&
      (before === '(' || before === ',')
    ) {
      // Right inside a function argument slot — surface named ranges & workbook tables
      const namedRangeItems: FormulaAutocompleteNamedRangeItem[] = namedRanges
        .slice(0, 8)
        .map(toNamedRangeItem);
      const tableItems: FormulaAutocompleteTableItem[] = tables.slice(0, 8).map((t) => ({
        kind: 'table',
        tableName: t.name,
        sheetName: t.sheetName,
        fieldCount: t.fields.length,
        dataRowCount: t.dataRowCount,
        insertText: t.name,
      }));
      autocomplete = {
        prefix: '',
        replaceStart: start,
        replaceEnd: end,
        matches: [],
        items: [...namedRangeItems, ...tableItems],
        mode: 'default',
      };
    }
  }

  return { autocomplete, signature };
}

export function formatParamSignature(param: FormulaParam): string {
  const label = param.repeatable ? `${param.name}, ...` : param.name;
  return param.optional ? `[${label}]` : label;
}
