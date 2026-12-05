// Excel specifications and limits that apply to a single formula:
// https://support.microsoft.com/en-us/excel/excel-specifications-and-limits
export const LIMITS = Object.freeze({
  /** Characters in a formula, counting the leading "=". */
  formulaLength: 8192,
  /**
   * Levels of functions nested inside the outermost function. Excel accepts
   * 65 functions on one path, as in =ABS(ABS(...)) with 65 ABS calls.
   */
  nesting: 64,
  /** Characters in one text value written in a formula. */
  textLiteral: 255,
  /** Arguments to one function call. */
  functionArguments: 255,
  /** Parameters of one LAMBDA. */
  lambdaParameters: 253,
  /** Name and value pairs in one LET. */
  letPairs: 126,
});
