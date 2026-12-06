// Validation of the text inside ref("..."). The compiler emits that text
// unchanged, so this module only has to make sure it is one reference Excel can
// read in place: a cell or range, a table column, or a workbook name.

const MAX_ROW = 1048576;
const MAX_COLUMN = 16384; // XFD

const QUOTED_SHEET = /^'(?:[^']|'')+'!/;
const PLAIN_SHEET = /^(?:\[[^\]]+\])?[\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?!/u;
const CELL = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
const COLUMN = /^\$?([A-Za-z]{1,3})$/;
const ROW = /^\$?(\d+)$/;
const TABLE_PREFIX = /^([\p{L}_\\][\p{L}\p{N}_.\\]*)?\[/u;
const NAME = /^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u;

/** True when a name, compared case-insensitively, reads as an A1 cell address. */
export function looksLikeCell(name) {
  return /^[A-Za-z]{1,3}\d+$/.test(name);
}

/** True when a name reads as an R1C1 reference such as R, C, RC, R1 or R2C3. */
export function looksLikeR1C1(name) {
  return name.length > 0 && /^(?:[Rr]\d*)?(?:[Cc]\d*)?$/.test(name);
}

/**
 * Why Excel would not accept an identifier as a workbook name, or undefined
 * when it would. Imports and definitions are written into formulas by name.
 */
export function workbookNameProblem(name) {
  if (!NAME.test(name)) return 'a workbook name starts with a letter, _ or \\ and holds only letters, digits, _, . and \\';
  if (looksLikeCell(name)) return 'it reads as a cell address';
  if (looksLikeR1C1(name)) return 'it reads as an R1C1 reference';
  if (/^(?:TRUE|FALSE)$/i.test(name)) return 'it is a logical value';
  return undefined;
}

/**
 * Checks reference text. Returns { ok: true, names } where names lists the
 * workbook and table names the reference mentions, or { ok: false, reason }.
 */
export function parseReference(text) {
  if (text.length === 0) return invalid('the reference is empty');
  if (/^\s|\s$/.test(text)) return invalid('remove the leading or trailing spaces');

  const sheet = QUOTED_SHEET.exec(text) ?? PLAIN_SHEET.exec(text);
  const body = sheet ? text.slice(sheet[0].length) : text;
  if (body.length === 0) return invalid('nothing follows the sheet name');

  const area = checkArea(body);
  if (area !== null) return area === true ? valid([]) : invalid(area);

  const table = TABLE_PREFIX.exec(body);
  if (table) {
    const error = checkBrackets(body, table[0].length - 1);
    return error ? invalid(error) : valid(table[1] ? [table[1]] : []);
  }

  const name = body.endsWith('#') ? body.slice(0, -1) : body;
  if (NAME.test(name)) {
    if (looksLikeCell(name)) return invalid(`${name} is outside the worksheet`);
    if (looksLikeR1C1(name)) return invalid(`${name} reads as an R1C1 reference`);
    if (/^(?:TRUE|FALSE)$/i.test(name)) return invalid(`${name} is a logical value`);
    return valid([name]);
  }

  return invalid('expected a cell such as A1, a range such as $B7:$F7, a table column such as Table1[Amount], or a workbook name');
}

function valid(names) {
  return { ok: true, names };
}

function invalid(reason) {
  return { ok: false, reason };
}

// Returns true for a valid A1 area, a reason string for an A1 area that is out
// of bounds, or null when the text is not shaped like an A1 area at all.
function checkArea(text) {
  const spill = text.endsWith('#');
  const parts = (spill ? text.slice(0, -1) : text).split(':');
  if (parts.length > 2) return null;
  if (spill && parts.length !== 1) return null;

  if (parts.every((part) => CELL.test(part))) {
    for (const part of parts) {
      const [, column, row] = CELL.exec(part);
      const error = checkColumn(column) ?? checkRow(row);
      if (error) return error;
    }
    return true;
  }
  if (spill) return null;
  if (parts.length === 2 && parts.every((part) => COLUMN.test(part))) {
    for (const part of parts) {
      const error = checkColumn(COLUMN.exec(part)[1]);
      if (error) return error;
    }
    return true;
  }
  if (parts.length === 2 && parts.every((part) => ROW.test(part))) {
    for (const part of parts) {
      const error = checkRow(ROW.exec(part)[1]);
      if (error) return error;
    }
    return true;
  }
  return null;
}

function checkColumn(letters) {
  let number = 0;
  for (const letter of letters.toUpperCase()) number = number * 26 + (letter.charCodeAt(0) - 64);
  return number > MAX_COLUMN ? `column ${letters} is past XFD, the last column` : undefined;
}

function checkRow(digits) {
  const row = Number(digits);
  return row < 1 || row > MAX_ROW ? `row ${digits} is outside 1 to ${MAX_ROW}` : undefined;
}

// Structured references nest brackets, as in Table1[[#This Row],[Amount]], and
// use ' to escape a bracket, # or ' inside a column name.
function checkBrackets(text, start) {
  let depth = 0;
  for (let i = start; i < text.length; i++) {
    const char = text[i];
    if (char === "'") {
      i++;
    } else if (char === '[') {
      depth++;
    } else if (char === ']') {
      depth--;
      if (depth === 0) {
        if (i !== text.length - 1) return 'unexpected text after the closing ]';
        if (i === start + 1) return 'the brackets are empty';
        return undefined;
      }
    }
  }
  return 'the brackets are not closed';
}
