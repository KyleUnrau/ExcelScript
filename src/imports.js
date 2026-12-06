// Reads the import statements that name definitions in other files:
//
//   import sumLedgerTillDate from workbook/sumLedgerColumn.js;
//   import { TaxOn, Rates as rates } from "./rates.js";
//
// JavaScript only allows a quoted module name, and only in a module, so these
// statements are taken out of the source before it is parsed. Each is replaced
// with spaces, keeping its line breaks, so the positions of everything else,
// and of the diagnostics that point there, stay the same. modules.js finds the
// files and what they define.

import { tokenizer, tokTypes } from 'acorn';
import { EXCEL_FUNCTION_NAMES } from './excel-functions.js';
import { workbookNameProblem } from './references.js';

const OPTIONS = { ecmaVersion: 'latest', locations: true, allowReturnOutsideFunction: true };
const IMPORT_HINT = 'Write import name from folder/file.js; or import { a, b } from folder/file.js;';

/**
 * Returns { text, imports }: the source with the import statements blanked,
 * and for each name imported { name, local, loc, path, pathLoc }. name is the
 * name the file defines, local the identifier the script uses for it, and
 * path the file as written.
 */
export function extractImports(source, diagnostics) {
  const imports = [];
  const spans = [];
  const tokens = new TokenStream(source);
  let depth = 0;
  try {
    for (let token = tokens.next(); token.type !== tokTypes.eof; token = tokens.next()) {
      const label = token.type.label;
      if (label === '{' || label === '${') depth++;
      else if (label === '}') depth--;
      // import(...) and import.meta are expressions; the parser reports those.
      if (token.type.keyword !== 'import' || ['(', '.'].includes(tokens.peek().type.label)) continue;

      const statement = new ImportReader(tokens, token, diagnostics);
      if (depth > 0) {
        diagnostics.error(
          'invalid-import',
          'An import must be at the top level of the script, outside functions and blocks.',
          token.loc,
          'Move it to the top of the file.',
        );
        statement.skip();
      } else if (statement.read()) {
        imports.push(...statement.imports);
      }
      spans.push([token.start, statement.end]);
    }
  } catch (error) {
    // The parser reports the same problem with its location.
    if (!(error instanceof SyntaxError)) throw error;
  }

  let text = source;
  for (const [start, end] of spans.reverse()) {
    text = text.slice(0, start) + text.slice(start, end).replace(/[^\r\n\u2028\u2029]/g, ' ') + text.slice(end);
  }
  return { text, imports };
}

// Reads tokens one at a time, so a path written without quotes, such as
// workbook/sumLedgerColumn.js, can be read as raw text rather than as tokens.
class TokenStream {
  constructor(source) {
    this.source = source;
    this.parser = tokenizer(source, OPTIONS);
    this.buffer = [];
  }

  peek() {
    if (this.buffer.length === 0) this.buffer.push(this.parser.getToken());
    return this.buffer[0];
  }

  next() {
    return this.buffer.length > 0 ? this.buffer.shift() : this.parser.getToken();
  }

  // The text after a token on its line, up to a space or ;, as a token of its
  // own. Nothing may have been peeked past `after`.
  readWord(after) {
    let start = after.end;
    while (this.source[start] === ' ' || this.source[start] === '\t') start++;
    let end = start;
    while (end < this.source.length && !/[\s;]/.test(this.source[end])) end++;
    if (end === start) return undefined;
    // The path holds no line break, so the tokenizer's line count still holds.
    this.parser.pos = end;
    const column = (offset) => after.loc.end.column + (offset - after.end);
    const { line } = after.loc.end;
    return {
      value: this.source.slice(start, end),
      start,
      end,
      loc: { start: { line, column: column(start) }, end: { line, column: column(end) } },
    };
  }
}

class ImportReader {
  constructor(tokens, keyword, diagnostics) {
    this.tokens = tokens;
    this.keyword = keyword;
    this.end = keyword.end;
    this.diagnostics = diagnostics;
    this.imports = [];
  }

  peek() {
    return this.tokens.peek();
  }

  next() {
    const token = this.tokens.next();
    this.end = token.end;
    return token;
  }

  isName(token, value) {
    return token?.type.label === 'name' && (value === undefined || token.value === value);
  }

  // Skips to the end of the statement, so its remains are not read as code.
  skip() {
    const line = this.keyword.loc.start.line;
    for (let token = this.peek(); token.type !== tokTypes.eof && token.loc.start.line === line; token = this.peek()) {
      this.next();
      if (token.type.label === ';') break;
    }
  }

  fail(token, message, hint = IMPORT_HINT) {
    this.diagnostics.error('invalid-import', message, token?.loc ?? this.keyword.loc, hint);
    this.skip();
    return false;
  }

  read() {
    const specifiers = [];
    let token = this.next();
    if (this.isName(token)) {
      specifiers.push({ name: token, local: token });
      if (this.peek().type.label === ',') {
        this.next();
        token = this.next();
      } else {
        token = undefined;
      }
    }
    if (token?.type.label === '*') {
      return this.fail(token, 'A namespace import is not supported.', 'Import each name: import { a, b } from folder/file.js;');
    }
    if (token?.type.label === '{') {
      if (!this.readNamed(specifiers)) return false;
    } else if (token) {
      return this.fail(token, 'Expected the names to import.');
    }

    const from = this.next();
    if (!this.isName(from, 'from')) return this.fail(from, 'Expected `from` after the names to import.');
    const quoted = /^[ \t]*["']/.test(this.tokens.source.slice(from.end));
    const path = quoted ? this.next() : this.tokens.readWord(from);
    if (!path || (quoted && path.type.label !== 'string')) return this.fail(path ?? from, 'Expected the file to import from.');
    this.end = path.end;
    if (this.peek().type.label === ';') this.next();

    for (const { name, local } of specifiers) {
      if (this.checkName(name)) {
        this.imports.push({ name: name.value, local: local.value, loc: local.loc, path: path.value, pathLoc: path.loc });
      }
    }
    return true;
  }

  // { a, b as c } after the opening brace, up to the closing one.
  readNamed(specifiers) {
    while (this.peek().type.label !== '}') {
      const name = this.next();
      if (!this.isName(name)) return this.fail(name, 'Expected a name to import.');
      let local = name;
      if (this.isName(this.peek(), 'as')) {
        this.next();
        local = this.next();
        if (!this.isName(local)) return this.fail(local, 'Expected a name after `as`.');
      }
      specifiers.push({ name, local });
      if (this.peek().type.label === ',') this.next();
      else if (this.peek().type.label !== '}') return this.fail(this.peek(), 'Expected `,` or `}`.');
    }
    this.next();
    return true;
  }

  // The name is written into the formula as it is, so it must be one Excel
  // reads as a workbook name.
  checkName(token) {
    const name = token.value;
    const problem = workbookNameProblem(name);
    if (problem) {
      this.diagnostics.error('invalid-import', `\`${name}\` cannot be a workbook name: ${problem}.`, token.loc);
      return false;
    }
    if (EXCEL_FUNCTION_NAMES.has(name.toUpperCase())) {
      this.diagnostics.error(
        'invalid-import',
        `\`${name}\` is an Excel function, so it needs no import.`,
        token.loc,
        `Call it as ${name.toUpperCase()}(...).`,
      );
      return false;
    }
    return true;
  }
}
