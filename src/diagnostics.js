// Diagnostics carry 1-based line and column numbers that point into the
// Excel Script source, so an editor or a terminal can show where a problem is.

export class DiagnosticBag {
  constructor() {
    this.items = [];
    this.seen = new Set();
    this.errorsReported = 0;
  }

  error(code, message, loc, hint) {
    this.errorsReported++;
    this.add('error', code, message, loc, hint);
  }

  warning(code, message, loc, hint) {
    this.add('warning', code, message, loc, hint);
  }

  add(severity, code, message, loc, hint) {
    const diagnostic = { severity, code, message };
    if (loc) {
      diagnostic.line = loc.start.line;
      diagnostic.column = loc.start.column + 1;
      diagnostic.endLine = loc.end.line;
      diagnostic.endColumn = loc.end.column + 1;
    }
    if (hint) diagnostic.hint = hint;
    // A function written once per table is lowered once per table, so the
    // same problem in its body can be found more than once.
    const key = JSON.stringify(diagnostic);
    if (this.seen.has(key)) return;
    this.seen.add(key);
    this.items.push(diagnostic);
  }

  get hasErrors() {
    return this.errorsReported > 0;
  }

  /** Errors reported so far, counting a repeat of an earlier one. */
  get errorCount() {
    return this.errorsReported;
  }

  sorted() {
    return [...this.items].sort((a, b) => (a.line ?? 0) - (b.line ?? 0) || (a.column ?? 0) - (b.column ?? 0));
  }
}

/** A zero-width location at a point, for diagnostics such as a missing return. */
export function pointLoc(position) {
  return { start: position, end: position };
}

const LINE_BREAK = /\r\n?|[\n\u2028\u2029]/;

/**
 * Renders a diagnostic with the source line it points to:
 *
 *   error[unknown-identifier]: `acount` is not declared.
 *    --> ledger.js:3:18
 *     |
 *   3 | const total = SUM(acount);
 *     |                   ^^^^^^
 *     = hint: Declare it with const, or use ref("acount") for a workbook name.
 */
export function formatDiagnostic(diagnostic, source, filename = '<source>') {
  const lines = [`${diagnostic.severity}[${diagnostic.code}]: ${diagnostic.message}`];
  if (diagnostic.line !== undefined) {
    const text = source.split(LINE_BREAK)[diagnostic.line - 1] ?? '';
    const gutter = String(diagnostic.line).length;
    const blank = ' '.repeat(gutter);
    const start = diagnostic.column - 1;
    const end = diagnostic.endLine === diagnostic.line ? diagnostic.endColumn - 1 : text.length;
    const indent = text.slice(0, start).replace(/[^\t]/g, ' ');
    lines.push(`${blank}--> ${filename}:${diagnostic.line}:${diagnostic.column}`);
    lines.push(`${blank} |`);
    lines.push(`${diagnostic.line} | ${text}`);
    lines.push(`${blank} | ${indent}${'^'.repeat(Math.max(1, end - start))}`);
  }
  if (diagnostic.hint) lines.push(`${' '.repeat(String(diagnostic.line ?? '').length)} = hint: ${diagnostic.hint}`);
  return lines.join('\n');
}

export function formatDiagnostics(diagnostics, source, filename) {
  return diagnostics.map((diagnostic) => formatDiagnostic(diagnostic, source, filename)).join('\n\n');
}
