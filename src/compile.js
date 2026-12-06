import { resolve } from 'node:path';
import { parse } from 'acorn';
import { analyze } from './analyze.js';
import { DiagnosticBag } from './diagnostics.js';
import { emitCompact, emitFormula } from './emit.js';
import { extractImports } from './imports.js';
import { children } from './ir.js';
import { LIMITS } from './limits.js';
import { lowerScript } from './lower.js';
import { defaultReadFile, resolveImports } from './modules.js';
import { assignNames } from './names.js';
import { optimize } from './optimize.js';

const FORMATS = new Set(['compact', 'pretty']);

/**
 * Compiles Excel Script source, the body of a function that ends with a
 * return, into one Excel formula.
 *
 * A script without a return defines names instead: each top-level const and
 * function compiles to a formula of its own, to save in the workbook's Name
 * Manager under its name. The result then has definitions in place of formula.
 *
 * A script imports definitions from other files, as in
 * import sumLedgerTillDate from workbook/sumLedgerColumn.js; and the compiler
 * reads those files to check what is imported.
 *
 * @param {string} source
 * @param {{ format?: 'compact' | 'pretty', filename?: string, readFile?: (path: string) => string }} [options]
 *   format: compact (the default) writes the formula on one line, ready to
 *   paste into a cell. pretty breaks LET, LAMBDA and long calls over indented
 *   lines for the formula bar.
 *   filename: the path of the source. Imports are relative to its folder, or
 *   to the current folder without it.
 *   readFile: reads an imported file, by absolute path, as text. Defaults to
 *   reading it from disk.
 * @returns {{ ok: boolean, formula: string | null, definitions?: { name: string, formula: string }[] | null, diagnostics: object[] }}
 *   formula starts with "=" and is null when any diagnostic is an error, or
 *   when the script defines names. definitions is only present when the
 *   script defines names, in source order, and is null when any diagnostic is
 *   an error. Each diagnostic has severity, code, message, an optional hint,
 *   and 1-based line, column, endLine and endColumn.
 */
export function compile(source, options = {}) {
  if (typeof source !== 'string') throw new TypeError('compile() expects the source text as a string.');
  const format = options.format ?? 'compact';
  if (!FORMATS.has(format)) throw new TypeError(`Unknown format "${format}". Use "compact" or "pretty".`);

  const shared = { readFile: options.readFile ?? defaultReadFile, modules: new Map(), active: new Set() };
  return compileFile(source, format, options.filename, shared);
}

// Compiles one file, sharing the files read so far with the files it imports
// from. active holds the files being compiled, so a file that imports from a
// file importing from it is not compiled again.
function compileFile(source, format, filename, shared) {
  const path = filename === undefined ? undefined : resolve(filename);
  const context = {
    filename: path,
    readFile: shared.readFile,
    modules: shared.modules,
    check: (importedPath, importedSource) => {
      if (shared.active.has(importedPath)) return undefined;
      return compileFile(importedSource, 'compact', importedPath, shared).diagnostics;
    },
  };
  if (path) shared.active.add(path);
  try {
    const first = compileOnce(source, format, true, context);
    // Substituting single-use calculations nests functions more deeply. When
    // that crosses Excel's limit, try again keeping each const as a LET step.
    return first.tooDeep ? compileOnce(source, format, false, context).result : first.result;
  } catch (error) {
    // The compiler walks the syntax tree recursively, so an expression nested
    // thousands of levels deep, such as thousands of nested calls, can run
    // out of stack. Report it rather than crash.
    if (!(error instanceof RangeError) || !/call stack/i.test(error.message)) throw error;
    const diagnostics = new DiagnosticBag();
    reportTooComplex(diagnostics, { line: 1, column: 0 });
    return { ok: false, formula: null, diagnostics: diagnostics.sorted() };
  } finally {
    if (path) shared.active.delete(path);
  }
}

function reportTooComplex(diagnostics, position) {
  diagnostics.error(
    'too-complex',
    'The program nests expressions too deeply to compile.',
    { start: position, end: { line: position.line, column: position.column + 1 } },
    'Bind parts of the expression with const, or use a function such as SUM in place of a long chain of operators.',
  );
}

function compileOnce(source, format, inlineSingleUse, context) {
  const diagnostics = new DiagnosticBag();
  const finish = (formula, tooDeep = false, definitions = undefined) => {
    const result = { ok: !diagnostics.hasErrors, formula: diagnostics.hasErrors ? null : formula };
    if (definitions !== undefined) result.definitions = diagnostics.hasErrors ? null : definitions;
    result.diagnostics = diagnostics.sorted();
    return { result, tooDeep };
  };

  const { text, imports: written } = extractImports(source, diagnostics);
  if (diagnostics.hasErrors) return finish(null);
  // An import that cannot be resolved is still declared, so its uses do not
  // add "not declared" errors.
  const imports = resolveImports(written, context, diagnostics);

  let program;
  try {
    program = parse(text, {
      ecmaVersion: 'latest',
      sourceType: 'script',
      allowReturnOutsideFunction: true,
      locations: true,
    });
  } catch (error) {
    if (!(error instanceof SyntaxError) || !error.loc) throw error;
    const message = error.message.replace(/ \(\d+:\d+\)$/, '');
    if (message.startsWith('Not enough stack space')) {
      reportTooComplex(diagnostics, error.loc);
      return finish(null);
    }
    const { line, column } = error.loc;
    diagnostics.error(
      'syntax-error',
      `${message}.`,
      { start: { line, column }, end: { line, column: column + 1 } },
      message.startsWith('Unexpected token')
        ? 'Excel Script is plain JavaScript; type annotations and other TypeScript syntax are not supported.'
        : undefined,
    );
    return finish(null);
  }

  const { body, definitions, referenceNames } = lowerScript(program, diagnostics, imports);
  if (definitions) {
    if (diagnostics.hasErrors) return finish(null, false, null);
    for (const definition of definitions) analyze(definition.body, diagnostics);
    if (diagnostics.hasErrors) return finish(null, false, null);
    let tooDeep = false;
    const compiled = definitions.map(({ name, body: root }) => {
      optimize(root, { inlineSingleUse });
      assignNames(root, referenceNames);
      const formula = emitFormula(root, format);
      if (checkLimits(root, formula, diagnostics)) tooDeep = true;
      return { name, formula };
    });
    return finish(null, tooDeep && inlineSingleUse, compiled);
  }
  if (diagnostics.hasErrors) return finish(null);
  analyze(body, diagnostics);
  if (diagnostics.hasErrors) return finish(null);

  optimize(body, { inlineSingleUse });
  assignNames(body, referenceNames);
  const formula = emitFormula(body, format);
  const tooDeep = checkLimits(body, formula, diagnostics);
  return finish(formula, tooDeep && inlineSingleUse);
}

// Reports formulas Excel would refuse. Returns true when the nesting limit is
// exceeded.
function checkLimits(root, formula, diagnostics) {
  if (formula.length > LIMITS.formulaLength) {
    const largest = largestPart(root);
    diagnostics.error(
      'formula-too-long',
      `The formula is ${count(formula.length)} characters long; Excel allows at most ${count(LIMITS.formulaLength)}.`,
      largest.loc,
      `This expression accounts for ${count(largest.size)} of those characters. Move part of the calculation into another cell, or into a LAMBDA in the Name Manager.`,
    );
  }

  const deepest = { depth: 0, loc: root.loc };
  measureNesting(root, 0, root.loc, deepest);
  // The outermost function is not nested, so the levels are one fewer than
  // the functions on the path.
  const levels = deepest.depth - 1;
  if (levels > LIMITS.nesting) {
    diagnostics.error(
      'nesting-too-deep',
      `The formula nests functions ${levels} levels deep; Excel allows at most ${LIMITS.nesting}.`,
      deepest.loc,
      'The deepest level is in this expression. Bind part of the calculation with const so it becomes its own LET step.',
    );
    return true;
  }
  return false;
}

// Counts the functions on the deepest path: each Excel function, LET, LAMBDA
// and call of a LAMBDA. Excel counts LAMBDA calls such as f(x) the same way.
function measureNesting(node, depth, loc, deepest) {
  const here = node.loc ?? loc;
  let level = depth;
  if (node.kind === 'call' || node.kind === 'apply' || node.kind === 'lambda') level++;
  if (node.kind === 'block') level += Math.ceil(node.bindings.length / LIMITS.letPairs);
  if (level > deepest.depth) {
    deepest.depth = level;
    deepest.loc = here;
  }
  for (const child of children(node)) measureNesting(child, level, here, deepest);
}

function largestPart(root) {
  const parts = root.bindings.map((binding) => ({
    loc: binding.loc,
    size: binding.excelName.length + emitCompact(binding.value).length + 2,
  }));
  parts.push({ loc: root.result.loc ?? root.loc, size: emitCompact(root.result).length });
  return parts.reduce((largest, part) => (part.size > largest.size ? part : largest));
}

function count(value) {
  return value.toLocaleString('en-US');
}
