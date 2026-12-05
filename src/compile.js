import { parse } from 'acorn';
import { analyze } from './analyze.js';
import { DiagnosticBag } from './diagnostics.js';
import { emitCompact, emitFormula } from './emit.js';
import { children } from './ir.js';
import { LIMITS } from './limits.js';
import { lowerScript } from './lower.js';
import { assignNames } from './names.js';
import { optimize } from './optimize.js';

const FORMATS = new Set(['compact', 'pretty']);

/**
 * Compiles Excel Script source, the body of a function that ends with a
 * return, into one Excel formula.
 *
 * @param {string} source
 * @param {{ format?: 'compact' | 'pretty' }} [options]
 *   compact (the default) writes the formula on one line, ready to paste into
 *   a cell. pretty breaks LET, LAMBDA and long calls over indented lines for
 *   the formula bar.
 * @returns {{ ok: boolean, formula: string | null, diagnostics: object[] }}
 *   formula starts with "=" and is null when any diagnostic is an error.
 *   Each diagnostic has severity, code, message, an optional hint, and 1-based
 *   line, column, endLine and endColumn.
 */
export function compile(source, options = {}) {
  if (typeof source !== 'string') throw new TypeError('compile() expects the source text as a string.');
  const format = options.format ?? 'compact';
  if (!FORMATS.has(format)) throw new TypeError(`Unknown format "${format}". Use "compact" or "pretty".`);

  try {
    const first = compileOnce(source, format, true);
    // Substituting single-use calculations nests functions more deeply. When
    // that crosses Excel's limit, try again keeping each const as a LET step.
    return first.tooDeep ? compileOnce(source, format, false).result : first.result;
  } catch (error) {
    // The compiler walks the syntax tree recursively, so an expression nested
    // thousands of levels deep, such as thousands of nested calls, can run
    // out of stack. Report it rather than crash.
    if (!(error instanceof RangeError) || !/call stack/i.test(error.message)) throw error;
    const diagnostics = new DiagnosticBag();
    reportTooComplex(diagnostics, { line: 1, column: 0 });
    return { ok: false, formula: null, diagnostics: diagnostics.sorted() };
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

function compileOnce(source, format, inlineSingleUse) {
  const diagnostics = new DiagnosticBag();
  const finish = (formula, tooDeep = false) => ({
    result: {
      ok: !diagnostics.hasErrors,
      formula: diagnostics.hasErrors ? null : formula,
      diagnostics: diagnostics.sorted(),
    },
    tooDeep,
  });

  let program;
  try {
    program = parse(source, {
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

  const { body, referenceNames } = lowerScript(program, diagnostics);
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
