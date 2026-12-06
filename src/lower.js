// Lowers the acorn syntax tree of a script into the compiler's tree (see
// ir.js). This is where names are resolved: a local binding first, then ref(),
// then an Excel function. Anything outside the supported subset is reported
// here with its source location.

import { EXCEL_FUNCTION_NAMES, lookupExcelFunction } from './excel-functions.js';
import { pointLoc } from './diagnostics.js';
import { parseReference, workbookNameProblem } from './references.js';
import { children } from './ir.js';
import { LIMITS } from './limits.js';

const BINARY_OPERATORS = {
  '+': '+',
  '-': '-',
  '*': '*',
  '/': '/',
  '**': '^',
  '===': '=',
  '==': '=',
  '!==': '<>',
  '!=': '<>',
  '<': '<',
  '<=': '<=',
  '>': '>',
  '>=': '>=',
};

const BINARY_HINTS = {
  '%': "Use MOD(a, b). Excel's MOD takes the sign of the divisor, while JavaScript's % takes the sign of the dividend.",
  '&': 'JavaScript & is bitwise AND: use BITAND(a, b). To join text, use + with a text operand, or CONCAT(a, b).',
  '|': 'Use BITOR(a, b).',
  '^': 'JavaScript ^ is bitwise XOR: use BITXOR(a, b). For powers, use **.',
  '<<': 'Use BITLSHIFT(a, n).',
  '>>': 'Use BITRSHIFT(a, n).',
  '>>>': 'Use BITRSHIFT(a, n).',
};

const COMPARISONS = new Set(['===', '==', '!==', '!=', '<', '<=', '>', '>=']);
const ARITHMETIC = new Set(['-', '*', '/', '**']);

// Excel functions whose result is always a boolean, or always a number, so it
// can be an IF condition as it is. Errors pass through either way.
const BOOLEAN_FUNCTIONS = new Set([
  'AND', 'OR', 'NOT', 'XOR', 'TRUE', 'FALSE', 'EXACT', 'REGEXTEST', 'ISBLANK', 'ISERR', 'ISERROR', 'ISEVEN',
  'ISODD', 'ISFORMULA', 'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISOMITTED', 'ISREF', 'ISTEXT',
]);
const NUMBER_FUNCTIONS = new Set([
  'SUM', 'SUMIF', 'SUMIFS', 'SUMPRODUCT', 'COUNT', 'COUNTA', 'COUNTBLANK', 'COUNTIF', 'COUNTIFS', 'ROWS',
  'COLUMNS', 'LEN', 'ABS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'MOD', 'MIN', 'MAX', 'AVERAGE',
]);

const LOOP_HINT = 'Use Excel array functions such as MAP, REDUCE, SCAN, or SEQUENCE.';

const STATEMENTS = {
  IfStatement: ['`if` statements are not supported.', 'Use a conditional expression: return test ? a : b;'],
  ForStatement: ['Loops are not supported.', LOOP_HINT],
  ForInStatement: ['Loops are not supported.', LOOP_HINT],
  ForOfStatement: ['Loops are not supported.', LOOP_HINT],
  WhileStatement: ['Loops are not supported.', LOOP_HINT],
  DoWhileStatement: ['Loops are not supported.', LOOP_HINT],
  SwitchStatement: ['`switch` statements are not supported.', 'Use SWITCH(...) or a conditional expression.'],
  TryStatement: ['`try` statements are not supported.', 'Use IFERROR(value, fallback) to handle Excel errors.'],
  ThrowStatement: ['`throw` statements are not supported.', 'Return an Excel error value such as NA() instead.'],
  ClassDeclaration: ['Classes are not supported.'],
  BlockStatement: ['Nested blocks are not supported.'],
  LabeledStatement: ['Labels are not supported.'],
  BreakStatement: ['`break` is not supported.'],
  ContinueStatement: ['`continue` is not supported.'],
  WithStatement: ['`with` statements are not supported.'],
  DebuggerStatement: ['`debugger` statements are not supported.'],
};

const EXPRESSIONS = {
  AssignmentExpression: ['Assignment is not supported.', 'Bindings cannot change; declare a new const instead.'],
  UpdateExpression: ['`++` and `--` are not supported.', 'Bindings cannot change; declare a new const instead.'],
  MemberExpression: ['Property access is not supported.'],
  ChainExpression: ['Optional chaining is not supported.'],
  NewExpression: ['`new` is not supported.'],
  ThisExpression: ['`this` is not supported.'],
  ObjectExpression: ['Object literals are not supported.'],
  SequenceExpression: ['Comma expressions are not supported.'],
  TaggedTemplateExpression: ['Tagged templates are not supported.'],
  AwaitExpression: ['`await` is not supported.'],
  YieldExpression: ['`yield` is not supported.'],
  ClassExpression: ['Classes are not supported.'],
  ImportExpression: ['`import()` is not supported.'],
  MetaProperty: ['`new.target` and `import.meta` are not supported.'],
};

const ERROR = { kind: 'error' };

class Scope {
  constructor(parent, owner) {
    this.parent = parent;
    this.owner = owner;
    this.bindings = new Map();
  }

  lookup(name) {
    for (let scope = this; scope; scope = scope.parent) {
      const binding = scope.bindings.get(name);
      if (binding) return binding;
    }
    return undefined;
  }
}

/**
 * Lowers a parsed script. imports lists the workbook names the script
 * imports (see imports.js).
 *
 * A script that returns a value gives { body, referenceNames }: the top-level
 * block, and the upper-case workbook and table names the formula mentions.
 *
 * A script without a return defines names: each top-level const and function
 * becomes a formula of its own, for the workbook's Name Manager. That gives
 * { definitions, referenceNames }, where each definition is { name, loc, body }
 * and body is a block with no bindings whose result is the value. The
 * definitions refer to one another by name, as workbook names do.
 */
export function lowerScript(program, diagnostics, imports = []) {
  const lowerer = new Lowerer(diagnostics);
  const scope = new Scope(null, null);
  const imported = imports.map((entry) => lowerer.declareImport(scope, entry)).filter(Boolean);

  let result;
  if (definesNames(program.body)) {
    lowerer.definesNames = true;
    const bindings = lowerer.lowerBody(program.body, scope, { kind: 'definitions', node: program });
    result = { definitions: lowerer.collectDefinitions(bindings) };
  } else {
    result = { body: lowerer.lowerBody(program.body, scope, { kind: 'script', node: program }) };
  }
  lowerer.finishSpecializations();

  if (!diagnostics.hasErrors) {
    for (const binding of imported) {
      if (binding.refs === 0) diagnostics.warning('unused-binding', `\`${binding.name}\` is imported but never used.`, binding.loc);
    }
  }
  return { ...result, referenceNames: lowerer.referenceNames };
}

/**
 * True when a script defines names: it declares something at the top level
 * and has no return there. An if statement at the top level returns, or is
 * reported as a missing return.
 */
export function definesNames(statements) {
  const declares = statements.some((statement) => statement.type === 'VariableDeclaration' || statement.type === 'FunctionDeclaration');
  const returns = statements.some((statement) => statement.type === 'ReturnStatement' || statement.type === 'IfStatement');
  return declares && !returns;
}

/**
 * The names a script that defines names declares at the top level, read
 * from its syntax: { name, arity, minArity, table }. arity is the number of
 * parameters of a function, or null for another value, and minArity the
 * number without defaults; table is the table a const bound to ref("Table")
 * names.
 */
export function declaredNames(statements) {
  const names = [];
  for (const statement of statements) {
    if (statement.type === 'FunctionDeclaration') {
      names.push({ name: statement.id.name, ...parameterCounts(statement), table: undefined });
    } else if (statement.type === 'VariableDeclaration' && statement.kind === 'const') {
      for (const { id, init } of statement.declarations) {
        if (id.type !== 'Identifier') continue;
        names.push({ name: id.name, ...parameterCounts(isFunctionNode(init) ? init : undefined), table: referencedTable(init) });
      }
    }
  }
  return names;
}

function referencedTable(init) {
  if (init?.type !== 'CallExpression' || init.callee.type !== 'Identifier' || init.callee.name !== 'ref') return undefined;
  const text = init.arguments.length === 1 ? textValue(init.arguments[0]) : undefined;
  const parsed = text === undefined ? undefined : parseReference(text);
  return parsed?.ok && parsed.names.length === 1 && parsed.names[0] === text ? text : undefined;
}

// Stands for the script itself in the graph of which function uses which.
const SCRIPT = { name: '(script)' };

class Lowerer {
  constructor(diagnostics) {
    this.diagnostics = diagnostics;
    this.referenceNames = new Set();
    // The local function whose body is being lowered, or SCRIPT.
    this.currentFunction = SCRIPT;
    // [user, used] pairs: the function, or SCRIPT, that uses a local function.
    this.functionUses = [];
    // Errors that only apply if their function is used: { owner, report }.
    this.deferredErrors = [];
    this.specialized = [];
    this.tableParameterCache = new Map();
    // True when the script defines names rather than returning a value.
    this.definesNames = false;
  }

  // An imported name reads as the workbook name it imports, as ref("Name")
  // would, and the formula keeps it free so no LET name hides it. The file
  // that defines it gives the number of parameters of a function, and the
  // table a const is bound to, so its columns can be read.
  declareImport(scope, { name, local, loc, arity = null, minArity = arity, table }) {
    const binding = this.declare(scope, { name: local, loc }, 'workbook', 0);
    if (!binding) return undefined;
    binding.workbookName = name;
    binding.arity = arity;
    binding.minArity = minArity;
    binding.importedTable = table;
    this.referenceNames.add(name.toUpperCase());
    return binding;
  }

  // The name a definition is written under is its identifier, unchanged, so
  // it must be one Excel accepts, and two definitions must differ by more
  // than case.
  collectDefinitions(bindings) {
    const definitions = [];
    const seen = new Map();
    for (const binding of bindings) {
      const upper = binding.name.toUpperCase();
      const problem = workbookNameProblem(binding.name);
      if (problem) {
        this.diagnostics.error('invalid-name', `\`${binding.name}\` cannot be a workbook name: ${problem}.`, binding.loc, 'Rename it.');
      } else if (EXCEL_FUNCTION_NAMES.has(upper)) {
        this.diagnostics.error(
          'invalid-name',
          `\`${binding.name}\` is the name of an Excel function, so it cannot name a definition.`,
          binding.loc,
          'Rename it.',
        );
      } else if (seen.has(upper)) {
        this.diagnostics.error(
          'duplicate-declaration',
          `\`${binding.name}\` differs from \`${seen.get(upper)}\` only by case, and Excel ignores case in names.`,
          binding.loc,
        );
      }
      seen.set(upper, binding.name);
      this.referenceNames.add(upper);
      const loc = (binding.fnNode ?? binding.init)?.loc ?? binding.loc;
      definitions.push({ name: binding.name, loc: binding.loc, body: { kind: 'block', bindings: [], result: binding.value, loc } });
    }
    return definitions;
  }

  // A function that reads columns from a parameter is only correct for the
  // calls that pass it a table, and those calls use copies of it written for
  // their tables. The original is only reported, and only written into the
  // formula, if something uses it directly. Copies get the table's name when
  // a function has more than one version.
  finishSpecializations() {
    const graph = new Map();
    for (const [user, used] of this.functionUses) {
      if (!graph.has(user)) graph.set(user, []);
      graph.get(user).push(used);
    }
    const live = new Set([SCRIPT]);
    const stack = [SCRIPT];
    while (stack.length > 0) {
      for (const next of graph.get(stack.pop()) ?? []) {
        if (!live.has(next)) {
          live.add(next);
          stack.push(next);
        }
      }
    }
    for (const { owner, report } of this.deferredErrors) if (live.has(owner)) report();
    for (const original of this.specialized) {
      if (original.specializations.size === 1 && !live.has(original)) continue;
      for (const copy of original.specializations.values()) {
        copy.name = [original.name, ...copy.tables.values()].join('_');
      }
    }
  }

  unsupported(node, message, hint) {
    this.diagnostics.error('unsupported-syntax', message, node.loc, hint);
    return ERROR;
  }

  declare(scope, id, kind, order) {
    if (scope.bindings.has(id.name)) {
      this.diagnostics.error('duplicate-declaration', `\`${id.name}\` is already declared in this scope.`, id.loc);
      return undefined;
    }
    const binding = {
      name: id.name,
      kind,
      owner: scope.owner,
      order,
      value: null,
      arity: null,
      refs: 0,
      loc: id.loc,
      excelName: null,
      scope,
    };
    scope.bindings.set(id.name, binding);
    return binding;
  }

  // A script, function or branch body: const and function declarations, if
  // statements whose branches return, and a final return. Function
  // declarations are hoisted, so they may also follow the return, as helpers
  // often do in JavaScript.
  //
  // The body of a script that defines names has only declarations, and gives
  // the list of its bindings rather than a block.
  //
  // An if statement without an else splits the body into segments. The
  // statements after it only run when its condition is false, so the next
  // segment becomes the third argument of its IF, in a LET of its own. That
  // keeps every calculation in the branch where the source runs it.
  lowerBody(statements, scope, context) {
    const errorsBefore = this.diagnostics.errorCount;
    const segments = [newSegment(statements[0])];
    const bindings = [];
    const pending = [];
    const inspect = [];
    let terminal;

    const list = [...statements];
    for (let i = 0; i < list.length; i++) {
      const statement = list[i];
      if (terminal && statement.type !== 'FunctionDeclaration' && statement.type !== 'EmptyStatement') {
        this.diagnostics.error(
          'unreachable-code',
          'This code comes after the return statement, so it never runs.',
          statement.loc,
          'Move it above the return, or remove it.',
        );
        continue;
      }
      const segment = segments.at(-1);
      switch (statement.type) {
        case 'VariableDeclaration':
          // After reporting let, var or destructuring, the names are still
          // declared, so their uses do not add "not declared" errors.
          if (statement.kind !== 'const') {
            this.unsupported(
              statement,
              `\`${statement.kind}\` declarations are not supported.`,
              'Use const. Bindings cannot be reassigned.',
            );
          }
          for (const declarator of statement.declarations) {
            if (declarator.id.type !== 'Identifier') {
              this.unsupported(declarator.id, 'Destructuring is not supported.', 'Declare each value with its own const.');
              for (const id of patternIdentifiers(declarator.id)) this.declare(scope, id, 'const', bindings.length);
              if (declarator.init) inspect.push(() => this.lowerExpression(declarator.init, scope));
              continue;
            }
            const binding = this.declare(scope, declarator.id, 'const', bindings.length);
            if (!binding) continue;
            binding.segment = segments.length - 1;
            if (statement.kind === 'const') binding.init = declarator.init;
            if (isFunctionNode(declarator.init)) {
              Object.assign(binding, parameterCounts(declarator.init));
              binding.fnNode = declarator.init;
            }
            binding.siblings = bindings;
            bindings.push(binding);
            pending.push({ binding, node: declarator.init });
          }
          break;
        case 'FunctionDeclaration': {
          const binding = this.declare(scope, statement.id, 'function', bindings.length);
          if (!binding) break;
          binding.segment = 0;
          Object.assign(binding, parameterCounts(statement));
          binding.fnNode = statement;
          binding.siblings = bindings;
          bindings.push(binding);
          pending.push({ binding, node: statement });
          break;
        }
        case 'ReturnStatement':
          terminal = statement;
          break;
        case 'IfStatement':
          if (alwaysReturns(statement)) {
            terminal = statement;
            break;
          }
          // The consequent returns, or is reported when it is lowered. The
          // rest of the body is what runs when the condition is false.
          segment.guard = statement;
          segments.push(newSegment(list[i + 1]));
          if (statement.alternate?.type === 'IfStatement') {
            // if (a) return x; else if (b) ... reads as if (a) return x; if (b) ...
            list.splice(i + 1, 0, statement.alternate);
            segments.at(-1).start = statement.alternate.loc.start;
          } else if (statement.alternate) {
            inspect.push(() => this.lowerBranch(statement.alternate, scope));
          }
          break;
        case 'EmptyStatement':
          break;
        case 'ExpressionStatement': {
          if (statement.directive) break;
          const type = statement.expression.type;
          const [message, hint] = type === 'AssignmentExpression' || type === 'UpdateExpression'
            ? EXPRESSIONS[type]
            : ['An expression statement has no effect.', 'Bind the value with const, or return it.'];
          this.unsupported(statement, message, hint);
          inspect.push(() => this.inspectStatement(statement, scope));
          break;
        }
        default: {
          const [message, hint] = STATEMENTS[statement.type] ?? [`${statement.type} is not supported.`];
          this.unsupported(statement, message, hint);
          inspect.push(() => this.inspectStatement(statement, scope));
        }
      }
    }

    // Definitions are workbook names, so uses of them, including their own
    // uses in recursion, are written as the name. The caller takes the
    // bindings from here.
    const defining = context.kind === 'definitions';
    if (defining) for (const binding of bindings) binding.definition = true;

    for (const { binding, node } of pending) {
      if (!node) binding.value = ERROR; // let x; already reported
      else if (node.type === 'FunctionDeclaration' || isFunctionNode(node)) binding.value = this.lowerFunction(node, scope, binding.name, binding);
      else binding.value = this.lowerExpression(node, scope);
    }

    if (defining) {
      for (const check of inspect) check();
      return bindings;
    }

    for (const segment of segments) {
      if (!segment.guard) continue;
      segment.test = this.lowerCondition(segment.guard.test, scope);
      segment.consequent = this.lowerBranch(segment.guard.consequent, scope);
    }

    let result = ERROR;
    if (!terminal) {
      this.reportMissingReturn(statements, context, segments.at(-2)?.guard);
    } else if (terminal.type === 'IfStatement') {
      result = {
        kind: 'call',
        name: 'IF',
        args: [this.lowerCondition(terminal.test, scope), this.lowerBranch(terminal.consequent, scope), this.lowerBranch(terminal.alternate, scope)],
        loc: terminal.loc,
      };
    } else if (!terminal.argument) {
      this.diagnostics.error('missing-return', 'The return statement needs a value.', terminal.loc);
    } else {
      result = this.lowerExpression(terminal.argument, scope);
    }
    for (const check of inspect) check();

    if (segments.length > 1) this.placeInSegments(bindings, segments, result);

    // An error can hide a use, for example inside syntax that was reported
    // rather than lowered, so a scope with errors gets no unused warnings.
    if (this.diagnostics.errorCount === errorsBefore) {
      for (const binding of bindings) {
        if (binding.refs === 0) {
          this.diagnostics.warning('unused-binding', `\`${binding.name}\` is declared but never used.`, binding.loc);
        }
      }
    }

    // Build the nested blocks from the innermost segment outwards.
    let block;
    for (let i = segments.length - 1; i >= 0; i--) {
      const segment = segments[i];
      block = {
        kind: 'block',
        bindings: bindings.filter((binding) => binding.segment === i),
        result: segment.guard
          ? { kind: 'call', name: 'IF', args: [segment.test, segment.consequent, block], loc: segment.guard.loc }
          : result,
        loc: i === 0 ? context.node.loc : { start: segment.start ?? context.node.loc.end, end: context.node.loc.end },
      };
    }
    return block;
  }

  // The value of one branch of an if statement: a return, or a block with its
  // own declarations that ends with one.
  lowerBranch(node, scope) {
    if (node.type === 'ReturnStatement') {
      if (node.argument) return this.lowerExpression(node.argument, scope);
      this.diagnostics.error('missing-return', 'The return statement needs a value.', node.loc);
      return ERROR;
    }
    const body = node.type === 'BlockStatement' ? node.body : [node];
    return this.lowerBody(body, new Scope(scope, scope.owner), { kind: 'branch', node });
  }

  // Each segment of a body becomes its own LET, nested inside the IF of the
  // segment before it, so a name bound in a later segment cannot be seen from
  // an earlier one. In JavaScript, reading such a name before its declaration
  // has run throws, so those reads are reported.
  //
  // A const stays in the segment that declares it. A function moves to the
  // first segment where every const it reads, directly or through other
  // functions, exists: a function declaration is hoisted to the first segment
  // when it reads none.
  placeInSegments(bindings, segments, result) {
    const members = new Set(bindings);
    const isLambda = (binding) => binding.value.kind === 'lambda';
    const lambdaRefs = new Map();
    const cause = new Map();
    for (const binding of bindings) {
      if (isLambda(binding)) lambdaRefs.set(binding, collectLocals(binding.value.body, members));
    }
    for (let changed = true; changed;) {
      changed = false;
      for (const [binding, refs] of lambdaRefs) {
        for (const { binding: target } of refs) {
          if (target.segment > binding.segment) {
            binding.segment = target.segment;
            cause.set(binding, cause.get(target) ?? target);
            changed = true;
          }
        }
      }
    }

    const check = (node, segment) => {
      for (const { binding, loc } of collectLocals(node, members)) {
        if (binding.segment <= segment) continue;
        const missing = cause.get(binding) ?? binding;
        const through = missing === binding ? '' : ` through the call to \`${binding.name}\``;
        const guard = segments[segment].guard;
        this.diagnostics.error(
          'used-before-declaration',
          `\`${missing.name}\` is used${through} before its declaration has run.`,
          loc,
          `Code after the \`if\` on line ${guard.loc.start.line} only runs when its condition is false. Declare \`${missing.name}\` above that \`if\`.`,
        );
      }
    };
    for (const binding of bindings) {
      if (!isLambda(binding)) check(binding.value, binding.segment);
    }
    segments.forEach((segment, i) => {
      if (segment.guard) {
        check(segment.test, i);
        check(segment.consequent, i);
      }
    });
    check(result, segments.length - 1);
  }

  reportMissingReturn(statements, context, guard) {
    if (guard) {
      const subject = {
        script: 'the script',
        function: context.name ? `function \`${context.name}\`` : 'the function',
        branch: 'this branch',
      }[context.kind];
      this.diagnostics.error(
        'missing-return',
        `When this condition is false, ${subject} ends without returning a value.`,
        guard.test.loc,
        'Add a return after the `if` for when the condition is false, for example: return "";',
      );
    } else if (context.kind === 'script') {
      const last = statements.at(-1);
      const loc = last ? pointLoc(last.loc.end) : pointLoc({ line: 1, column: 0 });
      this.diagnostics.error(
        'missing-return',
        'The script must end with a return statement.',
        loc,
        'Return the value the cell should show, for example: return total; or declare names with const and function to define them for the Name Manager.',
      );
    } else {
      const end = context.node.loc.end;
      const loc = context.node.type === 'BlockStatement'
        ? { start: { line: end.line, column: end.column - 1 }, end }
        : context.node.loc;
      const message = context.kind === 'branch'
        ? 'This branch of the `if` statement must end with a return statement.'
        : `${context.name ? `Function \`${context.name}\`` : 'This function'} must end with a return statement.`;
      this.diagnostics.error('missing-return', message, loc);
    }
  }

  // Lowers what an unsupported statement holds, only to report the problems
  // inside it and to count the names it uses. The statement itself has been
  // reported, so the statements nested in it are not reported again, and
  // neither are the assignments and declarations a loop needs.
  inspectStatement(statement, scope) {
    const inner = new Scope(scope, scope.owner);
    const declare = (pattern) => {
      for (const id of patternIdentifiers(pattern)) {
        if (!inner.bindings.has(id.name)) this.declare(inner, id, 'const', 0);
      }
    };
    const expression = (node) => {
      if (!node) return;
      switch (node.type) {
        case 'AssignmentExpression':
          if (node.left.type === 'Identifier') {
            const binding = inner.lookup(node.left.name);
            if (binding) binding.refs++;
          } else {
            expression(node.left);
          }
          expression(node.right);
          break;
        case 'UpdateExpression':
          expression(node.argument);
          break;
        case 'VariableDeclaration':
          visit(node);
          break;
        default:
          this.lowerExpression(node, inner);
      }
    };
    const visit = (node) => {
      if (!node) return;
      switch (node.type) {
        case 'VariableDeclaration':
          for (const declarator of node.declarations) declare(declarator.id);
          for (const declarator of node.declarations) expression(declarator.init);
          break;
        case 'FunctionDeclaration':
          declare(node.id);
          this.lowerFunction(node, inner, node.id.name);
          break;
        case 'BlockStatement':
          node.body.forEach(visit);
          break;
        case 'ExpressionStatement':
          expression(node.expression);
          break;
        case 'ReturnStatement':
        case 'ThrowStatement':
          expression(node.argument);
          break;
        case 'IfStatement':
          expression(node.test);
          visit(node.consequent);
          visit(node.alternate);
          break;
        case 'ForStatement':
          expression(node.init);
          expression(node.test);
          expression(node.update);
          visit(node.body);
          break;
        case 'ForInStatement':
        case 'ForOfStatement':
          if (node.left.type === 'VariableDeclaration') node.left.declarations.forEach((declarator) => declare(declarator.id));
          else expression(node.left);
          expression(node.right);
          visit(node.body);
          break;
        case 'WhileStatement':
        case 'DoWhileStatement':
          expression(node.test);
          visit(node.body);
          break;
        case 'SwitchStatement':
          expression(node.discriminant);
          for (const switchCase of node.cases) {
            expression(switchCase.test);
            switchCase.consequent.forEach(visit);
          }
          break;
        case 'TryStatement':
          visit(node.block);
          if (node.handler?.param) declare(node.handler.param);
          visit(node.handler?.body);
          visit(node.finalizer);
          break;
        case 'LabeledStatement':
          visit(node.body);
          break;
        case 'WithStatement':
          expression(node.object);
          visit(node.body);
          break;
        default:
          break;
      }
    };
    visit(statement);
  }

  // binding is the local function being lowered, if it has one. A copy
  // written for tables has binding.tables, which maps parameter positions to
  // table names: those parameters are not LAMBDA parameters, and read as the
  // table.
  lowerFunction(node, scope, name, binding) {
    if (!binding) return this.lowerFunctionBody(node, scope, name, undefined);
    const previous = this.currentFunction;
    this.currentFunction = binding;
    try {
      return this.lowerFunctionBody(node, scope, name, binding.tables);
    } finally {
      this.currentFunction = previous;
    }
  }

  lowerFunctionBody(node, scope, name, tables) {
    if (node.async || node.generator) {
      return this.unsupported(node, 'Async functions and generators are not supported.');
    }
    if (node.type === 'FunctionExpression' && node.id) {
      return this.unsupported(node.id, 'Named function expressions are not supported.', 'Use a function declaration, or drop the name.');
    }

    const lambda = { kind: 'lambda', params: [], body: null, name, loc: node.loc };
    const inner = new Scope(scope, lambda);
    const defaults = [];
    let firstDefault;
    for (const param of node.params) {
      if (param.type === 'AssignmentPattern' && param.left.type === 'Identifier') {
        firstDefault ??= param.left;
        const binding = this.lowerDefaultParameter(param, inner, lambda);
        if (binding) defaults.push(binding);
        continue;
      }
      if (param.type !== 'Identifier') {
        const message = param.type === 'RestElement' ? 'Rest parameters are not supported.' : 'Destructuring parameters are not supported.';
        this.unsupported(param, message);
        for (const id of patternIdentifiers(param)) this.declare(inner, id, 'param', lambda.params.length);
        continue;
      }
      if (firstDefault) {
        this.unsupported(
          param,
          `\`${param.name}\` has no default value, so it cannot follow \`${firstDefault.name}\`, which has one.`,
          `A call can only leave out its last arguments. Move \`${param.name}\` before the parameters with defaults, or give it a default too.`,
        );
      }
      const binding = this.declare(inner, param, 'param', lambda.params.length);
      const table = tables?.get(node.params.indexOf(param));
      if (binding && table) binding.table = table;
      else if (binding) lambda.params.push(binding);
    }
    if (node.params.length > LIMITS.lambdaParameters) {
      this.diagnostics.error(
        'too-many-parameters',
        `A LAMBDA can take at most ${LIMITS.lambdaParameters} parameters; this function has ${node.params.length}.`,
        node.loc,
      );
    }

    if (node.expression) {
      lambda.body = { kind: 'block', bindings: [], result: this.lowerExpression(node.body, inner), loc: node.body.loc };
    } else {
      lambda.body = this.lowerBody(node.body.body, inner, { kind: 'function', name, node: node.body });
    }
    // The defaults come first in the body's LET, before anything that reads them.
    if (defaults.length > 0 && lambda.body.kind === 'block') lambda.body.bindings.unshift(...defaults);
    return lambda;
  }

  // A parameter with a default value is an optional LAMBDA parameter,
  // written [name], and the body reads it through a LET step that applies the
  // default when a call leaves the argument out:
  //
  //   LAMBDA(price, [rate], LET(rate_2, IF(ISOMITTED(rate), 0.05, rate), ...))
  //
  // The step reads as a parameter, so the compiler assumes nothing about its
  // value from the default. As in JavaScript, the default may read the
  // parameters before it but not those after it or the body's declarations.
  lowerDefaultParameter(param, scope, lambda) {
    const id = param.left;
    const fallback = this.lowerExpression(param.right, scope);
    const binding = this.declare(scope, id, 'param', lambda.params.length);
    if (!binding) return undefined;
    const optional = { name: id.name, kind: 'param', owner: lambda, order: lambda.params.length, value: null, arity: null, refs: 0, loc: id.loc, excelName: null, optional: true };
    lambda.params.push(optional);
    const argument = () => ({ kind: 'local', binding: optional, loc: id.loc });
    const omitted = { kind: 'call', name: 'ISOMITTED', args: [argument()], loc: id.loc };
    binding.value = { kind: 'call', name: 'IF', args: [omitted, fallback, argument()], loc: param.loc };
    return binding;
  }

  lowerExpression(node, scope, context = {}) {
    switch (node.type) {
      case 'Literal':
        return this.lowerLiteral(node);
      case 'TemplateLiteral':
        if (node.expressions.length > 0) {
          return this.unsupported(node, 'Template literals with ${} placeholders are not supported.', 'Use CONCAT(...) to join text.');
        }
        return this.lowerText(node.quasis[0].value.cooked, node);
      case 'Identifier':
        return this.lowerIdentifier(node, scope, context);
      case 'BinaryExpression':
        return this.lowerBinary(node, scope);
      case 'LogicalExpression':
        return this.lowerLogical(node, scope);
      case 'UnaryExpression':
        return this.lowerUnary(node, scope);
      case 'ConditionalExpression':
        return {
          kind: 'call',
          name: 'IF',
          args: [this.lowerCondition(node.test, scope), this.lowerExpression(node.consequent, scope), this.lowerExpression(node.alternate, scope)],
          loc: node.loc,
        };
      case 'CallExpression':
        return this.lowerCall(node, scope);
      case 'ArrowFunctionExpression':
      case 'FunctionExpression':
        return this.lowerFunction(node, scope);
      case 'ArrayExpression':
        return this.lowerArray(node, scope);
      case 'MemberExpression':
        if (context.asArgument) {
          const name = dottedName(node);
          const fn = name && !scope.lookup(rootName(node)) && lookupExcelFunction(name);
          if (fn) return { kind: 'builtin', name: fn, loc: node.loc };
        }
        return this.lowerMember(node, scope);
      default: {
        const [message, hint] = EXPRESSIONS[node.type] ?? [`${node.type} is not supported.`];
        return this.unsupported(node, message, hint);
      }
    }
  }

  // table.Column and table["Column"] read a column of a table that a const
  // names with ref, as ref("Table[Column]") would. Inside a function, a
  // parameter holds a value rather than a table, so it has no columns to name.
  //
  // table[name], with a name calculated in Excel, looks the column up among
  // the table's headers. INDEX of a range returns a range, so the result can
  // go where Excel requires one, as in SUMIFS.
  lowerMember(node, scope) {
    const object = node.object;
    const table = !node.optional && this.tableName(object, scope);
    if (table) {
      const column = node.computed ? this.constantText(node.property, scope) : node.property.name;
      if (column !== undefined) {
        if (object.type === 'Identifier') scope.lookup(object.name).refs++;
        if (node.computed && node.property.type === 'Identifier') scope.lookup(node.property.name).refs++;
        return this.lowerReferenceText(`${table}[${columnSpecifier(column)}]`, node.property, node);
      }
      // ledger[DR] with no DR declared is most likely meant as ledger["DR"].
      const meantAsText = node.property.type === 'Identifier' && !scope.lookup(node.property.name);
      if (!meantAsText) {
        if (object.type === 'Identifier') scope.lookup(object.name).refs++;
        const name = this.lowerExpression(node.property, scope);
        const headers = this.lowerReferenceText(`${table}[#Headers]`, node.property, node);
        const position = { kind: 'call', name: 'XMATCH', args: [name, headers], loc: node.property.loc };
        const tableRef = this.lowerReferenceText(table, object, object);
        return { kind: 'call', name: 'INDEX', args: [tableRef, { kind: 'num', value: 0 }, position], loc: node.loc };
      }
      if (node.property.type === 'Identifier') {
        const name = object.type === 'Identifier' ? object.name : `ref("${table}")`;
        const column = node.property.name;
        return this.unsupported(
          node,
          `\`${column}\` is not declared, so \`${name}[${column}]\` has no column name to read.`,
          `To read the ${column} column, write ${name}.${column}, ${name}["${column}"], or ref("${table}[${column}]"). To name the column with a value, declare \`${column}\`.`,
        );
      }
    }
    if (object.type === 'Identifier' && scope.lookup(object.name)?.kind === 'param') {
      const binding = scope.lookup(object.name);
      binding.refs++;
      if (this.definesNames) return this.lowerParameterColumn(node, scope, binding);
      const report = () => this.unsupported(
        node,
        'A parameter\'s columns can only be read when the function is given a table, and here it is given another value.',
        'Pass ref("Table") or a const bound to it, and the compiler writes a copy of the function that reads that table. Calling the function some other way, or passing it as a value, uses it without a table.',
      );
      this.deferredErrors.push({ owner: this.currentFunction, report });
      return ERROR;
    }
    return this.unsupported(node, 'Property access is not supported.');
  }

  // A function defined for the Name Manager is called from other formulas,
  // so it cannot be written for the tables they pass. A parameter's column is
  // looked up among the headers in the row above the range the call passes,
  // which is the header row when the call passes a table such as CADLedger.
  // OFFSET is the only way to reach that row, and it is volatile: Excel
  // recalculates a formula that calls the function after every change.
  lowerParameterColumn(node, scope, binding) {
    const name = node.computed ? this.lowerExpression(node.property, scope) : { kind: 'str', value: node.property.name, loc: node.property.loc };
    const range = () => ({ kind: 'local', binding, loc: node.object.loc });
    const number = (value) => ({ kind: 'num', value });
    const headers = { kind: 'call', name: 'OFFSET', args: [range(), number(-1), number(0), number(1)], loc: node.object.loc };
    const position = { kind: 'call', name: 'XMATCH', args: [name, headers], loc: node.property.loc };
    return { kind: 'call', name: 'INDEX', args: [range(), number(0), position], loc: node.loc };
  }

  // The text of a text literal, or of a const bound to one.
  constantText(node, scope, seen = new Set()) {
    if (node.type !== 'Identifier') return textValue(node);
    const binding = scope.lookup(node.name);
    if (binding?.kind !== 'const' || !binding.init || seen.has(binding)) return undefined;
    seen.add(binding);
    return this.constantText(binding.init, binding.scope, seen);
  }

  // The table or workbook name that a node refers to: a const bound to
  // ref("Name"), or the call ref("Name") itself.
  tableName(node, scope) {
    let call = node;
    if (node.type === 'Identifier') {
      const binding = scope.lookup(node.name);
      if (binding?.table) return binding.table;
      if (binding?.kind === 'workbook') return binding.importedTable;
      if (binding?.kind !== 'const' || !binding.init) return undefined;
      call = binding.init;
      scope = binding.scope;
    }
    if (call.type !== 'CallExpression' || call.callee.type !== 'Identifier' || call.callee.name !== 'ref' || scope.lookup('ref')) {
      return undefined;
    }
    const text = call.arguments.length === 1 ? textValue(call.arguments[0]) : undefined;
    const parsed = text === undefined ? undefined : parseReference(text);
    return parsed?.ok && parsed.names.length === 1 && parsed.names[0] === text ? text : undefined;
  }

  // What the compiler can tell about the value of an expression without
  // calculating it: 'text', 'number', 'boolean', 'null', or undefined when it
  // cannot tell. A const is followed to its initializer.
  //
  // In JavaScript, + joins when either operand is text, so a + with a text
  // operand is a join and its value is text. Otherwise it adds, and Excel's +
  // gives a number or an error.
  kindOf(node, scope, seen = new Set()) {
    switch (node.type) {
      case 'Literal':
        if (node.value === null && !node.regex) return 'null';
        return { string: 'text', number: 'number', boolean: 'boolean' }[typeof node.value];
      case 'TemplateLiteral':
        return 'text';
      case 'Identifier': {
        const binding = scope.lookup(node.name);
        if (!binding) return node.name === 'undefined' ? 'null' : undefined;
        if (binding.kind !== 'const' || !binding.init || seen.has(binding)) return undefined;
        seen.add(binding);
        return this.kindOf(binding.init, binding.scope, seen);
      }
      case 'BinaryExpression': {
        // A chain such as a + b + c nests to the left; walk it with a loop.
        while (node.type === 'BinaryExpression' && node.operator === '+') {
          if (this.kindOf(node.right, scope, seen) === 'text') return 'text';
          node = node.left;
        }
        if (node.type !== 'BinaryExpression') return this.kindOf(node, scope, seen) === 'text' ? 'text' : 'number';
        if (COMPARISONS.has(node.operator)) return 'boolean';
        return ARITHMETIC.has(node.operator) ? 'number' : undefined;
      }
      case 'UnaryExpression':
        return { '!': 'boolean', '-': 'number' }[node.operator];
      case 'LogicalExpression':
      case 'ConditionalExpression': {
        const [a, b] = node.type === 'LogicalExpression' ? [node.left, node.right] : [node.consequent, node.alternate];
        const kind = this.kindOf(a, scope, seen);
        return node.operator !== '??' && kind === this.kindOf(b, scope, seen) ? kind : undefined;
      }
      case 'CallExpression': {
        const name = dottedName(node.callee);
        if (!name || scope.lookup(rootName(node.callee))) return undefined;
        const fn = lookupExcelFunction(name);
        if (BOOLEAN_FUNCTIONS.has(fn)) return 'boolean';
        return NUMBER_FUNCTIONS.has(fn) ? 'number' : undefined;
      }
      default:
        return undefined;
    }
  }

  // An expression used for its truthiness: the test of if, ?: and !, and the
  // operands of && and || there. Excel's IF treats numbers and booleans as
  // JavaScript does, but returns #VALUE! for text, including the "" that null
  // becomes. A value that may be text is tested as JavaScript would test it.
  lowerCondition(node, scope) {
    if (node.type === 'LogicalExpression' && node.operator !== '??') {
      const left = this.lowerCondition(node.left, scope);
      const right = this.lowerCondition(node.right, scope);
      const args = node.operator === '&&' ? [left, right, FALSE_NODE] : [left, TRUE_NODE, right];
      return { kind: 'call', name: 'IF', args, loc: node.loc };
    }
    const value = this.lowerExpression(node, scope);
    const kind = this.kindOf(node, scope);
    if (kind === 'boolean' || kind === 'number') return value;
    return bindValue('test', value, scope, node.loc, truthy);
  }

  // a && b and a || b return one of their operands, as in JavaScript, and
  // only calculate b when a does not decide the result. IF does both: with a
  // single condition it calculates only the branch it picks, and with an
  // array it picks element by element. a ?? b treats "" as null.
  lowerLogical(node, scope) {
    const right = () => this.lowerExpression(node.right, scope);
    const leftKind = this.kindOf(node.left, scope);
    if (node.operator !== '??' && leftKind === 'boolean') {
      const left = this.lowerExpression(node.left, scope);
      const args = node.operator === '&&' ? [left, right(), FALSE_NODE] : [left, TRUE_NODE, right()];
      return { kind: 'call', name: 'IF', args, loc: node.loc };
    }
    return bindValue('operand', this.lowerExpression(node.left, scope), scope, node.loc, (left) => {
      const test = node.operator === '??'
        ? { kind: 'binary', op: '=', left, right: { kind: 'str', value: '' } }
        : leftKind === 'number' ? left : truthy(left);
      // a || b keeps a when it is truthy; a && b and a ?? b keep it otherwise.
      const args = node.operator === '||' ? [test, left, right()] : [test, right(), left];
      return { kind: 'call', name: 'IF', args, loc: node.loc };
    });
  }

  lowerLiteral(node) {
    if (node.regex) {
      return this.unsupported(
        node,
        'Regular expression literals are not supported.',
        'Pass the pattern as text to REGEXTEST, REGEXEXTRACT, or REGEXREPLACE.',
      );
    }
    if (node.bigint !== undefined) return this.unsupported(node, 'BigInt literals are not supported.');
    switch (typeof node.value) {
      case 'number':
        if (!Number.isFinite(node.value)) {
          this.diagnostics.error('invalid-number', 'This number is too large for Excel.', node.loc);
          return ERROR;
        }
        return { kind: 'num', value: node.value, loc: node.loc };
      case 'string':
        return this.lowerText(node.value, node);
      case 'boolean':
        return { kind: 'bool', value: node.value, loc: node.loc };
      default:
        return nullNode(node);
    }
  }

  lowerText(value, node) {
    if (value.length > LIMITS.textLiteral) {
      this.diagnostics.error(
        'text-too-long',
        `Text in an Excel formula is limited to ${LIMITS.textLiteral} characters; this text has ${value.length}.`,
        node.loc,
        'Split the text into shorter pieces and join them with CONCAT(...).',
      );
    }
    return { kind: 'str', value, loc: node.loc };
  }

  lowerIdentifier(node, scope, context) {
    const binding = scope.lookup(node.name);
    if (binding?.table) {
      binding.refs++;
      return this.lowerReferenceText(binding.table, node, node);
    }
    if (binding && isWorkbookName(binding)) {
      binding.refs++;
      return workbookReference(binding, node);
    }
    if (binding) {
      binding.refs++;
      if (binding.fnNode) this.functionUses.push([this.currentFunction, binding]);
      return { kind: 'local', binding, loc: node.loc };
    }
    const fn = lookupExcelFunction(node.name);
    if (fn && context.asArgument && fn !== 'LET' && fn !== 'LAMBDA') {
      return { kind: 'builtin', name: fn, loc: node.loc };
    }
    if (node.name === 'undefined') return nullNode(node);
    if (fn) {
      const literal = { TRUE: 'true', FALSE: 'false' }[fn];
      this.diagnostics.error(
        'function-as-value',
        `\`${node.name}\` is an Excel function; call it as ${fn}(...).`,
        node.loc,
        literal && `For the boolean value, write \`${literal}\`.`,
      );
    } else if (node.name === 'ref') {
      this.diagnostics.error('invalid-reference', 'ref must be called with reference text, as in ref("A1:B10").', node.loc);
    } else {
      const hint = {
        NaN: 'Excel has no NaN value. Use NA() for a missing number.',
        Infinity: 'Excel has no infinite numbers.',
      }[node.name] ?? `Declare it with const, or use ref("${node.name}") for a workbook name.`;
      this.diagnostics.error('unknown-identifier', `\`${node.name}\` is not declared.`, node.loc, hint);
    }
    return ERROR;
  }

  // A chain such as a + b + c nests to the left. It is walked with a loop so
  // that a long chain does not use a stack frame per operator.
  lowerBinary(node, scope) {
    const chain = [];
    let innermost = node;
    while (innermost.type === 'BinaryExpression') {
      chain.push(innermost);
      innermost = innermost.left;
    }
    let result = this.lowerExpression(innermost, scope);
    let leftKind = this.kindOf(innermost, scope);
    for (const current of chain.reverse()) {
      let op = BINARY_OPERATORS[current.operator];
      const rightKind = this.kindOf(current.right, scope);
      if (!op) {
        result = this.unsupported(current, `The ${current.operator} operator is not supported.`, BINARY_HINTS[current.operator]);
      } else if (current.operator === '+' && (leftKind === 'text' || rightKind === 'text')) {
        op = '&';
      } else if ((ARITHMETIC.has(current.operator) || current.operator === '+') && (leftKind === 'null' || rightKind === 'null')) {
        // Only the innermost operand can be null: every later left operand
        // is the result of an operator.
        this.reportNullArithmetic(leftKind === 'null' ? innermost : current.right);
        result = ERROR;
      }
      const right = this.lowerExpression(current.right, scope);
      if (result !== ERROR) result = { kind: 'binary', op, left: result, right, loc: current.loc };
      leftKind = !op ? undefined : op === '&' ? 'text' : COMPARISONS.has(current.operator) ? 'boolean' : 'number';
    }
    return result;
  }

  reportNullArithmetic(node) {
    this.diagnostics.error(
      'null-arithmetic',
      'null has no numeric value in Excel, so this calculation would be #VALUE!.',
      node.loc,
      'Use 0 in place of null, or test for it first, as in x === null ? 0 : x.',
    );
  }

  lowerUnary(node, scope) {
    switch (node.operator) {
      case '-':
        if (this.kindOf(node.argument, scope) === 'null') {
          this.reportNullArithmetic(node.argument);
          return ERROR;
        }
        return { kind: 'neg', operand: this.lowerExpression(node.argument, scope), loc: node.loc };
      case '!':
        return { kind: 'call', name: 'NOT', args: [this.lowerCondition(node.argument, scope)], loc: node.loc };
      case '+':
        return this.unsupported(node, 'Unary + is not supported.', 'Use VALUE(x) to convert text to a number, or N(x).');
      default:
        return this.unsupported(node, `The ${node.operator} operator is not supported.`);
    }
  }

  lowerArguments(node, scope) {
    return node.arguments.map((arg) =>
      arg.type === 'SpreadElement'
        ? this.unsupported(arg, 'Spread arguments are not supported.')
        : this.lowerExpression(arg, scope, { asArgument: true }),
    );
  }

  lowerCall(node, scope) {
    if (node.optional) return this.unsupported(node, 'Optional calls are not supported.');
    const callee = node.callee;

    if (callee.type === 'Identifier') {
      const binding = scope.lookup(callee.name);
      if (binding && isWorkbookName(binding)) {
        // A workbook LAMBDA receives tables as they are; one defined here
        // finds their columns by header (see lowerParameterColumn).
        binding.refs++;
        const args = this.lowerArguments(node, scope);
        this.checkArity(binding.name, binding, args.length, node);
        return { kind: 'apply', callee: workbookReference(binding, callee), args, loc: node.loc };
      }
      if (binding) {
        binding.refs++;
        const tables = this.tablesPassed(binding, node, scope);
        if (tables.size > 0) return this.lowerSpecializedCall(binding, tables, node, scope);
        if (binding.fnNode) this.functionUses.push([this.currentFunction, binding]);
        const args = this.lowerArguments(node, scope);
        this.checkArity(binding.name, binding, args.length, node);
        return { kind: 'apply', callee: { kind: 'local', binding, loc: callee.loc }, args, loc: node.loc };
      }
      if (callee.name === 'ref') return this.lowerReference(node);
      return this.lowerExcelCall(callee.name, callee, node, scope);
    }

    if (callee.type === 'MemberExpression') {
      const name = dottedName(callee);
      if (name && !scope.lookup(rootName(callee))) return this.lowerExcelCall(name, callee, node, scope);
      return this.unsupported(callee, 'Property access and method calls are not supported.');
    }

    let target;
    if (callee.type === 'CallExpression' && callee.callee.type === 'Identifier' && callee.callee.name === 'ref' && !scope.lookup('ref')) {
      target = this.lowerReference(callee);
    } else if (isFunctionNode(callee)) {
      target = this.lowerFunction(callee, scope);
      this.checkArity('This function', parameterCounts(callee), node.arguments.length, node);
    } else {
      return this.unsupported(callee, 'Only local functions, Excel functions, and ref("Name") can be called.');
    }
    return { kind: 'apply', callee: target, args: this.lowerArguments(node, scope), loc: node.loc };
  }

  // The arguments of a call that are tables, by position, where the function
  // reads columns from that parameter: those calls use a copy of the function
  // written for the tables.
  tablesPassed(binding, node, scope) {
    const tables = new Map();
    if (!binding.fnNode || node.arguments.some((arg) => arg.type === 'SpreadElement')) return tables;
    node.arguments.forEach((arg, i) => {
      if (i >= binding.fnNode.params.length) return;
      const table = this.tableName(arg, scope);
      if (table && this.readsColumns(binding.fnNode, i, binding.scope)) tables.set(i, table);
    });
    return tables;
  }

  lowerSpecializedCall(binding, tables, node, scope) {
    this.checkArity(binding.name, binding, node.arguments.length, node);
    const copy = this.specialize(binding, tables);
    copy.refs++;
    this.functionUses.push([this.currentFunction, copy]);
    const args = [];
    node.arguments.forEach((arg, i) => {
      if (!tables.has(i)) args.push(this.lowerExpression(arg, scope, { asArgument: true }));
      else if (arg.type === 'Identifier') scope.lookup(arg.name).refs++;
    });
    return { kind: 'apply', callee: { kind: 'local', binding: copy, loc: node.callee.loc }, args, loc: node.loc };
  }

  // The copy of a function for these tables, bound next to the function. A
  // call inside the copy that passes the same tables on gets its own copy in
  // turn.
  specialize(original, tables) {
    const key = [...tables].map(([i, table]) => `${i}:${table.toUpperCase()}`).join(',');
    if (!original.specializations) {
      original.specializations = new Map();
      this.specialized.push(original);
    }
    let copy = original.specializations.get(key);
    if (copy) return copy;
    copy = {
      ...original,
      value: null,
      arity: original.arity - tables.size,
      minArity: original.minArity - tables.size,
      refs: 0,
      excelName: null,
      tables,
      specializations: undefined,
    };
    original.specializations.set(key, copy);
    original.siblings.push(copy);
    copy.value = this.lowerFunction(original.fnNode, original.scope, original.name, copy);
    return copy;
  }

  // True when a function reads columns from its parameter at this position,
  // or passes the parameter on to a function that does. It looks at the
  // syntax, before the function is lowered; scope resolves the functions it
  // calls that it does not declare itself.
  readsColumns(fnNode, index, scope) {
    const key = `${fnNode.start}:${index}`;
    const cache = this.tableParameterCache;
    if (cache.has(key)) return cache.get(key);
    cache.set(key, false); // a function that passes the parameter to itself
    const param = fnNode.params[index];
    if (param?.type !== 'Identifier') return false;
    const name = param.name;
    const own = new Map();
    for (const statement of fnNode.body.type === 'BlockStatement' ? fnNode.body.body : []) {
      if (statement.type === 'FunctionDeclaration') own.set(statement.id.name, statement);
      if (statement.type === 'VariableDeclaration') {
        for (const declarator of statement.declarations) {
          if (declarator.id.type === 'Identifier' && isFunctionNode(declarator.init)) own.set(declarator.id.name, declarator.init);
        }
      }
    }
    const resolve = (callee) => own.get(callee) ?? scope.lookup(callee)?.fnNode;
    const found = someNode(fnNode.body, (node) => {
      if (isFunctionNode(node) || node.type === 'FunctionDeclaration') {
        return node.params.some((other) => other.type === 'Identifier' && other.name === name) ? 'skip' : false;
      }
      if (node.type === 'MemberExpression' && node.object.type === 'Identifier' && node.object.name === name) return true;
      if (node.type === 'CallExpression' && node.callee.type === 'Identifier') {
        const target = resolve(node.callee.name);
        return Boolean(target) && node.arguments.some(
          (arg, i) => arg.type === 'Identifier' && arg.name === name && this.readsColumns(target, i, scope),
        );
      }
      return false;
    });
    cache.set(key, found);
    return found;
  }

  // counts is { arity, minArity }: a binding, or parameterCounts of a
  // function. A call may leave out the arguments of parameters with defaults.
  checkArity(name, { arity, minArity = arity }, actual, node) {
    if (arity === null || (actual >= minArity && actual <= arity)) return;
    const label = name === 'This function' ? name : `\`${name}\``;
    const expected = minArity === arity ? `${arity}` : `${minArity} to ${arity}`;
    this.diagnostics.error(
      'argument-count',
      `${label} takes ${expected} argument${arity === 1 ? '' : 's'}, but this call passes ${actual}.`,
      node.loc,
      'An Excel LAMBDA returns #VALUE! when it receives the wrong number of arguments.',
    );
  }

  lowerExcelCall(name, callee, node, scope) {
    const fn = lookupExcelFunction(name);
    if (!fn) {
      this.diagnostics.error(
        'unknown-function',
        `\`${name}\` is not a local function or a known Excel function.`,
        callee.loc,
        `To call a LAMBDA defined in the workbook's Name Manager, write ref("${name}")(...).`,
      );
      this.lowerArguments(node, scope);
      return ERROR;
    }
    if (fn === 'LET') return this.unsupported(callee, 'LET cannot be called directly.', 'Declare values with const; the compiler writes the LET.');
    if (fn === 'LAMBDA') {
      return this.unsupported(callee, 'LAMBDA cannot be called directly.', 'Write a function declaration or an arrow function; the compiler writes the LAMBDA.');
    }
    const args = this.lowerArguments(node, scope);
    if (args.length > LIMITS.functionArguments) {
      this.diagnostics.error(
        'too-many-arguments',
        `An Excel function takes at most ${LIMITS.functionArguments} arguments; this call passes ${args.length}.`,
        node.loc,
      );
    }
    return { kind: 'call', name: fn, args, loc: node.loc };
  }

  lowerReference(node) {
    const [arg, ...extra] = node.arguments;
    const text = arg && textValue(arg);
    if (text === undefined || extra.length > 0) {
      this.diagnostics.error(
        'invalid-reference',
        'ref() takes one text literal, such as ref("A1:B10").',
        node.loc,
        'References are fixed when the formula is compiled, so the text cannot be calculated.',
      );
      return ERROR;
    }
    return this.lowerReferenceText(text, arg, node);
  }

  lowerReferenceText(text, textNode, node) {
    const parsed = parseReference(text);
    if (!parsed.ok) {
      this.diagnostics.error('invalid-reference', `"${text}" is not a reference Excel can use here: ${parsed.reason}.`, textNode.loc);
      return ERROR;
    }
    for (const name of parsed.names) this.referenceNames.add(name.toUpperCase());
    return { kind: 'ref', text, loc: node.loc };
  }

  lowerArray(node, scope) {
    const nested = node.elements.length > 0 && node.elements.every((element) => element?.type === 'ArrayExpression');
    const rows = nested ? node.elements.map((row) => row.elements) : [node.elements];
    const lowered = rows.map((row) => row.map((element) => this.lowerArrayElement(element, node, scope)));
    if (lowered.some((row) => row.length === 0)) {
      return this.unsupported(node, 'Empty arrays are not supported.');
    }
    if (lowered.some((row) => row.length !== lowered[0].length)) {
      return this.unsupported(node, 'Every row of an array constant must have the same length.');
    }
    return { kind: 'array', rows: lowered, loc: node.loc };
  }

  lowerArrayElement(element, array, scope) {
    if (element?.type === 'Literal' && !element.regex && element.bigint === undefined) return this.lowerLiteral(element);
    if (element?.type === 'Identifier' && element.name === 'undefined' && !scope.lookup('undefined')) return nullNode(element);
    if (element?.type === 'TemplateLiteral' && element.expressions.length === 0) return this.lowerText(element.quasis[0].value.cooked, element);
    if (element?.type === 'UnaryExpression' && element.operator === '-' && element.argument.type === 'Literal' && typeof element.argument.value === 'number') {
      return { kind: 'neg', operand: this.lowerLiteral(element.argument), loc: element.loc };
    }
    return this.unsupported(
      element ?? array,
      'An array literal can only hold numbers, text, true or false, and null.',
      'Use HSTACK or VSTACK to build an array from calculated values.',
    );
  }
}

// An imported name, or a definition in a script that defines names: both are
// names in the workbook, written into the formula as they are.
function isWorkbookName(binding) {
  return binding.kind === 'workbook' || binding.definition === true;
}

function workbookReference(binding, node) {
  return { kind: 'ref', text: binding.workbookName ?? binding.name, loc: node.loc };
}

function patternIdentifiers(pattern) {
  switch (pattern?.type) {
    case 'Identifier':
      return [pattern];
    case 'AssignmentPattern':
      return patternIdentifiers(pattern.left);
    case 'RestElement':
      return patternIdentifiers(pattern.argument);
    case 'ArrayPattern':
      return pattern.elements.flatMap(patternIdentifiers);
    case 'ObjectPattern':
      return pattern.properties.flatMap((property) => patternIdentifiers(property.type === 'Property' ? property.value : property));
    default:
      return [];
  }
}

const TRUE_NODE = { kind: 'bool', value: true };
const FALSE_NODE = { kind: 'bool', value: false };

// null and undefined are empty text, which a cell shows as blank and which
// compares equal to an empty cell.
function nullNode(node) {
  return { kind: 'str', value: '', loc: node.loc };
}

// JavaScript's truthiness, element by element: false for FALSE, 0, "" and an
// empty cell, and true for anything else. The value is read three times, so
// it should be a name or a reference.
function truthy(value) {
  const differs = (other) => ({ kind: 'binary', op: '<>', left: value, right: other });
  return {
    kind: 'binary',
    op: '*',
    left: { kind: 'binary', op: '*', left: differs({ kind: 'str', value: '' }), right: differs({ kind: 'num', value: 0 }) },
    right: differs(FALSE_NODE),
  };
}

// Binds a calculated value to a name in a LET of its own, so that build can
// read it more than once. The optimizer writes a reference or a constant in
// place when that is shorter.
function bindValue(name, value, scope, loc, build) {
  const binding = { name, kind: 'const', owner: scope.owner, order: 0, value, arity: null, refs: 0, loc, excelName: null };
  return { kind: 'block', bindings: [binding], result: build({ kind: 'local', binding, loc }), loc };
}

// True when test returns true for node or a node inside it. test returns
// 'skip' to leave out what is inside a node.
function someNode(node, test) {
  if (Array.isArray(node)) return node.some((item) => someNode(item, test));
  if (!node || typeof node.type !== 'string') return false;
  const result = test(node);
  if (result === true) return true;
  if (result === 'skip') return false;
  for (const [key, value] of Object.entries(node)) {
    if (key !== 'loc' && value && typeof value === 'object' && someNode(value, test)) return true;
  }
  return false;
}

function newSegment(first) {
  return { start: first?.loc.start, guard: null, test: null, consequent: null };
}

// True when a statement returns on every path through it.
function alwaysReturns(statement) {
  switch (statement?.type) {
    case 'ReturnStatement':
      return true;
    case 'BlockStatement':
      return statement.body.some(alwaysReturns);
    case 'IfStatement':
      return alwaysReturns(statement.consequent) && alwaysReturns(statement.alternate);
    default:
      return false;
  }
}

// Every use of a member binding inside node, including inside nested functions.
function collectLocals(node, members, found = []) {
  if (node.kind === 'local' && members.has(node.binding)) found.push({ binding: node.binding, loc: node.loc });
  for (const child of children(node)) collectLocals(child, members, found);
  return found;
}

// { arity, minArity } of a function: the number of its parameters, and the
// number a call must pass, which leaves out those with defaults. Both are null
// for a value that is not a function. Only trailing parameters may have
// defaults; a required one after them is reported where it is lowered.
function parameterCounts(fnNode) {
  if (!fnNode) return { arity: null, minArity: null };
  const params = fnNode.params;
  const firstDefault = params.findIndex((param) => param.type === 'AssignmentPattern');
  return { arity: params.length, minArity: firstDefault === -1 ? params.length : firstDefault };
}

function isFunctionNode(node) {
  return node?.type === 'ArrowFunctionExpression' || node?.type === 'FunctionExpression';
}

// A column name as a structured reference writes it: in a second pair of
// brackets when it holds a space or a special character, with ' before each
// [, ], # and '.
const BRACKETED_COLUMN = /[\s,:.[\]#'"{}$^&*+=\-<>/]/;

function columnSpecifier(column) {
  const escaped = column.replace(/[[\]#']/g, "'$&");
  return BRACKETED_COLUMN.test(column) ? `[${escaped}]` : escaped;
}

function textValue(node) {
  if (node.type === 'Literal' && typeof node.value === 'string') return node.value;
  if (node.type === 'TemplateLiteral' && node.expressions.length === 0) return node.quasis[0].value.cooked;
  return undefined;
}

// STDEV.S parses as a member expression; read it back as a dotted name.
function dottedName(node) {
  if (node.type === 'Identifier') return node.name;
  if (node.type === 'MemberExpression' && !node.computed && !node.optional && node.property.type === 'Identifier') {
    const object = dottedName(node.object);
    return object && `${object}.${node.property.name}`;
  }
  return undefined;
}

function rootName(node) {
  return node.type === 'MemberExpression' ? rootName(node.object) : node.name;
}
