// Lowers the acorn syntax tree of a script into the compiler's tree (see
// ir.js). This is where names are resolved: a local binding first, then ref(),
// then an Excel function. Anything outside the supported subset is reported
// here with its source location.

import { lookupExcelFunction } from './excel-functions.js';
import { pointLoc } from './diagnostics.js';
import { parseReference } from './references.js';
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
  '&': 'JavaScript & is bitwise AND: use BITAND(a, b). To join text, use CONCAT(a, b).',
  '|': 'Use BITOR(a, b).',
  '^': 'JavaScript ^ is bitwise XOR: use BITXOR(a, b). For powers, use **.',
  '<<': 'Use BITLSHIFT(a, n).',
  '>>': 'Use BITRSHIFT(a, n).',
  '>>>': 'Use BITRSHIFT(a, n).',
};

const LOGICAL_HINTS = {
  '&&': 'Use AND(a, b) for single values, or (a) * (b) to combine array masks element by element.',
  '||': 'Use OR(a, b) for single values, or (a) + (b) > 0 to combine array masks element by element.',
  '??': 'Use IF(ISBLANK(x), fallback, x), or IFERROR(x, fallback) for errors.',
};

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
 * Lowers a parsed script. Returns { body, referenceNames }: the top-level
 * block, and the upper-case workbook and table names that ref() mentions.
 */
export function lowerScript(program, diagnostics) {
  const lowerer = new Lowerer(diagnostics);
  const body = lowerer.lowerBody(program.body, new Scope(null, null), { kind: 'script', node: program });
  return { body, referenceNames: lowerer.referenceNames };
}

class Lowerer {
  constructor(diagnostics) {
    this.diagnostics = diagnostics;
    this.referenceNames = new Set();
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
    };
    scope.bindings.set(id.name, binding);
    return binding;
  }

  // A script or function body: const declarations and function declarations,
  // then one return. Function declarations are hoisted, so they may also
  // follow the return, as helpers often do in JavaScript.
  lowerBody(statements, scope, context) {
    const bindings = [];
    const pending = [];
    let returnStatement;

    for (const statement of statements) {
      if (returnStatement && statement.type !== 'FunctionDeclaration' && statement.type !== 'EmptyStatement') {
        this.diagnostics.error(
          'unreachable-code',
          'This code comes after the return statement, so it never runs.',
          statement.loc,
          'Move it above the return, or remove it.',
        );
        continue;
      }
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
              continue;
            }
            const binding = this.declare(scope, declarator.id, 'const', bindings.length);
            if (!binding) continue;
            if (isFunctionNode(declarator.init)) binding.arity = declarator.init.params.length;
            bindings.push(binding);
            pending.push({ binding, node: declarator.init });
          }
          break;
        case 'FunctionDeclaration': {
          const binding = this.declare(scope, statement.id, 'function', bindings.length);
          if (!binding) break;
          binding.arity = statement.params.length;
          bindings.push(binding);
          pending.push({ binding, node: statement });
          break;
        }
        case 'ReturnStatement':
          returnStatement = statement;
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
          break;
        }
        default: {
          const [message, hint] = STATEMENTS[statement.type] ?? [`${statement.type} is not supported.`];
          this.unsupported(statement, message, hint);
        }
      }
    }

    for (const { binding, node } of pending) {
      if (!node) binding.value = ERROR; // let x; already reported
      else if (node.type === 'FunctionDeclaration' || isFunctionNode(node)) binding.value = this.lowerFunction(node, scope, binding.name);
      else binding.value = this.lowerExpression(node, scope);
    }

    let result = ERROR;
    if (!returnStatement) {
      this.reportMissingReturn(statements, context);
    } else if (!returnStatement.argument) {
      this.diagnostics.error('missing-return', 'The return statement needs a value.', returnStatement.loc);
    } else {
      result = this.lowerExpression(returnStatement.argument, scope);
    }

    for (const binding of bindings) {
      if (binding.refs === 0) {
        this.diagnostics.warning('unused-binding', `\`${binding.name}\` is declared but never used.`, binding.loc);
      }
    }

    return { kind: 'block', bindings, result, loc: context.node.loc };
  }

  reportMissingReturn(statements, context) {
    if (context.kind === 'script') {
      const last = statements.at(-1);
      const loc = last ? pointLoc(last.loc.end) : pointLoc({ line: 1, column: 0 });
      this.diagnostics.error(
        'missing-return',
        'The script must end with a return statement.',
        loc,
        'Return the value the cell should show, for example: return total;',
      );
    } else {
      const end = context.node.loc.end;
      const loc = { start: { line: end.line, column: end.column - 1 }, end };
      this.diagnostics.error(
        'missing-return',
        `${context.name ? `Function \`${context.name}\`` : 'This function'} must end with a return statement.`,
        loc,
      );
    }
  }

  lowerFunction(node, scope, name) {
    if (node.async || node.generator) {
      return this.unsupported(node, 'Async functions and generators are not supported.');
    }
    if (node.type === 'FunctionExpression' && node.id) {
      return this.unsupported(node.id, 'Named function expressions are not supported.', 'Use a function declaration, or drop the name.');
    }

    const lambda = { kind: 'lambda', params: [], body: null, name, loc: node.loc };
    const inner = new Scope(scope, lambda);
    for (const param of node.params) {
      if (param.type !== 'Identifier') {
        const message = {
          AssignmentPattern: 'Default parameter values are not supported.',
          RestElement: 'Rest parameters are not supported.',
        }[param.type] ?? 'Destructuring parameters are not supported.';
        this.unsupported(param, message);
        for (const id of patternIdentifiers(param)) this.declare(inner, id, 'param', lambda.params.length);
        continue;
      }
      const binding = this.declare(inner, param, 'param', lambda.params.length);
      if (binding) lambda.params.push(binding);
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
    return lambda;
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
        return this.unsupported(node, `The ${node.operator} operator is not supported.`, LOGICAL_HINTS[node.operator]);
      case 'UnaryExpression':
        return this.lowerUnary(node, scope);
      case 'ConditionalExpression':
        return {
          kind: 'call',
          name: 'IF',
          args: [node.test, node.consequent, node.alternate].map((part) => this.lowerExpression(part, scope)),
          loc: node.loc,
        };
      case 'CallExpression':
        return this.lowerCall(node, scope);
      case 'ArrowFunctionExpression':
      case 'FunctionExpression':
        return this.lowerFunction(node, scope);
      case 'ArrayExpression':
        return this.lowerArray(node);
      case 'MemberExpression':
        if (context.asArgument) {
          const name = dottedName(node);
          const fn = name && !scope.lookup(rootName(node)) && lookupExcelFunction(name);
          if (fn) return { kind: 'builtin', name: fn, loc: node.loc };
        }
        return this.unsupported(node, 'Property access is not supported.');
      default: {
        const [message, hint] = EXPRESSIONS[node.type] ?? [`${node.type} is not supported.`];
        return this.unsupported(node, message, hint);
      }
    }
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
        return this.unsupported(node, '`null` has no Excel equivalent.', 'Use "" for empty text, 0, or NA() for a missing value.');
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
    if (binding) {
      binding.refs++;
      return { kind: 'local', binding, loc: node.loc };
    }
    const fn = lookupExcelFunction(node.name);
    if (fn && context.asArgument && fn !== 'LET' && fn !== 'LAMBDA') {
      return { kind: 'builtin', name: fn, loc: node.loc };
    }
    if (fn) {
      this.diagnostics.error('function-as-value', `\`${node.name}\` is an Excel function; call it as ${fn}(...).`, node.loc);
    } else if (node.name === 'ref') {
      this.diagnostics.error('invalid-reference', 'ref must be called with reference text, as in ref("A1:B10").', node.loc);
    } else {
      const hint = {
        undefined: 'Excel has no undefined value. Use "" for empty text or NA() for a missing value.',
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
    for (const current of chain.reverse()) {
      const op = BINARY_OPERATORS[current.operator];
      if (!op) {
        result = this.unsupported(current, `The ${current.operator} operator is not supported.`, BINARY_HINTS[current.operator]);
      } else if (current.operator === '+' && (isText(current.left) || isText(current.right))) {
        this.diagnostics.error(
          'text-concatenation',
          "Excel's + only adds numbers, so it cannot join text.",
          current.loc,
          'Use CONCAT(a, b) to join text.',
        );
        result = ERROR;
      } else {
        result = { kind: 'binary', op, left: result, right: this.lowerExpression(current.right, scope), loc: current.loc };
      }
    }
    return result;
  }

  lowerUnary(node, scope) {
    switch (node.operator) {
      case '-':
        return { kind: 'neg', operand: this.lowerExpression(node.argument, scope), loc: node.loc };
      case '!':
        return { kind: 'call', name: 'NOT', args: [this.lowerExpression(node.argument, scope)], loc: node.loc };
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
      if (binding) {
        binding.refs++;
        const args = this.lowerArguments(node, scope);
        this.checkArity(binding.name, binding.arity, args.length, node);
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
      this.checkArity('This function', callee.params.length, node.arguments.length, node);
    } else {
      return this.unsupported(callee, 'Only local functions, Excel functions, and ref("Name") can be called.');
    }
    return { kind: 'apply', callee: target, args: this.lowerArguments(node, scope), loc: node.loc };
  }

  checkArity(name, expected, actual, node) {
    if (expected === null || expected === actual) return;
    const label = name === 'This function' ? name : `\`${name}\``;
    this.diagnostics.error(
      'argument-count',
      `${label} takes ${expected} argument${expected === 1 ? '' : 's'}, but this call passes ${actual}.`,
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
    const parsed = parseReference(text);
    if (!parsed.ok) {
      this.diagnostics.error('invalid-reference', `"${text}" is not a reference Excel can use here: ${parsed.reason}.`, arg.loc);
      return ERROR;
    }
    for (const name of parsed.names) this.referenceNames.add(name.toUpperCase());
    return { kind: 'ref', text, loc: node.loc };
  }

  lowerArray(node) {
    const nested = node.elements.length > 0 && node.elements.every((element) => element?.type === 'ArrayExpression');
    const rows = nested ? node.elements.map((row) => row.elements) : [node.elements];
    const lowered = rows.map((row) => row.map((element) => this.lowerArrayElement(element, node)));
    if (lowered.some((row) => row.length === 0)) {
      return this.unsupported(node, 'Empty arrays are not supported.');
    }
    if (lowered.some((row) => row.length !== lowered[0].length)) {
      return this.unsupported(node, 'Every row of an array constant must have the same length.');
    }
    return { kind: 'array', rows: lowered, loc: node.loc };
  }

  lowerArrayElement(element, array) {
    if (element?.type === 'Literal' && ['number', 'string', 'boolean'].includes(typeof element.value) && !element.regex) {
      return this.lowerLiteral(element);
    }
    if (element?.type === 'TemplateLiteral' && element.expressions.length === 0) return this.lowerText(element.quasis[0].value.cooked, element);
    if (element?.type === 'UnaryExpression' && element.operator === '-' && element.argument.type === 'Literal' && typeof element.argument.value === 'number') {
      return { kind: 'neg', operand: this.lowerLiteral(element.argument), loc: element.loc };
    }
    return this.unsupported(
      element ?? array,
      'An array literal can only hold numbers, text, and true or false.',
      'Use HSTACK or VSTACK to build an array from calculated values.',
    );
  }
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

function isFunctionNode(node) {
  return node?.type === 'ArrowFunctionExpression' || node?.type === 'FunctionExpression';
}

function isText(node) {
  return (node.type === 'Literal' && typeof node.value === 'string') || node.type === 'TemplateLiteral';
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
