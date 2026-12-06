// Prints the tree as Excel formula text. Parentheses come from Excel's own
// precedence rules rather than the source's, because the two languages
// differ: Excel applies unary minus before ^, evaluates ^ from left to right,
// and gives = and < the same precedence.

import { LIMITS } from './limits.js';

// Higher binds tighter. Every binary operator in Excel is left-associative.
const PRECEDENCE = { '=': 1, '<>': 1, '<': 1, '<=': 1, '>': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
const NEGATION = 6;
const ATOM = 7;

const INDENT = '    ';
const WIDTH = 80;

export function emitFormula(root, format = 'compact') {
  return `=${format === 'pretty' ? emitPretty(root, 0) : emitCompact(root)}`;
}

export function emitCompact(node) {
  switch (node.kind) {
    case 'block': {
      const { bindings, result } = splitLet(node);
      if (bindings.length === 0) return emitCompact(result);
      const parts = bindings.flatMap((binding) => [binding.excelName, emitCompact(binding.value)]);
      return `LET(${[...parts, emitCompact(result)].join(',')})`;
    }
    case 'lambda':
      return `LAMBDA(${[...node.params.map(paramName), emitCompact(node.body)].join(',')})`;
    case 'call':
      return `${node.name}(${node.args.map(emitCompact).join(',')})`;
    case 'apply':
      return `${emitCompact(node.callee)}(${node.args.map(emitCompact).join(',')})`;
    case 'binary':
      return emitBinary(node, emitCompact, '');
    case 'neg':
      return `-${wrap(emitCompact(node.operand), precedence(node.operand) < NEGATION)}`;
    default:
      return emitAtom(node);
  }
}

function emitPretty(node, depth) {
  switch (node.kind) {
    case 'block': {
      const { bindings, result } = splitLet(node);
      if (bindings.length === 0) return emitPretty(result, depth);
      const pad = INDENT.repeat(depth + 1);
      const lines = bindings.map((binding) => `${pad}${binding.excelName}, ${emitPretty(binding.value, depth + 1)},`);
      lines.push(`${pad}${emitPretty(result, depth + 1)}`);
      return `LET(\n${lines.join('\n')}\n${INDENT.repeat(depth)})`;
    }
    case 'lambda': {
      const params = node.params.map(paramName);
      const body = emitPretty(node.body, depth + 1);
      const inline = `LAMBDA(${[...params, body].join(', ')})`;
      if (!body.includes('\n') && fits(inline, depth)) return inline;
      return `LAMBDA(${params.map((param) => `${param}, `).join('').trimEnd()}\n${INDENT.repeat(depth + 1)}${body}\n${INDENT.repeat(depth)})`;
    }
    case 'call':
      return emitPrettyCall(node.name, node.args, depth);
    case 'apply':
      return emitPrettyCall(emitPretty(node.callee, depth), node.args, depth);
    case 'binary':
      return emitBinary(node, (operand) => emitPretty(operand, depth), ' ');
    case 'neg':
      return `-${wrap(emitPretty(node.operand, depth), precedence(node.operand) < NEGATION)}`;
    default:
      return emitAtom(node);
  }
}

function emitPrettyCall(head, args, depth) {
  const parts = args.map((arg) => emitPretty(arg, depth + 1));
  const inline = `${head}(${parts.join(', ')})`;
  if (!parts.some((part) => part.includes('\n')) && fits(inline, depth)) return inline;
  const pad = INDENT.repeat(depth + 1);
  return `${head}(\n${parts.map((part) => `${pad}${part}`).join(',\n')}\n${INDENT.repeat(depth)})`;
}

// An optional parameter, one with a default in the source, is written in brackets.
function paramName(param) {
  return param.optional ? `[${param.excelName}]` : param.excelName;
}

function fits(text, depth) {
  return INDENT.length * depth + text.length <= WIDTH;
}

// LET takes at most 126 name and value pairs; a longer block nests a second
// LET as the calculation of the first.
function splitLet(block) {
  if (block.bindings.length <= LIMITS.letPairs) return block;
  return {
    bindings: block.bindings.slice(0, LIMITS.letPairs),
    result: { kind: 'block', bindings: block.bindings.slice(LIMITS.letPairs), result: block.result },
  };
}

// A chain such as a+b+c nests to the left. It is printed with a loop so that
// a long chain does not use a stack frame per operator. Operators are
// left-associative, so a left operand of equal precedence needs no
// parentheses and a right operand does.
function emitBinary(node, print, space) {
  const chain = [];
  let innermost = node;
  while (innermost.kind === 'binary') {
    chain.push(innermost);
    innermost = innermost.left;
  }
  let text = print(innermost);
  let textPrecedence = precedence(innermost);
  for (const current of chain.reverse()) {
    const own = PRECEDENCE[current.op];
    const left = wrap(text, textPrecedence < own);
    const right = wrap(print(current.right), precedence(current.right) <= own);
    text = `${left}${space}${current.op}${space}${right}`;
    textPrecedence = own;
  }
  return text;
}

function precedence(node) {
  if (node.kind === 'binary') return PRECEDENCE[node.op];
  if (node.kind === 'neg') return NEGATION;
  return ATOM;
}

function wrap(text, parenthesize) {
  return parenthesize ? `(${text})` : text;
}

function emitAtom(node) {
  switch (node.kind) {
    case 'num':
      return formatNumber(node.value);
    case 'str':
      return `"${node.value.replaceAll('"', '""')}"`;
    case 'bool':
      return node.value ? 'TRUE' : 'FALSE';
    case 'array':
      return `{${node.rows.map((row) => row.map(emitCompact).join(',')).join(';')}}`;
    case 'ref':
      return node.text;
    case 'builtin':
      return node.name;
    case 'local':
      return node.binding.excelName;
    default:
      throw new Error(`Cannot emit a ${node.kind} node`);
  }
}

// Excel reads scientific notation with an upper-case E: 1E+21, 1E-7.
function formatNumber(value) {
  const text = String(value);
  return text.includes('e') ? text.toUpperCase() : text;
}
