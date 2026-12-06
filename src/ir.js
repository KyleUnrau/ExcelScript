// The compiler lowers JavaScript syntax into this small tree before it
// optimizes and prints it. Every node has a `kind` and, when it comes from the
// source, a `loc` in acorn's format for diagnostics.
//
//   num     { value }                 number literal
//   str     { value }                 text literal
//   bool    { value }                 TRUE or FALSE
//   array   { rows: node[][] }        array constant such as {1,2;3,4}
//   ref     { text }                  cell, range, table or workbook name, emitted verbatim
//   builtin { name }                  an Excel function passed as a value, as in BYROW(r, SUM)
//   local   { binding }               use of a const, function or parameter
//   call    { name, args }            Excel function call, including IF and NOT
//   apply   { callee, args }          call of a LAMBDA value: a local, ref("Name") or a lambda
//   binary  { op, left, right }       Excel operator: = <> < <= > >= & + - * / ^
//   neg     { operand }               unary minus
//   lambda  { params, body, name }    LAMBDA; params are bindings, body is a block
//                                     a param with optional set is written [name]
//   block   { bindings, result }      LET when bindings is not empty; a function
//                                     body, or a branch of an if statement
//   error   {}                        placeholder after a reported error
//
// A binding is { name, kind: 'const' | 'function' | 'param' | 'workbook', owner,
// order, value, arity, refs, loc, excelName }. Its owner is the lambda whose
// scope declares it, or null at the top of the script. A workbook binding is
// an import, and its workbookName is the name the formula uses. The top-level
// bindings of a script that defines names have definition set; uses of them
// and of imports are written as ref nodes, never as locals. While lowering, a binding also holds
// its scope, a const its initializer (init), and a binding declared in a body
// the segment of that body it belongs to (see lowerBody in lower.js).

export function children(node) {
  switch (node.kind) {
    case 'call':
      return node.args;
    case 'apply':
      return [node.callee, ...node.args];
    case 'binary':
      return [node.left, node.right];
    case 'neg':
      return [node.operand];
    case 'lambda':
      return [node.body];
    case 'block':
      return [...node.bindings.map((binding) => binding.value), node.result];
    default:
      return [];
  }
}

/**
 * Calls visit for each block inside node that is not inside another block:
 * the bodies of lambdas, and the blocks of if statements' branches.
 */
export function forEachInnerBlock(node, visit) {
  for (const child of children(node)) {
    if (child.kind === 'block') visit(child);
    else forEachInnerBlock(child, visit);
  }
}

/** Calls visit for the block and every block nested inside it, outermost first. */
export function forEachBlock(block, visit) {
  visit(block);
  forEachInnerBlock(block, (inner) => forEachBlock(inner, visit));
}

/** Replaces uses of bindings and drops their declarations, in place. */
export function rewriteBindings(node, replacements, dropped) {
  switch (node.kind) {
    case 'local': {
      const replacement = replacements.get(node.binding);
      return replacement ? rewriteBindings(replacement, replacements, dropped) : node;
    }
    case 'block':
      node.bindings = node.bindings.filter((binding) => !dropped.has(binding));
      for (const binding of node.bindings) binding.value = rewriteBindings(binding.value, replacements, dropped);
      node.result = rewriteBindings(node.result, replacements, dropped);
      return node;
    case 'lambda':
      node.body = rewriteBindings(node.body, replacements, dropped);
      return node;
    case 'call':
      node.args = node.args.map((arg) => rewriteBindings(arg, replacements, dropped));
      return node;
    case 'apply':
      node.callee = rewriteBindings(node.callee, replacements, dropped);
      node.args = node.args.map((arg) => rewriteBindings(arg, replacements, dropped));
      return node;
    case 'binary':
      node.left = rewriteBindings(node.left, replacements, dropped);
      node.right = rewriteBindings(node.right, replacements, dropped);
      return node;
    case 'neg':
      node.operand = rewriteBindings(node.operand, replacements, dropped);
      return node;
    default:
      return node;
  }
}
