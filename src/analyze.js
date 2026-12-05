// Checks that each block's bindings can be written as one LET, and puts them
// in an order LET accepts. LET only sees names bound before the current one,
// while JavaScript hoists function declarations, so a function may need to
// move below the constants it reads.

import { children, forEachOutermostLambda } from './ir.js';

export function analyze(block, diagnostics) {
  const members = new Set(block.bindings);
  const allRefs = new Map();
  const immediateRefs = new Map();
  for (const binding of block.bindings) {
    const all = [];
    const immediate = [];
    // A lambda's body runs when it is called, not when it is bound. Lambdas
    // nested in any other value are treated as running right away, because
    // MAP, BYROW and similar functions call them while the value is computed.
    const deferred = binding.value.kind === 'lambda';
    collectRefs(deferred ? binding.value.body : binding.value, members, all, deferred ? null : immediate);
    allRefs.set(binding, all);
    immediateRefs.set(binding, immediate);
  }

  const inOrder = checkTemporalDeadZone(block, allRefs, immediateRefs, diagnostics);
  const acyclic = inOrder && checkRecursion(block, allRefs, diagnostics);
  if (acyclic) block.bindings = topologicalOrder(block.bindings, allRefs);

  for (const child of children(block)) {
    forEachOutermostLambda(child, (lambda) => analyze(lambda.body, diagnostics));
  }
}

function collectRefs(node, members, all, immediate) {
  if (node.kind === 'local' && members.has(node.binding)) {
    const ref = { binding: node.binding, loc: node.loc };
    all.push(ref);
    immediate?.push(ref);
    return;
  }
  for (const child of children(node)) collectRefs(child, members, all, immediate);
}

// JavaScript throws when a const is read before its declaration has run.
// Reading it through a function call counts too: the call runs the function's
// body. Such programs are reported instead of being compiled into a formula
// that quietly works.
function checkTemporalDeadZone(block, allRefs, immediateRefs, diagnostics) {
  let ok = true;
  for (const current of block.bindings) {
    if (current.kind !== 'const') continue;
    const visited = new Set();
    const stack = immediateRefs.get(current).map((ref) => ({ ...ref, via: null }));
    while (stack.length > 0) {
      const { binding, loc, via } = stack.pop();
      if (binding.kind === 'const' && binding.order >= current.order) {
        const through = via ? ` through the call to \`${via.name}\`` : '';
        diagnostics.error(
          'used-before-declaration',
          `\`${binding.name}\` is used${through} before its declaration has run.`,
          loc,
          binding === current ? undefined : `Declare \`${binding.name}\` above \`${current.name}\`.`,
        );
        ok = false;
        break;
      }
      if (binding.value.kind === 'lambda' && !visited.has(binding)) {
        visited.add(binding);
        for (const ref of allRefs.get(binding)) stack.push({ binding: ref.binding, loc, via: via ?? binding });
      }
    }
  }
  return ok;
}

// LET cannot bind a LAMBDA that calls itself, directly or through another
// local function, because a LET name is not visible inside its own value.
function checkRecursion(block, allRefs, diagnostics) {
  const state = new Map();
  let ok = true;
  const visit = (binding) => {
    state.set(binding, 'active');
    for (const { binding: next } of allRefs.get(binding)) {
      if (state.get(next) === 'active') {
        diagnostics.error(
          'recursive-function',
          `\`${next.name}\` calls itself, and recursive local functions are not supported.`,
          next.loc,
          'LET cannot bind a recursive LAMBDA. Define the function in the Name Manager and call it with ref("Name")(...).',
        );
        ok = false;
      } else if (!state.has(next)) {
        visit(next);
      }
    }
    state.set(binding, 'done');
  };
  for (const binding of block.bindings) if (!state.has(binding)) visit(binding);
  return ok;
}

// Places each binding after the bindings it uses, keeping source order
// wherever the dependencies allow.
function topologicalOrder(bindings, allRefs) {
  const placed = new Set();
  const ordered = [];
  while (ordered.length < bindings.length) {
    const next = bindings.find(
      (binding) => !placed.has(binding) && allRefs.get(binding).every((ref) => ref.binding === binding || placed.has(ref.binding)),
    );
    placed.add(next);
    ordered.push(next);
  }
  return ordered;
}
