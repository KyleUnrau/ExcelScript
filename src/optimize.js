// Keeps simple output simple. The rules only ever substitute a binding's
// value at its use sites; they never merge separate calculations and never
// move a calculation out of a conditional branch, so volatile functions and
// IF keep their behavior.
//
// - A binding nothing uses is dropped.
// - An alias (const b = a) is replaced by what it names.
// - A literal or reference is substituted wherever that does not lengthen the
//   formula; repeating it costs nothing to calculate.
// - A calculation used once is substituted at its use, unless that use is
//   inside a function, where it would run on every call. This rule can be
//   turned off to keep the source's LET steps.
// - Functions always stay LAMBDA bindings.

import { emitCompact } from './emit.js';
import { children, forEachBlock, rewriteBindings } from './ir.js';

export function optimize(root, { inlineSingleUse = true } = {}) {
  const aliases = new Map();
  forEachBlock(root, (block) => {
    for (const binding of block.bindings) if (binding.value.kind === 'local') aliases.set(binding, binding.value);
  });
  rewriteBindings(root, aliases, new Set(aliases.keys()));

  for (;;) {
    const usage = countUses(root);
    const replacements = new Map();
    const dropped = new Set();
    forEachBlock(root, (block) => {
      for (const binding of block.bindings) {
        const use = usage.get(binding);
        if (!use) {
          dropped.add(binding);
        } else if (binding.value.kind !== 'lambda' && shouldInline(binding, use, inlineSingleUse)) {
          replacements.set(binding, binding.value);
          dropped.add(binding);
        }
      }
    });
    if (dropped.size === 0) return root;
    rewriteBindings(root, replacements, dropped);
  }
}

function shouldInline(binding, use, inlineSingleUse) {
  if (isConstant(binding.value)) {
    if (use.count === 1) return true;
    const valueLength = emitCompact(binding.value).length;
    const nameLength = binding.name.length;
    // Substituted: the value at every use. Bound: "name,value," plus the name at every use.
    return use.count * valueLength <= nameLength + valueLength + 2 + use.count * nameLength;
  }
  return inlineSingleUse && use.count === 1 && !use.insideFunction;
}

function isConstant(node) {
  switch (node.kind) {
    case 'num':
    case 'str':
    case 'bool':
    case 'array':
    case 'ref':
    case 'builtin':
      return true;
    case 'neg':
      return node.operand.kind === 'num';
    default:
      return false;
  }
}

// Counts uses of each binding that the result can reach. A binding that is
// only used by unreachable bindings has no entry.
function countUses(root) {
  const usage = new Map();
  const visitBlock = (block, owner) => {
    visit(block.result, owner);
    // Bindings are in dependency order, so walking backwards sees each use of
    // a binding before deciding whether the binding itself is reachable.
    for (let i = block.bindings.length - 1; i >= 0; i--) {
      const binding = block.bindings[i];
      if (usage.has(binding)) visit(binding.value, owner);
    }
  };
  const visit = (node, owner) => {
    if (node.kind === 'local') {
      let use = usage.get(node.binding);
      if (!use) usage.set(node.binding, (use = { count: 0, insideFunction: false }));
      use.count++;
      if (node.binding.owner !== owner) use.insideFunction = true;
      return;
    }
    if (node.kind === 'lambda') {
      visitBlock(node.body, node);
      return;
    }
    if (node.kind === 'block') {
      visitBlock(node, owner);
      return;
    }
    for (const child of children(node)) visit(child, owner);
  };
  visitBlock(root, null);
  return usage;
}
