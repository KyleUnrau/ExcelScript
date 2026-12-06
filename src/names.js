// Chooses the LET and LAMBDA names written into the formula. Excel compares
// names without regard to case and rejects names that read as cell addresses,
// so a JavaScript identifier cannot always be used as it is.
//
// A name is never reused by a binding nested inside its scope, so no name in
// the formula shadows another. Separate functions may still reuse a parameter
// name such as x.

import { EXCEL_FUNCTION_NAMES } from './excel-functions.js';
import { children } from './ir.js';
import { looksLikeCell, looksLikeR1C1 } from './references.js';

const MAX_NAME_LENGTH = 200;

/**
 * Sets excelName on every binding left in the tree. referenceNames holds the
 * upper-case workbook and table names that ref() uses: a LET name equal to one
 * of them would hide it from the rest of the formula.
 */
export function assignNames(root, referenceNames) {
  const reserved = new Set([...EXCEL_FUNCTION_NAMES, 'TRUE', 'FALSE', ...referenceNames]);
  const isReserved = (name) => {
    const upper = name.toUpperCase();
    return reserved.has(upper) || looksLikeCell(upper) || looksLikeR1C1(upper);
  };

  const pick = (sourceName, taken) => {
    const stem = legalize(sourceName);
    const available = (name) => !taken.has(name.toUpperCase()) && !isReserved(name);
    if (available(stem)) return stem;
    if (isReserved(stem) && available(`${stem}_`)) return `${stem}_`;
    for (let i = 2; ; i++) if (available(`${stem}_${i}`)) return `${stem}_${i}`;
  };

  const nameBlock = (block, visible) => {
    const taken = new Set(visible);
    for (const binding of block.bindings) {
      binding.excelName = pick(binding.name, taken);
      taken.add(binding.excelName.toUpperCase());
    }
    for (const child of children(block)) nameLambdas(child, taken);
  };

  const nameLambdas = (node, visible) => {
    if (node.kind === 'block') {
      nameBlock(node, visible);
      return;
    }
    if (node.kind !== 'lambda') {
      for (const child of children(node)) nameLambdas(child, visible);
      return;
    }
    const taken = new Set(visible);
    for (const param of node.params) {
      param.excelName = pick(param.name, taken);
      taken.add(param.excelName.toUpperCase());
    }
    nameBlock(node.body, taken);
  };

  nameBlock(root, new Set());
}

// Excel names hold letters, digits, underscores and periods, and LET requires
// the first character to be a letter. JavaScript also allows $ and a leading _.
function legalize(name) {
  const cleaned = name.replace(/[^\p{L}\p{Nd}_]/gu, '_').replace(/^[^\p{L}]+/u, '');
  return (cleaned || 'x').slice(0, MAX_NAME_LENGTH);
}
