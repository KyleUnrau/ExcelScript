import assert from 'node:assert/strict';
import { compile } from '../src/index.js';

/** Compiles source that must succeed and returns the formula. */
export function formula(source, options) {
  const result = compile(source, options);
  assert.ok(result.ok, `expected success, got ${JSON.stringify(result.diagnostics, null, 2)}`);
  return result.formula;
}

/** Compiles source that must fail and returns the error diagnostics. */
export function errors(source) {
  const result = compile(source);
  assert.equal(result.ok, false, `expected errors, got ${result.formula}`);
  assert.equal(result.formula, null);
  return result.diagnostics.filter((diagnostic) => diagnostic.severity === 'error');
}

/** Compiles source that must fail with exactly one error, and returns it. */
export function error(source) {
  const found = errors(source);
  assert.equal(found.length, 1, `expected one error, got ${JSON.stringify(found, null, 2)}`);
  return found[0];
}

export const LEDGER_FORMULA =
  '=LET(account,XLOOKUP(TRUE,LEN($B7:$F7)>0,$B7:$F7),dates,CADLedger[Date],sumSide,LAMBDA(amounts,' +
  'SUMIFS(amounts,CADLedger[Account],account,dates,"<>",dates,CONCAT("<=",BalanceSheetDate))' +
  '+SUMIFS(amounts,CADLedger[Account],account,dates,"")),sumSide(CADLedger[DR])-sumSide(CADLedger[CR]))';
