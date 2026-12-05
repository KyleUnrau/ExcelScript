import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import { looksLikeCell, looksLikeR1C1, parseReference } from '../src/references.js';

describe('parseReference', () => {
  const valid = [
    ['A1', []],
    ['$B$7', []],
    ['$B7:$F7', []],
    ['XFD1048576', []],
    ['A:A', []],
    ['$A:$C', []],
    ['1:1', []],
    ['$3:$5', []],
    ['A1#', []],
    ['Sheet1!A1', []],
    ["'My Sheet'!A1:B2", []],
    ["'It''s'!A1", []],
    ['[Book.xlsx]Sheet1!A1', []],
    ['Sheet1:Sheet3!A1', []],
    ['CADLedger[Account]', ['CADLedger']],
    ['Table1[[#This Row],[Amount]]', ['Table1']],
    ['Table1[[Q1]:[Q4]]', ['Table1']],
    ["Table1[Col']Name]", ['Table1']],
    ['[@Amount]', []],
    ['BalanceSheetDate', ['BalanceSheetDate']],
    ['Sheet1!LocalName', ['LocalName']],
    ['_Total', ['_Total']],
    ['Tax.Rate', ['Tax.Rate']],
    ['Größe', ['Größe']],
  ];
  for (const [text, names] of valid) {
    it(`accepts ${text}`, () => assert.deepEqual(parseReference(text), { ok: true, names }));
  }

  const invalid = [
    ['', /empty/],
    [' A1', /spaces/],
    ['A1:B2:C3', /expected a cell/],
    ['A1:B2#', /expected a cell/],
    ['XFE1', /column XFE is past XFD/],
    ['A0', /row 0 is outside/],
    ['A1048577', /row 1048577 is outside/],
    ['Table1[Amount', /not closed/],
    ['Table1[]', /empty/],
    ['Table1[A]x', /after the closing/],
    ['R1C1', /R1C1/],
    ['TRUE', /logical value/],
    ['A1 B1', /expected a cell/],
    ['SUM(A1)', /expected a cell/],
    ['Sheet1!', /nothing follows/],
    ['1:A', /expected a cell/],
  ];
  for (const [text, reason] of invalid) {
    it(`rejects ${JSON.stringify(text)}`, () => {
      const result = parseReference(text);
      assert.equal(result.ok, false);
      assert.match(result.reason, reason);
    });
  }
});

describe('name checks', () => {
  it('recognizes names that read as cells', () => {
    for (const name of ['A1', 'a1', 'XFD1', 'abc123']) assert.ok(looksLikeCell(name), name);
    for (const name of ['abcd1', 'a1_', 'total', '1A']) assert.ok(!looksLikeCell(name), name);
  });

  it('recognizes names that read as R1C1 references', () => {
    for (const name of ['R', 'c', 'RC', 'R1', 'C12', 'R1C1', 'rc3']) assert.ok(looksLikeR1C1(name), name);
    for (const name of ['', 'Rate', 'CR', 'R1C1x']) assert.ok(!looksLikeR1C1(name), name);
  });
});
