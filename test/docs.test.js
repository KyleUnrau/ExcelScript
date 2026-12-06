import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { describe, it } from 'node:test';
import { LEDGER_FORMULA, formula } from './helpers.js';

const read = (path) => readFileSync(new URL(path, import.meta.url), 'utf8').replaceAll('\r\n', '\n');

describe('README', () => {
  const readme = read('../README.md');
  const source = read('../examples/ledger-balance.js');

  it('shows the example source as it is in examples/', () => {
    assert.ok(readme.includes(source.trim()));
  });

  it('shows the formulas the compiler writes for it', () => {
    assert.ok(readme.includes(`\n${LEDGER_FORMULA}\n`));
    assert.ok(readme.includes(`\n${formula(source, { format: 'pretty' })}\n`));
  });
});

describe('docs/language.md', () => {
  it('shows a program that compiles', () => {
    const docs = read('../docs/language.md');
    const program = docs.match(/## Program shape[\s\S]*?```js\n([\s\S]*?)```/)[1];
    assert.equal(formula(program), '=LET(withTax,LAMBDA(amount,amount*(1+TaxRate)),withTax(SUM(Sales[Net])))');
  });

  it('shows the formula the compiler writes for a function that reads columns of a parameter', () => {
    const docs = read('../docs/language.md');
    const example = docs.match(/A function may read columns[\s\S]*?```js\n([\s\S]*?)\/\/ (=.*)\n```/);
    assert.equal(formula(example[1]), example[2]);
  });

  it('shows the formula the compiler writes for the if statement example', () => {
    const docs = read('../docs/language.md');
    const example = docs.match(/### `if` statements[\s\S]*?```js\n([\s\S]*?)\/\/ (=.*)\n```/);
    assert.equal(formula(example[1]), example[2]);
  });
});
