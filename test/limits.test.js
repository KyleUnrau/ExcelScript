import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import { LIMITS } from '../src/index.js';
import { error, formula } from './helpers.js';

// CONCAT of 40 texts of 200 characters plus one of `last` characters compiles
// to a formula of 8,131 + last characters.
function concatOf(last, count = 40) {
  const texts = Array.from({ length: count }, () => `"${'x'.repeat(200)}"`);
  texts.push(`"${'x'.repeat(last)}"`);
  return `CONCAT(${texts.join(', ')})`;
}

function nested(depth, inner = '1') {
  return `${'ABS('.repeat(depth)}${inner}${')'.repeat(depth)}`;
}

describe('formula length', () => {
  it(`accepts a formula of exactly ${LIMITS.formulaLength} characters`, () => {
    assert.equal(formula(`return ${concatOf(61)};`).length, 8192);
  });

  it('reports the measured length and the expression that contributes most', () => {
    const found = error(`return ${concatOf(62)};`);
    assert.equal(found.code, 'formula-too-long');
    assert.equal(found.message, 'The formula is 8,193 characters long; Excel allows at most 8,192.');
    assert.equal(`${found.line}:${found.column}`, '1:8');
    assert.match(found.hint, /accounts for 8,192 of those characters/);
  });

  it('points to the largest LET step', () => {
    const found = error(
      `const small = SUM(ref("A1:A2"));\nconst big = ${concatOf(0, 41)};\nreturn LEN(big) + LEN(big) + small + small;`,
    );
    assert.equal(found.code, 'formula-too-long');
    assert.equal(`${found.line}:${found.column}`, '2:7');
  });
});

describe('function nesting', () => {
  it('accepts 65 functions on one path: the outermost plus 64 nested levels', () => {
    assert.equal(formula(`return ${nested(65)};`), `=${nested(65)}`);
  });

  it('reports the depth and the innermost function of the deepest path', () => {
    const found = error(`return ${nested(66)};`);
    assert.equal(found.code, 'nesting-too-deep');
    assert.equal(found.message, 'The formula nests functions 65 levels deep; Excel allows at most 64.');
    assert.equal(`${found.line}:${found.column}`, `1:${8 + 65 * 4}`);
  });

  it('counts each conditional as an IF', () => {
    const chain = (count) => Array.from({ length: count }, (_, i) => `ref("A1") === ${i} ? ${i} : `).join('');
    assert.ok(formula(`return ${chain(65)}-1;`).startsWith('=IF(A1=0,0,IF('));
    assert.equal(error(`return ${chain(66)}-1;`).code, 'nesting-too-deep');
  });

  it('counts LET and calls of local functions, as Excel does', () => {
    const calls = (count) => `${'f('.repeat(count)}1${')'.repeat(count)}`;
    const source = (count) => `function f(v) { return v + 1; }\nreturn ${calls(count)};`;
    assert.ok(formula(source(64)).startsWith('=LET(f,LAMBDA(v,v+1),f(f('));
    assert.equal(error(source(65)).code, 'nesting-too-deep');
  });

  it('keeps const steps when substituting them would nest too deeply', () => {
    const source = `const a = ${nested(40)};\nreturn ${nested(30, 'a')};`;
    assert.equal(formula(source), `=LET(a,${nested(40)},${nested(30, 'a')})`);
  });
});

describe('expression depth', () => {
  it('compiles the longest chain of operators that fits in a formula', () => {
    assert.equal(formula(`return ${Array(4096).fill('1').join(' + ')};`).length, 8192);
  });

  it('reports an expression too deep to compile instead of crashing', () => {
    for (const source of [`return ${Array(20000).fill('1').join(' + ')};`, `return ${nested(5000)};`]) {
      const found = error(source);
      assert.equal(found.code, 'too-complex');
      assert.match(found.hint, /SUM/);
    }
  });
});

describe('other limits', () => {
  it(`allows text of ${LIMITS.textLiteral} characters and reports longer text`, () => {
    assert.equal(formula(`return "${'x'.repeat(255)}";`).length, 258);
    const found = error(`return "${'x'.repeat(256)}";`);
    assert.equal(found.code, 'text-too-long');
    assert.equal(found.message, 'Text in an Excel formula is limited to 255 characters; this text has 256.');
    assert.match(found.hint, /CONCAT/);
  });

  it(`allows ${LIMITS.functionArguments} arguments to a function and reports more`, () => {
    const args = (count) => Array.from({ length: count }, () => '1').join(', ');
    assert.ok(formula(`return SUM(${args(255)});`).startsWith('=SUM(1,1,'));
    assert.equal(error(`return SUM(${args(256)});`).code, 'too-many-arguments');
  });

  it(`reports a function with more than ${LIMITS.lambdaParameters} parameters`, () => {
    const params = Array.from({ length: 254 }, (_, i) => `p${i}`).join(', ');
    assert.equal(error(`function f(${params}) { return 1; }\nreturn f;`).code, 'too-many-parameters');
  });
});
