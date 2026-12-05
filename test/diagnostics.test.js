import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import { compile, formatDiagnostic } from '../src/index.js';
import { error, errors, formula } from './helpers.js';

function at(diagnostic) {
  return `${diagnostic.line}:${diagnostic.column}`;
}

describe('unknown identifiers', () => {
  it('point to the identifier', () => {
    const found = error('const total = SUM(acount);\nreturn total;');
    assert.equal(found.code, 'unknown-identifier');
    assert.equal(found.message, '`acount` is not declared.');
    assert.deepEqual([found.line, found.column, found.endLine, found.endColumn], [1, 19, 1, 25]);
    assert.equal(found.hint, 'Declare it with const, or use ref("acount") for a workbook name.');
  });

  it('are found inside functions', () => {
    const found = error('function f(x) {\n  const y = x + z;\n  return y;\n}\nreturn f(1);');
    assert.equal(found.code, 'unknown-identifier');
    assert.equal(at(found), '2:17');
  });

  it('are all reported, in source order', () => {
    const found = errors('const a = foo;\nconst b = bar;\nreturn a + b;');
    assert.deepEqual(found.map((item) => `${item.code} ${at(item)}`), ['unknown-identifier 1:11', 'unknown-identifier 2:11']);
  });

  it('explain JavaScript values Excel does not have', () => {
    assert.match(error('return undefined;').hint, /no undefined value/);
    assert.match(error('return NaN;').hint, /NA\(\)/);
  });

  it('suggest calling an Excel function that is used as a value', () => {
    const found = error('const f = SUM; return f(1);');
    assert.equal(found.code, 'function-as-value');
    assert.equal(found.message, '`SUM` is an Excel function; call it as SUM(...).');
    assert.equal(at(found), '1:11');
  });

  it('report unknown functions with a way to call workbook LAMBDAs', () => {
    const found = error('return SUMIFZ(ref("A1"));');
    assert.equal(found.code, 'unknown-function');
    assert.deepEqual([found.line, found.column, found.endColumn], [1, 8, 14]);
    assert.equal(found.hint, 'To call a LAMBDA defined in the workbook\'s Name Manager, write ref("SUMIFZ")(...).');
  });
});

describe('missing returns', () => {
  it('point to the end of the script', () => {
    const found = error('const x = SUM(ref("A1"));');
    assert.equal(found.code, 'missing-return');
    assert.equal(found.message, 'The script must end with a return statement.');
    assert.equal(at(found), '1:26');
  });

  it('point to the start of an empty script', () => {
    const found = error('');
    assert.equal(found.code, 'missing-return');
    assert.equal(at(found), '1:1');
  });

  it('point to the closing brace of a function', () => {
    const found = error('function f(x) {\n  const y = x;\n}\nreturn f(1);');
    assert.equal(found.code, 'missing-return');
    assert.equal(found.message, 'Function `f` must end with a return statement.');
    assert.equal(at(found), '3:1');
  });

  it('name the const that holds an arrow function', () => {
    const found = error('const f = (x) => {\n  const y = x;\n};\nreturn f(1);');
    assert.equal(found.message, 'Function `f` must end with a return statement.');
    assert.equal(at(found), '3:1');
  });

  it('require a value', () => {
    const found = error('return;');
    assert.equal(found.code, 'missing-return');
    assert.equal(found.message, 'The return statement needs a value.');
  });

  it('report code after the return', () => {
    const found = error('return 1; const x = 2;');
    assert.equal(found.code, 'unreachable-code');
    assert.equal(at(found), '1:11');
  });
});

describe('unsupported syntax', () => {
  const cases = [
    ['let x = 1; return x;', '1:1', /`let` declarations/, /Use const/],
    ['var x = 1; return x;', '1:1', /`var` declarations/],
    ['for (const v of [1]) {} return 1;', '1:1', /Loops/, /MAP, REDUCE, SCAN/],
    ['while (true) {} return 1;', '1:1', /Loops/],
    ['if (true) { return 1; } return 2;', '1:1', /`if` statements/, /test \? a : b/],
    ['const x = 1; x = 2; return x;', '1:14', /Assignment/],
    ['const x = 1; x++; return x;', '1:14', /`\+\+` and `--`/],
    ['SUM(1); return 1;', '1:1', /expression statement has no effect/],
    ['return 1 && 2;', '1:8', /&&/, /AND\(a, b\)/],
    ['return 1 || 2;', '1:8', /\|\|/, /OR\(a, b\)/],
    ['return 7 % 2;', '1:8', /%/, /MOD\(a, b\)/],
    ['return 6 & 3;', '1:8', /&/, /CONCAT/],
    ['return +ref("A1");', '1:8', /Unary \+/, /VALUE/],
    ['return typeof 1;', '1:8', /typeof/],
    ['return { a: 1 };', '1:8', /Object literals/],
    ['return null;', '1:8', /null/],
    ['return /a+/;', '1:8', /Regular expression/, /REGEXTEST/],
    ['return 10n;', '1:8', /BigInt/],
    ['return `a${1}`;', '1:8', /placeholders/, /CONCAT/],
    ['return ref("A1").value;', '1:8', /Property access/],
    ['return ref("A1")?.value;', '1:8', /Optional chaining/],
    ['return new Date();', '1:8', /`new`/],
    ['return (1, 2);', '1:9', /Comma expressions/],
    ['return [1, SUM(2)];', '1:12', /only hold numbers, text/, /HSTACK or VSTACK/],
    ['return [[1, 2], [3]];', '1:8', /same length/],
    ['async function f() { return 1; } return f();', '1:1', /Async/],
    ['function f(a = 1) { return a; } return f(1);', '1:12', /Default parameter/],
    ['function f(...a) { return 1; } return f(1);', '1:12', /Rest parameters/],
    ['const { a } = ref("A1"); return a;', '1:7', /Destructuring/],
    ['class A {} return 1;', '1:1', /Classes/],
    ['try { } catch { } return 1;', '1:1', /`try`/, /IFERROR/],
    ['return MAP(ref("A1:A2"), function named(x) { return x; });', '1:35', /Named function expressions/],
    ['return LET(1);', '1:8', /LET cannot be called/, /const/],
    ['return LAMBDA(1);', '1:8', /LAMBDA cannot be called/, /arrow function/],
    ['return SUM(...ref("A1:A2"));', '1:12', /Spread/],
  ];
  for (const [source, location, message, hint] of cases) {
    it(source, () => {
      const found = error(source);
      assert.equal(found.code, 'unsupported-syntax');
      assert.equal(at(found), location);
      assert.match(found.message, message);
      if (hint) assert.match(found.hint, hint);
    });
  }

  it('reports parse errors with their position', () => {
    const found = error('const x: number = 1;\nreturn x;');
    assert.equal(found.code, 'syntax-error');
    assert.equal(found.message, 'Unexpected token.');
    assert.equal(at(found), '1:8');
    assert.match(found.hint, /TypeScript/);
  });

  it('reports a duplicate declaration', () => {
    const found = error('const a = 1;\nconst a = 2;\nreturn a;');
    assert.equal(found.code, 'syntax-error');
    assert.equal(found.line, 2);
  });

  it('reports duplicate functions and parameters, which sloppy JavaScript allows', () => {
    const twice = error('function f() { return 1; }\nfunction f() { return 2; }\nreturn f();');
    assert.equal(twice.code, 'duplicate-declaration');
    assert.equal(at(twice), '2:10');
    assert.equal(error('function f(a, a) { return a; }\nreturn f(1, 2);').code, 'duplicate-declaration');
  });

  it('refuses + with text, which Excel cannot add', () => {
    const found = error('return "Total: " + ref("A1");');
    assert.equal(found.code, 'text-concatenation');
    assert.match(found.hint, /CONCAT\(a, b\)/);
  });
});

describe('references', () => {
  const cases = [
    ['return ref(1);', /one text literal/],
    ['const t = "A1"; return ref(t);', /one text literal/],
    ['return ref("A1", "B1");', /one text literal/],
    ['return ref("A1:B2:C3");', /"A1:B2:C3" is not a reference Excel can use here/],
    ['return ref("XFE1");', /column XFE is past XFD/],
    ['return ref("A0");', /row 0 is outside/],
    ['return ref("Table1[Amount");', /brackets are not closed/],
    ['return ref("A1 B1");', /expected a cell/],
    ['return ref;', /ref must be called/],
  ];
  for (const [source, message] of cases) {
    it(source, () => {
      const found = error(source);
      assert.equal(found.code, 'invalid-reference');
      assert.match(found.message, message);
    });
  }
});

describe('functions', () => {
  it('check the number of arguments to a local function', () => {
    const found = error('function f(a) { return a; } return f(1, 2);');
    assert.equal(found.code, 'argument-count');
    assert.equal(found.message, '`f` takes 1 argument, but this call passes 2.');
    assert.equal(at(found), '1:36');
  });

  it('report recursion, which LET cannot bind', () => {
    const found = error('function fact(n) { return n <= 1 ? 1 : n * fact(n - 1); } return fact(5);');
    assert.equal(found.code, 'recursive-function');
    assert.equal(at(found), '1:10');
    assert.match(found.hint, /Name Manager/);
  });

  it('report mutual recursion', () => {
    const found = errors('function a(n) { return b(n); } function b(n) { return a(n); } return a(1);');
    assert.ok(found.length > 0);
    assert.ok(found.every((item) => item.code === 'recursive-function'));
  });
});

describe('use before declaration', () => {
  it('reports a const read before its declaration', () => {
    const found = error('const a = b + 1;\nconst b = 2;\nreturn a;');
    assert.equal(found.code, 'used-before-declaration');
    assert.equal(found.message, '`b` is used before its declaration has run.');
    assert.equal(at(found), '1:11');
  });

  it('reports a const read through a function call', () => {
    const found = error('const a = f(1);\nconst k = 2;\nfunction f(x) { return x + k; }\nreturn a;');
    assert.equal(found.code, 'used-before-declaration');
    assert.equal(found.message, '`k` is used through the call to `f` before its declaration has run.');
    assert.equal(at(found), '1:11');
  });

  it('reports a const read in its own value', () => {
    assert.equal(error('const x = x + 1; return x;').code, 'used-before-declaration');
  });

  it('reports a callback that reads a later const', () => {
    assert.equal(error('const m = MAP(ref("A1:A2"), (v) => v + k); const k = 2; return m;').code, 'used-before-declaration');
  });

  it('allows a function value to read a later const', () => {
    assert.equal(formula('const f = (v) => v * k; const k = SUM(ref("A1")); return f(1) + f(2);'), '=LET(k,SUM(A1),f,LAMBDA(v,v*k),f(1)+f(2))');
  });
});

describe('formatDiagnostic', () => {
  it('shows the source line with a caret under the problem', () => {
    const source = 'const total = SUM(acount);\nreturn total;';
    const [diagnostic] = compile(source).diagnostics;
    assert.equal(
      formatDiagnostic(diagnostic, source, 'ledger.js'),
      [
        'error[unknown-identifier]: `acount` is not declared.',
        ' --> ledger.js:1:19',
        '  |',
        '1 | const total = SUM(acount);',
        '  |                   ^^^^^^',
        '  = hint: Declare it with const, or use ref("acount") for a workbook name.',
      ].join('\n'),
    );
  });

  it('keeps tabs so the caret lines up', () => {
    const source = '\treturn foo;';
    const [diagnostic] = compile(source).diagnostics;
    assert.equal(formatDiagnostic(diagnostic, source).split('\n')[4], '  | \t       ^^^');
  });
});
