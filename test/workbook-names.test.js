import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { describe, it } from 'node:test';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { compile } from '../src/index.js';
import { error } from './helpers.js';

const SUM_COLUMN = `function sumColumn(columnName, account, ledger, cutoff) {
    const amounts = ledger[columnName];
    const accounts = ledger["Account"];
    const dates = ledger["Date"];

    const datedTransactionSum = SUMIFS(
        amounts,
        accounts, account,
        dates, "<=" + cutoff
    );

    const undatedTransactionSum = SUMIFS(
        amounts,
        accounts, account,
        dates, ""
    );

    return datedTransactionSum + undatedTransactionSum;
}
`;

const SUM_COLUMN_FORMULA =
  '=LAMBDA(columnName,account,ledger,cutoff,LET(' +
  'amounts,INDEX(ledger,0,XMATCH(columnName,OFFSET(ledger,-1,0,1))),' +
  'accounts,INDEX(ledger,0,XMATCH("Account",OFFSET(ledger,-1,0,1))),' +
  'dates,INDEX(ledger,0,XMATCH("Date",OFFSET(ledger,-1,0,1))),' +
  'SUMIFS(amounts,accounts,account,dates,"<="&cutoff)+SUMIFS(amounts,accounts,account,dates,"")))';

const LEDGER_BALANCE = `import sumColumn from workbook/sumColumn.js;

const ledger = ref("CADLedger");
const cutoff = ref("NetIncomeDate");
const names = ref("$B18:$D18");
const account = XLOOKUP(true, LEN(names) > 0, names);

return sumColumn("DR", account, ledger, cutoff) - sumColumn("CR", account, ledger, cutoff);
`;

/** Compiles a script that must define names, and returns { name: formula }. */
function definitions(source, options) {
  const result = compile(source, options);
  assert.ok(result.ok, `expected success, got ${JSON.stringify(result.diagnostics, null, 2)}`);
  assert.equal(result.formula, null);
  return Object.fromEntries(result.definitions.map(({ name, formula: text }) => [name, text]));
}

describe('a script without a return', () => {
  it('compiles a function to a LAMBDA for the Name Manager', () => {
    assert.deepEqual(compile(SUM_COLUMN), {
      ok: true,
      formula: null,
      definitions: [{ name: 'sumColumn', formula: SUM_COLUMN_FORMULA }],
      diagnostics: [],
    });
  });

  it('compiles each const and function separately, in source order', () => {
    const source = 'const taxRate = 0.05;\nconst ledger = ref("CADLedger");\nconst withTax = (amount) => amount * (1 + taxRate);';
    assert.deepEqual(compile(source).definitions, [
      { name: 'taxRate', formula: '=0.05' },
      { name: 'ledger', formula: '=CADLedger' },
      { name: 'withTax', formula: '=LAMBDA(amount,amount*(1+taxRate))' },
    ]);
  });

  it('refers to the other definitions by name, in any order', () => {
    const found = definitions('const total = net(ref("A1:A3")) * factor;\nconst factor = 2;\nfunction net(values) { return SUM(values); }');
    assert.equal(found.total, '=net(A1:A3)*factor');
  });

  it('allows recursion, which a workbook LAMBDA supports', () => {
    const found = definitions('function factorial(n) { return n <= 1 ? 1 : n * factorial(n - 1); }');
    assert.equal(found.factorial, '=LAMBDA(n_,IF(n_<=1,1,n_*factorial(n_-1)))');
  });

  it('writes a parameter with a default as an optional LAMBDA parameter', () => {
    const found = definitions('function withTax(amount, tax = 0.05) { return amount * (1 + tax); }');
    assert.equal(found.withTax, '=LAMBDA(amount,[tax],amount*(1+IF(ISOMITTED(tax),0.05,tax)))');
  });

  it('checks the number of arguments passed to a definition', () => {
    const found = error('function twice(x) { return x * 2; }\nconst four = twice(2, 3);');
    assert.equal(found.code, 'argument-count');
  });

  it('reads a column of a table named by a definition as a structured reference', () => {
    const found = definitions('const ledger = ref("CADLedger");\nconst debits = SUM(ledger.DR);');
    assert.equal(found.debits, '=SUM(CADLedger[DR])');
  });

  it('passes a table to a function defined in the same script by name', () => {
    const found = definitions('const ledger = ref("CADLedger");\nfunction net(t) { return SUM(t.DR) - SUM(t.CR); }\nconst balance = net(ledger);');
    assert.equal(found.balance, '=net(ledger)');
    assert.equal(found.net, '=LAMBDA(t_,SUM(INDEX(t_,0,XMATCH("DR",OFFSET(t_,-1,0,1))))-SUM(INDEX(t_,0,XMATCH("CR",OFFSET(t_,-1,0,1)))))');
  });

  it('still writes a nested function for a table it is given', () => {
    const source = 'const ledger = ref("CADLedger");\nfunction debits(account) {\n  function side(t) { return SUMIFS(t.DR, t.Account, account); }\n  return side(ledger);\n}';
    assert.equal(definitions(source).debits, '=LAMBDA(account,LET(side,LAMBDA(SUMIFS(CADLedger[DR],CADLedger[Account],account)),side()))');
  });

  it('prints each definition over indented lines in pretty format', () => {
    const found = definitions(SUM_COLUMN, { format: 'pretty' });
    assert.ok(found.sumColumn.startsWith('=LAMBDA(columnName, account, ledger, cutoff,\n    LET(\n'));
    assert.equal(found.sumColumn.replace(/\s+/g, ''), SUM_COLUMN_FORMULA.replace(/\s+/g, ''));
  });

  it('gives no definitions when there are errors', () => {
    const result = compile('const x = foo;');
    assert.equal(result.ok, false);
    assert.equal(result.formula, null);
    assert.equal(result.definitions, null);
  });

  it('reports a name Excel would not accept', () => {
    assert.match(error('const A1 = 2;').message, /^`A1` cannot be a workbook name: it reads as a cell address\.$/);
    assert.equal(error('const r = 2;').code, 'invalid-name');
    assert.equal(error('const $total = 2;').code, 'invalid-name');
    const fn = error('function sum(x) { return x; }');
    assert.equal(fn.code, 'invalid-name');
    assert.match(fn.message, /Excel function/);
  });

  it('reports names that differ only by case', () => {
    const found = error('const total = 1;\nconst Total = 2;');
    assert.equal(found.code, 'duplicate-declaration');
    assert.deepEqual([found.line, found.column], [2, 7]);
  });

  it('does not warn that a definition is unused', () => {
    assert.deepEqual(compile('const rateOfTax = 0.05;').diagnostics, []);
  });
});

// The files a script may import from, under a folder that does not exist on
// disk: compile reads them through readFile.
const ROOT = resolve('/excelscript-workspace');
const FILES = {
  'workbook/sumColumn.js': SUM_COLUMN,
  'rates.js': 'const TaxOn = (amount) => amount * 0.05;\nconst Rates = 2;\nconst ledgerTable = ref("CADLedger");\nconst total = 100;',
  'broken.js': 'const good = 1;\nconst bad = foo + bar;',
  'cell.js': 'return 1;',
  'tax.js': 'function withTax(amount, tax = 0.05) { return amount * (1 + tax); }',
  'odd.js': 'import { evenCheck } from ./even.js;\nfunction oddCheck(n) { return n === 0 ? false : evenCheck(n - 1); }',
  'even.js': 'import { oddCheck } from ./odd.js;\nfunction evenCheck(n) { return n === 0 ? true : oddCheck(n - 1); }',
};

/** Compiles source as the file main.js next to FILES. */
function compileWithFiles(source, options = {}) {
  const files = new Map(Object.entries(FILES).map(([path, text]) => [resolve(ROOT, path), text]));
  const readFile = (path) => {
    if (!files.has(path)) throw new Error(`ENOENT: ${path}`);
    return files.get(path);
  };
  return compile(source, { filename: join(ROOT, 'main.js'), readFile, ...options });
}

function importedFormula(source) {
  const result = compileWithFiles(source);
  assert.ok(result.ok, `expected success, got ${JSON.stringify(result.diagnostics, null, 2)}`);
  return result.formula;
}

function importError(source) {
  const found = compileWithFiles(source).diagnostics.filter((diagnostic) => diagnostic.severity === 'error');
  assert.equal(found.length, 1, `expected one error, got ${JSON.stringify(found, null, 2)}`);
  return found[0];
}

describe('import from a file', () => {
  it('calls a defined LAMBDA by name and passes tables as they are', () => {
    assert.deepEqual(compileWithFiles(LEDGER_BALANCE), {
      ok: true,
      formula:
        '=LET(account,XLOOKUP(TRUE,LEN($B18:$D18)>0,$B18:$D18),' +
        'sumColumn("DR",account,CADLedger,NetIncomeDate)-sumColumn("CR",account,CADLedger,NetIncomeDate))',
      diagnostics: [],
    });
  });

  it('accepts named imports, renaming with as, a quoted path, and a path without .js', () => {
    const source = 'import { TaxOn, Rates as rates } from "./rates.js"\nimport total from rates;\nreturn TaxOn(total) * rates;';
    assert.equal(importedFormula(source), '=TaxOn(total)*Rates');
  });

  it('reads the columns of an imported const bound to a table', () => {
    assert.equal(importedFormula('import { ledgerTable } from rates.js;\nreturn SUM(ledgerTable.DR);'), '=SUM(CADLedger[DR])');
  });

  it('checks the number of arguments passed to an imported function', () => {
    const found = importError('import sumColumn from workbook/sumColumn.js;\nreturn sumColumn("DR", ref("A1"));');
    assert.equal(found.code, 'argument-count');
    assert.equal(found.message, '`sumColumn` takes 4 arguments, but this call passes 2.');
  });

  it('lets a call to an imported function leave out arguments that have defaults', () => {
    assert.equal(importedFormula('import withTax from tax.js;\nreturn withTax(100) + withTax(100, 0.1);'), '=withTax(100)+withTax(100,0.1)');
    const found = importError('import withTax from tax.js;\nreturn withTax();');
    assert.equal(found.code, 'argument-count');
    assert.equal(found.message, '`withTax` takes 1 to 2 arguments, but this call passes 0.');
  });

  it('keeps LET and LAMBDA names from hiding an imported name', () => {
    assert.equal(importedFormula('import total from rates.js;\nconst f = (total) => total * 2;\nreturn f(total);'), '=LET(f,LAMBDA(total_,total_*2),f(total))');
  });

  it('can be used by definitions', () => {
    const result = compileWithFiles('import TaxOn from rates.js;\nconst withTax = (x) => x + TaxOn(x);');
    assert.deepEqual(result.definitions, [{ name: 'withTax', formula: '=LAMBDA(x,x+TaxOn(x))' }]);
  });

  it('allows two files that import from each other', () => {
    assert.equal(importedFormula('import { oddCheck } from odd.js;\nreturn oddCheck(3);'), '=oddCheck(3)');
    const odd = compileWithFiles(FILES['odd.js'], { filename: join(ROOT, 'odd.js') });
    assert.deepEqual(odd.definitions, [{ name: 'oddCheck', formula: '=LAMBDA(n_,IF(n_=0,FALSE,evenCheck(n_-1)))' }]);
  });

  it('keeps the positions of the code around it', () => {
    const found = importError('import total from rates.js; return foo;');
    assert.equal(found.code, 'unknown-identifier');
    assert.deepEqual([found.line, found.column], [1, 36]);
  });

  it('warns about a name imported and never used', () => {
    const result = compileWithFiles('import total from rates.js;\nreturn 1;');
    assert.equal(result.formula, '=1');
    assert.equal(result.diagnostics[0].code, 'unused-binding');
    assert.equal(result.diagnostics[0].message, '`total` is imported but never used.');
  });

  it('reports a file that cannot be read, pointing at the path', () => {
    const found = importError('import x from "missing/file.js";\nreturn x;');
    assert.equal(found.code, 'invalid-import');
    assert.equal(found.message, 'Cannot read `missing/file.js`.');
    assert.deepEqual([found.line, found.column, found.endColumn], [1, 15, 32]);
  });

  it('reports a name the file does not define, listing the names it does', () => {
    const found = importError('import sumTotal from workbook/sumColumn.js;\nreturn sumTotal(1);');
    assert.equal(found.message, '`workbook/sumColumn.js` does not define `sumTotal`.');
    assert.equal(found.hint, 'It defines `sumColumn`.');
    assert.equal(importError('import { taxon } from rates.js;\nreturn taxon(1);').hint, 'It defines `TaxOn`; imported names must match exactly.');
  });

  it('reports a file with errors', () => {
    const found = importError('import { good } from broken.js;\nreturn good;');
    assert.equal(found.message, '`broken.js` has 2 errors at line 2, column 13: `foo` is not declared.');
    assert.equal(found.hint, 'Compile broken.js to see them all.');
  });

  it('reports a file that returns a value', () => {
    assert.equal(importError('import x from cell.js;\nreturn x;').message, '`cell.js` returns a value, so it defines no names to import.');
  });

  it('reports namespace imports, Excel functions, and names Excel would not accept', () => {
    assert.match(error('import * as all from rates.js;\nreturn 1;').message, /namespace/);
    assert.match(error('import sum from rates.js;\nreturn 1;').message, /Excel function/);
    assert.match(error('import B2 from rates.js;\nreturn B2;').message, /cell address/);
    assert.equal(error('import x from;\nreturn 1;').message, 'Expected the file to import from.');
  });

  it('reports an import inside a function', () => {
    const found = error('function f() {\n  import x from rates.js;\n  return 1;\n}\nreturn f();');
    assert.equal(found.code, 'invalid-import');
    assert.deepEqual([found.line, found.column], [2, 3]);
  });

  it('reports a local declaration with an imported name', () => {
    assert.equal(importError('import total from rates.js;\nconst total = 1;\nreturn total;').code, 'duplicate-declaration');
  });
});

describe('excelscript CLI with definitions', () => {
  const cli = fileURLToPath(new URL('../bin/excelscript.js', import.meta.url));

  it('prints each name, then its formula', () => {
    const { status, stdout } = spawnSync(process.execPath, [cli], { input: 'const a_rate = 2;\nconst doubled = a_rate * 2;', encoding: 'utf8' });
    assert.equal(status, 0);
    assert.equal(stdout, 'a_rate\n=2\n\ndoubled\n=a_rate*2\n');
  });

  it('reads imports relative to the folder of the file it compiles', () => {
    const folder = mkdtempSync(join(tmpdir(), 'excelscript-'));
    try {
      mkdirSync(join(folder, 'workspace', 'workbook'), { recursive: true });
      writeFileSync(join(folder, 'workspace', 'workbook', 'sumColumn.js'), SUM_COLUMN);
      writeFileSync(join(folder, 'workspace', 'ledger-balance.js'), LEDGER_BALANCE);
      const { status, stdout } = spawnSync(process.execPath, [cli, join(folder, 'workspace', 'ledger-balance.js')], { cwd: folder, encoding: 'utf8' });
      assert.equal(status, 0);
      assert.match(stdout, /^=LET\(account,.*sumColumn\("DR",account,CADLedger,NetIncomeDate\)/);
    } finally {
      rmSync(folder, { recursive: true, force: true });
    }
  });
});
