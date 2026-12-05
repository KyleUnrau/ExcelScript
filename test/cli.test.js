import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { describe, it } from 'node:test';
import { LEDGER_FORMULA } from './helpers.js';

const cli = fileURLToPath(new URL('../bin/excelscript.js', import.meta.url));
const example = fileURLToPath(new URL('../examples/ledger-balance.js', import.meta.url));

function run(args, input) {
  return spawnSync(process.execPath, [cli, ...args], { input, encoding: 'utf8' });
}

describe('excelscript CLI', () => {
  it('prints the formula for a file', () => {
    const { status, stdout, stderr } = run([example]);
    assert.equal(status, 0);
    assert.equal(stdout, `${LEDGER_FORMULA}\n`);
    assert.equal(stderr, '');
  });

  it('reads standard input', () => {
    const { status, stdout } = run([], 'return SUM(ref("A2:A10"));');
    assert.equal(status, 0);
    assert.equal(stdout, '=SUM(A2:A10)\n');
  });

  it('prints pretty output', () => {
    const { stdout } = run(['--pretty', example]);
    assert.ok(stdout.startsWith('=LET(\n    account, '));
  });

  it('prints errors with their location and exits with 1', () => {
    const { status, stdout, stderr } = run([], 'return foo;');
    assert.equal(status, 1);
    assert.equal(stdout, '');
    assert.match(stderr, /^error\[unknown-identifier\]: `foo` is not declared\.\n --> <stdin>:1:8\n/);
  });

  it('prints warnings and still succeeds', () => {
    const { status, stdout, stderr } = run([], 'const unused = 1;\nreturn 2;');
    assert.equal(status, 0);
    assert.equal(stdout, '=2\n');
    assert.match(stderr, /^warning\[unused-binding\]/);
  });

  it('prints JSON', () => {
    const { status, stdout } = run(['--json'], 'return foo;');
    assert.equal(status, 1);
    const result = JSON.parse(stdout);
    assert.equal(result.ok, false);
    assert.equal(result.formula, null);
    assert.equal(result.diagnostics[0].code, 'unknown-identifier');
  });

  it('shows help', () => {
    const { status, stdout } = run(['--help']);
    assert.equal(status, 0);
    assert.match(stdout, /^Usage: excelscript/);
  });

  it('exits with 2 for bad arguments and unreadable files', () => {
    assert.equal(run(['--wide']).status, 2);
    assert.equal(run(['a.js', 'b.js']).status, 2);
    assert.equal(run(['no-such-file.js']).status, 2);
  });
});
