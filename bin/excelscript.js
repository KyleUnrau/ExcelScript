#!/usr/bin/env node
import { readFileSync } from 'node:fs';
import { parseArgs } from 'node:util';
import { compile, formatDiagnostic } from '../src/index.js';

const USAGE = `Usage: excelscript [options] [file]

Compiles an Excel Script file into one Excel formula and prints it.
Reads standard input when no file is given, or when the file is "-".

Options:
  --pretty   Break LET, LAMBDA and long calls over indented lines.
  --json     Print { ok, formula, diagnostics } as JSON.
  -h, --help Show this help.`;

let parsed;
try {
  parsed = parseArgs({
    allowPositionals: true,
    options: {
      pretty: { type: 'boolean' },
      json: { type: 'boolean' },
      help: { type: 'boolean', short: 'h' },
    },
  });
} catch (error) {
  console.error(`${error.message}\n\n${USAGE}`);
  process.exit(2);
}

const { values, positionals } = parsed;
if (values.help) {
  console.log(USAGE);
  process.exit(0);
}
if (positionals.length > 1) {
  console.error(`Expected at most one file.\n\n${USAGE}`);
  process.exit(2);
}

const file = positionals[0] ?? '-';
let source;
try {
  source = readFileSync(file === '-' ? 0 : file, 'utf8');
} catch (error) {
  console.error(`Cannot read ${file === '-' ? 'standard input' : file}: ${error.message}`);
  process.exit(2);
}

const result = compile(source, { format: values.pretty ? 'pretty' : 'compact' });
if (values.json) {
  console.log(JSON.stringify(result, null, 2));
} else {
  const name = file === '-' ? '<stdin>' : file;
  for (const diagnostic of result.diagnostics) console.error(`${formatDiagnostic(diagnostic, source, name)}\n`);
  if (result.ok) console.log(result.formula);
}
process.exitCode = result.ok ? 0 : 1;
