// Finds the files a script imports from and checks what it imports: that the
// file exists, compiles, defines names rather than returning a value, and
// defines each name imported. What a file defines is read from its syntax,
// so two files may import from each other, as workbook names may refer to
// each other.

import { readFileSync } from 'node:fs';
import { dirname, extname, resolve } from 'node:path';
import { parse } from 'acorn';
import { DiagnosticBag } from './diagnostics.js';
import { extractImports } from './imports.js';
import { declaredNames, definesNames } from './lower.js';

export function defaultReadFile(path) {
  return readFileSync(path, 'utf8');
}

/**
 * Resolves each import from extractImports. context holds filename, the
 * importing file or undefined for text without a file; readFile; modules, a
 * Map of the files read so far by path; and check(path, source), which
 * compiles a file and returns its diagnostics, or undefined when that file is
 * already being compiled.
 *
 * Returns { name, local, loc, arity, minArity, table } for every import,
 * reporting the ones that cannot be resolved. arity is the number of
 * parameters of an imported function, minArity the number a call must pass,
 * and table the table an imported const is bound to.
 */
export function resolveImports(imports, context, diagnostics) {
  return imports.map((entry) => {
    const resolved = { name: entry.name, local: entry.local, loc: entry.loc, arity: null, minArity: null, table: undefined };
    const module = loadModule(entry.path, context);
    if (!module) {
      diagnostics.error(
        'invalid-import',
        `Cannot read \`${entry.path}\`.`,
        entry.pathLoc,
        context.filename
          ? 'The path is relative to the folder of the importing file.'
          : 'Without a file name, the path is relative to the current folder.',
      );
      return resolved;
    }
    if (!reportModuleProblem(module, entry, context, diagnostics)) return resolved;

    const definition = module.definitions.get(entry.name);
    if (!definition) {
      const names = [...module.definitions.keys()];
      const sameLetters = names.find((name) => name.toUpperCase() === entry.name.toUpperCase());
      diagnostics.error(
        'invalid-import',
        `\`${entry.path}\` does not define \`${entry.name}\`.`,
        entry.loc,
        sameLetters ? `It defines \`${sameLetters}\`; imported names must match exactly.` : `It defines ${list(names)}.`,
      );
      return resolved;
    }
    return { ...resolved, arity: definition.arity, minArity: definition.minArity, table: definition.table };
  });
}

// Reports a file that does not compile or that returns a value. Returns
// true when names can be imported from it.
function reportModuleProblem(module, entry, context, diagnostics) {
  if (module.diagnostics === undefined) module.diagnostics = context.check(module.path, module.source);
  const errors = (module.diagnostics ?? []).filter((diagnostic) => diagnostic.severity === 'error');
  if (errors.length > 0) {
    const [first] = errors;
    const where = first.line === undefined ? '' : ` at line ${first.line}, column ${first.column}`;
    diagnostics.error(
      'invalid-import',
      `\`${entry.path}\` has ${errors.length === 1 ? 'an error' : `${errors.length} errors`}${where}: ${first.message}`,
      entry.pathLoc,
      `Compile ${entry.path} to see ${errors.length === 1 ? 'it' : 'them all'}.`,
    );
    return false;
  }
  if (!module.definesNames) {
    diagnostics.error(
      'invalid-import',
      `\`${entry.path}\` returns a value, so it defines no names to import.`,
      entry.pathLoc,
      'Import from a file of const and function declarations without a return.',
    );
    return false;
  }
  return true;
}

// A path without an extension may leave out .js.
function loadModule(specifier, context) {
  const base = context.filename ? dirname(resolve(context.filename)) : process.cwd();
  const path = resolve(base, specifier);
  for (const candidate of extname(path) ? [path] : [path, `${path}.js`]) {
    if (context.modules.has(candidate)) return context.modules.get(candidate);
    let source;
    try {
      source = context.readFile(candidate);
    } catch {
      continue;
    }
    if (typeof source !== 'string') continue;
    const module = describeModule(candidate, source);
    context.modules.set(candidate, module);
    return module;
  }
  return undefined;
}

function describeModule(path, source) {
  const module = { path, source, definesNames: false, definitions: new Map(), diagnostics: undefined };
  const { text } = extractImports(source, new DiagnosticBag());
  let program;
  try {
    program = parse(text, { ecmaVersion: 'latest', sourceType: 'script', allowReturnOutsideFunction: true });
  } catch {
    return module; // compiling the file reports it
  }
  module.definesNames = definesNames(program.body);
  for (const definition of declaredNames(program.body)) module.definitions.set(definition.name, definition);
  return module;
}

function list(names) {
  const quoted = names.map((name) => `\`${name}\``);
  if (quoted.length === 0) return 'no names';
  return quoted.length === 1 ? quoted[0] : `${quoted.slice(0, -1).join(', ')} and ${quoted.at(-1)}`;
}
