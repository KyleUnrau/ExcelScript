import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { describe, it } from 'node:test';
import { compile } from '../src/index.js';
import { LEDGER_FORMULA, formula } from './helpers.js';

const ledgerSource = readFileSync(new URL('../examples/ledger-balance.js', import.meta.url), 'utf8');

describe('ledger example', () => {
  it('compiles to one pasteable formula', () => {
    const result = compile(ledgerSource);
    assert.deepEqual(result, { ok: true, formula: LEDGER_FORMULA, diagnostics: [] });
  });

  it('defines one LAMBDA for sumColumn and calls it with the debit and credit column names', () => {
    assert.equal(LEDGER_FORMULA.match(/LAMBDA\(/g).length, 1);
    assert.match(LEDGER_FORMULA, /,sumColumn,LAMBDA\(columnName,/);
    assert.ok(LEDGER_FORMULA.endsWith(',sumColumn("DR",account,NetIncomeDate)-sumColumn("CR",account,NetIncomeDate))'));
  });

  it('writes the function for the ledger table and looks up the column it is given', () => {
    assert.ok(LEDGER_FORMULA.includes('INDEX(CADLedger,0,XMATCH(columnName,CADLedger[#Headers]))'));
  });

  it('writes the lookup row as given, so it moves when the formula is filled down', () => {
    assert.equal(LEDGER_FORMULA.split('$B18:$D18').length - 1, 2);
  });

  it('prints the same formula over indented lines in pretty format', () => {
    const pretty = formula(ledgerSource, { format: 'pretty' });
    assert.ok(pretty.startsWith('=LET(\n    account, XLOOKUP(TRUE, LEN($B18:$D18) > 0, $B18:$D18),\n'));
    assert.equal(pretty.replace(/\s+/g, ''), LEDGER_FORMULA);
  });
});

describe('simple output', () => {
  const cases = [
    ['return SUM(ref("A2:A10"));', '=SUM(A2:A10)'],
    ['return 42;', '=42'],
    ['return 1.5e21;', '=1.5E+21'],
    ['return 1e-7;', '=1E-7'],
    ['return 0x10;', '=16'],
    ['return true;', '=TRUE'],
    ['return \'say "hi"\';', '="say ""hi"""'],
    ['return `plain`;', '="plain"'],
    ['return [[1, 2], [3, -4]];', '={1,2;3,-4}'],
    ['return ["a", true, 0.5];', '={"a",TRUE,0.5}'],
    ['return sum(ref("A1:A3"));', '=SUM(A1:A3)'],
    ['return STDEV.S(ref("A1:A9")) + T_DIST_2T(1.5, 10);', '=STDEV.S(A1:A9)+T.DIST.2T(1.5,10)'],
    ['return BYROW(ref("A1:C3"), SUM);', '=BYROW(A1:C3,SUM)'],
    ['return ref("TaxOn")(ref("A1"));', '=TaxOn(A1)'],
    ['return ref("Sheet2!A1#");', '=Sheet2!A1#'],
    ['"use strict"; return 1;', '=1'],
  ];
  for (const [source, expected] of cases) {
    it(`${source} -> ${expected}`, () => assert.equal(formula(source), expected));
  }
});

describe('operators', () => {
  const cases = [
    ['return (-2) ** 2;', '=-2^2'],
    ['return -(2 ** 2);', '=-(2^2)'],
    ['return 2 ** 3 ** 2;', '=2^(3^2)'],
    ['return (2 ** 3) ** 2;', '=2^3^2'],
    ['return 2 ** -1;', '=2^-1'],
    ['return 1 - (2 - 3);', '=1-(2-3)'],
    ['return (1 - 2) - 3;', '=1-2-3'],
    ['return 1 + 2 * 3;', '=1+2*3'],
    ['return (1 + 2) * 3;', '=(1+2)*3'],
    ['return 6 / (2 * 3);', '=6/(2*3)'],
    ['return -(1 + 2);', '=-(1+2)'],
    ['return 2 * -3;', '=2*-3'],
    ['return 1 === (2 < 3);', '=1=(2<3)'],
    ['return 1 < 2 === true;', '=1<2=TRUE'],
    ['return 1 !== 2;', '=1<>2'],
    ['return 1 == 1 != false;', '=1=1<>FALSE'],
    ['return !(1 >= 2);', '=NOT(1>=2)'],
    ['return LEN(ref("A1:A3")) > 0;', '=LEN(A1:A3)>0'],
  ];
  for (const [source, expected] of cases) {
    it(`${source} -> ${expected}`, () => assert.equal(formula(source), expected));
  }
});

describe('conditional expressions', () => {
  it('compiles the division guard into IF, which only evaluates the branch it picks', () => {
    assert.equal(formula('const d = ref("A1"); return d === 0 ? 0 : 10 / d;'), '=IF(A1=0,0,10/A1)');
  });

  it('nests chained conditionals', () => {
    assert.equal(
      formula('const x = ref("A1"); return x > 0 ? 1 : x < 0 ? -1 : 0;'),
      '=IF(A1>0,1,IF(A1<0,-1,0))',
    );
  });

  it('may move a single-use calculation into the branch that uses it', () => {
    assert.equal(formula('const q = 10 / ref("A1"); return ref("A1") === 0 ? 0 : q;'), '=IF(A1=0,0,10/A1)');
  });

  it('keeps a shared calculation in LET instead of copying it into a branch', () => {
    assert.equal(
      formula('const d = ref("A1"); const q = 10 / d; return d === 0 ? 0 : q * q;'),
      '=LET(q,10/A1,IF(A1=0,0,q*q))',
    );
  });
});

describe('if statements', () => {
  it('compile an early return into IF, with the rest of the script as its third argument', () => {
    assert.equal(formula('const d = ref("A1");\nif (d === 0) return 0;\nreturn 10 / d;'), '=IF(A1=0,0,10/A1)');
  });

  it('compile if, else if and else', () => {
    const expected = '=IF(A1>0,1,IF(A1<0,-1,0))';
    assert.equal(formula('const x = ref("A1"); if (x > 0) { return 1; } else if (x < 0) { return -1; } else { return 0; }'), expected);
    assert.equal(formula('const x = ref("A1"); if (x > 0) return 1; else if (x < 0) return -1; return 0;'), expected);
    assert.equal(formula('const x = ref("A1"); if (x > 0) return 1; if (x < 0) return -1; return 0;'), expected);
  });

  it('keep declarations after an if in the branch that runs them', () => {
    assert.equal(
      formula('const d = ref("A1");\nif (d === 0) return 0;\nconst q = 10 / d;\nreturn q * q;'),
      '=IF(A1=0,0,LET(q,10/A1,q*q))',
    );
  });

  it('bind declarations inside a branch in a LET of its own', () => {
    assert.equal(
      formula('const x = SUM(ref("A1:A3"));\nif (x > 10) {\n  const y = x * 2;\n  return y * y;\n}\nreturn x;'),
      '=LET(x,SUM(A1:A3),IF(x>10,LET(y,x*2,y*y),x))',
    );
  });

  it('give a name in a branch its own Excel name when it shadows an outer one', () => {
    assert.equal(
      formula('const x = SUM(ref("A1:A3"));\nif (x > 10) {\n  const X = x * 2;\n  return X * X;\n}\nreturn x * x;'),
      '=LET(x,SUM(A1:A3),IF(x>10,LET(X_2,x*2,X_2*X_2),x*x))',
    );
  });

  it('hoist functions above the if, unless they read a const declared after it', () => {
    assert.equal(
      formula('if (ref("A1") > 0) return f(1);\nreturn f(2);\nfunction f(v) { return v * 2; }'),
      '=LET(f,LAMBDA(v,v*2),IF(A1>0,f(1),f(2)))',
    );
    assert.equal(
      formula('const d = ref("A1");\nif (d === 0) return 0;\nconst k = SUM(ref("B1:B3"));\nfunction f(v) { return v + k; }\nreturn f(d) * f(1);'),
      '=IF(A1=0,0,LET(k,SUM(B1:B3),f,LAMBDA(v,v+k),f(A1)*f(1)))',
    );
  });

  it('work inside functions', () => {
    assert.equal(
      formula('function direction(x) {\n  if (x > 0) return 1;\n  if (x < 0) return -1;\n  return 0;\n}\nreturn MAP(ref("A1:A3"), direction);'),
      '=LET(direction,LAMBDA(x,IF(x>0,1,IF(x<0,-1,0))),MAP(A1:A3,direction))',
    );
  });
});

describe('logical operators', () => {
  const cases = [
    // Comparisons are booleans, so they go straight into IF.
    ['return ref("A1") > 0 || ref("B1") > 0;', '=IF(A1>0,TRUE,B1>0)'],
    ['return ref("A1") > 0 && ref("B1") > 0;', '=IF(A1>0,B1>0,FALSE)'],
    ['const d = ref("A1"); return d !== 0 && 10 / d > 1;', '=IF(A1<>0,10/A1>1,FALSE)'],
    // Other values return an operand, tested with JavaScript's truthiness.
    ['return ref("A1") || "default";', '=IF((A1<>"")*(A1<>0)*(A1<>FALSE),A1,"default")'],
    ['return ref("A1") && ref("B1");', '=IF((A1<>"")*(A1<>0)*(A1<>FALSE),B1,A1)'],
    ['return SUM(ref("A1:A3")) || "none";', '=LET(operand,SUM(A1:A3),IF(operand,operand,"none"))'],
    ['return ref("A1") ?? "none";', '=IF(A1="","none",A1)'],
    ['return ref("A1:A3") * 2 ?? 0;', '=LET(operand,A1:A3*2,IF(operand="",0,operand))'],
    ['return MAP(ref("A1:A3"), (v) => v || "-");', '=MAP(A1:A3,LAMBDA(v,IF((v<>"")*(v<>0)*(v<>FALSE),v,"-")))'],
    // Conditions.
    ['if (ref("A1")) return 1; return 2;', '=IF((A1<>"")*(A1<>0)*(A1<>FALSE),1,2)'],
    ['return COUNT(ref("A1:A3")) ? 1 : 2;', '=IF(COUNT(A1:A3),1,2)'],
    ['const ok = ref("A1") > 0; return ok ? 1 : 2;', '=IF(A1>0,1,2)'],
    ['if (ref("A1") > 0 || ref("B1")) return 1; return 2;', '=IF(IF(A1>0,TRUE,(B1<>"")*(B1<>0)*(B1<>FALSE)),1,2)'],
    ['return !(ref("A1") > 0);', '=NOT(A1>0)'],
    ['return !ref("A1");', '=NOT((A1<>"")*(A1<>0)*(A1<>FALSE))'],
    ['return CONCAT(ref("A1"), "x") ? 1 : 2;', '=IF(LET(test,CONCAT(A1,"x"),(test<>"")*(test<>0)*(test<>FALSE)),1,2)'],
  ];
  for (const [source, expected] of cases) {
    it(`${source} -> ${expected}`, () => assert.equal(formula(source), expected));
  }
});

describe('null and undefined', () => {
  const cases = [
    ['return null;', '=""'],
    ['return undefined;', '=""'],
    ['if (ref("A1") > 0) return 1; return null;', '=IF(A1>0,1,"")'],
    ['return [1, null, undefined];', '={1,"",""}'],
    ['return ref("A1") === null;', '=A1=""'],
    ['return ref("A1") != undefined;', '=A1<>""'],
    ['return SUMIFS(ref("C1:C9"), ref("B1:B9"), null);', '=SUMIFS(C1:C9,B1:B9,"")'],
    ['return "a" + null;', '="a"&""'],
    ['const undefined = 5; return undefined;', '=5'],
  ];
  for (const [source, expected] of cases) {
    it(`${source} -> ${expected}`, () => assert.equal(formula(source), expected));
  }
});

describe('text joins', () => {
  const cases = [
    ['return "<=" + ref("A1");', '="<="&A1'],
    ['return ref("A1") + " items";', '=A1&" items"'],
    ['return "a" + 1 + 2;', '="a"&1&2'],
    ['return 1 + 2 + "a";', '=1+2&"a"'],
    ['return "a" + (1 + 2);', '="a"&1+2'],
    ['return ref("A1") + ("-" + ref("B1"));', '=A1&("-"&B1)'],
    ['return `total: ` + SUM(ref("A1:A3"));', '="total: "&SUM(A1:A3)'],
    ['return "a" + ref("A1") === "ab";', '="a"&A1="ab"'],
    ['const prefix = "<="; return COUNTIFS(ref("A1:A9"), prefix + ref("B1"));', '=COUNTIFS(A1:A9,"<="&B1)'],
    ['const label = "n=" + ref("A1"); return label + "!";', '="n="&A1&"!"'],
    ['return ref("A1") + ref("B1");', '=A1+B1'],
  ];
  for (const [source, expected] of cases) {
    it(`${source} -> ${expected}`, () => assert.equal(formula(source), expected));
  }
});

describe('table columns', () => {
  const cases = [
    ['const t = ref("CADLedger"); return SUM(t.DR) - SUM(t["CR"]);', '=SUM(CADLedger[DR])-SUM(CADLedger[CR])'],
    ['return SUM(ref("CADLedger").DR);', '=SUM(CADLedger[DR])'],
    ['const t = ref("Sales"); return SUM(t["Net Amount"]);', '=SUM(Sales[[Net Amount]])'],
    ['const t = ref("Sales"); return SUM(t["Units #[1]"]);', "=SUM(Sales[[Units '#'[1']]])"],
  ];
  for (const [source, expected] of cases) {
    it(`${source} -> ${expected}`, () => assert.equal(formula(source), expected));
  }

  it('may be read from a parameter: the function is written for the table each call passes', () => {
    assert.equal(
      formula('const a = ref("CADLedger");\nfunction total(t, k) { return SUM(t.DR) * k; }\nreturn total(a, 2) + total(a, 3);'),
      '=LET(total,LAMBDA(k,SUM(CADLedger[DR])*k),total(2)+total(3))',
    );
    assert.equal(
      formula('function total(t) { return ROWS(t) + SUM(t["Net Amount"]); }\nreturn total(ref("Sales"));'),
      '=LET(total,LAMBDA(ROWS(Sales)+SUM(Sales[[Net Amount]])),total())',
    );
  });

  it('write one copy of the function per table, named after it', () => {
    assert.equal(
      formula('function total(t) { return SUM(t.DR) - SUM(t.CR); }\nreturn total(ref("CADLedger")) + total(ref("USDLedger"));'),
      '=LET(total_CADLedger,LAMBDA(SUM(CADLedger[DR])-SUM(CADLedger[CR])),' +
        'total_USDLedger,LAMBDA(SUM(USDLedger[DR])-SUM(USDLedger[CR])),total_CADLedger()+total_USDLedger())',
    );
  });

  it('follow a table passed on from one function to another, and into nested functions', () => {
    assert.equal(
      formula('function side(t, k) { return SUM(t.DR) * k; }\nfunction both(t) { return side(t, 1) + side(t, 2); }\nreturn both(ref("CADLedger"));'),
      '=LET(side,LAMBDA(k,SUM(CADLedger[DR])*k),both,LAMBDA(side(1)+side(2)),both())',
    );
    assert.equal(
      formula('function outer(t) { function inner(x) { return SUM(t.DR) * x; } return inner(1) + inner(2); }\nreturn outer(ref("CADLedger"));'),
      '=LET(outer,LAMBDA(LET(inner,LAMBDA(x,SUM(CADLedger[DR])*x),inner(1)+inner(2))),outer())',
    );
  });

  it('may be named by a const bound to text', () => {
    assert.equal(formula('const t = ref("CADLedger");\nconst side = "DR";\nreturn SUM(t[side]);'), '=SUM(CADLedger[DR])');
  });

  it('look up a column whose name is calculated among the table headers', () => {
    assert.equal(
      formula('const t = ref("CADLedger");\nreturn SUM(t[ref("A1")]);'),
      '=SUM(INDEX(CADLedger,0,XMATCH(A1,CADLedger[#Headers])))',
    );
    assert.equal(
      formula('function sumColumn(name, t) { return SUMIFS(t[name], t.Account, "Cash"); }\nconst l = ref("CADLedger");\nreturn sumColumn("DR", l) - sumColumn("CR", l);'),
      '=LET(sumColumn,LAMBDA(name,SUMIFS(INDEX(CADLedger,0,XMATCH(name,CADLedger[#Headers])),CADLedger[Account],"Cash")),' +
        'sumColumn("DR")-sumColumn("CR"))',
    );
  });

  it('count as uses of the const that names the table', () => {
    assert.deepEqual(compile('const t = ref("CADLedger"); return SUM(t.DR);').diagnostics, []);
  });
});

describe('LET steps', () => {
  it('binds a calculation that is used more than once', () => {
    assert.equal(formula('const x = SUM(ref("A1:A3")); return x * x;'), '=LET(x,SUM(A1:A3),x*x)');
  });

  it('substitutes calculations that are used once', () => {
    assert.equal(formula('const x = SUM(ref("A1:A3")); return x + 1;'), '=SUM(A1:A3)+1');
    assert.equal(
      formula('const a = SUM(ref("A1:A3")); const b = a * 2; return b + 1;'),
      '=SUM(A1:A3)*2+1',
    );
  });

  it('follows aliases to the value they name', () => {
    assert.equal(formula('const a = SUM(ref("A1:A3")); const b = a; return b * b;'), '=LET(a,SUM(A1:A3),a*a)');
  });

  it('drops unused bindings and warns about them', () => {
    const result = compile('const unused = SUM(ref("A1")); return 1;');
    assert.equal(result.formula, '=1');
    assert.deepEqual(
      result.diagnostics.map(({ severity, code, line, column }) => ({ severity, code, line, column })),
      [{ severity: 'warning', code: 'unused-binding', line: 1, column: 7 }],
    );
  });

  it('keeps a calculation bound when its only use is inside a function', () => {
    assert.equal(
      formula('const total = SUM(ref("A1:A3")); return MAP(ref("B1:B3"), (v) => v / total);'),
      '=LET(total,SUM(A1:A3),MAP(B1:B3,LAMBDA(v,v/total)))',
    );
  });

  it('substitutes constants and references anywhere when that keeps the formula short', () => {
    assert.equal(
      formula('const rate = 0.05; return MAP(ref("B1:B3"), (v) => v * rate) + rate;'),
      '=MAP(B1:B3,LAMBDA(v,v*0.05))+0.05',
    );
    assert.equal(
      formula('const data = ref("\'Quarterly Results\'!$A$1:$A$100"); return SUM(data) + COUNT(data) + MAX(data);'),
      "=LET(data,'Quarterly Results'!$A$1:$A$100,SUM(data)+COUNT(data)+MAX(data))",
    );
  });

  it('never merges separate volatile calls, or splits a shared one', () => {
    assert.equal(formula('return RAND() - RAND();'), '=RAND()-RAND()');
    assert.equal(formula('const roll = RAND(); return roll - roll;'), '=LET(roll,RAND(),roll-roll)');
  });

  it('splits more than 126 bindings across nested LETs', () => {
    const count = 130;
    const lines = Array.from({ length: count }, (_, i) => `const item${i} = SUM(ref("A${i + 1}"));`);
    const uses = Array.from({ length: count }, (_, i) => `item${i} * item${i}`).join(' + ');
    const result = formula(`${lines.join('\n')}\nreturn ${uses};`);
    assert.ok(result.startsWith('=LET(item0,SUM(A1),'));
    assert.match(result, /,item125,SUM\(A126\),LET\(item126,SUM\(A127\),/);
    assert.equal(result.match(/LET\(/g).length, 2);
  });
});

describe('functions', () => {
  it('may be declared after the return', () => {
    assert.equal(
      formula('const k = SUM(ref("A1:A2")); return f(1) + f(2); function f(x) { return x * k; }'),
      '=LET(k,SUM(A1:A2),f,LAMBDA(x,x*k),f(1)+f(2))',
    );
  });

  it('may read constants declared after them', () => {
    assert.equal(
      formula('function f(x) { return x * k; } const k = SUM(ref("A1:A2")); return f(1) + f(2);'),
      '=LET(k,SUM(A1:A2),f,LAMBDA(x,x*k),f(1)+f(2))',
    );
  });

  it('nest inside other functions and close over their parameters', () => {
    assert.equal(
      formula('function outer(a) { function inner(b) { return a + b; } return inner(1) * inner(2); } return outer(ref("A1"));'),
      '=LET(outer,LAMBDA(a,LET(inner,LAMBDA(b,a+b),inner(1)*inner(2))),outer(A1))',
    );
  });

  it('keep their parameters apart from outer names they shadow', () => {
    assert.equal(
      formula('const x = SUM(ref("A1:A2")); function g(x) { return x * 2; } return g(x) + g(x + 1);'),
      '=LET(x,SUM(A1:A2),g,LAMBDA(x_2,x_2*2),g(x)+g(x+1))',
    );
  });

  it('may reuse a parameter name in separate arrow functions', () => {
    assert.equal(
      formula('return MAP(ref("A1:A3"), (v) => v + 1) + MAP(ref("B1:B3"), (v) => v * 2);'),
      '=MAP(A1:A3,LAMBDA(v,v+1))+MAP(B1:B3,LAMBDA(v,v*2))',
    );
  });

  it('can be passed as values', () => {
    assert.equal(
      formula('function double(v) { return v * 2; } return MAP(ref("A1:A3"), double);'),
      '=LET(double,LAMBDA(v,v*2),MAP(A1:A3,double))',
    );
  });

  it('may take no parameters', () => {
    assert.equal(
      formula('function baseline() { return SUM(ref("A1:A3")); } return baseline() + baseline();'),
      '=LET(baseline,LAMBDA(SUM(A1:A3)),baseline()+baseline())',
    );
  });

  it('may be const arrow functions with block bodies', () => {
    assert.equal(
      formula('const f = (x) => { const y = x * 2; return y + y; }; return f(1) + f(2);'),
      '=LET(f,LAMBDA(x,LET(y,x*2,y+y)),f(1)+f(2))',
    );
  });

  it('shadow Excel functions of the same name', () => {
    assert.equal(
      formula('function sum(a, b) { return a + b; } return sum(1, 2) * sum(3, 4);'),
      '=LET(sum_,LAMBDA(a,b,a+b),sum_(1,2)*sum_(3,4))',
    );
  });
});

describe('default parameters', () => {
  it('are optional LAMBDA parameters, and ISOMITTED applies the default', () => {
    assert.equal(
      formula('function grow(x, by = 0.05) { return x * (1 + by); } return grow(100) + grow(100, 0.1);'),
      '=LET(grow,LAMBDA(x,[by],x*(1+IF(ISOMITTED(by),0.05,by))),grow(100)+grow(100,0.1))',
    );
  });

  it('keep the defaulted value as a LET step when the body reads it more than once', () => {
    assert.equal(
      formula('function f(x, by = 0.05) { return x * by + by; } return f(100);'),
      '=LET(f,LAMBDA(x,[by],LET(by_2,IF(ISOMITTED(by),0.05,by),x*by_2+by_2)),f(100))',
    );
  });

  it('may read the parameters before them', () => {
    assert.equal(formula('const f = (a, b = a * 2) => a + b; return f(1) + f(1, 5);'), '=LET(f,LAMBDA(a,[b],a+IF(ISOMITTED(b),a*2,b)),f(1)+f(1,5))');
  });

  it('say nothing about the argument a call passes, so its truthiness is tested as JavaScript would', () => {
    assert.equal(
      formula('function f(x, flag = true) { return flag ? x : -x; } return f(ref("A1"));'),
      '=LET(f,LAMBDA(x,[flag],LET(flag_2,IF(ISOMITTED(flag),TRUE,flag),IF((flag_2<>"")*(flag_2<>0)*(flag_2<>FALSE),x,-x))),f(A1))',
    );
  });

  it('may follow a table parameter in a function written for its table', () => {
    assert.equal(
      formula('function total(t, side = 1) { return SUM(t.DR) * side; } return total(ref("CADLedger")) + total(ref("CADLedger"), -1);'),
      '=LET(total,LAMBDA([side],SUM(CADLedger[DR])*IF(ISOMITTED(side),1,side)),total()+total(-1))',
    );
  });
});

describe('generated names', () => {
  it('avoid names that read as cell addresses', () => {
    assert.equal(formula('const a1 = SUM(ref("B1:B2")); return a1 * a1;'), '=LET(a1_,SUM(B1:B2),a1_*a1_)');
    assert.equal(
      formula('const r = SUM(ref("A1:A2")); const c = SUM(ref("B1:B2")); return r * c + r * c;'),
      '=LET(r_,SUM(A1:A2),c_,SUM(B1:B2),r_*c_+r_*c_)',
    );
  });

  it('keep names apart that differ only by case', () => {
    assert.equal(
      formula('const total = SUM(ref("A1:A2")); const Total = SUM(ref("B1:B2")); return total * Total + total * Total;'),
      '=LET(total,SUM(A1:A2),Total_2,SUM(B1:B2),total*Total_2+total*Total_2)',
    );
  });

  it('do not hide workbook and table names used by ref()', () => {
    assert.equal(
      formula('const balanceSheetDate = SUM(ref("A1:A2")); return balanceSheetDate * ref("BalanceSheetDate") + balanceSheetDate;'),
      '=LET(balanceSheetDate_,SUM(A1:A2),balanceSheetDate_*BalanceSheetDate+balanceSheetDate_)',
    );
    assert.equal(
      formula('const ledger = SUM(ref("A1:A2")); return ledger * SUM(ref("Ledger[Amount]")) + ledger;'),
      '=LET(ledger_,SUM(A1:A2),ledger_*SUM(Ledger[Amount])+ledger_)',
    );
  });

  it('drop characters Excel does not allow', () => {
    assert.equal(
      formula('const $cost = SUM(ref("A1:A2")); const _qty = SUM(ref("B1:B2")); return $cost * _qty + $cost * _qty;'),
      '=LET(cost,SUM(A1:A2),qty,SUM(B1:B2),cost*qty+cost*qty)',
    );
  });
});

describe('compile()', () => {
  it('rejects a non-string source and an unknown format', () => {
    assert.throws(() => compile(42), TypeError);
    assert.throws(() => compile('return 1;', { format: 'wide' }), TypeError);
  });
});
