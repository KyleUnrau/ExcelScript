# The Excel Script language

Excel Script is a subset of JavaScript that compiles into one Excel formula. This page lists what the subset contains, where the result behaves like Excel rather than JavaScript, and what the compiler does to produce the formula. The output needs Microsoft 365 Excel, because it uses `LET` and `LAMBDA`.

## Program shape

A program is the body of a function. It holds `const` declarations, function declarations and `if` statements that return, and ends with a `return`:

```js
const rate = ref("TaxRate");
const net = SUM(ref("Sales[Net]"));

function withTax(amount) {
  return amount * (1 + rate);
}

return withTax(net);
```

- Each `const` needs a value, and a binding cannot be reassigned. `let` and `var` are reported.
- Function declarations are hoisted as in JavaScript, so helpers may follow the `return`. Code of any other kind after the `return` is reported as unreachable.
- A function body follows the same rules: `const` declarations, nested function declarations, `if` statements that return, and a final `return`. See [`if` statements](#if-statements).
- The returned value may be a single value or an array, which spills into neighboring cells.
- `"use strict";` and empty statements are allowed and ignored.
- A program with declarations and no `return` defines names for the workbook instead of computing one value. See [Workbook names](#workbook-names).

## Values

| Source | Formula | Notes |
| --- | --- | --- |
| `42`, `0.5`, `1e21`, `0x10` | `42`, `0.5`, `1E+21`, `16` | |
| `"text"`, `'text'`, `` `text` `` | `"text"` | At most 255 characters, an Excel limit. Join longer text with `CONCAT`. A template literal may not contain `${...}`. |
| `true`, `false` | `TRUE`, `FALSE` | |
| `[1, 2, 3]` | `{1,2,3}` | An array constant: one row. |
| `[[1, 2], [3, 4]]` | `{1,2;3,4}` | Rows of equal length. Elements must be numbers, text or booleans; build arrays of calculated values with `HSTACK` or `VSTACK`. |

`null` and `undefined` compile to `""`. See [null and undefined](#null-and-undefined).

`NaN`, `Infinity`, regular expressions, BigInts and objects have no Excel equivalent and are reported.

## References

`ref("...")` takes one text literal and writes it into the formula unchanged, so the reference behaves exactly as if you had typed it:

| Kind | Examples |
| --- | --- |
| Cells and ranges | `ref("A1")`, `ref("$B7:$F7")`, `ref("A:A")`, `ref("3:5")`, `ref("A1#")` (a spilled range) |
| Other sheets | `ref("Sheet2!A1:B10")`, `ref("'Quarterly Results'!$A$1")`, `ref("[Book.xlsx]Sheet1!A1")` |
| Table columns | `ref("CADLedger[Account]")`, `ref("Table1[[#This Row],[Amount]]")`, `ref("[@Amount]")` |
| Workbook names | `ref("BalanceSheetDate")`, `ref("Sheet1!LocalName")` |

A `const` bound to a table, or `ref("Table")` itself, can name a column as a property. The compiler writes the structured reference, putting a column name with spaces or special characters in a second pair of brackets:

```js
const ledger = ref("CADLedger");
ledger.DR                   // CADLedger[DR]
ledger["Opening Balance"]   // CADLedger[[Opening Balance]]
```

The column name may also be a value. A `const` bound to text names the column as text does. Any other value, such as a parameter or a cell, is looked up among the table's headers while Excel calculates. `INDEX` returns a range, so the column can go where Excel requires one, as in `SUMIFS`:

```js
ledger[side]          // const side = "DR": CADLedger[DR]
ledger[columnName]    // INDEX(CADLedger,0,XMATCH(columnName,CADLedger[#Headers]))
```

A name that matches no header gives `#N/A`. `ledger[DR]` with no `DR` declared is reported, since `ledger["DR"]` is most likely meant.

A function may read columns of a table passed to it. In Excel, a `LAMBDA` parameter holds values without column names, so the compiler writes the function for the table instead: when a call passes a table, as `ref("Table")` or a `const` bound to one, the call uses a copy of the function in which that parameter is the table. That also applies when the function passes the parameter on to another function that reads its columns.

```js
const ledger = ref("CADLedger");
function net(t) { return SUM(t.DR) - SUM(t.CR); }
return net(ledger);
// =LET(net,LAMBDA(SUM(CADLedger[DR])-SUM(CADLedger[CR])),net())
```

- A function called with two tables is written twice, as `net_CADLedger` and `net_USDLedger`.
- The function is only written as it stands, without a table, when something calls it with another value or uses it as a value, as in `MAP(range, net)`. Reading a column of the parameter is then reported.

Relative parts of a reference move when the formula is filled or copied. `$B7:$F7` becomes `$B8:$F8` one row down, while table columns and workbook names stay put. The text is checked when the program is compiled: an unbalanced bracket, a column past `XFD`, or text that is not one of the forms above is reported. Because the reference is fixed at compile time, `ref()` cannot take a calculated value. Use `INDIRECT` or `OFFSET` for references built at calculation time.

A `LAMBDA` saved in the workbook's Name Manager is called through `ref`: `ref("TaxOn")(amount)` compiles to `TaxOn(amount)`. When a file of this project defines it, importing it, as in `import TaxOn from workbook/tax.js;`, lets you write `TaxOn(amount)` directly. See [Importing names](#importing-names).

## Excel functions

A name that is not declared in the program is looked up among Excel's built-in functions. Excel ignores case, so `sum(...)` and `SUM(...)` both compile to `SUM(...)`. Names with dots, such as `STDEV.S(...)` and `NORM.S.DIST(...)`, are written as they are. JavaScript cannot spell a name such as `T.DIST.2T`, so you may use underscores in place of the dots: `T_DIST_2T(...)`.

- An Excel function may be passed as a value to a function that takes one, as in `BYROW(ref("A1:C3"), SUM)`.
- An unknown function name is reported, with a hint to call workbook `LAMBDA`s through `ref`.
- `LET` and `LAMBDA` cannot be called directly. Use `const` and functions, and the compiler writes them.
- A local declaration hides an Excel function of the same name, as JavaScript scoping implies.

## Operators

| Source | Formula | Notes |
| --- | --- | --- |
| `a + b`, `a - b`, `a * b`, `a / b` | `a+b`, `a-b`, `a*b`, `a/b` | |
| `"<=" + a` | `"<="&a` | See [Joining text](#joining-text). |
| `a ** b` | `a^b` | |
| `-a` | `-a` | |
| `a === b`, `a == b` | `a=b` | Text compares without regard to case. |
| `a !== b`, `a != b` | `a<>b` | |
| `<`, `<=`, `>`, `>=` | the same | |
| `!a` | `NOT(a)` | See [Conditions](#conditions). |
| `test ? a : b` | `IF(test,a,b)` | |
| `a && b`, `a \|\| b` | `IF(a,b,FALSE)`, `IF(a,TRUE,b)` | For other operands than booleans, see [Logical operators](#logical-operators). |
| `a ?? b` | `IF(a="",b,a)` | See [null and undefined](#null-and-undefined). |

Parentheses in the formula follow Excel's precedence rules, which differ from JavaScript's, so `(-2) ** 2` compiles to `-2^2` and `-(2 ** 2)` to `-(2^2)`. Excel applies unary minus before `^` and evaluates `^` from left to right, so `2 ** 3 ** 2` compiles to `2^(3^2)`.

**Operators on ranges work cell by cell.** When an operand is a range or an array, Excel applies the operator to each element and returns an array of the same shape. `LEN(names) > 0` is an array of `TRUE` and `FALSE`, one for each cell of `names`, which is what `XLOOKUP(true, LEN(names) > 0, names)` needs. `ref("A1:A3") * 2` is an array of three numbers. The same applies to function calls that expect a single value, such as `LEN` here.

### Joining text

In JavaScript, `+` joins when either operand is text. Excel's `+` only adds numbers and joins with `&`. The compiler writes `&` when it can see that an operand of `+` is text: a text literal, a `const` bound to text, or another join. Chains follow JavaScript's order, from left to right:

| Source | Formula | JavaScript result |
| --- | --- | --- |
| `"<=" + date` | `"<="&date` | |
| `"a" + 1 + 2` | `"a"&1&2` | `"a12"` |
| `1 + 2 + "a"` | `1+2&"a"` | `"3a"`: Excel's `+` binds more tightly than `&` |

When neither operand is visibly text, as in `ref("A1") + ref("B1")`, the compiler writes `+`. If a cell holds text, Excel's `+` returns `#VALUE!` where JavaScript would join, so use `CONCAT` to join values that may be text. Booleans join as `TRUE` and `FALSE` rather than `true` and `false`, and numbers are written as Excel formats them, with at most 15 significant digits.

Not supported: `%` (use `MOD`, which takes the sign of the divisor rather than the dividend), the bitwise operators (use `BITAND`, `BITOR`, `BITXOR`, `BITLSHIFT`, `BITRSHIFT`), unary `+` (use `VALUE` or `N`), `typeof`, `in`, `instanceof`, assignment, `++` and `--`.

## Functions

Function declarations and arrow functions compile to `LAMBDA`:

```js
function sumSide(amounts) { ... }        // a LET step named sumSide
const double = (x) => x * 2;             // the same, from an arrow function
MAP(ref("A1:A3"), (x) => x * 2);         // an inline LAMBDA
```

- Functions may read the constants and parameters of the scopes around them, as closures do.
- A function may be passed as a value, as in `MAP(range, double)`, or take no parameters.
- A call must pass the declared number of arguments, leaving out only those of [parameters with defaults](#default-parameters), because a `LAMBDA` called with the wrong number of arguments returns `#VALUE!`.
- Recursion is reported, because `LET` cannot bind a `LAMBDA` that calls itself. A recursive function can be [defined as a workbook name](#defining-names), where Excel allows recursion, and imported where it is used.
- Rest parameters, destructuring, `async` functions, generators and named function expressions are reported.

Reading a `const` before its declaration has run is reported, as JavaScript would throw at that point. That includes reads through a function called too early, and reads in a callback that runs while the value is computed, as in `MAP`. A function may read a constant declared after it, provided it is only called after that constant exists.

### Default parameters

A parameter with a default value becomes an optional `LAMBDA` parameter, written in brackets. `ISOMITTED` tells whether a call left it out, and the body reads the default in that case:

```js
function withTax(amount, taxRate = 0.05) {
  return amount * (1 + taxRate);
}
// withTax: =LAMBDA(amount,[taxRate],amount*(1+IF(ISOMITTED(taxRate),0.05,taxRate)))
```

`withTax(100)` and `withTax(100, 0.1)` are both valid calls, from the program or, for a [definition](#defining-names), from any cell, where Excel's formula tooltip shows `[taxRate]` as optional. When the body reads the parameter more than once, the `IF` is a `LET` step, so it is calculated once.

- Parameters with defaults come last: a parameter without one cannot follow them, because a call can only leave out its last arguments.
- A default may read the parameters before it, and the constants and functions around the function, but not the function's own declarations.
- The default says nothing about the value a call passes. `flag = true` does not make `flag` a boolean, so `if (flag)` tests it as JavaScript would test any value.
- Write `true` and `false` for booleans. `TRUE` is the name of an Excel function.

## Workbook names

A formula that several cells share is best saved once, under a name in the workbook's Name Manager. One program defines such names, and others import them.

### Defining names

A program whose top level holds declarations and no `return` defines names. Each top-level `const` and function compiles to a formula of its own, which you save in the Name Manager under the same name: a function becomes a `LAMBDA`, and a `const` the formula for its value.

```js
function sumColumn(columnName, account, ledger) {
  return SUMIFS(ledger[columnName], ledger.Account, account);
}
// sumColumn: =LAMBDA(columnName,account,ledger,SUMIFS(INDEX(ledger,0,XMATCH(columnName,OFFSET(ledger,-1,0,1))),INDEX(ledger,0,XMATCH("Account",OFFSET(ledger,-1,0,1))),account))
```

The CLI prints each name followed by its formula. From JavaScript, `compile` returns `definitions`, a list of `{ name, formula }` in source order, and `formula` is `null`.

- The definitions are workbook names, so they refer to one another by name, in any order, and a function may call itself.
- The name is written into the workbook as it is, so it must be one Excel accepts: not a cell address such as `A1` or `TAX2023`, not `r` or `c`, not `TRUE` or `FALSE`, and without `$`. Excel ignores case, so two definitions that differ only by case are reported, and so is a definition with the name of an Excel function, such as `rate` or `sum`.
- Inside a definition, the rest of the language is unchanged. A nested function still becomes a `LAMBDA` bound in a `LET`.

**Columns of a table parameter.** A defined function is called from other formulas, so the compiler cannot write a copy of it for each table it is given, as it does for a [local function](#references). A column of a parameter is looked up instead among the headers in the row above the range the call passes. For a table such as `CADLedger`, which stands for the table's data rows, that row is the header row, and `ledger.Account` reads the `Account` column. `INDEX` returns a range, so the column can go where Excel requires one, as in `SUMIFS`.

Reaching the row above a range needs `OFFSET`, which is volatile: Excel recalculates every formula that calls the function after any change in the workbook, rather than only when its inputs change. For a large table, consider passing the columns themselves as parameters.

### Importing names

`import` names definitions from the file that defines them, so the program can use them by name. The formula refers to the workbook name, so the definitions must also be saved in the Name Manager:

```js
import sumLedgerTillDate from workbook/sumLedgerColumn.js;
import { TaxOn, Rates as rates } from "./rates.js";
```

- The path is relative to the folder of the importing file. Without a file, as for standard input, it is relative to the current folder. Quotes are optional for a path without spaces, and `.js` may be left out.
- The compiler reads the file and reports an import when the file cannot be read, has errors, returns a value rather than defining names, or does not define the name imported.
- An imported function is called by its name, and a call must pass the number of arguments the function declares. Its arguments are passed as they are: a table such as `ref("CADLedger")` is passed as the table, ready for a defined function to read its columns.
- An imported `const` bound to a table, such as `const ledger = ref("CADLedger");`, can name columns, as in `ledger.DR`.
- `import name from file` imports the definition with that name. `as` gives a name another identifier in the program; the formula uses the defined name.
- Two files may import from each other, as workbook names may refer to each other.
- Imports go at the top level. A name defined only in the workbook, with no file, is called through `ref("Name")(...)`.

## Where Excel differs from JavaScript

The formula runs in Excel, so values behave as Excel values:

- **Errors are values.** `10 / 0` is `#DIV/0!` rather than `Infinity`. An error passes through operators and most functions into the result, and the compiler neither adds nor removes error handling. Use `IFERROR` or `IFNA` to handle one. A `LET` step whose value is an error affects the result only if it is used.
- **Blank cells** read as `0` in arithmetic and as `""` in text comparisons. `ref("A1") === 0` is `TRUE` when A1 is empty.
- **Comparisons** of text ignore case. A number and text are never equal, and any text compares as greater than any number.
- **Booleans** count as 1 and 0 in arithmetic, as in JavaScript.

### Conditions

`test ? a : b` compiles to `IF(test, a, b)`, which returns the branch it picks: with a single `TRUE` or `FALSE` condition, Excel calculates only that branch. An error in the other branch does not reach the result, so `d === 0 ? 0 : 10 / d` returns 0 when `d` is 0. When the condition is an array, `IF` works element by element: it calculates both branches and picks from them per element. An error in the condition itself is the result.

**Truthiness follows JavaScript.** The test of `?:`, `if` and `!`, and the operands of `&&` and `||` there, count `FALSE`, `0`, `""`, `null` and an empty cell as false, and any other value as true, element by element. Excel's `IF` agrees for numbers and booleans, but returns `#VALUE!` for text. So a test the compiler cannot see is a number or a boolean is written as JavaScript's test:

| Source | Formula |
| --- | --- |
| `if (a > b)`, `if (ISBLANK(a))`, `if (COUNT(r))` | `IF(a>b, …)`: a comparison, a boolean or a number goes straight into `IF` |
| `if (ref("A1"))` | `IF((A1<>"")*(A1<>0)*(A1<>FALSE), …)` |
| `if (CONCAT(a, b))` | `IF(LET(test,CONCAT(a,b),(test<>"")*(test<>0)*(test<>FALSE)), …)` |

The compiler knows the kind of a literal, a comparison, arithmetic, `!`, a `const` bound to one of these, and Excel functions that always return a boolean (such as `AND`, `OR`, `ISBLANK`, `ISNUMBER`) or a number (such as `SUM`, `COUNT`, `COUNTIFS`, `ROWS`, `LEN`).

### Logical operators

`&&` and `||` work element by element, like the other operators: `ref("A1:A9") > 0 || ref("B1:B9") > 0` is an array of booleans, one for each row. `AND` and `OR` collapse a range into one value, so use them for "all" and "any" over a range: `AND(ref("A1:A9") > 0)`.

As in JavaScript, `a && b` and `a || b` return one of their operands, and only calculate `b` when `a` does not decide the result. Both compile to `IF`, which with a single condition calculates only the branch it picks:

| Source | Formula |
| --- | --- |
| `d !== 0 && 10 / d > 1` | `IF(d<>0,10/d>1,FALSE)`, so a zero `d` never reaches the division |
| `ref("A1") \|\| "default"` | `IF((A1<>"")*(A1<>0)*(A1<>FALSE),A1,"default")` |
| `SUM(r) \|\| "none"` | `LET(operand,SUM(r),IF(operand,operand,"none"))` |

When the left operand is a calculation that the result may return, it is bound with `LET` so it is calculated once. When it is an array, `IF` calculates both operands and picks per element, and an error in an element it does not pick does not reach the result.

### null and undefined

Excel has no blank value that a formula can return: a reference to an empty cell returns `0`. `null` and `undefined` compile to empty text, `""`, which the cell shows as blank and which compares equal to an empty cell:

| Source | Formula | Notes |
| --- | --- | --- |
| `return null;` | `""` | The cell shows nothing. |
| `[1, null]` | `{1,""}` | |
| `x === null`, `x == undefined` | `x=""` | `TRUE` for `null`, `""` and an empty cell. |
| `x !== null` | `x<>""` | |
| `a ?? b` | `IF(a="",b,a)` | `""` counts as null. |
| `SUMIFS(r, dates, null)` | `SUMIFS(r,dates,"")` | As a criterion, matches empty cells. |

- `null` and `undefined` are the same value, and equal to `""`: `"" === null` is `TRUE`, and `"" ?? "x"` is `"x"`.
- `null` has no numeric value in Excel, where `""` in arithmetic is `#VALUE!`. `null + 1`, or `null` in any other calculation, is reported as `null-arithmetic`; `null` in a join is empty text, so `"a" + null` is `"a"`.
- A program may declare its own `undefined`, which then hides this one.

### `if` statements

An `if` statement whose branch returns compiles to `IF`, so its condition behaves as in a conditional expression. Without an `else`, the rest of the body is what runs when the condition is false, and becomes the third argument of the `IF`:

```js
const d = ref("A1");
if (d === 0) return 0;
const q = 10 / d;
return q * q;
// =IF(A1=0,0,LET(q,10/A1,q*q))
```

- `if`, `else if` and `else` chains compile to nested `IF`s. A branch may be a single `return` or a block with its own `const` declarations, which become a `LET` inside that branch.
- Every branch must end with a `return`. An `if` with no `else` must be followed by a `return` for when its condition is false.
- Declarations after an `if` only run when its condition is false, so they stay inside that `IF`'s branch. A `const` declared after an `if` cannot be read before it, in the `if`'s condition or branch, as JavaScript would throw there.
- Function declarations are hoisted above the `if`, unless they read a `const` declared after it.

## What the compiler writes

- Each scope with bindings becomes one `LET`, and each function becomes a `LAMBDA` bound in that `LET`. The declarations after an `if`, and those inside a branch, become a `LET` inside that branch of the `IF`. A scope with more than 126 bindings, the most one `LET` takes, continues in a nested `LET`.
- Bindings appear in source order, except that a function moves below the constants it reads, because a `LET` name only sees the names before it.
- **Simple programs stay simple.** `return SUM(ref("A2:A10"));` compiles to `=SUM(A2:A10)`. The compiler:
  - drops bindings nothing uses, with a warning;
  - replaces an alias such as `const b = a` with what it names;
  - writes a literal or reference in place wherever that keeps the formula from growing. A short reference such as `$B7:$F7` is repeated, and a long one used many times stays a `LET` step;
  - writes a calculation used once in place, unless that use is inside a function, where it would be recalculated on every call.
- **Calculations are never merged or moved out of a branch.** Each source call is its own formula call, so `RAND() - RAND()` stays two calls, and `const r = RAND(); return r - r;` stays one `LET` step. A calculation is only ever moved to the place that uses it, so nothing leaves a conditional branch.
- If writing single-use calculations in place would nest functions past Excel's limit, the compiler keeps every `const` as its own `LET` step instead.
- **Names.** `LET` and `LAMBDA` names come from the source identifiers, adjusted to be legal and unambiguous in Excel. A name that reads as a cell or R1C1 reference (`a1`, `r`, `c`), matches an Excel function (`sum`, `n`, `t`, `price`), or matches a table or workbook name used in a `ref` gets a trailing underscore: `a1_`, `sum_`. Excel ignores case, so names that differ only by case get a number: `total` and `Total_2`. Characters Excel does not allow, such as `$`, become underscores, and leading ones are dropped. A name is never reused inside its own scope, so no name hides another.

## Limits

The compiler reports a formula that Excel would refuse, with the measured size and a source expression that contributes to it. [scripts/verify-excel.ps1](../scripts/verify-excel.ps1) checks the length and nesting limits against Excel itself.

| Limit | Value | Reported as |
| --- | --- | --- |
| Formula length, including `=` | 8,192 characters | `formula-too-long`, pointing at the largest step |
| Function nesting | 64 levels inside the outermost function: 65 functions on one path, counting each Excel function, `IF`, `LET`, `LAMBDA` and call of a local function | `nesting-too-deep`, pointing at the deepest call |
| Text in a formula | 255 characters | `text-too-long` |
| Arguments to one function | 255 | `too-many-arguments` |
| Parameters of one function | 253 | `too-many-parameters` |

Excel also limits a formula's internal, compiled form to 16,384 bytes. That size depends on Excel's own encoding and cannot be measured from the text, so check large formulas by entering them in Excel.

## Diagnostics

Every diagnostic has a stable `code`:

| Code | Meaning |
| --- | --- |
| `syntax-error` | The source is not valid JavaScript. |
| `unsupported-syntax` | Valid JavaScript outside the subset, with a hint where Excel has an equivalent. |
| `unknown-identifier` | A name that is neither declared nor an Excel function. |
| `unknown-function` | A call of a name that is neither a local function nor an Excel function. |
| `function-as-value` | An Excel function used as a value outside a call's arguments. |
| `invalid-reference` | `ref()` without one text literal, or with text that is not a reference. |
| `missing-return` | A script, function or `if` branch without a final `return`, or a `return` with no value. A script with declarations and no `return` [defines names](#defining-names) instead. |
| `invalid-import` | An `import` from a file that cannot be read, has errors, returns a value, or does not define the name; or one that is not at the top level, imports a namespace, or names an Excel function or something Excel would not accept as a name. |
| `invalid-name` | A definition whose name Excel would not accept, or that is the name of an Excel function. |
| `unreachable-code` | Code after the `return`. |
| `duplicate-declaration` | A second declaration of a name in one scope, including an imported name, or two definitions that differ only by case. |
| `used-before-declaration` | A `const` read before its declaration has run, including one declared after an `if` that returns. |
| `recursive-function` | A function that calls itself, directly or through other functions. |
| `argument-count` | A call of a local function with the wrong number of arguments. |
| `invalid-number` | A number too large for Excel. |
| `null-arithmetic` | `null` or `undefined` in a calculation, where Excel's `""` would be `#VALUE!`. |
| `text-too-long`, `too-many-arguments`, `too-many-parameters`, `formula-too-long`, `nesting-too-deep` | An Excel limit; see [Limits](#limits). |
| `too-complex` | An expression nested thousands of levels deep, beyond what the compiler can walk. A chain of operators such as `a + b + c + ...` is not nested in this sense, and compiles at any length Excel allows. |
| `unused-binding` (warning) | A `const`, function or import nothing uses. It is left out of the formula. Definitions are never reported, since other formulas use them. Not reported in a scope with errors, where an error may hide a use. |

## Not in this release

Loops, `switch`, mutation, objects, classes, `async` code, writes to the workbook, and TypeScript syntax such as type annotations are outside the subset. Use Excel's array functions (`MAP`, `REDUCE`, `SCAN`, `MAKEARRAY`, `SEQUENCE`) in place of loops.
