# Excel Script

Write a worksheet calculation as a small JavaScript program, then compile it into one native Microsoft 365 Excel formula. You can name intermediate results with `const`, factor work into local functions, and `return` the answer. The compiler writes `LET` for the names, `LAMBDA` for the functions and `IF` for conditionals. You paste the formula into a cell, and it recalculates like any other formula, with no macros, add-ins or workbook functions to install.

## Example

The source, [examples/ledger-balance.js](examples/ledger-balance.js), reads the first account name in `$B7:$F7`. It sums that account's debits and credits in the `CADLedger` table up to `BalanceSheetDate`, includes undated entries once, and returns debits minus credits:

```js
// Account balance from the CADLedger table, as of BalanceSheetDate.
// Put the formula in a row whose B:F cells hold the account name.
const names = ref("$B7:$F7");
const account = XLOOKUP(true, LEN(names) > 0, names);
const accounts = ref("CADLedger[Account]");
const dates = ref("CADLedger[Date]");
const cutoff = ref("BalanceSheetDate");

function sumSide(amounts) {
  const dated = SUMIFS(amounts, accounts, account, dates, "<>", dates, CONCAT("<=", cutoff));
  const undated = SUMIFS(amounts, accounts, account, dates, "");
  return dated + undated;
}

return sumSide(ref("CADLedger[DR]")) - sumSide(ref("CADLedger[CR]"));
```

`ref("...")` names a cell, range, table column or workbook name, and the text is written into the formula as it is. Because `$B7:$F7` stays a relative row reference, the lookup moves to `$B8:$F8` when the formula is filled down. In `LEN(names) > 0`, Excel applies `LEN` and `>` to each cell of the range, which produces the lookup mask.

`npm run example` compiles it:

```
=LET(
    account, XLOOKUP(TRUE, LEN($B7:$F7) > 0, $B7:$F7),
    dates, CADLedger[Date],
    sumSide, LAMBDA(amounts,
        SUMIFS(
            amounts,
            CADLedger[Account],
            account,
            dates,
            "<>",
            dates,
            CONCAT("<=", BalanceSheetDate)
        ) + SUMIFS(amounts, CADLedger[Account], account, dates, "")
    ),
    sumSide(CADLedger[DR]) - sumSide(CADLedger[CR])
)
```

Without `--pretty`, the formula is written on one line, ready to paste into a cell:

```
=LET(account,XLOOKUP(TRUE,LEN($B7:$F7)>0,$B7:$F7),dates,CADLedger[Date],sumSide,LAMBDA(amounts,SUMIFS(amounts,CADLedger[Account],account,dates,"<>",dates,CONCAT("<=",BalanceSheetDate))+SUMIFS(amounts,CADLedger[Account],account,dates,"")),sumSide(CADLedger[DR])-sumSide(CADLedger[CR]))
```

The compiler substituted the references that are cheaper to repeat than to name, and `dated` and `undated`, which are each used once. It kept `account` in a `LET` step so the lookup runs once rather than on every `sumSide` call.

### Expected result

Given this ledger, with `BalanceSheetDate` set to 2026-12-31:

| Account | Date       | DR  | CR |
| ------- | ---------- | --- | -- |
| Cash    | 2026-12-31 | 100 |    |
| Cash    |            |     | 25 |
| Cash    | 2027-01-05 | 40  |    |
| Other   | 2026-12-01 | 500 |    |

Row 7 has `B7` empty and `Cash` in `C7`. The formula returns **75**: the debit of 100 on the cutoff date, minus the undated credit of 25. The debit of 40 falls after the cutoff, and the 500 belongs to another account. Changing the credit to 30 recalculates the balance to **70**.

## Usage

Requires Node.js 20 or later. Run `npm install` once.

```sh
node bin/excelscript.js examples/ledger-balance.js           # one line, ready to paste
node bin/excelscript.js --pretty examples/ledger-balance.js  # indented, for the formula bar
echo 'return SUM(ref("A2:A10"));' | node bin/excelscript.js  # =SUM(A2:A10)
node bin/excelscript.js --json program.js                    # { ok, formula, diagnostics }
```

The CLI exits with 1 when the program has errors and prints each one with its location:

```
error[unknown-identifier]: `foo` is not declared.
 --> program.js:1:8
  |
1 | return foo + SUM(ref("A1:A3"));
  |        ^^^
  = hint: Declare it with const, or use ref("foo") for a workbook name.
```

From JavaScript:

```js
import { compile, formatDiagnostics } from 'excelscript';

const { ok, formula, diagnostics } = compile(source, { format: 'compact' }); // or 'pretty'
if (!ok) console.error(formatDiagnostics(diagnostics, source, 'program.js'));
```

`formula` is `null` when any diagnostic is an error. Each diagnostic has a `severity` (`error` or `warning`), a `code`, a `message`, an optional `hint`, and 1-based `line`, `column`, `endLine` and `endColumn`.

## Language

The source is plain JavaScript without type annotations, read as the body of a function: `const` declarations, function declarations, and a final `return`. Excel functions are called by name. Operators keep their JavaScript meaning where Excel has the same operator, with Excel's handling of ranges, errors and blank cells. Anything outside this subset is reported with its line and column.

[docs/language.md](docs/language.md) describes the supported syntax, where Excel's behavior differs from JavaScript's, how the formula is generated, and the limits the compiler checks.

## Development

```sh
npm test              # unit tests
npm run verify:excel  # checks formulas in Excel itself (Windows, Microsoft 365 Excel)
```

[scripts/verify-excel.ps1](scripts/verify-excel.ps1) starts a hidden Excel and builds the ledger above in a new workbook. It checks the results 75 and 70, fills the formula down a row, and runs the division example. It also compiles a set of programs that are valid JavaScript and checks that Excel calculates the same values as Node. Finally, it confirms that Excel accepts a formula at the compiler's length and nesting limits and refuses one just past them. The workbook is closed without saving.
