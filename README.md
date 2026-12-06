# Excel Script

Write a worksheet calculation as a small JavaScript program, then compile it into one native Microsoft 365 Excel formula. You can name intermediate results with `const`, factor work into local functions, branch with `if`, and `return` the answer. The compiler writes `LET` for the names, `LAMBDA` for the functions and `IF` for conditions and logical operators. You paste the formula into a cell, and it recalculates like any other formula, with no macros, add-ins or workbook functions to install.

## Example

The source, [examples/ledger-balance.js](examples/ledger-balance.js), reads the first account name in `$B18:$D18`. It sums that account's debits and credits in the `CADLedger` table up to `NetIncomeDate`, includes undated entries once, and returns debits minus credits:

```js
// Account balance from the CADLedger table, as of NetIncomeDate.
// Put the formula in a row whose B:D cells hold the account name.
const ledger = ref("CADLedger");
const cutoff = ref("NetIncomeDate");
const names = ref("$B18:$D18");
const account = XLOOKUP(true, LEN(names) > 0, names);

function sumColumn(columnName, account, ledger, cutoff) {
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

return sumColumn("DR", account, ledger, cutoff) - sumColumn("CR", account, ledger, cutoff);
```

`ref("...")` names a cell, range, table or workbook name, and the text is written into the formula as it is. Because `$B18:$D18` stays a relative row reference, the lookup moves to `$B19:$D19` when the formula is filled down. In `LEN(names) > 0`, Excel applies `LEN` and `>` to each cell of the range, which produces the lookup mask.

`sumColumn` takes the ledger table and the name of a column. A `LAMBDA` parameter holds values without column names, so the compiler writes `sumColumn` for the `CADLedger` table that every call passes, and drops that parameter. The column name is only known when `sumColumn` is called, so `ledger[columnName]` looks the column up among the table's headers. `INDEX` returns a range, which `SUMIFS` requires.

`npm run example` compiles it:

```
=LET(
    account, XLOOKUP(TRUE, LEN($B18:$D18) > 0, $B18:$D18),
    sumColumn, LAMBDA(columnName, account_2, cutoff,
        LET(
            amounts, INDEX(CADLedger, 0, XMATCH(columnName, CADLedger[#Headers])),
            SUMIFS(
                amounts,
                CADLedger[Account],
                account_2,
                CADLedger[Date],
                "<=" & cutoff
            ) + SUMIFS(amounts, CADLedger[Account], account_2, CADLedger[Date], "")
        )
    ),
    sumColumn("DR", account, NetIncomeDate) - sumColumn("CR", account, NetIncomeDate)
)
```

Without `--pretty`, the formula is written on one line, ready to paste into a cell:

```
=LET(account,XLOOKUP(TRUE,LEN($B18:$D18)>0,$B18:$D18),sumColumn,LAMBDA(columnName,account_2,cutoff,LET(amounts,INDEX(CADLedger,0,XMATCH(columnName,CADLedger[#Headers])),SUMIFS(amounts,CADLedger[Account],account_2,CADLedger[Date],"<="&cutoff)+SUMIFS(amounts,CADLedger[Account],account_2,CADLedger[Date],""))),sumColumn("DR",account,NetIncomeDate)-sumColumn("CR",account,NetIncomeDate))
```

The compiler substituted the references that are cheaper to repeat than to name, and `datedTransactionSum` and `undatedTransactionSum`, which are each used once. It kept `account` in a `LET` step so the lookup runs once rather than on every `sumColumn` call, and `amounts`, which both `SUMIFS` read.

### Expected result

Given this ledger, with `NetIncomeDate` set to 2026-12-31:

| Account | Date       | DR  | CR |
| ------- | ---------- | --- | -- |
| Cash    | 2026-12-31 | 100 |    |
| Cash    |            |     | 25 |
| Cash    | 2027-01-05 | 40  |    |
| Other   | 2026-12-01 | 500 |    |

Row 18 has `B18` empty and `Cash` in `C18`. The formula returns **75**: the debit of 100 on the cutoff date, minus the undated credit of 25. The debit of 40 falls after the cutoff, and the 500 belongs to another account. Changing the credit to 30 recalculates the balance to **70**.

## More examples

### A balance sheet history

[examples/balance-sheet-historical.js](examples/balance-sheet-historical.js) fills a column of a reporting table, one row per date. For the account named in `Z4`, each row shows either the account's balance on that date or the movement on that date, depending on the workbook name `Mode`. A row stays blank when the ledger has no entries on its date and the date is not before `BalanceSheetDate`:

```js
const ledger = ref("CADLedger");
const accountName = ref("Z$4");
const reportingDate = ref("[@Date]");
const balanceSheetDate = ref("BalanceSheetDate");

function computeLedgerColumn(
    account,
    dateCriteria,
    column,
    accountRange,
    dateRange
) {
    return SUMIFS(
        column,
        accountRange, account,
        dateRange, dateCriteria
    );
}

function computeLedgerDelta(
    account,
    dateCriteria,
    ledger
) {
    const debitSum = computeLedgerColumn(account, dateCriteria, ledger["DR"], ledger["Account"], ledger["Date"]);
    const creditSum = computeLedgerColumn(account, dateCriteria, ledger["CR"], ledger["Account"], ledger["Date"]);

    return debitSum - creditSum;
}

function computeBalance(
    account,
    date,
    ledger
) {
    return computeLedgerDelta(account, "<=" + date, ledger) + computeLedgerDelta(account, "", ledger);
}

if (COUNTIFS(ledger["Date"], reportingDate) > 0 || balanceSheetDate > reportingDate) {
    if (ref("Mode") === "Balances") return computeBalance(accountName, reportingDate, ledger);
    return computeLedgerDelta(accountName, reportingDate, ledger);
}

return undefined;
```

It uses several things the first example does not:

- **Tables as parameters.** `computeLedgerDelta` reads `ledger["DR"]`, `ledger["Account"]` and `ledger["Date"]` from its `ledger` parameter. A `LAMBDA` parameter holds values without column names, so every call that passes the `CADLedger` table uses a version of the function written for that table. The table is passed on from `computeBalance` to `computeLedgerDelta`, and neither `LAMBDA` takes it as a parameter.
- **`if` statements and early returns.** The nested `if`s become nested `IF`s, and the code after the outer `if` becomes the value when its condition is false.
- **`||`** compiles to `IF(a, TRUE, b)`, which only calculates `b` when it needs to.
- **`return undefined;`** gives `""`, which the cell shows as blank.
- **`"<=" + date`** joins text, so it compiles to `"<="&date`.

The compiled formula:

```
=LET(
    computeLedgerColumn, LAMBDA(account, dateCriteria, column_, accountRange, dateRange,
        SUMIFS(column_, accountRange, account, dateRange, dateCriteria)
    ),
    computeLedgerDelta, LAMBDA(account, dateCriteria,
        computeLedgerColumn(
            account,
            dateCriteria,
            CADLedger[DR],
            CADLedger[Account],
            CADLedger[Date]
        ) - computeLedgerColumn(
            account,
            dateCriteria,
            CADLedger[CR],
            CADLedger[Account],
            CADLedger[Date]
        )
    ),
    computeBalance, LAMBDA(account, date_,
        computeLedgerDelta(account, "<=" & date_) + computeLedgerDelta(account, "")
    ),
    IF(
        IF(
            COUNTIFS(CADLedger[Date], [@Date]) > 0,
            TRUE,
            BalanceSheetDate > [@Date]
        ),
        IF(
            Mode = "Balances",
            computeBalance(Z$4, [@Date]),
            computeLedgerDelta(Z$4, [@Date])
        ),
        ""
    )
)
```

### Early returns and blank cells

`null` and `undefined` compile to `""`. `target === null` is true for an empty cell too:

```js
const sales = ref("B2");
const target = ref("C2");

if (target === null) return null; // no target yet: leave the cell blank
if (target === 0) return "n/a";
return sales / target;
```

```
=IF(C2="","",IF(C2=0,"n/a",B2/C2))
```

### Logic over whole columns

Comparisons and logical operators work cell by cell, so `large || exported` is a column of `TRUE` and `FALSE`, one per row, ready for `FILTER`. Use `AND(...)` and `OR(...)` when you want a single answer for a whole range.

```js
const large = ref("Sales[Amount]") > 10000;
const exported = ref("Sales[Region]") === "Export";

return FILTER(ref("Sales[Invoice]"), large || exported, "none");
```

```
=FILTER(Sales[Invoice],IF(Sales[Amount]>10000,TRUE,Sales[Region]="Export"),"none")
```

### Defaults and text

`a ?? b` uses `b` when `a` is blank, and `+` with text joins it:

```js
const name = ref("A2") ?? "(unnamed)";
const total = SUM(ref("B2:M2"));

return name + ": " + TEXT(total, "#,##0.00");
```

```
=IF(A2="","(unnamed)",A2)&": "&TEXT(SUM(B2:M2),"#,##0.00")
```

### One function, several tables

A function called with different tables is written once for each table:

```js
function net(ledger) {
  return SUM(ledger.DR) - SUM(ledger.CR);
}

return net(ref("CADLedger")) + net(ref("USDLedger")) * ref("USDRate");
```

```
=LET(
    net_CADLedger, LAMBDA(SUM(CADLedger[DR]) - SUM(CADLedger[CR])),
    net_USDLedger, LAMBDA(SUM(USDLedger[DR]) - SUM(USDLedger[CR])),
    net_CADLedger() + net_USDLedger() * USDRate
)
```

### Rules for each row

Arrow functions become `LAMBDA`s, so `MAP` can apply a block of `if` statements to every cell of a column:

```js
return MAP(ref("Orders[Amount]"), (amount) => {
  if (amount === null) return null;
  if (amount >= 1000) return "Large";
  return "Small";
});
```

```
=MAP(Orders[Amount],LAMBDA(amount,IF(amount="","",IF(amount>=1000,"Large","Small"))))
```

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

const { ok, formula, diagnostics } = compile(source, { format: 'compact', filename: 'program.js' }); // or 'pretty'
if (!ok) console.error(formatDiagnostics(diagnostics, source, 'program.js'));
```

`filename` is optional: imports are relative to its folder, or to the current folder without it. `formula` is `null` when any diagnostic is an error. A program with declarations and no `return` defines names for the workbook's Name Manager: the result then has `definitions`, a list of `{ name, formula }`, in place of `formula`, and the CLI prints each name followed by its formula. Each diagnostic has a `severity` (`error` or `warning`), a `code`, a `message`, an optional `hint`, and 1-based `line`, `column`, `endLine` and `endColumn`.

## Language

The source is plain JavaScript without type annotations, read as the body of a function: `const` declarations, function declarations, `if` statements that return, and a final `return`. Excel functions are called by name, and `ref("...")` reads cells, ranges, tables and workbook names. Operators keep their JavaScript meaning, including `&&`, `||`, `??`, joining text with `+`, and `null`, with Excel's handling of ranges, errors and blank cells. Anything outside this subset is reported with its line and column.

A program without a `return` defines names instead: each `const` and function becomes a formula of its own, such as a `LAMBDA` to save in the Name Manager. Another program uses them after importing them from that file, as in `import sumLedgerTillDate from workbook/sumLedgerColumn.js;`, and the compiler checks that the file defines them.

[docs/language.md](docs/language.md) describes the supported syntax, where Excel's behavior differs from JavaScript's, how the formula is generated, and the limits the compiler checks.

## Development

```sh
npm test              # unit tests
npm run verify:excel  # checks formulas in Excel itself (Windows, Microsoft 365 Excel)
```

[scripts/verify-excel.ps1](scripts/verify-excel.ps1) starts a hidden Excel and builds the ledger above in a new workbook. It checks the results 75 and 70, fills the formula down a row, and runs the division example. It saves a compiled `LAMBDA` in the Name Manager and checks that a formula importing it gives the same balances. It also compiles a set of programs that are valid JavaScript, including `if` statements, logical operators, `null` and text joins, and checks that Excel calculates the same values as Node. It checks the logical operators cell by cell over a column of mixed values, and functions written for a table. Finally, it confirms that Excel accepts a formula at the compiler's length and nesting limits and refuses one just past them. The workbook is closed without saving.
