<#
.SYNOPSIS
Checks compiled formulas in a real copy of Microsoft 365 Excel.

.DESCRIPTION
Compiles the examples, builds the ledger fixture described in the README in a
new workbook, enters the formulas, and compares the values Excel calculates
with the expected results. It also checks that Excel accepts formulas at the
length and nesting limits the compiler enforces, and refuses them one step
past those limits.

Excel runs hidden, and the workbook is closed without saving. Requires Windows,
Node.js, and desktop Excel with LET and LAMBDA (Microsoft 365).
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$cli = Join-Path $root 'bin/excelscript.js'
$script:failures = 0

function Get-Formula([string] $Path) {
    $output = & node $cli (Join-Path $root $Path)
    if ($LASTEXITCODE -ne 0) { throw "excelscript could not compile $Path" }
    return ($output -join "`n").Trim()
}

# Compiles source text. Returns the formula, or $null when the compiler
# reports an error.
function Get-FormulaFromSource([string] $Source) {
    # --json keeps diagnostics off stderr, which PowerShell 5.1 would raise as errors.
    $result = ($Source | & node $cli --json) -join "`n" | ConvertFrom-Json
    if ($result.ok) { return $result.formula }
    return $null
}

# Compiles source text that defines names. Returns its { name, formula } list.
function Get-DefinitionsFromSource([string] $Source) {
    $result = ($Source | & node $cli --json) -join "`n" | ConvertFrom-Json
    if (-not $result.ok -or $null -eq $result.definitions) { throw "excelscript could not compile the definitions: $Source" }
    return $result.definitions
}

Add-Type -Namespace ExcelScript -Name Native -MemberDefinition @'
[DllImport("user32.dll")]
public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
'@

# Value2 returns Excel errors as Int32 codes such as -2146826281 (#DIV/0!).
function Format-Value($Value) {
    if ($Value -is [int]) {
        $errors = @{ 2000 = '#NULL!'; 2007 = '#DIV/0!'; 2015 = '#VALUE!'; 2023 = '#REF!'; 2029 = '#NAME?';
            2036 = '#NUM!'; 2042 = '#N/A'; 2045 = '#SPILL!'; 2047 = '#BLOCKED!'; 2049 = '#FIELD!'; 2050 = '#CALC!' }
        $code = $Value + 2146828288
        if ($errors.ContainsKey($code)) { return $errors[$code] }
    }
    return $Value
}

function Test-Equal([string] $Name, $Actual, $Expected) {
    $shown = Format-Value $Actual
    if ($shown -is [double] -and $Expected -is [double]) { $same = [math]::Abs($shown - $Expected) -lt 1e-9 } else { $same = "$shown" -ceq "$Expected" }
    if ($same) {
        Write-Host "PASS  $Name"
    } else {
        Write-Host "FAIL  $Name"
        Write-Host "      expected: $Expected"
        Write-Host "      actual:   $shown"
        $script:failures++
    }
}

# Checks that the compiler and Excel agree about a source at the edge of a
# limit: both accept it, or both refuse it. When the compiler refuses it,
# Excel is given RawFormula, the text the source would compile to.
function Test-Limit($Cell, [string] $Name, [string] $Source, [string] $RawFormula, [bool] $Expected) {
    $formula = Get-FormulaFromSource $Source
    $compiled = $null -ne $formula
    if (-not $compiled) { $formula = $RawFormula }
    try {
        $Cell.Formula2 = $formula
        $accepted = $true
    } catch {
        $accepted = $false
    }
    $Cell.ClearContents() | Out-Null
    $describe = @{ $true = 'accepted'; $false = 'refused' }
    Test-Equal "compiler: $Name is $($describe[$Expected])" $describe[$compiled] $describe[$Expected]
    Test-Equal "Excel:    $Name is $($describe[$Expected])" $describe[$accepted] $describe[$Expected]
}

$ledger = Get-Formula 'examples/ledger-balance.js'
$division = Get-Formula 'examples/safe-division.js'
Write-Host "Ledger formula:   $ledger"
Write-Host "Division formula: $division"
Write-Host ''

# New-Object starts a separate, hidden Excel. If Excel ever hands back an
# instance someone is using, stop rather than close their workbooks.
$excel = New-Object -ComObject Excel.Application
if ($excel.Visible -or $excel.Workbooks.Count -gt 0) {
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    throw 'Excel returned an instance that is already in use. Close Excel and run the script again.'
}
$excelProcessId = 0
[void][ExcelScript.Native]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelProcessId)
$workbook = $sheet = $table = $probe = $null
try {
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()
    $sheet = $workbook.Worksheets.Item(1)

    # Ledger: a debit on the cutoff date, an undated credit, a debit after the
    # cutoff, and a debit for another account.
    $cutoff = (Get-Date '2026-12-31').ToOADate()
    $rows = @(
        @('Account', 'Date', 'DR', 'CR'),
        @('Cash', $cutoff, 100, $null),
        @('Cash', $null, $null, 25),
        @('Cash', ($cutoff + 5), 40, $null),
        @('Other', ($cutoff - 30), 500, $null)
    )
    # PowerShell's COM binder keeps the type of the first value assigned at a
    # call site, so the loop writes every cell as text and lets Excel parse it.
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt 4; $c++) {
            $address = '{0}{1}' -f [char](72 + $c), ($r + 1)
            if ($null -ne $rows[$r][$c]) { $sheet.Range($address).Formula = [string]$rows[$r][$c] }
        }
    }
    $table = $sheet.ListObjects.Add(1, $sheet.Range('H1:K5'), [Type]::Missing, 1)
    $table.Name = 'CADLedger'
    $sheet.Range('M1').Value2 = $cutoff
    $workbook.Names.Add('NetIncomeDate', "='$($sheet.Name)'!`$M`$1") | Out-Null

    # Lookup rows: the account comes after a blank cell. Row 19 is for the fill-down check.
    $sheet.Range('C18').Value2 = 'Cash'
    $sheet.Range('D18').Value2 = 'Other'
    $sheet.Range('D19').Value2 = 'Other'

    $sheet.Range('A18').Formula2 = $ledger
    $excel.Calculate()
    Test-Equal 'ledger balance is 75' $sheet.Range('A18').Value2 75.0

    $sheet.Range('K3').Value2 = 30
    $excel.Calculate()
    Test-Equal 'ledger balance recalculates to 70 when the undated credit is 30' $sheet.Range('A18').Value2 70.0

    $sheet.Range('A18:A19').FillDown() | Out-Null
    $excel.Calculate()
    Test-Equal 'filled-down formula looks up $B19:$D19 and keeps the table and name references' $sheet.Range('A19').Formula2 $ledger.Replace('$B18:$D18', '$B19:$D19')
    Test-Equal 'filled-down formula calculates the balance of the account in row 19' $sheet.Range('A19').Value2 500.0

    # A function defined as a workbook name finds the columns of the table a
    # formula passes it by their headers, and a formula that imports the
    # function from its file calls it by name.
    $definitionSource = @'
function sumColumn(columnName, account, ledger, cutoff) {
    const dated = SUMIFS(ledger[columnName], ledger.Account, account, ledger["Date"], "<=" + cutoff);
    const undated = SUMIFS(ledger[columnName], ledger.Account, account, ledger["Date"], "");
    return dated + undated;
}
'@
    $definitions = Get-DefinitionsFromSource $definitionSource
    foreach ($definition in $definitions) { $workbook.Names.Add($definition.name, $definition.formula) | Out-Null }
    $definitionFolder = Join-Path ([System.IO.Path]::GetTempPath()) "excelscript-$([guid]::NewGuid())"
    New-Item -ItemType Directory $definitionFolder | Out-Null
    $definitionFile = Join-Path $definitionFolder 'sumColumn.js'
    [System.IO.File]::WriteAllText($definitionFile, $definitionSource)
    $importing = Get-FormulaFromSource ("import sumColumn from `"$($definitionFile.Replace('\', '/'))`";`n" + @'
const ledger = ref("CADLedger");
const cutoff = ref("NetIncomeDate");
const names = ref("$B18:$D18");
const account = XLOOKUP(true, LEN(names) > 0, names);
return sumColumn("DR", account, ledger, cutoff) - sumColumn("CR", account, ledger, cutoff);
'@)
    Remove-Item -Recurse -Force $definitionFolder
    if ($null -eq $importing) { throw 'excelscript could not compile the formula that imports sumColumn' }
    Write-Host "Defined sumColumn: $($definitions[0].formula)"
    Write-Host "Importing formula: $importing"
    $sheet.Range('E18').Formula2 = $importing
    $sheet.Range('E18:E19').FillDown() | Out-Null
    $excel.Calculate()
    Test-Equal 'a formula calling a defined LAMBDA by name gives the ledger balance, 70' $sheet.Range('E18').Value2 70.0
    Test-Equal 'filled down, the defined LAMBDA gives the balance of the account in row 19' $sheet.Range('E19').Value2 500.0
    $sheet.Range('E18:E19').ClearContents() | Out-Null

    # A default parameter is an optional parameter of the defined LAMBDA, so a
    # cell may call it with or without that argument.
    $optional = Get-DefinitionsFromSource 'function withTax(amount, taxRate = 0.25) { return amount * (1 + taxRate); }'
    $workbook.Names.Add($optional[0].name, $optional[0].formula) | Out-Null
    Write-Host "Defined withTax: $($optional[0].formula)"
    $sheet.Range('E18').Formula2 = '=withTax(100)'
    $sheet.Range('E19').Formula2 = '=withTax(100,0.5)'
    $excel.Calculate()
    Test-Equal 'a defined LAMBDA called without its optional argument uses the default, 125' $sheet.Range('E18').Value2 125.0
    Test-Equal 'a defined LAMBDA called with its optional argument uses it, 150' $sheet.Range('E19').Value2 150.0
    $sheet.Range('E18:E19').ClearContents() | Out-Null

    $sheet.Range('B1').Formula2 = $division
    $sheet.Range('A1').Value2 = 0
    $excel.Calculate()
    Test-Equal 'conditional returns 0 for a numeric zero without #DIV/0!' $sheet.Range('B1').Value2 0.0
    $sheet.Range('A1').Value2 = 4
    $excel.Calculate()
    Test-Equal 'conditional divides when A1 is 4' $sheet.Range('B1').Value2 2.5

    # A LET step that holds #DIV/0! must not leak when only the other branch runs.
    $shared = Get-FormulaFromSource 'const d = ref("A1"); const q = 10 / d; return d === 0 ? 0 : q * q;'
    $sheet.Range('B2').Formula2 = $shared
    $sheet.Range('A1').Value2 = 0
    $excel.Calculate()
    Test-Equal "unused LET error stays contained: $shared" $sheet.Range('B2').Value2 0.0

    # Programs that are also plain JavaScript must give the same value in
    # Excel as in Node: precedence, unary minus with **, closures, shadowing,
    # functions declared after the return, if statements, and joining text.
    $probe = $sheet.Range('Z1')
    $evaluate = "let s='';process.stdin.on('data',d=>s+=d).on('end',()=>{const v=new Function(s)();console.log(typeof v==='string'?v:JSON.stringify(v))})"
    $programs = @(
        'return (-2) ** 2;',
        'return -(2 ** 2);',
        'return 2 ** 3 ** 2;',
        'return (2 ** 3) ** 2;',
        'return 2 ** -1;',
        'return 10 - (4 - 3) - -(-3);',
        'return 2 * (3 + 4) - 6 / (1 + 2);',
        'return 1 === (2 < 3);',
        'return (1 < 2) === true;',
        'return !(3 > 4) === true;',
        'const scale = 3; const f = (x) => x * scale + 1; return f(2) + f(f(1));',
        'const x = 4 * 4; function g(x) { return x * 2; } return g(x + 1) + x;',
        'const k = 5 + 1; return h(2) + h(3); function h(n) { return n * k; }',
        'const t = 2 * 5; const u = t * t; return u > 50 ? u - t : u + t;',
        'const x = 7; if (x > 5) return x * 2; return x;',
        'const x = -3; if (x > 0) { return 1; } else if (x < 0) { return -1; } else { return 0; }',
        'const d = 0; if (d === 0) return 0; const q = 10 / d; return q * q;',
        'const n = 4; if (n > 10) { const m = n * 2; return m * m; } const m = n + 1; return m * m;',
        'const k = 3; if (k < 0) return 0; const j = k * 2; function f(v) { return v + j; } return f(1);',
        'if (2 < 1) return f(0); return f(1); function f(v) { return v * 3; }',
        'return "a" + 1 + 2;',
        'return 1 + 2 + "a";',
        'return "x" + (1 + 2) + "y";',
        'const p = "<="; const c = p + 5; return c + "!";',
        'return 0 || 5;',
        'return 3 && 4;',
        'return 0 && 4;',
        'return (2 > 1) || (1 / 0 > 1);',
        'const d = 0; return d !== 0 && 10 / d > 1;',
        'return null ?? 7;',
        'const x = 5; return x ?? "none";',
        'const s = "abc"; return s ? 1 : 2;',
        'const e = ""; return e || "default";',
        'return null === null;',
        'return !"" && !0;',
        'function f(x, by = 2) { return x * by + by; } return f(3) + f(3, 10);',
        'const f = (a, b = a * 2) => a + b; return f(1) * 10 + f(1, 5);',
        'function f(x, on = true) { return on ? x : -x; } return f(4) + f(4, false) * 10 + f(4, 0) * 100;'
    )
    foreach ($program in $programs) {
        $expected = $program | & node -e $evaluate
        $formula = Get-FormulaFromSource $program
        $probe.Formula2 = $formula
        $excel.Calculate()
        $value = $probe.Value2
        $actual = if ($value -is [bool]) { "$value".ToLowerInvariant() } else { "$value" }
        $probe.ClearContents() | Out-Null
        Test-Equal "matches JavaScript: $program -> $formula" $actual $expected
    }

    # A program that returns null leaves the cell blank.
    $sheet.Range('B4').Formula2 = Get-FormulaFromSource 'if (2 < 1) return 1; return null;'
    $excel.Calculate()
    Test-Equal 'return null shows a blank cell' $sheet.Range('B4').Text ''

    # Logical operators work element by element, with JavaScript's truthiness:
    # P1:P8 hold TRUE, FALSE, 0, 5, "abc", two empty cells, and "".
    $values = @('=TRUE', '=FALSE', '0', '5', 'abc', $null, $null, '=""')
    for ($r = 0; $r -lt $values.Count; $r++) {
        if ($null -ne $values[$r]) { $sheet.Range("P$($r + 1)").Formula = $values[$r] }
    }
    $elementwise = [ordered]@{
        'return ref("P1:P8") || "d";' = 'TRUE|d|d|5|abc|d|d|d'
        'return ref("P1:P8") && "x";' = 'x|FALSE|0|x|x|0|0|'
        'return ref("P1:P8") ?? "d";' = 'TRUE|FALSE|0|5|abc|d|d|d'
        'return MAP(ref("P1:P8"), (v) => !v);' = 'FALSE|TRUE|TRUE|FALSE|FALSE|TRUE|TRUE|TRUE'
    }
    foreach ($program in $elementwise.Keys) {
        $formula = Get-FormulaFromSource $program
        $sheet.Range('R1').Formula2 = $formula
        $excel.Calculate()
        $spilled = @(1..8 | ForEach-Object { $sheet.Range("R$_").Text }) -join '|'
        $sheet.Range('R1').ClearContents() | Out-Null
        Test-Equal "element by element: $program -> $formula" $spilled $elementwise[$program]
    }

    # 65 functions on one path: the outermost plus 64 nested levels.
    foreach ($depth in 65, 66) {
        $nested = ('ABS(' * $depth) + '1' + (')' * $depth)
        Test-Limit $probe "$depth nested functions" "return $nested;" "=$nested" ($depth -eq 65)
    }
    # CONCAT of 40 texts of 200 characters and one of 61 is 8,192 characters.
    foreach ($last in 61, 62) {
        $texts = @(1..40 | ForEach-Object { '"' + ('x' * 200) + '"' }) + ('"' + ('x' * $last) + '"')
        $call = 'CONCAT(' + ($texts -join ',') + ')'
        Test-Limit $probe "a $(8131 + $last)-character formula" "return $call;" "=$call" ($last -eq 61)
    }

    # Table columns read through a const. The last column's name needs a
    # second pair of brackets and escapes for [, ] and #. Adding the column
    # moves cells to the right of the table, so this check runs last.
    $columns = Get-FormulaFromSource 'const t = ref("CADLedger"); return SUM(t.DR) - SUM(t["CR"]) + SUM(t["Net [#1]"]);'
    $column = $table.ListColumns.Add()
    $column.Name = 'Net [#1]'
    $column.DataBodyRange.Cells.Item(1).Value2 = 1000
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($column)
    $sheet.Range('B3').Formula2 = $columns
    $excel.Calculate()
    Test-Equal "table columns: $columns" $sheet.Range('B3').Value2 1610.0

    # A function that reads columns of a parameter is written for the table
    # each call passes, as a LAMBDA without that parameter. A column named by
    # a parameter is looked up among the headers, and SUMIFS takes it as a
    # range, also through a LET step.
    $specialized = @{
        'function net(t) { return SUM(t.DR) - SUM(t["CR"]); } return net(ref("CADLedger"));' = 610.0
        'const l = ref("CADLedger"); function side(t, k) { return SUM(t["Net [#1]"]) * k; } function both(t) { return side(t, 1) + side(t, 2); } return both(l);' = 3000.0
        'function sumColumn(name, t) { return SUMIFS(t[name], t.Account, "Cash"); } const l = ref("CADLedger"); return sumColumn("DR", l) - sumColumn("CR", l);' = 110.0
        'function sumColumn(name, t) { const amounts = t[name]; return SUMIFS(amounts, t.Account, "Cash") + SUMIFS(amounts, t.Account, "Other"); } const l = ref("CADLedger"); return sumColumn("DR", l) - sumColumn("CR", l);' = 610.0
    }
    foreach ($program in $specialized.Keys) {
        $formula = Get-FormulaFromSource $program
        $sheet.Range('B5').Formula2 = $formula
        $excel.Calculate()
        Test-Equal "table parameter: $formula" $sheet.Range('B5').Value2 $specialized[$program]
    }
} finally {
    if ($workbook) { $workbook.Close($false) }
    $excel.Quit()
    foreach ($object in $probe, $table, $sheet, $workbook, $excel) {
        if ($object) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    # Excel can outlive Quit while a reference is pending. Stop the instance
    # this script started, and only that one, if it is still running.
    $started = if ($excelProcessId -gt 0) { Get-Process -Id $excelProcessId -ErrorAction SilentlyContinue }
    if ($started -and $started.ProcessName -eq 'EXCEL' -and -not $started.WaitForExit(10000)) {
        Stop-Process -Id $excelProcessId -Force
    }
}

Write-Host ''
if ($script:failures -gt 0) {
    Write-Host "$($script:failures) check(s) failed."
    exit 1
}
Write-Host 'All Excel checks passed.'
