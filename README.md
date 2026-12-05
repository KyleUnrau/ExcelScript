# Excel Script
```ExcelScript
const accountNameRange: Range = $B7:$F7;
const accountName: string = XLOOKUP(TRUE, nameRange <> "", nameRange);

function sumColumn(
    column: Range,
    account: string,
    accountRange: Range = CADLedger[Account],
    dateRange: Range = CADLedger[Date]
): number {
    const datedTransactions = SUMIFS(
        column,
        accountRange, account,
        dateRange, "<=" & BalanceSheetDate
    );

    const undatedTransactions = SUMIFS(
        column,
        accountRange, account,
    );

    return datedTransactions + undatedTransactions;
}

return sumColumn(CADLedger[DR], accountName) - sumColumn(CADLedger[CR], accountName);
```

# Compiled Formula
```Excel Formula
=LET(
    AccountNameRange, $B7:$F7,
    AccountName, XLOOKUP(TRUE, AccountNameRange <> "", AccountNameRange),
    SumSide, LAMBDA(EntrySide,
        SUMIFS(
            EntrySide,
            CADLedger[Account], AccountName,
            CADLedger[Date], "<=" & BalanceSheetDate
        )
        +
        SUMIFS(
            EntrySide,
            CADLedger[Account], AccountName,
            CADLedger[Date], ""
        )
    ),
    SumSide(CADLedger[DR]) - SumSide(CADLedger[CR])
)
```