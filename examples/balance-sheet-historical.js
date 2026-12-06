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