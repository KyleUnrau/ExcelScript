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
