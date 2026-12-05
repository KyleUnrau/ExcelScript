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
