// qryProductSummary: included lines grouped by product (feeds Product Review columns C:D).
let
    Inc   = Table.SelectRows(qryLines, each [Status] = "Included"),
    G     = Table.Group(Inc, {"ProductKey"}, {{"Gross", each List.Sum([GrossAmt]), type number},
                                              {"Credits", each List.Sum([CreditAmt]), type number}}),
    Out   = Table.Sort(G, {{"Gross", Order.Descending}, {"ProductKey", Order.Ascending}})
in
    Out
