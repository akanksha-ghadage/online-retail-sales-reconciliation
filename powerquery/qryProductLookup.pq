// qryProductLookup: exactly one row per ProductKey (UPPER(TRIM(StockCode))).
// Standard label = the most frequent cleaned description for the key (ties: alphabetical).
let
    L          = Table.SelectColumns(qryLines, {"ProductKey", "Description"}),
    Keys       = Table.Distinct(Table.SelectColumns(L, {"ProductKey"})),
    WithDesc   = Table.SelectRows(L, each [Description] <> null and Text.Trim([Description]) <> ""),
    Clean      = Table.TransformColumns(WithDesc, {{"Description", each Text.Combine(List.Select(Text.Split(Text.Upper(Text.Trim(_)), " "), each _ <> ""), " "), type text}}),
    Counted    = Table.Group(Clean, {"ProductKey", "Description"}, {{"n", each Table.RowCount(_), Int64.Type}}),
    Variants   = Table.Group(Counted, {"ProductKey"}, {{"SourceDescVariants", each Table.RowCount(_), Int64.Type}}),
    Ranked     = Table.Buffer(Table.Sort(Counted, {{"ProductKey", Order.Ascending}, {"n", Order.Descending}, {"Description", Order.Ascending}})),
    Best       = Table.Distinct(Ranked, {"ProductKey"}),
    J1         = Table.NestedJoin(Keys, {"ProductKey"}, Best, {"ProductKey"}, "B", JoinKind.LeftOuter),
    E1         = Table.ExpandTableColumn(J1, "B", {"Description"}, {"ProductLabel"}),
    J2         = Table.NestedJoin(E1, {"ProductKey"}, Variants, {"ProductKey"}, "V", JoinKind.LeftOuter),
    E2         = Table.ExpandTableColumn(J2, "V", {"SourceDescVariants"}),
    Filled     = Table.ReplaceValue(Table.ReplaceValue(E2, null, "(NO DESCRIPTION IN SOURCE)", Replacer.ReplaceValue, {"ProductLabel"}),
                    null, 0, Replacer.ReplaceValue, {"SourceDescVariants"}),
    NonMerch   = {"POST", "DOT", "M", "C2", "D", "S", "BANK CHARGES", "AMAZONFEE", "CRUK", "B"},
    Cat        = Table.AddColumn(Filled, "Category", each if List.Contains(NonMerch, [ProductKey]) or Text.StartsWith([ProductKey], "GIFT_")
                    then "Non-merchandise" else "Merchandise", type text),
    Out        = Table.Sort(Table.SelectColumns(Cat, {"ProductKey", "ProductLabel", "Category", "SourceDescVariants"}), {{"ProductKey", Order.Ascending}})
in
    Out
