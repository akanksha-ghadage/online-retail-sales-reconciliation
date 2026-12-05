// qryLines: every source invoice line, kept 1:1 with the source, plus classification columns.
// Column order matches the Lines sheet (A:S) so the workbook formulas keep working after a refresh.
let
    Src        = Excel.Workbook(File.Contents(SourceFilePath), null, true),
    Raw        = Src{[Item = "Online Retail", Kind = "Sheet"]}[Data],
    Promoted   = Table.PromoteHeaders(Raw, [PromoteAllScalars = true]),
    // keys and IDs as TEXT so they are never reformatted; amounts and dates typed and validated below
    Typed      = Table.TransformColumnTypes(Promoted, {
                    {"InvoiceNo", type text}, {"StockCode", type text}, {"Description", type text},
                    {"Quantity", Int64.Type}, {"InvoiceDate", type datetime}, {"UnitPrice", type number},
                    {"CustomerID", type text}, {"Country", type text}}, "en-GB"),
    Indexed    = Table.AddIndexColumn(Typed, "SourceRow", 2, 1, Int64.Type),   // = row number in the source sheet
    KeyCols    = {"InvoiceNo", "StockCode", "Description", "Quantity", "InvoiceDate", "UnitPrice", "CustomerID", "Country"},
    // exact repeats: first occurrence (lowest SourceRow) of an identical 8-field line is kept
    FirstSeen  = Table.Group(Indexed, KeyCols, {{"FirstRow", each List.Min([SourceRow]), Int64.Type}}),
    Joined     = Table.Join(Indexed, KeyCols, Table.PrefixColumns(FirstSeen, "F"),
                    List.Transform(KeyCols, each "F." & _), JoinKind.LeftOuter),
    Repeat     = Table.AddColumn(Joined, "IsRepeat", each [SourceRow] <> [F.FirstRow], type logical),
    Trimmed    = Table.RemoveColumns(Repeat, List.Transform(KeyCols, each "F." & _) & {"F.FirstRow"}),
    NonMerch   = {"POST", "DOT", "M", "C2", "D", "S", "BANK CHARGES", "AMAZONFEE", "CRUK", "B"},
    AddKey     = Table.AddColumn(Trimmed, "ProductKey", each Text.Upper(Text.Trim([StockCode])), type text),
    AddMonth   = Table.AddColumn(AddKey, "InvoiceMonth", each Date.ToText(Date.From([InvoiceDate]), "yyyy-MM"), type text),
    AddC       = Table.AddColumn(AddMonth, "IsCInvoice", each if Text.StartsWith([InvoiceNo], "C") then "Y" else "N", type text),
    AddAmt     = Table.AddColumn(AddC, "LineAmount", each Number.Round([Quantity] * [UnitPrice], 3), type number),
    AddReason  = Table.AddColumn(AddAmt, "ExclusionReason", each
                    if [InvoiceNo] = null or [StockCode] = null or [Quantity] = null or [Quantity] = 0
                       or [UnitPrice] = null or [InvoiceDate] = null
                       or [InvoiceDate] < #datetime(2010,12,1,0,0,0) or [InvoiceDate] >= #datetime(2011,12,10,0,0,0)
                       or Text.Length(Text.Select([InvoiceNo], {"0".."9"})) <> 6 then "E1 Invalid field"
                    else if Text.StartsWith([InvoiceNo], "A") then "E2 Bad-debt adjustment (A invoice)"
                    else if List.Contains(NonMerch, [ProductKey]) or Text.StartsWith([ProductKey], "GIFT_") then "E3 Non-merchandise code"
                    else if [UnitPrice] = 0 and [Quantity] < 0 then "E4 Zero price, negative qty (stock adjustment)"
                    else if [UnitPrice] = 0 then "E5 Zero price, positive qty"
                    else if [UnitPrice] < 0 then "E6 Negative unit price"
                    else if [IsRepeat] then "E7 Exact repeat of earlier line"
                    else null, type text),
    AddStatus  = Table.AddColumn(AddReason, "Status", each if [ExclusionReason] = null then "Included" else "Excluded", type text),
    AddClass   = Table.AddColumn(AddStatus, "LineClass", each
                    if [Status] = "Excluded" then "Excluded"
                    else if [Quantity] > 0 and [IsCInvoice] = "N" then "Sale"
                    else if [Quantity] < 0 and [IsCInvoice] = "Y" then "Credit - C cancellation"
                    else if [Quantity] < 0 then "Credit - non-C negative"
                    else "Positive C line", type text),
    AddGross   = Table.AddColumn(AddClass, "GrossAmt", each if [LineClass] = "Sale" then [LineAmount] else 0, type number),
    AddCredit  = Table.AddColumn(AddGross, "CreditAmt", each if Text.StartsWith([LineClass], "Credit") then -[LineAmount] else 0, type number),
    AddNet     = Table.AddColumn(AddCredit, "NetAmt", each [GrossAmt] - [CreditAmt], type number),
    Ordered    = Table.SelectColumns(AddNet, {"SourceRow", "InvoiceNo", "StockCode", "ProductKey", "Description",
                    "Quantity", "InvoiceDate", "UnitPrice", "CustomerID", "Country", "InvoiceMonth", "IsCInvoice",
                    "LineAmount", "Status", "ExclusionReason", "LineClass", "GrossAmt", "CreditAmt", "NetAmt"}),
    Sorted     = Table.Sort(Ordered, {{"SourceRow", Order.Ascending}})
in
    Sorted
