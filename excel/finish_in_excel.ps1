<#
finish_in_excel.ps1  -  adds the Excel-native objects that can only be created by Excel itself:
  * Power Query queries (SourceFilePath, qryLines, qryProductLookup, qryProductSummary)
  * reloads the Lines and ProductLookup sheets from Power Query (same columns, so all formulas keep working)
  * native PivotTables by month, country and product, PivotCharts (gross vs net, credit value) and
    Month / Country slicers on the Dashboard
Requires Microsoft Excel for Windows (2019 / 2021 / Microsoft 365).

Usage (PowerShell, from the folder holding the files):
  powershell -ExecutionPolicy Bypass -File .\finish_in_excel.ps1 -Source "C:\path\Online Retail.xlsx"
Options:
  -Workbook <path>    workbook to finish (default: Retail_Sales_Reconciliation.xlsx next to this script)
  -Source   <path>    the UCI Online Retail.xlsx source file (default: next to this script)
  -SkipReload         add the queries but keep the current Lines / ProductLookup values (faster)
#>
param(
  [string]$Workbook = (Join-Path $PSScriptRoot 'Retail_Sales_Reconciliation.xlsx'),
  [string]$Source   = (Join-Path $PSScriptRoot 'Online Retail.xlsx'),
  [string]$PqFolder = (Join-Path $PSScriptRoot 'pq'),
  [switch]$SkipReload
)
$ErrorActionPreference = 'Stop'
# ---- Power Query M embedded so the script is self-contained (same text as pq/*.pq) ----
$EmbeddedM = @{}
$EmbeddedM['qryLines'] = @'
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
'@
$EmbeddedM['qryProductLookup'] = @'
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
'@
$EmbeddedM['qryProductSummary'] = @'
// qryProductSummary: included lines grouped by product (feeds Product Review columns C:D).
let
    Inc   = Table.SelectRows(qryLines, each [Status] = "Included"),
    G     = Table.Group(Inc, {"ProductKey"}, {{"Gross", each List.Sum([GrossAmt]), type number},
                                              {"Credits", each List.Sum([CreditAmt]), type number}}),
    Out   = Table.Sort(G, {{"Gross", Order.Descending}, {"ProductKey", Order.Ascending}})
in
    Out
'@

$M = [Type]::Missing
function Log($t) { Write-Host ("[{0:HH:mm:ss}] {1}" -f (Get-Date), $t) }

$Workbook = (Resolve-Path $Workbook).Path
$Source   = (Resolve-Path $Source).Path
Log "Opening $Workbook"
$xl = New-Object -ComObject Excel.Application
# WPS Office registers itself as Excel.Application in the 64-bit COM view and reports Name = "Microsoft Excel"
# (Version 12.0, Path under Kingsoft). Microsoft Excel may still own the 32-bit (WOW6432Node) registration,
# so if we got WPS from a 64-bit host, relaunch this script under 32-bit Windows PowerShell.
if ($xl.Path -match 'Kingsoft|WPS' -or [double]$xl.Version -lt 14) {
  $fake = "{0} {1} at {2}" -f $xl.Name, $xl.Version, $xl.Path
  $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); $xl = $null
  $ps32 = Join-Path $env:WINDIR 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'
  if ([Environment]::Is64BitProcess -and (Test-Path $ps32)) {
    Log "Excel.Application resolved to WPS ($fake). Relaunching under 32-bit PowerShell to reach Microsoft Excel..."
    $a = @('-NoProfile','-ExecutionPolicy','Bypass','-File', $PSCommandPath, '-Workbook', $Workbook, '-Source', $Source, '-PqFolder', $PqFolder)
    if ($SkipReload) { $a += '-SkipReload' }
    & $ps32 @a
    exit $LASTEXITCODE
  }
  throw "Excel.Application is $fake (WPS Office), not Microsoft Excel. Power Query and PivotCharts need Microsoft Excel for Windows."
}
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
try {
  Log ("Spreadsheet app: {0} version {1} at {2}" -f $xl.Name, $xl.Version, $xl.Path)
  if ($xl.Name -notmatch 'Microsoft Excel') { throw "Excel.Application is '$($xl.Name)', not Microsoft Excel. Power Query and PivotCharts need Microsoft Excel for Windows." }
  if ([double]$xl.Version -lt 16) { Log 'WARNING: Excel older than 2016; Power Query COM loading may not work.' }
  $wb = $xl.Workbooks.Open($Workbook)
  $xl.Calculation = -4135   # manual while building

  # ---------------- Power Query ----------------
  function Set-Query($name, $formula) {
    foreach ($q in @($wb.Queries)) { if ($q.Name -eq $name) { $q.Delete() } }
    [void]$wb.Queries.Add($name, $formula)
  }
  $srcM = '"' + $Source.Replace('"','""') + '" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'
  Set-Query 'SourceFilePath' $srcM
  foreach ($n in 'qryLines','qryProductLookup','qryProductSummary') {
    $f = Join-Path $PqFolder "$n.pq"
    $mText = if (Test-Path $f) { [IO.File]::ReadAllText($f) } else { $EmbeddedM[$n] }
    # inline the source path so qryLines touches the file directly (avoids the Formula.Firewall
    # "references other queries" error that a separate parameter query can trigger)
    if ($n -eq 'qryLines') { $mText = $mText.Replace('File.Contents(SourceFilePath)', 'File.Contents("' + $Source.Replace('"','""') + '")') }
    Set-Query $n $mText
  }
  Log "Queries added: $(@($wb.Queries | ForEach-Object Name) -join ', ')"

  function Load-Query($qname, $sheetName) {
    $ws = $wb.Worksheets.Item($sheetName)
    foreach ($lo in @($ws.ListObjects)) { $lo.Unlist() }
    $ws.AutoFilterMode = $false
    $ws.Cells.Clear()
    $conn = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$qname;Extended Properties=`"`""
    $lo = $ws.ListObjects.Add(0, $conn, $M, 1, $ws.Range('A1'))
    $lo.Name = "tbl_$qname"
    $qt = $lo.QueryTable
    $qt.CommandType = 2
    $qt.CommandText = "SELECT * FROM [$qname]"
    $qt.BackgroundQuery = $false
    $qt.AdjustColumnWidth = $true
    $qt.RefreshStyle = 1
    [void]$qt.Refresh($false)
    try { $qt.WorkbookConnection.Name = "Query - $qname" } catch { }
    Log "$qname loaded to $sheetName : $($lo.ListRows.Count) rows"
    return $lo
  }

  # Step 1: a tiny diagnostic query evaluates the real queries and returns their row count or the exact
  # Power Query error text (Excel's COM layer only reports a generic E_FAIL).
  $diagM = @'
let
    Test = (name as text, t as function) =>
        let r = try Table.RowCount(t()) in
        {name, if r[HasError] then "ERROR: " & Text.From(r[Error][Reason]) & " | " & Text.From(r[Error][Message])
                                     & " | " & (try Text.From(r[Error][Detail]) otherwise "")
               else Text.From(r[Value])}
in
    #table({"Query", "Result"}, {Test("qryLines", () => qryLines), Test("qryProductLookup", () => qryProductLookup)})
'@
  Set-Query 'qryDiagnostic' $diagM
  $diagWs = $wb.Worksheets.Add()
  $diagWs.Name = 'PQ_Diagnostic'
  $reloadOk = $false
  if (-not $SkipReload) {
    Log 'Testing the Power Query queries (reads all 541,909 rows; a few minutes)...'
    try {
      [void](Load-Query 'qryDiagnostic' 'PQ_Diagnostic')
      $l1 = $diagWs.Range('B2').Text; $l2 = $diagWs.Range('B3').Text
      Log "  qryLines         -> $l1"
      Log "  qryProductLookup -> $l2"
      $reloadOk = ($l1 -eq '541909') -and ($l2 -match '^\d+$')
    } catch {
      Log "  Diagnostic load failed: $($_.Exception.Message)"
    }
  }
  # remove the diagnostic sheet and query again
  $xl.DisplayAlerts = $false
  foreach ($lo in @($diagWs.ListObjects)) { $lo.Delete() }
  $diagWs.Delete()
  foreach ($q in @($wb.Queries)) { if ($q.Name -eq 'qryDiagnostic') { $q.Delete() } }
  # Excel names the connection "Connection", so match on the connection string, not the name
  foreach ($cn in @($wb.Connections)) {
    $cs = try { $cn.OLEDBConnection.Connection } catch { '' }
    if ($cn.Name -like '*qryDiagnostic*' -or $cs -like '*Location=qryDiagnostic;*') { $cn.Delete() }
  }

  if ($reloadOk) {
    Log 'Queries are healthy. Reloading Lines and ProductLookup from Power Query...'
    $loLines = Load-Query 'qryLines' 'Lines'
    $lw = $wb.Worksheets.Item('Lines')
    $lw.Range('G:G').NumberFormat = 'yyyy-mm-dd hh:mm'
    $loLk = Load-Query 'qryProductLookup' 'ProductLookup'
  } elseif (-not $SkipReload) {
    Log 'Power Query reload SKIPPED (see the result above). The queries stay in the workbook; Lines keeps its current values.'
    Log 'Copy the lines above into the chat so the query can be fixed. Continuing with PivotTables...'
  }

  # ---------------- PivotTables ----------------
  $lastRow = $wb.Worksheets.Item('Lines').Cells.Item($wb.Worksheets.Item('Lines').Rows.Count, 1).End(-4162).Row
  $srcRange = $wb.Worksheets.Item('Lines').Range("A1:S$lastRow")
  Log "PivotTable source: Lines!A1:S$lastRow"
  $pc = $wb.PivotCaches().Create(1, $srcRange, 6)
  $GBP = '"£"#,##0;("£"#,##0);"-"'

  function New-Pivot($sheet, $cell, $name, $rowField, $fields) {
    $ws = $wb.Worksheets.Item($sheet)
    $pt = $pc.CreatePivotTable($ws.Range($cell), $name, $true, 6)
    $pt.ManualUpdate = $true
    $pt.RowAxisLayout(1)  # tabular
    $rf = $pt.PivotFields($rowField); $rf.Orientation = 1; $rf.Position = 1
    foreach ($f in $fields) {
      $df = $pt.AddDataField($pt.PivotFields($f[0]), $f[1], -4157)
      $df.NumberFormat = $GBP
    }
    $sf = $pt.PivotFields('Status'); $sf.Orientation = 3; $sf.CurrentPage = 'Included'
    $pt.ManualUpdate = $false
    return $pt
  }
  $valFields = @(@('GrossAmt','Gross sales '), @('CreditAmt','Credits '), @('NetAmt','Net sales '))

  $mp = $wb.Worksheets.Item('Monthly Pivot')
  $mp.Range('AA2').Value2 = 'Native PivotTables (filter with the Dashboard slicers)'
  $ptMonth   = New-Pivot 'Monthly Pivot' 'AA5' 'pvtMonth' 'InvoiceMonth' $valFields
  $ptCountry = New-Pivot 'Monthly Pivot' 'AG5' 'pvtCountry' 'Country' $valFields
  $ptCountry.PivotFields('Country').AutoSort(2, 'Gross sales ')
  $ptProduct = New-Pivot 'Product Review' 'X5' 'pvtProduct' 'ProductKey' $valFields
  $ptProduct.PivotFields('ProductKey').AutoSort(2, 'Gross sales ')
  Log 'PivotTables: pvtMonth, pvtCountry, pvtProduct'

  # chart pivots live on their own sheet so the charts can be filtered without moving the review tables
  $pcs = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
  $pcs.Name = 'PivotChart Data'
  $ptChart1 = New-Pivot 'PivotChart Data' 'A3' 'pvtChartGrossNet' 'InvoiceMonth' @(@('GrossAmt','Gross sales '), @('NetAmt','Net sales '))
  $ptChart2 = New-Pivot 'PivotChart Data' 'F3' 'pvtChartCredit'  'InvoiceMonth' @(,@('CreditAmt','Credit value '))

  # ---------------- PivotCharts + slicers on the Dashboard ----------------
  $d = $wb.Worksheets.Item('Dashboard')
  $top = $d.Range('B39').Top
  $d.Range('B38').Value2 = 'PivotCharts: use the Month and Country slicers (they filter every PivotTable in the workbook)'
  $d.Range('B38').Font.Bold = $true
  function New-PivotChart($pt, $type, $left, $title) {
    $shp = $d.Shapes.AddChart2(-1, $type, $left, $top + 70, 470, 260)
    $shp.Chart.SetSourceData($pt.TableRange1)
    $shp.Chart.HasTitle = $true; $shp.Chart.ChartTitle.Text = $title
    return $shp
  }
  [void](New-PivotChart $ptChart1 51 $d.Range('B39').Left 'Gross vs net sales by month (PivotChart)')
  [void](New-PivotChart $ptChart2 4  ($d.Range('B39').Left + 490) 'Credit value by month (PivotChart)')

  $allPivots = @($ptMonth, $ptCountry, $ptProduct, $ptChart1, $ptChart2)
  $scMonth = $wb.SlicerCaches.Add2($ptChart1, 'InvoiceMonth')
  [void]$scMonth.Slicers.Add($d, $M, 'slMonth', 'Invoice month', $top, $d.Range('B39').Left + 990, 150, 330)
  $scCountry = $wb.SlicerCaches.Add2($ptChart1, 'Country')
  [void]$scCountry.Slicers.Add($d, $M, 'slCountry', 'Country', $top, $d.Range('B39').Left + 1150, 170, 330)
  foreach ($p in $allPivots) {
    if ($p.Name -ne 'pvtChartGrossNet') { $scMonth.PivotTables.AddPivotTable($p); $scCountry.PivotTables.AddPivotTable($p) }
  }
  Log 'PivotCharts and slicers added to Dashboard'

  # ---------------- recalc, report checks, save ----------------
  $xl.Calculation = -4105
  $xl.CalculateFull()
  $c = $wb.Worksheets.Item('Checks')
  $r = 5
  while ($c.Cells.Item($r, 2).Text -ne '') {
    Log ("Check {0,2}: {1,-5} {2} = {3}" -f $c.Cells.Item($r,1).Text, $c.Cells.Item($r,5).Text, $c.Cells.Item($r,2).Text, $c.Cells.Item($r,3).Text)
    $r++
  }
  Log ("Overall: " + $c.Cells.Item($r + 1, 5).Text)
  $wb.Worksheets.Item('Dashboard').Activate()
  $wb.Save()
  Log "Saved $Workbook"
}
finally {
  if ($wb) { $wb.Close($false) }
  $xl.Quit()
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
}
