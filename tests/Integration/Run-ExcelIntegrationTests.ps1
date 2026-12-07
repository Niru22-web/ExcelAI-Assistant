<#
.SYNOPSIS
  End-to-end tests of the Excel AI Assistant inside a real Excel instance.

.DESCRIPTION
  Starts a separate, hidden Excel instance, builds synthetic test workbooks in memory (never saved),
  and drives the add-in through its COM automation interface
  (Application.COMAddIns("ExcelAI.AddIn").Object). Requires the add-in to be built and registered
  (building the ExcelAI.AddIn project registers it for the current user).

.PARAMETER LargeRows
  Row count for the large-dataset timing test (default 100000; use 1048575 for the 1M test).
#>
param([int]$LargeRows = 100000, [switch]$Visible)

$ErrorActionPreference = 'Stop'
$results = New-Object System.Collections.Generic.List[object]
function Check([string]$name, [bool]$condition, [string]$detail = '') {
    $results.Add([pscustomobject]@{ Test = $name; Result = $(if ($condition) { 'PASS' } else { 'FAIL' }); Detail = $detail })
}
function J([string]$json) { $json | ConvertFrom-Json }

function New-TestData([int]$rows, [int]$seed) {
    $rnd = New-Object System.Random $seed
    $centers = 'Pune','Mumbai','Delhi','Chennai','Kolkata','Nagpur'
    $statuses = 'Paid','Pending','Void','Refund'
    $depts = 'Pathology','Radiology','Cardiology'
    $start = [datetime]'2025-01-01'
    $data = New-Object 'object[,]' ($rows + 1), 7
    $headers = 'Txn ID','Txn Date','Center','Department','Status','Amount','Qty'
    for ($c = 0; $c -lt 7; $c++) { $data[0, $c] = $headers[$c] }
    for ($r = 1; $r -le $rows; $r++) {
        $status = $statuses[$rnd.Next(4)]
        $amount = [math]::Round(500 + $rnd.NextDouble() * 9500, 2)
        if ($status -eq 'Refund') { $amount = -$amount }
        $data[$r, 0] = 'TXN' + $r.ToString('000000')
        $data[$r, 1] = $start.AddDays($rnd.Next(365)).ToOADate()
        $data[$r, 2] = $centers[$rnd.Next(6)]
        $data[$r, 3] = $depts[$rnd.Next(3)]
        $data[$r, 4] = $status
        $data[$r, 5] = $amount
        $data[$r, 6] = [double]$rnd.Next(1, 6)
    }
    return ,$data
}

function Write-Data($sheet, $data) {
    $rows = $data.GetLength(0); $cols = $data.GetLength(1)
    $range = $sheet.Range($sheet.Cells(1, 1), $sheet.Cells($rows, $cols))
    $range.Value2 = $data
    $sheet.Range("B2:B$rows").NumberFormat = 'dd-mm-yyyy'
    $sheet.Range("F2:F$rows").NumberFormat = '#,##0.00'
}

$addinReg = Get-ItemProperty 'HKCU:\Software\Microsoft\Office\Excel\Addins\ExcelAI.AddIn' -ErrorAction SilentlyContinue
if (-not $addinReg) {
    Write-Host 'The add-in is not registered for this user. Run .\build\Build-AddIn.ps1 first (from a normal PowerShell window).' -ForegroundColor Red
    exit 1
}
Write-Host "Add-in manifest: $($addinReg.Manifest) (LoadBehavior $($addinReg.LoadBehavior))"

$excel = New-Object -ComObject Excel.Application
$excel.Visible = [bool]$Visible
$excel.DisplayAlerts = $false
try {
    $addin = $null
    foreach ($a in $excel.COMAddIns) { if ($a.ProgId -eq 'ExcelAI.AddIn') { $addin = $a } }
    if ($null -eq $addin) { throw 'Excel did not list ExcelAI.AddIn. Start Excel normally once: if it shows a VSTO error or the add-in is under File > Options > Add-ins > Disabled Items, fix that and re-run.' }
    if (-not $addin.Connect) { $addin.Connect = $true }
    $api = $addin.Object
    Check 'Add-in loads in Excel' ($null -ne $api) "Connect=$($addin.Connect)"
    if ($null -eq $api) { throw 'Automation object not available; is the add-in built and registered?' }

    $ping = J $api.Ping()
    Check 'Ping / capability detection' ($ping.ok -and $ping.capabilities) $ping.capabilities

    # ---- Workbook with 2,000 transactions, a duplicate row and a blank row --------------------
    $wb = $excel.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Data'
    $data = New-TestData 2000 7
    Write-Data $ws $data
    $null = $ws.Range('A10:G10').Copy($ws.Range('A2002'))           # exact duplicate of row 10 (values and formats)
    $ws.Range('A5').Select() | Out-Null

    $a = J $api.AnalyzeSelection()
    Check 'Range detection from a single cell (CurrentRegion)' ($a.ok -and $a.region -eq "'Data'!`$A`$1:`$G`$2002") $a.region
    Check 'Header detection' ($a.hasHeader -eq $true)
    Check 'Record count' ($a.rows -eq 2001) "rows=$($a.rows)"
    Check 'Duplicate row found' ($a.duplicateRows -eq 1) "duplicates=$($a.duplicateRows)"
    Check 'Date column typed from number format' (($a.columnRoles -join ';') -match 'Txn Date:Date:Date') ($a.columnRoles -join '; ')
    Check 'Center classified as location category' (($a.columnRoles -join ';') -match 'Center:Category:Text:Location')
    Check 'Txn ID duplicate flagged' (($a.insights -join ';') -match 'repeated Txn ID')
    Check 'Recommendations include Center-wise Amount' (($a.recommendations -join ';') -match 'PivotTable:Center-wise Amount') ($a.recommendations -join '; ')
    Check 'Recommendations include Monthly Amount' (($a.recommendations -join ';') -match 'Monthly Amount')

    # ---- PivotTables -------------------------------------------------------------------------------
    $pivotRecs = @($a.recommendations | Where-Object { $_ -match '^(PivotTable|Chart):' })
    $sheetsBefore = $wb.Worksheets.Count
    $created = 0
    for ($i = 0; $i -lt [math]::Min(6, $pivotRecs.Count); $i++) {
        $p = J $api.CreatePivotFromRecommendation($i)
        Check "Create pivot #$i" $p.ok "$($p.title): $($p.message) $($p.warnings -join ' ')"
        if ($p.ok) { $created++ }
    }
    Check 'One new sheet per PivotTable, source untouched' (($wb.Worksheets.Count - $sheetsBefore) -eq $created -and $ws.Range('A1').Value2 -eq 'Txn ID')

    $monthlySheet = $null
    foreach ($s in $wb.Worksheets) { if ($s.Name -like 'Monthly Amount*' -and $s.Name -notlike '*Trend*') { $monthlySheet = $s } }
    if ($monthlySheet) {
        $pt = $monthlySheet.PivotTables(1)
        $rowItems = $pt.RowRange.Rows.Count
        Check 'Monthly pivot is grouped by month (12 months + header + total)' ($rowItems -eq 14) "row range rows=$rowItems"
    } else { Check 'Monthly pivot sheet exists' $false }

    $centerSheet = $wb.Worksheets.Item('Center-wise Amount')
    $pt = $centerSheet.PivotTables(1)
    $grand = $pt.DataBodyRange.Cells($pt.DataBodyRange.Rows.Count, 1).Value2
    $expected = 0.0; for ($r = 1; $r -le 2000; $r++) { $expected += $data[$r, 5] }; $expected += $ws.Range('F10').Value2
    Check 'Pivot grand total equals source total' ([math]::Abs($grand - $expected) -lt 0.01) "pivot=$grand expected=$expected"
    $chartCount = 0; foreach ($s in $wb.Worksheets) { $chartCount += $s.ChartObjects().Count }
    Check 'PivotCharts created for chart recommendations' ($chartCount -ge 1) "charts=$chartCount"

    $refresh = J $api.RefreshAllPivotTables()
    Check 'Refresh all PivotTables' $refresh.ok $refresh.message

    # ---- Formulas ----------------------------------------------------------------------------------
    $ws.Activate()
    $ws.Range('A5').Select() | Out-Null
    $null = J $api.AnalyzeSelection()
    $summary = $wb.Worksheets.Add()
    $summary.Name = 'Summary'
    $summary.Range('B2').Select() | Out-Null
    $g = J $api.GenerateFormulas('total amount for Pune where status is Paid')
    Check 'Generate SUMIFS from natural language' ($g.ok -and $g.formulas[0] -like '=SUMIFS(Data!$F$2:$F$2002,Data!$C$2:$C$2002,"Pune",Data!$E$2:$E$2002,"Paid")') ($g.formulas -join ' | ')
    $ins = J $api.InsertFormula($g.formulas[0])
    $exp = 0.0; for ($r = 1; $r -le 2000; $r++) { if ($data[$r, 2] -eq 'Pune' -and $data[$r, 4] -eq 'Paid') { $exp += $data[$r, 5] } }
    if ($data[9, 2] -eq 'Pune' -and $data[9, 4] -eq 'Paid') { $exp += $data[9, 5] }
    $val = $summary.Range('B2').Value2
    Check 'Inserted formula calculates the correct total' ($ins.ok -and [math]::Abs($val - $exp) -lt 0.01) "value=$val expected=$exp"
    $again = J $api.InsertFormula('=1+1')
    Check 'Never overwrites a non-empty cell without confirmation' (-not $again.ok) $again.error

    $summary.Range('D2').Select() | Out-Null
    $u = J $api.GenerateFormulas('unique center')
    $ins2 = J $api.InsertFormula($u.formulas[0])
    Check 'Dynamic array formula spills (UNIQUE)' ($ins2.ok -and $summary.Range('D7').Value2 -ne $null -and $summary.Range('D8').Value2 -eq $null) ($u.formulas[0])

    $c = J $api.CheckFormula('=IFERROR(VLOOKUP(A2,Data!$A$2:$G$2002,6,FALSE),0)')
    Check 'Validator suggests XLOOKUP rewrite' ($c.suggestions[0] -eq '=XLOOKUP(A2,Data!$A$2:$A$2002,Data!$F$2:$F$2002,0)') ($c.suggestions -join ' | ')
    $bad = J $api.CheckFormula('=SUM(A1:A3')
    Check 'Validator reports syntax error' (-not $bad.valid) ($bad.issues -join ' | ')

    # ---- Reports -----------------------------------------------------------------------------------
    $ws.Activate(); $ws.Range('A5').Select() | Out-Null
    $null = J $api.AnalyzeSelection()
    foreach ($mode in @($true, $false)) {
        $rep = J $api.CreateReport('Center-wise Performance Report', $mode)
        $ok = $rep.ok
        if ($ok) {
            $rs = $wb.Worksheets.Item($rep.sheet)
            $found = $rs.Columns(1).Find('Total', [Type]::Missing, -4163, 1)   # xlValues, xlWhole
            $reportTotal = if ($found) { $rs.Cells($found.Row, 3).Value2 } else { $null }
            $ok = $found -and [math]::Abs($reportTotal - $expected) -lt 0.01
            $errors = 0; foreach ($cell in $rs.UsedRange.Cells) { if ($cell.Value2 -is [int]) { $errors++ } }
            $ok = $ok -and $errors -eq 0
        }
        Check "Report (live=$mode): totals match the source and no error cells" $ok "$($rep.message) total=$reportTotal expected=$expected errors=$errors"
    }
    $mis = J $api.CreateReport('Monthly MIS Report', $true)
    Check 'Monthly MIS report with cross-tab' ($mis.ok -and $mis.tables.Count -eq 2) ($mis.tables -join ' | ')
    foreach ($title in 'Billing Pending Report','Collection Reconciliation Report','Transaction Summary Report','Amount Variance Analysis','Financial MIS Report') {
        $r = J $api.CreateReport($title, $true)
        $errs = 0
        if ($r.ok) { foreach ($cell in $wb.Worksheets.Item($r.sheet).UsedRange.Cells) { if ($cell.Value2 -is [int]) { $errs++ } } }
        Check "Report: $title" ($r.ok -and $errs -eq 0) "$($r.message) errors=$errs"
    }

    # ---- Dashboard ---------------------------------------------------------------------------------
    $ws.Activate(); $ws.Range('A5').Select() | Out-Null
    $null = J $api.AnalyzeSelection()
    $db = J $api.CreateDashboard()
    if ($db.ok) {
        $ds = $wb.Worksheets.Item($db.sheet)
        $pts = $ds.PivotTables().Count
        $charts = $ds.ChartObjects().Count
        $caches = 0; foreach ($sc in $wb.SlicerCaches) { $caches++ }
        $card = $ds.Range('A5').Value2
        Check 'Dashboard created with pivots, charts and slicers' ($pts -ge 5 -and $charts -ge 3 -and $caches -ge 2) "pivots=$pts charts=$charts slicer caches=$caches warnings=$($db.warnings -join ' ')"
        Check 'Dashboard KPI card equals source total' ([math]::Abs($card - $expected) -lt 0.01) "card=$card expected=$expected"
        $centerCache = $null; foreach ($sc in $wb.SlicerCaches) { if ($sc.SourceName -eq 'Center') { $centerCache = $sc } }
        if ($centerCache) {
            $centerCache.SlicerItems.Item('Delhi').Selected = $false
            $ds.Calculate()
            $delhi = 0.0; for ($r = 1; $r -le 2000; $r++) { if ($data[$r, 2] -eq 'Delhi') { $delhi += $data[$r, 5] } }
            if ($data[9, 2] -eq 'Delhi') { $delhi += $data[9, 5] }
            $filtered = $ds.Range('A5').Value2
            Check 'Slicer filters the KPI cards (Delhi excluded)' ([math]::Abs($filtered - ($expected - $delhi)) -lt 0.01) "card=$filtered expected=$($expected - $delhi)"
            $centerCache.ClearManualFilter()
        } else { Check 'Center slicer exists' $false }
    } else { Check 'Dashboard created' $false "$($db.error)$($db.message)" }

    # ---- Protected sheet ---------------------------------------------------------------------------
    $summary.Activate(); $summary.Range('F2').Select() | Out-Null
    $summary.Protect()
    $prot = J $api.InsertFormula('=1+1')
    Check 'Refuses to write into a protected sheet' (-not $prot.ok) "$($prot.error)$($prot.message)"
    $summary.Unprotect()

    # ---- Excel Table: structured references ---------------------------------------------------------
    $lo = $ws.ListObjects.Add(1, $ws.Range('A1:G2002'), $null, 1)
    $lo.Name = 'Sales'
    $ws.Activate(); $ws.Range('C50').Select() | Out-Null
    $t = J $api.AnalyzeSelection()
    $tf = J $api.GenerateFormulas('total amount for Delhi')
    Check 'Excel Table detected and structured references used' ($t.ok -and $tf.formulas[0] -eq '=SUMIFS(Sales[Amount],Sales[Center],"Delhi")') ($tf.formulas -join ' | ')

    # ---- Task pane ---------------------------------------------------------------------------------
    $pane = J $api.ShowPane('Data')
    Check 'Task pane opens' ($pane.ok -and $pane.visible) ($pane | ConvertTo-Json -Compress)

    $wb.Close($false)

    # ---- Data cleaning and automation ---------------------------------------------------------------
    $wb3 = $excel.Workbooks.Add()
    $m = $wb3.Worksheets.Item(1); $m.Name = 'Messy'
    $messy = New-Object 'object[,]' 9, 5
    $vals = @(
        @('Master ID', 'Center', 'Amount', 'Bill Date', 'Check'),
        @('M1', '  Pune ', '1,250.50', '15-04-2025', $null),
        @('M2', 'pune', '2000', '17-05-2025', $null),
        @('M3', 'Delhi', '300', '01-06-2025', $null),
        @($null, $null, $null, $null, $null),
        @('M1', 'Pune', '1250.5', '15-04-2025', $null),
        @('M4', 'Mumbai', '(500)', '03-07-2025', $null),
        @('M5', 'Mumbai', '700', '04-07-2025', $null),
        @('M6', 'Pune', '800', '05-07-2025', $null))
    for ($r = 0; $r -lt 9; $r++) { for ($c = 0; $c -lt 5; $c++) { $messy[$r, $c] = $vals[$r][$c] } }
    $m.Range('C2:D9').NumberFormat = '@'          # make numbers and dates genuinely text
    $m.Range('A1:E9').Value2 = $messy
    $m.Range('E8').Formula = '=LEN(B8)'            # a formula cell inside the data must survive
    $m.Range('A1:E9').Select() | Out-Null           # whole range: the blank row would split an automatic region
    $a3 = J $api.AnalyzeSelection()
    $clean = J $api.CleanAll($true)
    Check 'Cleaning applies the previewed plan' $clean.ok "$($clean.message) $($clean.warnings -join ' ')"
    $backupExists = $false; foreach ($s in $wb3.Worksheets) { if ($s.Name -like 'Messy backup*') { $backupExists = $true } }
    Check 'Backup sheet created before cleaning' $backupExists
    Check 'Spaces trimmed and spellings unified' ($m.Range('B2').Value2 -eq 'Pune' -and $m.Range('B3').Value2 -eq 'Pune') "B2='$($m.Range('B2').Value2)' B3='$($m.Range('B3').Value2)'"
    Check 'Numbers stored as text converted' ($m.Range('C2').Value2 -is [double] -and $m.Range('C2').Value2 -eq 1250.5) "C2=$($m.Range('C2').Value2) ($($m.Range('C2').Value2.GetType().Name))"
    Check 'Dates stored as text converted' ($m.Range('D2').Value2 -is [double] -and [DateTime]::FromOADate($m.Range('D2').Value2) -eq [datetime]'2025-04-15') "D2=$($m.Range('D2').Text)"
    Check 'Formula cell left untouched' ($m.Range('E6').HasFormula -and $m.Range('E6').Value2 -eq 6) $m.Range('E6').Formula   # moved up two rows (blank + duplicate removed)
    $used = $m.Range('A1').CurrentRegion.Rows.Count
    Check 'Blank row and duplicate removed (9 -> 7 rows incl. header)' ($used -eq 7) "rows=$used"

    $jan = $wb3.Worksheets.Add(); $jan.Name = 'Jan'
    $jan.Range('A1').Value2 = 'ID'; $jan.Range('B1').Value2 = 'Amount'; $jan.Range('A2').Value2 = 'A'; $jan.Range('B2').Value2 = 1; $jan.Range('A3').Value2 = 'B'; $jan.Range('B3').Value2 = 2
    $feb = $wb3.Worksheets.Add(); $feb.Name = 'Feb'
    $feb.Range('A1').Value2 = 'Amount'; $feb.Range('B1').Value2 = 'ID'; $feb.Range('C1').Value2 = 'Center'
    $feb.Range('A2').Value2 = 3; $feb.Range('B2').Value2 = '00123'; $feb.Range('C2').Value2 = 'Pune'
    $feb.Range('B2').NumberFormat = '@'; $feb.Range('B2').Value2 = '00123'
    $comb = J $api.CombineSheets('Jan|Feb')
    $cs = if ($comb.ok) { $wb3.Worksheets.Item($comb.sheet) } else { $null }
    Check 'Combine sheets by header name' ($comb.ok -and $comb.rows -eq 3 -and ($comb.headers -join ',') -eq 'Source,ID,Amount,Center') "$($comb.message) headers=$($comb.headers -join ',')"
    if ($cs) { Check 'Combined data keeps text IDs as text' ($cs.Range('B4').Value2 -eq '00123') "B4=$($cs.Range('B4').Value2)" }

    $m.Activate(); $m.Range('A1').Select() | Out-Null
    $null = J $api.AnalyzeSelection()
    $tbl = J $api.FormatAsTable()
    Check 'Format as table' ($tbl.ok -and $m.ListObjects.Count -eq 1) $tbl.message
    $pdf = Join-Path $env:TEMP ("excelai-test-" + [guid]::NewGuid().ToString('N') + ".pdf")
    $exp = J $api.ExportActiveSheet('Pdf', $pdf)
    Check 'Export active sheet to PDF' ($exp.ok -and $exp.exists) $exp.message
    $csv = [IO.Path]::ChangeExtension($pdf, '.csv')
    $exp2 = J $api.ExportActiveSheet('Csv', $csv)
    Check 'Export active sheet to CSV' ($exp2.ok -and $exp2.exists -and (Get-Content $csv -TotalCount 1) -match 'Master ID') $exp2.message
    Remove-Item $pdf, $csv -ErrorAction SilentlyContinue
    $wb3.Close($false)

    # ---- Reconciliation of two sheets ------------------------------------------------------------------
    # Books: 500 transactions. Bank: the same minus 3 records, 5 amounts changed by +100, 2 extra records,
    # and the key column named differently ("Txn No").
    $wb4 = $excel.Workbooks.Add()
    $books = $wb4.Worksheets.Item(1); $books.Name = 'Books'
    $bd = New-TestData 500 21
    Write-Data $books $bd
    $drop = @(10, 20, 30); $bump = @(40, 50, 60, 70, 80)
    $bank = $wb4.Worksheets.Add([Type]::Missing, $books); $bank.Name = 'Bank'
    $kd = New-Object 'object[,]' (500 - 3 + 2 + 1), 7
    for ($c = 0; $c -lt 7; $c++) { $kd[0, $c] = $bd[0, $c] }
    $kd[0, 0] = 'Txn No'
    $k = 1; $expectedB = 0.0; $expectedA = 0.0
    for ($r = 1; $r -le 500; $r++) {
        $expectedA += $bd[$r, 5]
        if ($drop -contains $r) { continue }
        for ($c = 0; $c -lt 7; $c++) { $kd[$k, $c] = $bd[$r, $c] }
        if ($bump -contains $r) { $kd[$k, 5] = $bd[$r, 5] + 100 }
        $expectedB += $kd[$k, 5]; $k++
    }
    foreach ($extra in 1, 2) {
        $kd[$k, 0] = 'TXN90000' + $extra; $kd[$k, 1] = $bd[1, 1]; $kd[$k, 2] = 'Pune'; $kd[$k, 3] = 'Pathology'; $kd[$k, 4] = 'Paid'; $kd[$k, 5] = 250.0 * $extra; $kd[$k, 6] = 1.0
        $expectedB += $kd[$k, 5]; $k++
    }
    Write-Data $bank $kd
    $rc = J $api.Reconcile('Books', 'Bank', 'Txn ID=Txn No', 'Amount|Status|Qty', 'Center', 0.01, '')
    Check 'Reconcile: matched / mismatched / missing records' ($rc.ok -and $rc.matched -eq 492 -and $rc.mismatched -eq 5 -and $rc.onlyInA -eq 3 -and $rc.onlyInB -eq 2) "$($rc.message) $($rc.error)"
    $ai = if ($rc.ok) { [array]::IndexOf(@($rc.columns), 'Amount') } else { -1 }
    if ($ai -lt 0) { Check 'Reconcile: column-wise totals and mismatch counts' $false 'reconcile failed' } else {
    Check 'Reconcile: column-wise totals and mismatch counts' ($ai -ge 0 -and $rc.columnMismatched[$ai] -eq 5 -and [math]::Abs($rc.columnTotalA[$ai] - $expectedA) -lt 0.01 -and [math]::Abs($rc.columnTotalB[$ai] - $expectedB) -lt 0.01 -and $rc.columnMismatched[[array]::IndexOf(@($rc.columns), 'Status')] -eq 0) "columns=$($rc.columns -join ',') mismatched=$($rc.columnMismatched -join ',') totalA=$($rc.columnTotalA[$ai]) expectedA=$expectedA totalB=$($rc.columnTotalB[$ai]) expectedB=$expectedB"
    }
    Check 'Reconcile: group-wise (Center) summary' (@($rc.groups).Count -eq 6) "groups=$($rc.groups -join ',')"
    if ($rc.ok) {
        $rs = $wb4.Worksheets.Item($rc.sheet)
        $lo = $rs.ListObjects.Item(1)
        $first = $lo.DataBodyRange.Cells(1, 1).Value2
        Check 'Reconcile: detail table lists every record, problems first' ($lo.ListRows.Count -eq 502 -and $first -eq 'Mismatched') "rows=$($lo.ListRows.Count) first=$first sheet=$($rc.sheet)"
        Check 'Reconcile: source sheets unchanged' ($books.Range('A1').Value2 -eq 'Txn ID' -and $bank.Range('A1').Value2 -eq 'Txn No' -and $books.UsedRange.Rows.Count -eq 501 -and $bank.UsedRange.Rows.Count -eq 500)
    }

    # Debit/credit style: Fin holds negative amounts and dates typed as text; Adj holds positive amounts and real dates.
    $fin = $wb4.Worksheets.Add(); $fin.Name = 'Fin'
    $fin.Range('A1:D1').Value2 = [object[]]@('Family ID', 'Date', 'Amount', 'Description')
    $fin.Range('B2:B6').NumberFormat = '@'
    $finRows = @(@(465298, '10/27/2026', -604.65, 'Refund'), @(347855, '10/27/2026', -1308.51, 'Refund'), @(432601, '10/27/2026', -135, 'Write-off'), @(488908, '10/28/2026', 100, 'Fee'), @(111111, '10/29/2026', -50, 'Fee'))
    for ($r = 0; $r -lt 5; $r++) { for ($c = 0; $c -lt 4; $c++) { $fin.Cells($r + 2, $c + 1).Value2 = $finRows[$r][$c] } }
    $adj = $wb4.Worksheets.Add(); $adj.Name = 'Adj'
    $adj.Range('A1:D1').Value2 = [object[]]@('Family ID', 'Date', 'Amt', 'Narration')
    $adjRows = @(@(465298, 46322, 604.65, 'refund A'), @(347855, 46322, 1308.51, 'refund B'), @(432601, 46322.25, 135, 'w/o'), @(488908, 46323, 150, 'fee'), @(222222, 46324, 75, 'fee'))
    for ($r = 0; $r -lt 5; $r++) { for ($c = 0; $c -lt 4; $c++) { $adj.Cells($r + 2, $c + 1).Value2 = $adjRows[$r][$c] } }
    $op = J $api.Reconcile('Fin', 'Adj', 'Family ID', 'Date|Amount=Amt', 'Description=Narration', 0.01, 'signs=opposite;show=Description=Narration;details=Mismatched,OnlyInA,OnlyInB')
    Check 'Reconcile: opposite signs net to zero (-604.65 vs 604.65 matched)' ($op.ok -and $op.matched -eq 3 -and $op.mismatched -eq 1 -and $op.onlyInA -eq 1 -and $op.onlyInB -eq 1) "$($op.message) $($op.error)"
    if ($op.ok) {
        $di = [array]::IndexOf(@($op.columns), 'Date'); $mi = [array]::IndexOf(@($op.columns), 'Amount / Amt')
        Check 'Reconcile: text dates equal real dates; difference = A + B' ($op.columnTypes[$di] -eq 'Date' -and $op.columnMismatched[$di] -eq 0 -and [math]::Abs($op.columnDifference[$mi] - 275) -lt 0.001) "types=$($op.columnTypes -join ',') mismatched=$($op.columnMismatched -join ',') diff=$($op.columnDifference -join ',')"
        $os = $wb4.Worksheets.Item($op.sheet); $olo = $os.ListObjects.Item(1)
        $heads = @(); foreach ($h in $olo.HeaderRowRange.Cells) { $heads += $h.Value2 }
        Check 'Reconcile: description shown, only chosen statuses listed' ($olo.ListRows.Count -eq 3 -and $heads -contains 'Description (Fin)' -and $heads -contains 'Narration (Adj)') "rows=$($olo.ListRows.Count) headers=$($heads -join ',')"
        Check 'Reconcile: description-wise item counts' (@($op.groups) -contains 'Fee' -and $op.groupMismatched[[array]::IndexOf(@($op.groups), 'Fee')] -eq 1) "groups=$($op.groups -join ',') mismatched=$($op.groupMismatched -join ',')"
    }
    $it = J $api.Reconcile('Fin', 'Adj', 'Family ID', 'Date|Amount=Amt', 'Description=Narration', 0.01, 'signs=opposite;items=Fee')
    Check 'Reconcile: only the chosen items (Description = Fee)' ($it.ok -and $it.matched -eq 0 -and $it.mismatched -eq 1 -and $it.onlyInA -eq 1 -and $it.onlyInB -eq 1 -and @($it.groups).Count -eq 1) "$($it.message) $($it.error) groups=$($it.groups -join ',')"
    # A column that exists in sheet B only (Narration) and one in sheet A only (Description), different names.
    $ob = J $api.Reconcile('Fin', 'Adj', 'Family ID', 'Amount=Amt', '', 0.01, 'signs=opposite;show==Narration|Description=;details=Mismatched,OnlyInA,OnlyInB,Matched')
    if ($ob.ok) {
        $obs = $wb4.Worksheets.Item($ob.sheet); $oblo = $obs.ListObjects.Item(1)
        $obh = @(); foreach ($h in $oblo.HeaderRowRange.Cells) { $obh += $h.Value2 }
        $ni = [array]::IndexOf($obh, 'Narration (Adj)') + 1; $dsi = [array]::IndexOf($obh, 'Description (Fin)') + 1
        $vals = @(); for ($r = 1; $r -le $oblo.ListRows.Count; $r++) { $vals += [string]$oblo.DataBodyRange.Cells($r, $ni).Value2 }
        Check 'Reconcile: columns from one sheet only can be shown (B-only Narration, A-only Description)' ($ni -gt 0 -and $dsi -gt 0 -and -not ($obh -contains 'Narration (Fin)') -and $vals -contains 'refund A' -and $vals -contains 'fee') "headers=$($obh -join ',')"
    } else { Check 'Reconcile: columns from one sheet only can be shown (B-only Narration, A-only Description)' $false "$($ob.error)" }
    $wb4.Close($false)

    # ---- Rule-based records (one sheet -> Reco) ----------------------------------------------------
    $wb5 = $excel.Workbooks.Add()
    $fin14 = $wb5.Worksheets.Item(1); $fin14.Name = 'FIN 14'
    $items = @('Billing Adjustment Credit - Billing Error', 'Billing Adjustment Charge - Billing Error', '  billing adjustment   CREDIT -Billing Error (Oct) ', 'Service Fee', 'Billing Adjustment Credit - Billing Error', 'Billing Adjustment Credit - Goodwill')
    $who = @('ASA', 'ASA', 'asa ', 'ASA', 'KRN', 'ASA')
    $n5 = 200
    $fd = New-Object 'object[,]' ($n5 + 1), 5
    $fd[0, 0] = 'Txn ID'; $fd[0, 1] = 'Posting Date'; $fd[0, 2] = 'Item'; $fd[0, 3] = 'Amount'; $fd[0, 4] = 'Entry By'
    $expected5 = 0
    for ($i = 0; $i -lt $n5; $i++) {
        $fd[($i + 1), 0] = 'T' + (1000 + $i); $fd[($i + 1), 1] = 46300.0 + ($i % 28); $fd[($i + 1), 2] = $items[$i % 6]; $fd[($i + 1), 3] = [double](($i % 2) * 2 - 1) * (100 + $i); $fd[($i + 1), 4] = $who[$i % 6]
        if (($i % 6) -lt 3) { $expected5++ }
    }
    $fin14.Range('A1').Resize($n5 + 1, 5).Value2 = $fd
    $fin14.Range('A' + ($n5 + 2) + ':E' + ($n5 + 2)).Value2 = $fin14.Range('A2:E2').Value2   # a repeated transaction (T1000 again)
    $fin14.Range('A1:E1').AutoFilter(5, 'KRN') | Out-Null                                    # a filter must not hide records from the rules
    $rules = "Billing Adjustment Credit - Billing Error`tStartsWith`tASA`nBilling Adjustment Charge - Billing Error`tStarts With`tASA"
    $r1 = J $api.RuleReco('FIN 14', 'Item', 'Entry By', $rules, 'Reco', 'key=Txn ID')
    Check 'Rules: Starts With + Entry By pick the right records (case/space variants included)' ($r1.ok -and $r1.new -eq $expected5 -and $r1.duplicates -eq 1 -and $r1.ruleNew[1] -gt 0) "$($r1.message) $($r1.error) new=$($r1.new) expected=$expected5 dup=$($r1.duplicates)"
    $reco = $wb5.Worksheets.Item('Reco')
    $rh = @(); for ($c = 1; $c -le 9; $c++) { $rh += $reco.Cells(1, $c).Value2 }
    $logSheet = $wb5.Worksheets.Item('ExcelAI Reco Log')
    Check 'Rules: Reco sheet keeps original columns and text, plus rule/source columns; log hidden' ($reco.UsedRange.Rows.Count -eq $expected5 + 1 -and $reco.Range('C4').Value2 -eq $items[2] -and $rh -contains 'Matched Rule' -and $rh -contains 'Source' -and $logSheet.Visible -eq 0) "rows=$($reco.UsedRange.Rows.Count) C4=[$($reco.Range('C4').Value2)] headers=$($rh -join ',') logVisible=$($logSheet.Visible)"
    # The user works on Reco: adds a Remarks column, deletes one record. Next month new records arrive.
    $remCol = $reco.UsedRange.Columns.Count + 1
    $reco.Cells(1, $remCol).Value2 = 'Remarks'; $reco.Cells(2, $remCol).Value2 = 'checked by hand'
    $removedId = $reco.Range('A3').Value2
    $reco.Rows(3).Delete() | Out-Null
    $fin14.AutoFilterMode = $false
    $nd = New-Object 'object[,]' 10, 5
    for ($i = 0; $i -lt 10; $i++) { $nd[$i, 0] = 'N' + (5000 + $i); $nd[$i, 1] = 46330.0; $nd[$i, 2] = 'Billing Adjustment Charge - Billing Error #' + $i; $nd[$i, 3] = 10.0 + $i; $nd[$i, 4] = 'ASA' }
    $fin14.Range('A' + ($n5 + 3)).Resize(10, 5).Value2 = $nd
    $r2 = J $api.RuleReco('FIN 14', 'Item', 'Entry By', $rules, 'Reco', 'key=Txn ID')
    Check 'Rules: next upload adds only new records; removed record stays out' ($r2.ok -and $r2.new -eq 10 -and $r2.removed -eq 1 -and $r2.already -eq $expected5 - 1) "$($r2.message) $($r2.error) new=$($r2.new) removed=$($r2.removed) already=$($r2.already) removedId=$removedId"
    Check 'Rules: manual edits on Reco untouched' ($reco.Cells(2, $remCol).Value2 -eq 'checked by hand' -and $reco.UsedRange.Rows.Count -eq $expected5 + 10 -and $reco.Cells($expected5 + 10, 1).Value2 -eq 'N5009') "rows=$($reco.UsedRange.Rows.Count) remark=$($reco.Cells(2, $remCol).Value2) last=$($reco.Cells($expected5 + 10, 1).Value2)"
    $r3 = J $api.RuleReco('FIN 14', 'Item', 'Entry By', $rules, 'Reco', 'key=Txn ID')
    Check 'Rules: running again adds nothing (no duplicates)' ($r3.ok -and $r3.new -eq 0 -and $reco.UsedRange.Rows.Count -eq $expected5 + 10) "$($r3.message) $($r3.error)"
    $ex = J $api.RuleReco('FIN 14', 'Item', 'Entry By', "Service Fee`tExactMatch`t`nGoodwill`tEndsWith`t`nfee`tContains`tKRN", 'Fees', 'write=0')
    Check 'Rules: Exact Match / Ends With / Contains' ($ex.ok -and $ex.ruleMatched[0] -eq 33 -and $ex.ruleMatched[1] -eq 33 -and $ex.ruleMatched[2] -eq 0) "matched=$($ex.ruleMatched -join ',') $($ex.error)"
    # Both criteria in one reconciliation: the rules pick the FIN 14 records, which are matched with a bank sheet.
    $bk = $wb5.Worksheets.Add(); $bk.Name = 'Bank 14'
    $bk.Range('A1:C1').Value2 = [object[]]@('Txn No', 'Narration', 'Amount')
    $bankRows = @(@('T1000', 'Billing Adjustment Credit - Billing Error', -100.0), @('T1001', 'Billing Adjustment Charge - Billing Error', 999.0), @('T1006', 'Billing Adjustment Credit - Billing Error', -106.0), @('T1003', 'Service Fee', 103.0), @('X1', 'Billing Adjustment Charge - Billing Error', 5.0))
    for ($r = 0; $r -lt 5; $r++) { for ($c = 0; $c -lt 3; $c++) { $bk.Cells($r + 2, $c + 1).Value2 = $bankRows[$r][$c] } }
    $both = J $api.Reconcile('FIN 14', 'Bank 14', 'Txn ID=Txn No', 'Amount', '', 0.01, 'rules=Billing Adjustment Credit - Billing Error~StartsWith~ASA|Billing Adjustment Charge - Billing Error~StartsWith~ASA;ruleitem=Item=Narration;ruleentry=Entry By')
    Check 'Reconcile with item rules + second sheet in one run' ($both.ok -and $both.matched -eq 2 -and $both.mismatched -eq 1 -and $both.onlyInA -eq 109 -and $both.onlyInB -eq 1 -and ($both.warnings -join ' ') -like '*picked 112 of 211*') "$($both.message) $($both.error) m=$($both.matched) mm=$($both.mismatched) a=$($both.onlyInA) b=$($both.onlyInB) w=$($both.warnings -join ' | ')"
    $wb5.Close($false)

    # ---- Column split ---------------------------------------------------------------------------------
    $splitDir = Join-Path $env:TEMP 'ExcelAI-split-test'
    if (Test-Path $splitDir) { Remove-Item $splitDir -Recurse -Force }
    $wb6 = $excel.Workbooks.Add()
    $sd = $wb6.Worksheets.Item(1); $sd.Name = 'Data'
    $centers6 = @('Pune', 'Delhi', 'pune ', 'Mum/bai:x', $null, 'Chennai', 'Delhi')
    $statuses6 = @('Paid', 'Pending', 'Paid', 'Void')
    $n6 = 300
    $dd = New-Object 'object[,]' ($n6 + 1), 5
    $dd[0, 0] = 'Center'; $dd[0, 1] = 'Employee'; $dd[0, 2] = 'Status'; $dd[0, 3] = 'Amount'; $dd[0, 4] = 'Qty'
    for ($i = 0; $i -lt $n6; $i++) { $dd[($i + 1), 0] = $centers6[$i % 7]; $dd[($i + 1), 1] = 'E' + ($i % 5); $dd[($i + 1), 2] = $statuses6[$i % 4]; $dd[($i + 1), 3] = 10.5 * $i; $dd[($i + 1), 4] = [double]($i % 3 + 1) }
    $sd.Range('A1').Resize($n6 + 1, 5).Value2 = $dd
    $sd.Range('F1').Value2 = 'Total'; $sd.Range('G1').Value2 = 'Running'
    $sd.Range('F2:F' + ($n6 + 1)).Formula = '=D2*E2'
    $sd.Range('G2:G' + ($n6 + 1)).Formula = '=SUM($D$2:D2)'
    $sd.Range('D2:D' + ($n6 + 1)).NumberFormat = '#,##0.00'
    $sd.Range('A1:G' + ($n6 + 1)).Borders.LineStyle = 1
    $sd.Range('A1:G1').Font.Bold = $true
    $sd.Columns(1).ColumnWidth = 25
    $sp = J $api.SplitColumn('Data', 'Center', 'Sheets', '', '')
    $puneRows = 0; for ($i = 0; $i -lt $n6; $i++) { if ($i % 7 -eq 0 -or $i % 7 -eq 2) { $puneRows++ } }
    Check 'Split: one sheet per value (case/space variants together, blanks, special characters)' ($sp.ok -and @($sp.groups).Count -eq 5 -and $sp.records -eq $n6 -and @($sp.names) -contains 'Mum-bai-x' -and @($sp.names) -contains 'Blank') "$($sp.error) groups=$($sp.groups -join ',') names=$($sp.names -join ',')"
    if ($sp.ok) {
        $pune = $wb6.Worksheets.Item('Pune')
        Check 'Split: rows, header, number formats, borders and widths kept' ($pune.UsedRange.Rows.Count -eq $puneRows + 1 -and $pune.Range('A1').Value2 -eq 'Center' -and $pune.Range('D2').NumberFormat -eq '#,##0.00' -and $pune.Range('B3').Borders.Item(9).LineStyle -eq 1 -and [math]::Abs($pune.Columns(1).ColumnWidth - 25) -lt 0.6 -and $pune.Range('A1').Font.Bold) "rows=$($pune.UsedRange.Rows.Count) expected=$($puneRows + 1) fmt=$($pune.Range('D2').NumberFormat) width=$($pune.Columns(1).ColumnWidth)"
        Check 'Split: same-row formulas kept, other-row formulas copied as values' ($pune.Range('F3').HasFormula -and $pune.Range('F3').Formula -eq '=D3*E3' -and -not $pune.Range('G3').HasFormula -and @($sp.warnings | Where-Object { $_ -like '*copied as values*' }).Count -eq 1) "F3=$($pune.Range('F3').Formula) G3formula=$($pune.Range('G3').HasFormula) warnings=$($sp.warnings -join ' | ')"
    }
    $again = J $api.SplitColumn('Data', 'Center', 'Sheets', '', '')
    Check 'Split: existing sheets are not overwritten without confirmation' (-not $again.ok -and $again.error -like 'Sheets exist*') "$($again.error)"
    $sd.Range('A1:G' + ($n6 + 1)).AutoFilter(3, 'Paid') | Out-Null
    $vis = J $api.SplitColumn('Data', 'Employee', 'Sheets', '', 'visibleOnly=1;prefix=Paid-;blanks=0')
    Check 'Split: only rows visible in the filter, with a name prefix' ($vis.ok -and $vis.records -eq ($n6 / 2) -and $vis.filteredOut -eq ($n6 / 2) -and @($vis.names)[0] -eq 'Paid-E0') "$($vis.error) records=$($vis.records) names=$($vis.names -join ',')"
    $sd.AutoFilterMode = $false
    $fs = J $api.SplitColumn('Data', 'Status', 'Files', $splitDir, 'zip=1')
    $zipOk = $fs.ok -and (Test-Path $fs.zip)
    Check 'Split: separate Excel files plus one ZIP' ($fs.ok -and @(Get-ChildItem $splitDir -Filter *.xlsx).Count -eq 3 -and $zipOk) "$($fs.error) files=$(@(Get-ChildItem $splitDir -ErrorAction SilentlyContinue).Name -join ',')"
    if ($fs.ok) {
        $pf = $excel.Workbooks.Open((Join-Path $splitDir 'Paid.xlsx'))
        $pws = $pf.Worksheets.Item(1)
        Check 'Split: file holds only its records, formulas still work' ($pws.Name -eq 'Paid' -and $pws.UsedRange.Rows.Count -eq ($n6 / 2 + 1) -and $pws.Range('F2').HasFormula -and $pws.Range('F2').Value2 -eq $pws.Range('D2').Value2 * $pws.Range('E2').Value2) "sheet=$($pws.Name) rows=$($pws.UsedRange.Rows.Count)"
        $pf.Close($false)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zf = [IO.Compression.ZipFile]::OpenRead($fs.zip); $zc = $zf.Entries.Count; $zf.Dispose()
        Check 'Split: ZIP contains every file' ($zc -eq 3) "entries=$zc"
    }
    $again2 = J $api.SplitColumn('Data', 'Status', 'Files', $splitDir, '')
    Check 'Split: existing files are not overwritten without confirmation' (-not $again2.ok) "$($again2.error)"

    # ---- Auto formatting ------------------------------------------------------------------------------
    $fm = $wb6.Worksheets.Add(); $fm.Name = 'Fmt'
    $fm.Range('A1:C1').Value2 = [object[]]@('ID', 'Long description', 'Notes')
    for ($r = 2; $r -le 21; $r++) { $fm.Cells($r, 1).Value2 = $r; $fm.Cells($r, 2).Value2 = ('word ' * 60).Trim(); $fm.Cells($r, 3).Value2 = "line one`nline two`nline three" }
    $fm.Range('C2:C21').WrapText = $true
    $fm.Range('A1').Select() | Out-Null
    $af = J $api.AutoFormat('Selection', 'max=40;style=All')
    Check 'Auto format: column widths capped, long text wrapped' ($af.ok -and $fm.Columns(2).ColumnWidth -le 40.1 -and $fm.Range('B2').WrapText -and $fm.Columns(1).ColumnWidth -lt 10) "$($af.message) $($af.error) widthB=$($fm.Columns(2).ColumnWidth) widthA=$($fm.Columns(1).ColumnWidth)"
    Check 'Auto format: row heights fit multi-line text' ($fm.Rows(3).RowHeight -gt 30) "height=$($fm.Rows(3).RowHeight)"
    Check 'Auto format: all borders' ($fm.Range('B10').Borders.Item(7).LineStyle -eq 1 -and $fm.Range('A1:C21').Borders.Item(12).LineStyle -eq 1) "left=$($fm.Range('B10').Borders.Item(7).LineStyle)"
    $fm2 = $wb6.Worksheets.Add(); $fm2.Name = 'Fmt2'
    $fm2.Range('B2:D6').Value2 = 1
    $o = J $api.AutoFormat('Sheet', 'width=0;height=0;style=Outside')
    Check 'Auto format: entire sheet, outside border only' ($o.ok -and $fm2.Range('D6').Borders.Item(9).LineStyle -eq 1 -and $fm2.Range('B2:D6').Borders.Item(12).LineStyle -eq -4142) "$($o.message) $($o.error) target=$($o.target)"
    $big6 = $wb6.Worksheets.Add(); $big6.Name = 'BigFmt'
    $bd6 = New-TestData 50000 5
    Write-Data $big6 $bd6
    $swf = [Diagnostics.Stopwatch]::StartNew()
    $bf = J $api.AutoFormat('Sheet', 'style=Header')
    $swf.Stop()
    Check 'Auto format: 50,000 rows' ($bf.ok) ("{0:N0} ms. {1} {2}" -f $swf.ElapsedMilliseconds, $bf.message, $bf.error)
    $swb = [Diagnostics.Stopwatch]::StartNew()
    $bs = J $api.SplitColumn('BigFmt', 'Center', 'Sheets', '', 'prefix=Big-')
    $swb.Stop()
    Check 'Split: 50,000 rows into sheets' ($bs.ok -and $bs.records -eq 50000) ("{0:N0} ms, {1} sheets. {2}" -f $swb.ElapsedMilliseconds, @($bs.groups).Count, $bs.error)
    $wb6.Close($false)

    # ---- Aging analysis ------------------------------------------------------------------------------
    $wb7 = $excel.Workbooks.Add()
    $ag = $wb7.Worksheets.Item(1); $ag.Name = 'AgeData'
    $asOf = [datetime]'2026-10-31'
    function OA([string]$d) { if ($d -eq '') { return $null }; return ([datetime]$d).ToOADate() }
    $ag.Range('A1:F1').Value2 = [object[]]@('Bill No', 'Customer', 'Bill Date', 'Due Date', 'Balance', 'Status')
    $ag.Range('E2:E9').NumberFormat = '#,##0.00'
    $ageRows = @(
        @('B1', 'Asha Traders', (OA '2026-10-21'), (OA '2026-11-20'), 1000, 'Pending'),
        @('B2', 'Asha Traders', (OA '2026-09-21'), (OA '2026-10-21'), 2000, 'Pending'),
        @('B3', 'Bala & Co', (OA '2026-08-17'), (OA '2026-09-16'), '1,500.50', 'Partially Paid'),
        @('B4', 'Bala & Co', (OA '2026-06-23'), (OA '2026-07-23'), 500, 'Pending'),
        @('B5', 'asha traders ', (OA '2025-11-15'), '15/12/2025', 300, 'Pending'),
        @('B6', 'Chitra', (OA '2026-10-01'), (OA '2026-10-31'), 700, 'Paid'),
        @('B7', 'Chitra', (OA '2026-10-11'), $null, 250, 'Pending'),
        @('B8', 'Chitra', (OA '2026-08-22'), (OA '2026-09-21'), 0, 'Pending'))
    $ag.Range('C2:D9').NumberFormat = 'dd-mm-yyyy'
    $ag.Range('D6').NumberFormat = '@'; $ag.Range('E4').NumberFormat = '@'
    for ($r = 0; $r -lt 8; $r++) { for ($c = 0; $c -lt 6; $c++) { if ($null -ne $ageRows[$r][$c]) { $ag.Cells($r + 2, $c + 1).Value2 = $ageRows[$r][$c] } } }
    $a1 = J $api.Aging('AgeData', 'Due Date', 'Balance', 'Customer', 'asof=2026-10-31;status=Status;include=Pending|Partially Paid;skipzero=1')
    $expected = @(1, 1, 1, 0, 1, 1)
    Check 'Aging: days past due date in buckets (text date and text amount read, Paid and zero balance left out)' ($a1.ok -and $a1.records -eq 6 -and $a1.noDate -eq 1 -and $a1.filteredOut -eq 2 -and ((@($a1.counts) -join ',') -eq ($expected -join ',')) -and [math]::Abs($a1.total - 5550.5) -lt 0.001 -and $a1.overdue -eq 4 -and [math]::Abs($a1.overdueAmount - 4300.5) -lt 0.001) "buckets=$(@($a1.buckets) -join ',') counts=$(@($a1.counts) -join ',') total=$($a1.total) overdue=$($a1.overdue)/$($a1.overdueAmount) $($a1.error)"
    Check 'Aging: customers grouped ignoring case and spaces, largest first' (@($a1.groups)[0] -eq 'Asha Traders' -and [math]::Abs(@($a1.groupTotals)[0] - 3300) -lt 0.001) "groups=$(@($a1.groups) -join ',') totals=$(@($a1.groupTotals) -join ',')"
    if ($a1.ok) {
        $as = $wb7.Worksheets.Item($a1.sheet); $alo = $as.ListObjects.Item(1)
        $ah = @(); foreach ($h in $alo.HeaderRowRange.Cells) { $ah += $h.Value2 }
        $di = [array]::IndexOf($ah, 'Days overdue') + 1; $bi = [array]::IndexOf($ah, 'Aging bucket') + 1; $dd = [array]::IndexOf($ah, 'Due Date') + 1
        $firstBill = $alo.DataBodyRange.Cells(1, 1).Value2; $firstDays = $alo.DataBodyRange.Cells(1, $di).Value2
        $firstDue = $alo.DataBodyRange.Cells(1, $dd).Value2; $lastBucket = $alo.DataBodyRange.Cells($alo.ListRows.Count, $bi).Value2
        $exp5 = ($asOf - [datetime]'2025-12-15').Days
        Check 'Aging: sheet lists records oldest first with days and bucket; text due date written as a date' ($alo.ListRows.Count -eq 6 -and $firstBill -eq 'B5' -and $firstDays -eq $exp5 -and $firstDue -is [double] -and $lastBucket -eq 'No date' -and $as.Range('A1').Value2 -like 'Aging analysis: AgeData as of 31-Oct-2026*') "rows=$($alo.ListRows.Count) first=$firstBill days=$firstDays exp=$exp5 due=$firstDue last=$lastBucket"
        $cw = $as.UsedRange.Find('Customer-wise aging*')
        Check 'Aging: customer-wise aging table on the sheet' ($null -ne $cw) "sheet=$($a1.sheet)"
    }
    $a2 = J $api.Aging('AgeData', 'Bill Date', 'Balance', '', 'basis=doc;credit=30;asof=2026-10-31;buckets=15|30|60;write=0')
    Check 'Aging: invoice date + 30 credit days, custom buckets' ($a2.ok -and $a2.records -eq 8 -and $a2.noDate -eq 0 -and ((@($a2.buckets) -join ',') -eq 'Not due,0-15 days,16-30 days,31-60 days,Over 60 days') -and $a2.maxDays -eq ($asOf - [datetime]'2025-12-15').Days) "buckets=$(@($a2.buckets) -join ',') counts=$(@($a2.counts) -join ',') max=$($a2.maxDays) $($a2.error)"
    Check 'Aging: source sheet unchanged' ($ag.UsedRange.Rows.Count -eq 9 -and $ag.Range('D6').Value2 -eq '15/12/2025' -and $ag.Range('E4').Value2 -eq '1,500.50')
    $wb7.Close($false)

    # ---- Text extraction ---------------------------------------------------------------------------------
    $wb8 = $excel.Workbooks.Add()
    $bk = $wb8.Worksheets.Item(1); $bk.Name = 'Bank'
    $bk.Range('A1:C1').Value2 = [object[]]@('Txn Date', 'Narration', 'Credit')
    $narr = @('NEFT/UTIBN52026101512345/ASHA TRADERS/INV-2045', 'CHQ DEP 001234 BALA & CO', 'UPI/612345678901/asha@okhdfcbank/Pay', $null, 'Cash deposit')
    for ($r = 0; $r -lt 5; $r++) { $bk.Cells($r + 2, 1).Value2 = 46300 + $r; if ($null -ne $narr[$r]) { $bk.Cells($r + 2, 2).Value2 = $narr[$r] }; $bk.Cells($r + 2, 3).Value2 = 1000 * ($r + 1) }
    $bk.Range('E3').Value2 = 'note'      # a note to the right of the data: the new columns go after it, D and E stay as they are
    $x1 = J $api.Extract('Bank', 'Narration', 'Reference|ChequeNo|Part~Party~/~3', '')
    Check 'Extract: new columns after everything on the sheet (cells beside the data untouched)' ($x1.ok -and $bk.Range('F1').Value2 -eq 'UTR / Ref No' -and $bk.Range('G1').Value2 -eq 'Cheque No' -and $bk.Range('H1').Value2 -eq 'Party' -and $bk.Range('E3').Value2 -eq 'note' -and $null -eq $bk.Range('D2').Value2) "$($x1.message) $($x1.error) F1=$($bk.Range('F1').Value2) G1=$($bk.Range('G1').Value2) H1=$($bk.Range('H1').Value2)"
    Check 'Extract: values per row; cheque number keeps its leading zeros' ($bk.Range('F2').Value2 -eq 'UTIBN52026101512345' -and $bk.Range('F4').Value2 -eq '612345678901' -and $bk.Range('G3').Value2 -eq '001234' -and $bk.Range('H2').Value2 -eq 'ASHA TRADERS' -and $null -eq $bk.Range('F6').Value2 -and ((@($x1.found) -join ',') -eq '2,1,2')) "F2=$($bk.Range('F2').Value2) F4=$($bk.Range('F4').Value2) G3=$($bk.Range('G3').Value2) H2=$($bk.Range('H2').Value2) found=$(@($x1.found) -join ',')"
    $x2 = J $api.Extract('Bank', 'Narration', 'Reference', '')
    Check 'Extract: an existing column is not overwritten without confirmation' (-not $x2.ok -and $x2.error -like '*already has a column*') "$($x2.error)"
    $bk.Range('F2').Value2 = 'changed by hand'
    $x3 = J $api.Extract('Bank', 'Narration', 'Reference', 'replace=1')
    Check 'Extract: confirmed replace refreshes the same column' ($x3.ok -and $bk.Range('F2').Value2 -eq 'UTIBN52026101512345' -and $null -eq $bk.Range('I1').Value2) "$($x3.message) $($x3.error) F2=$($bk.Range('F2').Value2)"
    $bt = $wb8.Worksheets.Add(); $bt.Name = 'BankT'
    $bt.Range('A1:B1').Value2 = [object[]]@('Txn Date', 'Particulars')
    for ($r = 0; $r -lt 3; $r++) { $bt.Cells($r + 2, 1).Value2 = 46300 + $r; $bt.Cells($r + 2, 2).Value2 = $narr[$r] }
    $tbl = $bt.ListObjects.Add(1, $bt.Range('A1:B4'), $null, 1)
    $x4 = J $api.Extract('BankT', 'Particulars', 'Reference|InvoiceNo', '')
    Check 'Extract: an Excel Table is widened to the new columns' ($x4.ok -and $tbl.Range.Columns.Count -eq 4 -and $bt.Range('D2').Value2 -eq 'INV-2045') "$($x4.message) $($x4.error) cols=$($tbl.Range.Columns.Count)"
    $x5 = J $api.Extract('BankT', 'Particulars', 'UpiId|PaymentMode', 'target=sheet;all=1')
    if ($x5.ok) { $xs = $wb8.Worksheets.Item($x5.sheet); $xlo = $xs.ListObjects.Item(1) }
    Check 'Extract: to a new sheet (copy of the data plus extracted columns)' ($x5.ok -and $xlo.ListRows.Count -eq 3 -and $xlo.ListColumns.Count -eq 6 -and $xs.Range('E4').Value2 -eq 'asha@okhdfcbank' -and $bt.Range('E1').Value2 -eq $null) "$($x5.message) $($x5.error)"
    $wb8.Close($false)

    # ---- Bank reconciliation (amount and date, no common key) ----------------------------------------------
    $wb9 = $excel.Workbooks.Add()
    $bs = $wb9.Worksheets.Item(1); $bs.Name = 'Bank'
    $lg = $wb9.Worksheets.Add(); $lg.Name = 'Ledger'
    function OD([int]$d) { return ([datetime]"2026-10-$('{0:D2}' -f $d)").ToOADate() }
    $bs.Range('A1:D1').Value2 = [object[]]@('Value Date', 'Narration', 'Debit', 'Credit')
    $bankRows = @(
        @($null, 'Opening balance', $null, $null),
        @((OD 1), 'NEFT/UTIBN52026100112345/ASHA TRADERS', $null, 15000),
        @((OD 2), 'CHQ DEP 001234 BALA & CO', $null, 8000),
        @((OD 5), 'UPI/612345678901/CHITRA', $null, 2500),
        @((OD 9), 'IMPS/P2A/612399887766/DELTA', $null, 4000),
        @((OD 12), 'NEFT/FORTUNE MART', $null, 10000),
        @((OD 15), 'Bank charges', 250, $null),
        @((OD 20), 'NEFT/UTIBN52026102099999/ESHAN', $null, 1200))
    for ($r = 0; $r -lt $bankRows.Count; $r++) { for ($c = 0; $c -lt 4; $c++) { if ($null -ne $bankRows[$r][$c]) { $bs.Cells($r + 2, $c + 1).Value2 = $bankRows[$r][$c] } } }
    $bs.Range('A2:A9').NumberFormat = 'dd-mm-yyyy'
    $lg.Range('A1:D1').Value2 = [object[]]@('Date', 'Particulars', 'Ref No', 'Amount')
    $lg.Range('C2:C9').NumberFormat = '@'
    $ledgerRows = @(
        @((OD 1), 'Asha Traders', 'UTIBN52026100112345', -15000),
        @((OD 3), 'Bala & Co chq', '1234', -8000),
        @((OD 5), 'Chitra', $null, -2500),
        @((OD 7), 'Delta Pharma', $null, -4000),
        @((OD 11), 'Fortune Mart part 1', $null, -6000),
        @((OD 12), 'Fortune Mart part 2', $null, -4000),
        @((OD 20), 'Eshan Labs', 'UTIBN52026102099999', -1250),
        @((OD 25), 'Gamma Ltd', $null, -3000))
    for ($r = 0; $r -lt $ledgerRows.Count; $r++) { for ($c = 0; $c -lt 4; $c++) { if ($null -ne $ledgerRows[$r][$c]) { $lg.Cells($r + 2, $c + 1).Value2 = $ledgerRows[$r][$c] } } }
    $lg.Range('A2:A9').NumberFormat = 'dd-mm-yyyy'
    $br = J $api.BankReconcile('Bank', 'Ledger', 'date=Value Date|debit=Debit|credit=Credit|text=Narration', 'date=Date|amount=Amount|ref=Ref No|text=Particulars', 'signs=auto;window=3;group=3')
    Check 'Bank reco: sign convention detected (ledger receipts negative)' ($br.ok -and $br.signs -eq 'Opposite') "signs=$($br.signs) $($br.error)"
    Check 'Bank reco: by reference (also inside the narration, cheque 001234 = 1234), same date, within 3 days, split payment' ($br.byRef -eq 2 -and $br.sameDate -eq 1 -and $br.nearDate -eq 1 -and $br.splits -eq 1 -and $br.matches -eq 5) "ref=$($br.byRef) same=$($br.sameDate) near=$($br.nearDate) split=$($br.splits) matches=$($br.matches)"
    Check 'Bank reco: unmatched entries on both sides (bank charges, receipt not in bank, amount mismatch)' ($br.onlyA -eq 2 -and $br.onlyB -eq 2 -and ((@($br.onlyARows) -join ',') -eq '8,9') -and ((@($br.onlyBRows) -join ',') -eq '8,9') -and $br.entriesA -eq 7) "onlyA=$($br.onlyA) rows=$(@($br.onlyARows) -join ',') onlyB=$($br.onlyB) rows=$(@($br.onlyBRows) -join ',') entriesA=$($br.entriesA)"
    if ($br.ok) {
        $brs = $wb9.Worksheets.Item($br.sheet); $blo = $brs.ListObjects.Item(1)
        $firstStatus = $blo.DataBodyRange.Cells(1, 1).Value2; $lastStatus = $blo.DataBodyRange.Cells($blo.ListRows.Count, 1).Value2
        $tolCell = $brs.UsedRange.Find('*within the matching tolerance')
        $tolValue = if ($null -ne $tolCell) { $tolCell.Offset(0, 1).Value2 } else { $null }
        Check 'Bank reco: sheet with statement (difference fully explained) and all entries, unmatched first' ($blo.ListRows.Count -eq 15 -and $firstStatus -eq 'Only in Bank' -and $lastStatus -eq 'Matched' -and $null -ne $tolValue -and [math]::Abs([double]$tolValue) -lt 0.001) "rows=$($blo.ListRows.Count) first=$firstStatus last=$lastStatus tolerance=$tolValue sheet=$($br.sheet)"
    }
    $b1 = J $api.BankReconcile('Bank', 'Ledger', 'date=Value Date|debit=Debit|credit=Credit|text=Narration', 'date=Date|amount=Amount|ref=Ref No|text=Particulars', 'signs=opposite;window=1;group=1;refs=0;write=0')
    Check 'Bank reco: one-to-one only, 1-day window, no references' ($b1.ok -and $b1.splits -eq 0 -and $b1.byRef -eq 0 -and $b1.matches -eq 3) "matches=$($b1.matches) same=$($b1.sameDate) near=$($b1.nearDate)"
    Check 'Bank reco: source sheets unchanged' ($bs.UsedRange.Rows.Count -eq 9 -and $lg.UsedRange.Rows.Count -eq 9 -and $lg.Range('C3').Value2 -eq '1234')
    $wb9.Close($false)

    # ---- GST reconciliation (purchase register vs GSTR-2B download layout) -----------------------------------
    $wb10 = $excel.Workbooks.Add()
    $pr = $wb10.Worksheets.Item(1); $pr.Name = 'PR'
    $g2 = $wb10.Worksheets.Add(); $g2.Name = 'GSTR-2B'
    $Asha = '27AAPFU0939F1ZV'; $Bala = '29AABCT1332L1ZA'; $Chitra = '33AACCB1234M1ZZ'; $Delta = '07AAACR5055K1Z9'; $Gamma = '24AAGFG8888Q1ZD'
    $pr.Range('A1:H1').Value2 = [object[]]@('Supplier GSTIN', 'Supplier Name', 'Invoice No', 'Invoice Date', 'Taxable Value', 'IGST', 'CGST', 'SGST')
    $pr.Range('C2:C8').NumberFormat = '@'
    $prRows = @(
        @($Asha, 'Asha Traders', 'INV-2045', (OD 1), 10000, 0, 900, 900),
        @($Bala, 'Bala & Co', 'BC/0778/26-27', (OD 3), 5000, 900, 0, 0),
        @($Chitra, 'Chitra Stores', 'C-15', (OD 5), 8000, 0, 720, 720),
        @($Delta, 'Delta Pharma', 'D901', (OD 7), 2000, 360, 0, 0),
        @($Asha, 'Asha Traders', 'INV-2050', (OD 9), 3000, 0, 270, 270),
        @('27aapfu0939f1zv', 'Asha Traders', 'inv 2051', (OD 10), 1000, 0, 90, 90),
        @('27AAPFU0939F1ZX', 'Typo Supplier', 'T1', (OD 13), 500, 90, 0, 0))
    for ($r = 0; $r -lt $prRows.Count; $r++) { for ($c = 0; $c -lt 8; $c++) { $pr.Cells($r + 2, $c + 1).Value2 = $prRows[$r][$c] } }
    $pr.Range('D2:D8').NumberFormat = 'dd-mm-yyyy'
    # GSTR-2B as downloaded: title lines, then "Invoice details" / "Tax Amount" merged over the real headers.
    $g2.Range('A1').Value2 = 'Goods and Services Tax - GSTR 2B'
    $g2.Range('A2:B2').Value2 = [object[]]@("Taxpayer's GSTIN", '27ABCDE1234F1Z5')
    $g2.Range('A4:G4').Value2 = [object[]]@('GSTIN of supplier', 'Trade/Legal name', 'Invoice details', $null, $null, 'Taxable Value (₹)', 'Tax Amount')
    $g2.Range('C4:E4').Merge(); $g2.Range('G4:I4').Merge()
    $g2.Range('C5:I5').Value2 = [object[]]@('Invoice number', 'Invoice Date', 'Invoice Value(₹)', $null, 'Integrated Tax(₹)', 'Central Tax(₹)', 'State/UT Tax(₹)')
    $g2.Range('C6:C11').NumberFormat = '@'
    $g2.Range('D6:D11').NumberFormat = '@'
    $g2Rows = @(
        @($Asha, 'ASHA TRADERS', 'INV-2045', '01-10-2026', 11800, 10000, 0, 900, 900),
        @($Bala, 'BALA AND CO', '778', '03-10-2026', 5900, 5000, 900, 0, 0),
        @($Chitra, 'CHITRA STORES', 'C-15', '05-10-2026', 10030, 8500, 0, 765, 765),
        @($Delta, 'DELTA PHARMA', 'D901', '07-10-2026', 2360, 2000, 0, 180, 180),
        @($Asha, 'ASHA TRADERS', 'INV2051', '10-10-2026', 1180, 1000.5, 0, 90, 90),
        @($Gamma, 'GAMMA LTD', 'G-1', '20-10-2026', 8260, 7000, 1260, 0, 0))
    for ($r = 0; $r -lt $g2Rows.Count; $r++) { for ($c = 0; $c -lt 9; $c++) { $g2.Cells($r + 6, $c + 1).Value2 = $g2Rows[$r][$c] } }
    $gr = J $api.GstReconcile('PR', 'GSTR-2B', 'auto', 'auto', '')
    Check 'GST reco: GSTR-2B download headers read (title lines, two-row header)' ($gr.ok -and (@($gr.headersB) -contains 'Invoice number') -and (@($gr.headersB) -contains 'Integrated Tax(₹)') -and ((@($gr.compared) -join ',') -eq 'IGST,CGST,SGST')) "headers=$(@($gr.headersB) -join ' | ') compared=$(@($gr.compared) -join ',') $($gr.error)"
    Check 'GST reco: matched (exact, invoice no. format, GSTIN case), mismatched, only in books / 2B' ($gr.matched -eq 3 -and $gr.mismatched -eq 2 -and $gr.onlyA -eq 2 -and $gr.onlyB -eq 1) "matched=$($gr.matched) mismatched=$($gr.mismatched) onlyA=$($gr.onlyA) onlyB=$($gr.onlyB) rules=$(@($gr.rules) -join '; ')"
    Check 'GST reco: mismatch reasons (taxable + tax, IGST vs CGST/SGST); invalid GSTIN reported' ((@($gr.reasons) -contains 'C-15:Taxable value+CGST+SGST') -and (@($gr.reasons) -contains 'D901:IGST vs CGST/SGST') -and (@($gr.rules) -contains 'BC/0778/26-27:InvoiceFormat') -and (@($gr.warnings) -join ' ') -like '*27AAPFU0939F1ZX*') "reasons=$(@($gr.reasons) -join '; ') warnings=$(@($gr.warnings) -join ' | ')"
    if ($gr.ok) {
        $gs = $wb10.Worksheets.Item($gr.sheet); $glo = $gs.ListObjects.Item(1)
        $gFirst = $glo.DataBodyRange.Cells(1, 1).Value2; $gLast = $glo.DataBodyRange.Cells($glo.ListRows.Count, 1).Value2
        Check 'GST reco: sheet with summary, supplier-wise table and every invoice (problems first)' ($glo.ListRows.Count -eq 8 -and $gFirst -eq 'Mismatched' -and $gLast -eq 'Matched' -and $null -ne $gs.UsedRange.Find('Supplier-wise*')) "rows=$($glo.ListRows.Count) first=$gFirst last=$gLast sheet=$($gr.sheet)"
    }
    $g3 = J $api.GstReconcile('PR', 'GSTR-2B', 'auto', 'auto', 'lenient=0;amount=0;write=0')
    Check 'GST reco: strict invoice numbers leave the prefixed one unmatched' ($g3.ok -and $g3.matched -eq 2 -and $g3.onlyA -eq 3) "matched=$($g3.matched) onlyA=$($g3.onlyA)"
    Check 'GST reco: source sheets unchanged' ($g2.Range('C4').Value2 -eq 'Invoice details' -and $g2.Range('C7').Value2 -eq '778' -and $pr.UsedRange.Rows.Count -eq 8)
    $wb10.Close($false)

    # ---- Budget vs actual ---------------------------------------------------------------------------------------
    $wb11 = $excel.Workbooks.Add()
    $ex = $wb11.Worksheets.Item(1); $ex.Name = 'Expenses'
    $bg = $wb11.Worksheets.Add(); $bg.Name = 'Budget'
    $ex.Range('A1:D1').Value2 = [object[]]@('Voucher Date', 'Account Head', 'Narration', 'Amount')
    $exRows = @(
        @(([datetime]'2026-04-05').ToOADate(), 'Rent', 'April rent', 50000),
        @(([datetime]'2026-05-05').ToOADate(), 'Rent', 'May rent', 50000),
        @(([datetime]'2026-06-05').ToOADate(), 'Rent', 'June rent', 50000),
        @(([datetime]'2026-04-20').ToOADate(), 'Travel', 'Flights', 30000),
        @(([datetime]'2026-05-18').ToOADate(), 'travel ', 'Hotel', '45,000'),
        @(([datetime]'2026-06-02').ToOADate(), 'Travel', 'Taxi', 12000),
        @(([datetime]'2026-04-09').ToOADate(), 'Electricity', 'Bill', 9500),
        @(([datetime]'2026-05-09').ToOADate(), 'Electricity', 'Bill', 10200),
        @(([datetime]'2026-06-09').ToOADate(), 'Electricity', 'Bill', 10100),
        @(([datetime]'2026-05-30').ToOADate(), 'Repairs', 'AC repair', 8000),
        @(([datetime]'2026-07-05').ToOADate(), 'Rent', 'July rent', 50000))
    $ex.Range('D2:D12').NumberFormat = '#,##0.00'
    $ex.Range('D6').NumberFormat = '@'
    for ($r = 0; $r -lt $exRows.Count; $r++) { for ($c = 0; $c -lt 4; $c++) { $ex.Cells($r + 2, $c + 1).Value2 = $exRows[$r][$c] } }
    $ex.Range('A2:A12').NumberFormat = 'dd-mm-yyyy'
    $bmonths = @('Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar')
    $bg.Cells(1, 1).Value2 = 'Account Head'
    for ($m = 0; $m -lt 12; $m++) { $bg.Cells(1, $m + 2).Value2 = $bmonths[$m] }
    $bg.Cells(1, 14).Value2 = 'Total'
    $heads = @(@('Rent', 50000), @('Travel', 20000), @('Electricity', 10000), @('Training', 5000))
    for ($h = 0; $h -lt 4; $h++) { $bg.Cells($h + 2, 1).Value2 = $heads[$h][0]; for ($m = 0; $m -lt 12; $m++) { $bg.Cells($h + 2, $m + 2).Value2 = $heads[$h][1] }; $bg.Cells($h + 2, 14).Value2 = $heads[$h][1] * 12 }
    $bv = J $api.BudgetVsActual('Expenses', 'Budget', 'from=2026-04;to=2026-06')
    $bl = @{}; foreach ($x in @($bv.lines)) { $p = $x.Split(':'); $bl[$p[0]] = $p }
    Check 'Budget: month columns, Q1 period, totals (July left out, text amount and spelling counted)' ($bv.ok -and $bv.layout -eq 'MonthColumns' -and $bv.period -eq 'Apr-26 to Jun-26' -and [math]::Abs($bv.budget - 255000) -lt 0.01 -and [math]::Abs($bv.actual - 274800) -lt 0.01) "layout=$($bv.layout) period=$($bv.period) budget=$($bv.budget) actual=$($bv.actual) $($bv.error)"
    Check 'Budget: status per account head (over budget, on track, no budget, not spent)' ($bl['Travel'][3] -eq 'Over budget' -and $bl['Rent'][3] -eq 'On track' -and $bl['Electricity'][3] -eq 'On track' -and $bl['Repairs'][3] -eq 'No budget' -and $bl['Training'][3] -eq 'Not spent' -and $bl['Travel'][2] -eq '87000') "lines=$(@($bv.lines) -join '; ')"
    Check 'Budget: month-wise figures' ((@($bv.months) -join ';') -eq 'Apr-26:85000:89500;May-26:85000:113200;Jun-26:85000:72100') "months=$(@($bv.months) -join ';')"
    if ($bv.ok) {
        $bs2 = $wb11.Worksheets.Item($bv.sheet)
        $charts = $bs2.ChartObjects().Count
        $blo = $bs2.ListObjects.Item(1)
        Check 'Budget: sheet with summary, variance table, chart and month-by-head table' ($charts -eq 1 -and $blo.ListRows.Count -eq 13 -and $null -ne $bs2.UsedRange.Find('Account Head-wise*') -and $bs2.Range('A1').Value2 -like 'Budget vs actual: Apr-26 to Jun-26*') "charts=$charts detailRows=$($blo.ListRows.Count) sheet=$($bv.sheet)"
    }
    $b2 = J $api.BudgetVsActual('Expenses', 'Budget', 'write=0;threshold=0')
    Check 'Budget: year to date by default (all months with data), 0% threshold' ($b2.ok -and $b2.period -like 'Apr-26 to Jul-26*' -and (@($b2.lines) | Where-Object { $_ -like 'Electricity:*' }) -like '*Under budget') "period=$($b2.period) lines=$(@($b2.lines) -join '; ')"
    Check 'Budget: source sheets unchanged' ($ex.UsedRange.Rows.Count -eq 12 -and $bg.UsedRange.Rows.Count -eq 5 -and $ex.Range('D6').Value2 -eq '45,000')
    $wb11.Close($false)

    # ---- Forecast ------------------------------------------------------------------------------------------------
    $wbF = $excel.Workbooks.Add()
    $fs = $wbF.Worksheets.Item(1); $fs.Name = 'Sales History'
    $fs.Range('A1:C1').Value2 = [object[]]@('Bill Date', 'Center', 'Amount')
    $row = 2
    for ($i = 0; $i -lt 12; $i++) {
        $d = ([datetime]'2025-01-15').AddMonths($i).ToOADate()
        $fs.Cells($row, 1).Value2 = $d; $fs.Cells($row, 2).Value2 = 'Pune'; $fs.Cells($row, 3).Value2 = 1000 + 100 * $i; $row++
        $fs.Cells($row, 1).Value2 = $d; $fs.Cells($row, 2).Value2 = 'Mumbai'; $fs.Cells($row, 3).Value2 = 2000 + 50 * $i; $row++
    }
    $fs.Range("A2:A$($row - 1)").NumberFormat = 'dd-mm-yyyy'
    $fc = J $api.Forecast('Sales History', 'date=Bill Date;value=Amount;horizon=3;write=0')
    Check 'Forecast: straight line continued (monthly, 3 ahead)' ($fc.period -eq 'Month' -and $fc.history -eq 12 -and @($fc.forecast).Count -eq 3 -and [math]::Abs([double]$fc.forecast[0] - 4800) -lt 5 -and [double]$fc.low[0] -le [double]$fc.forecast[0] -and [double]$fc.high[0] -ge [double]$fc.forecast[0]) "period=$($fc.period) model=$($fc.model) forecast=$(@($fc.forecast) -join ',') $($fc.error)"
    $fg = J $api.Forecast('Sales History', 'date=Bill Date;value=Amount;group=Center;horizon=6')
    $pune = @($fg.series) | Where-Object { $_ -like 'Pune|*' }
    Check 'Forecast: per center with total' ($fg.ok -and @($fg.series).Count -eq 3 -and $null -ne $pune -and [math]::Abs([double]$pune.Split('|')[2] - (2200 + 2300 + 2400 + 2500 + 2600 + 2700)) -lt 30) "series=$(@($fg.series) -join '; ') $($fg.error)"
    if ($fg.ok) {
        $fsh = $wbF.Worksheets.Item($fg.sheet)
        Check 'Forecast: sheet with summary, methods, chart and group table' ($fsh.ChartObjects().Count -ge 1 -and $fsh.ListObjects.Count -ge 1 -and $null -ne $fsh.UsedRange.Find('Methods compared*') -and $fg.sheet -like 'Forecast*') "sheet=$($fg.sheet) charts=$($fsh.ChartObjects().Count) tables=$($fsh.ListObjects.Count)"
    }
    Check 'Forecast: source sheet unchanged' ($fs.UsedRange.Rows.Count -eq 25 -and $fs.Range('C2').Value2 -eq 1000)
    $wbF.Close($false)

    # ---- Filter records (multi-condition) ------------------------------------------------------------------------
    $wb12 = $excel.Workbooks.Add()
    $fb = $wb12.Worksheets.Item(1); $fb.Name = 'Bills'
    $fb.Range('A1:F1').Value2 = [object[]]@('Bill No', 'Center', 'Bill Date', 'Amount', 'Status', 'Remarks')
    $fbRows = @(
        @('B1', 'Pune', ([datetime]'2026-04-02').ToOADate(), 12000, 'Pending', 'urgent'),
        @('B2', 'pune ', ([datetime]'2026-04-20').ToOADate(), 8000, 'Paid', $null),
        @('B3', 'Delhi', ([datetime]'2026-05-05').ToOADate(), '15,500', 'Pending', 'follow up'),
        @('B4', 'Mumbai', '15/06/2026', 25000, 'Partially Paid', $null),
        @('B5', 'Chennai', ([datetime]'2026-07-01').ToOADate(), 9999, 'Pending', 'Urgent call'),
        @('B6', 'Delhi', ([datetime]'2026-06-30').ToOADate(), 10000, 'Disputed', $null))
    $fb.Range('C2:C7').NumberFormat = 'dd-mm-yyyy'; $fb.Range('C5').NumberFormat = '@'; $fb.Range('D4').NumberFormat = '@'
    for ($r = 0; $r -lt $fbRows.Count; $r++) { for ($c = 0; $c -lt 6; $c++) { if ($null -ne $fbRows[$r][$c]) { $fb.Cells($r + 2, $c + 1).Value2 = $fbRows[$r][$c] } } }
    $f1 = J $api.FilterRecords('Bills', 'Status~OneOf~Pending, Partially Paid|Amount~Greater~10000|Bill Date~Between~01-04-2026~30-06-2026', '')
    Check 'Filter: AND of one-of, greater than and date range (text amount and text date read)' ($f1.ok -and $f1.matches -eq 3 -and ((@($f1.rows) -join ',') -eq '2,4,5') -and ((@($f1.perCondition) -join ',') -eq '4,3,5')) "matches=$($f1.matches) rows=$(@($f1.rows) -join ',') per=$(@($f1.perCondition) -join ',') $($f1.error)"
    if ($f1.ok) {
        $fs = $wb12.Worksheets.Item($f1.sheet); $flo = $fs.ListObjects.Item(1)
        Check 'Filter: matching records copied to a new sheet with formats' ($flo.ListRows.Count -eq 3 -and $flo.DataBodyRange.Cells(1, 1).Value2 -eq 'B1' -and $flo.DataBodyRange.Cells(3, 1).Value2 -eq 'B4' -and $fs.Range('A2').Value2 -like 'Where Status is one of*' -and $flo.DataBodyRange.Cells(1, 3).NumberFormat -eq 'dd-mm-yyyy') "rows=$($flo.ListRows.Count) first=$($flo.DataBodyRange.Cells(1, 1).Value2) sheet=$($f1.sheet)"
    }
    $f2 = J $api.FilterRecords('Bills', 'Remarks~Contains~urgent|Center~Equals~DELHI', 'any=1;target=flag;flag=Follow up')
    Check 'Filter: OR, marked Yes / No in a new column' ($f2.ok -and $f2.matches -eq 4 -and $fb.Range('G1').Value2 -eq 'Follow up' -and $fb.Range('G2').Value2 -eq 'Yes' -and $fb.Range('G3').Value2 -eq 'No' -and $fb.Range('G4').Value2 -eq 'Yes') "matches=$($f2.matches) G=$($fb.Range('G1').Value2),$($fb.Range('G2').Value2),$($fb.Range('G3').Value2),$($fb.Range('G4').Value2) $($f2.error)"
    $f3 = J $api.FilterRecords('Bills', 'Status~Equals~Paid', 'target=flag;flag=Follow up')
    Check 'Filter: an existing column is not replaced without confirmation' (-not $f3.ok -and $fb.Range('G2').Value2 -eq 'Yes') "$($f3.error)"
    $f4 = J $api.FilterRecords('Bills', 'Status~Equals~Paid', 'target=flag;flag=Follow up;replace=1')
    Check 'Filter: confirmed replace refreshes the column' ($f4.ok -and $fb.Range('G2').Value2 -eq 'No' -and $fb.Range('G3').Value2 -eq 'Yes' -and $null -eq $fb.Range('H1').Value2) "$($f4.message) $($f4.error)"
    $f5 = J $api.FilterRecords('Bills', 'Remarks~IsBlank|Amount~Between~9000~11000', 'write=0')
    Check 'Filter: blank and between' ($f5.ok -and ((@($f5.rows) -join ',') -eq '7')) "rows=$(@($f5.rows) -join ',')"
    Check 'Filter: source values unchanged' ($fb.Range('A2').Value2 -eq 'B1' -and $fb.Range('D4').Value2 -eq '15,500' -and $fb.Range('C5').Value2 -eq '15/06/2026')
    $wb12.Close($false)

    # ---- Standard format for many sheets and files --------------------------------------------------------------
    $wb13 = $excel.Workbooks.Add()
    $s1 = $wb13.Worksheets.Item(1); $s1.Name = 'Sales'
    $s1.Range('A1').Value2 = 'Monthly sales report'
    $s1.Range('A3:E3').Value2 = [object[]]@('Invoice No', 'Bill Date', 'Center', 'Amount', 'Qty')
    for ($r = 0; $r -lt 20; $r++) { $s1.Cells($r + 4, 1).Value2 = 2045 + $r; $s1.Cells($r + 4, 2).Value2 = ([datetime]'2026-04-01').AddDays($r).ToOADate(); $s1.Cells($r + 4, 3).Value2 = @('Pune', 'Delhi')[$r % 2]; $s1.Cells($r + 4, 4).Value2 = 1000.5 + $r * 250; $s1.Cells($r + 4, 5).Value2 = $r + 1 }
    $s2 = $wb13.Worksheets.Add(); $s2.Name = 'Stock'
    $s2.Range('A1:C1').Value2 = [object[]]@('Item Code', 'Item', 'Qty')
    for ($r = 0; $r -lt 5; $r++) { $s2.Cells($r + 2, 1).Value2 = 100 + $r; $s2.Cells($r + 2, 2).Value2 = "Item $r"; $s2.Cells($r + 2, 3).Value2 = 1200 * ($r + 1) }
    $stockTable = $s2.ListObjects.Add(1, $s2.Range('A1:C6'), $null, 1)
    $tableFill = $s2.Range('A1').Interior.Color
    $fmtDir = Join-Path $env:TEMP 'ExcelAI-format-test'
    if (Test-Path $fmtDir) { Remove-Item $fmtDir -Recurse -Force }
    New-Item -ItemType Directory $fmtDir | Out-Null
    foreach ($n in @('North', 'South')) {
        $fwb = $excel.Workbooks.Add(); $fws = $fwb.Worksheets.Item(1)
        $fws.Range('A1:C1').Value2 = [object[]]@('Region', 'Month', 'Revenue')
        for ($r = 0; $r -lt 4; $r++) { $fws.Cells($r + 2, 1).Value2 = $n; $fws.Cells($r + 2, 2).Value2 = "M$r"; $fws.Cells($r + 2, 3).Value2 = 50000.25 * ($r + 1) }
        $fwb.SaveAs((Join-Path $fmtDir "$n.xlsx"), 51); $fwb.Close($false)
    }
    $s1.Activate()
    $fm = J $api.FormatStandard('Sales|Stock', $fmtDir, 'gridlines=1')
    $fl = @{}; foreach ($x in @($fm.lines)) { $p = $x.Split('|'); $fl["$($p[0])/$($p[1])"] = $p }
    Check 'Format: all sheets and files formatted' ($fm.ok -and @($fm.lines | Where-Object { $_ -like '*|ok|*' }).Count -eq 4) "lines=$(@($fm.lines) -join '; ') $($fm.error)"
    Check 'Format: header found under the title, styled, frozen, filter buttons' ($s1.Range('A3').Font.Bold -and [int]$s1.Range('A3').Interior.Color -eq 0x417C10 -and [int]$s1.Range('A3').Font.Color -eq 0xFFFFFF -and $s1.AutoFilterMode -and $s1.Range('A1').Interior.Color -ne 0x417C10) "bold=$($s1.Range('A3').Font.Bold) fill=$($s1.Range('A3').Interior.Color) filter=$($s1.AutoFilterMode)"
    $s1.Activate()
    $win = $excel.ActiveWindow
    Check 'Format: frozen header row and no gridlines' ($win.FreezePanes -and $win.SplitRow -eq 3 -and -not $win.DisplayGridlines) "freeze=$($win.FreezePanes) split=$($win.SplitRow) grid=$($win.DisplayGridlines)"
    Check 'Format: number formats by column type (invoice no. unchanged)' ($s1.Range('A4').NumberFormat -eq 'General' -and $s1.Range('B4').NumberFormat -eq 'dd-mmm-yyyy' -and $s1.Range('D4').NumberFormat -eq '#,##0.00' -and $s1.Range('E4').NumberFormat -eq '#,##0' -and $s1.Range('A4').Text -eq '2045' -and $s1.Range('D4').Value2 -eq 1000.5) "A=$($s1.Range('A4').NumberFormat) B=$($s1.Range('B4').NumberFormat) D=$($s1.Range('D4').NumberFormat) E=$($s1.Range('E4').NumberFormat) text=$($s1.Range('A4').Text)"
    Check 'Format: borders, font, and an Excel Table keeps its own header style' ($s1.Range('C10').Borders.Item(9).LineStyle -eq 1 -and $s1.Range('C10').Font.Name -eq 'Calibri' -and $s1.Range('C10').Font.Size -eq 10 -and $s2.Range('A1').Interior.Color -eq $tableFill -and $s2.Range('C2').NumberFormat -eq '#,##0' -and $s2.Range('A2').NumberFormat -eq 'General') "border=$($s1.Range('C10').Borders.Item(9).LineStyle) font=$($s1.Range('C10').Font.Name) $($s1.Range('C10').Font.Size) tableFill=$($s2.Range('A1').Interior.Color)/$tableFill qty=$($s2.Range('C2').NumberFormat) code=$($s2.Range('A2').NumberFormat)"
    $copy = Join-Path $fmtDir 'Formatted\North.xlsx'
    $orig = $excel.Workbooks.Open((Join-Path $fmtDir 'North.xlsx'), 0, $true)
    $origBold = $orig.Worksheets.Item(1).Range('A1').Font.Bold; $orig.Close($false)
    $cwb = $excel.Workbooks.Open($copy, 0, $true)
    $cws = $cwb.Worksheets.Item(1)
    $copyOk = $cws.Range('A1').Font.Bold -and $cws.Range('C2').NumberFormat -eq '#,##0.00' -and $cws.Range('C2').Value2 -eq 50000.25
    $cwb.Close($false)
    Check 'Format: folder files formatted as copies, originals unchanged' ((Test-Path $copy) -and (Test-Path (Join-Path $fmtDir 'Formatted\South.xlsx')) -and $copyOk -and -not $origBold) "copy=$(Test-Path $copy) copyOk=$copyOk origBold=$origBold"
    $fm2 = J $api.FormatStandard('', $fmtDir, '')
    Check 'Format: existing copies are not replaced without confirmation' (-not $fm2.ok -and $fm2.error -like 'Exists:*') "$($fm2.error)"
    $wb13.Close($false)
    Remove-Item $fmtDir -Recurse -Force -ErrorAction SilentlyContinue

    # ---- Payroll, email reports (.eml only), PDF import -------------------------------------------------------------
    $wb14 = $excel.Workbooks.Add()
    $sal = $wb14.Worksheets.Item(1); $sal.Name = 'Salary'
    $sal.Range('A1:G1').Value2 = [object[]]@('Emp Code', 'Employee Name', 'Basic', 'HRA', 'Special Allowance', 'LOP Days', 'Advance')
    $salRows = @(@('E01', 'Asha', 20000, 8000, 7000, $null, $null), @('E02', 'Bala', 9000, 3600, 2400, 3, 1000), @('E03', 'Chitra', 7000, 1000, $null, 0, $null))
    for ($r = 0; $r -lt 3; $r++) { for ($c = 0; $c -lt 7; $c++) { if ($null -ne $salRows[$r][$c]) { $sal.Cells($r + 2, $c + 1).Value2 = $salRows[$r][$c] } } }
    $py = J $api.Payroll('Salary', 'month=2026-04;pt=Maharashtra')
    Check 'Payroll: PF (ceiling), ESIC (below 21,000), PT, LOP proration, advance, net pay' ($py.ok -and (@($py.lines) -join ';') -eq 'Asha:35000:1800:0:200:0:33000:36800;Bala:13500:972:102:200:0:11226:14911;Chitra:8000:840:60:175:0:6925:9100') "lines=$(@($py.lines) -join ';') $($py.error)"
    if ($py.ok) {
        $ps = $wb14.Worksheets.Item($py.sheet); $plo = $ps.ListObjects.Item(1)
        $netCell = $ps.UsedRange.Find('Net pay (bank transfer)')
        Check 'Payroll: register table and payments summary on a new sheet' ($plo.ListRows.Count -eq 3 -and $null -ne $netCell -and $netCell.Offset(0, 3).Value2 -eq 51151 -and $null -ne $ps.UsedRange.Find('Provident fund*')) "rows=$($plo.ListRows.Count) net=$($netCell.Offset(0, 3).Value2) sheet=$($py.sheet)"
    }

    $em = $wb14.Worksheets.Add(); $em.Name = 'Sales'
    $em.Range('A1:D1').Value2 = [object[]]@('Center', 'Bill No', 'Amount', 'Manager Email')
    $emRows = @(@('Pune', 'B1', 1000, 'pune@example.com'), @('pune ', 'B2', 500.5, 'pune@example.com'), @('Delhi', 'B3', 2000, 'delhi@example.com'), @('Mumbai', 'B4', 300, 'nobody'))
    for ($r = 0; $r -lt 4; $r++) { for ($c = 0; $c -lt 4; $c++) { $em.Cells($r + 2, $c + 1).Value2 = $emRows[$r][$c] } }
    $mailDir = Join-Path $env:TEMP 'ExcelAI-mail-test'
    if (Test-Path $mailDir) { Remove-Item $mailDir -Recurse -Force }
    $er = J $api.EmailReports('Sales', 'Center', "email=Manager Email;amount=Amount;folder=$mailDir;table=1")
    $puneEml = Join-Path $mailDir 'Pune.eml'
    $emlText = if (Test-Path $puneEml) { Get-Content $puneEml -Raw } else { '' }
    Check 'Email: one .eml draft per value with its rows attached; invalid address skipped' ($er.ok -and ((@($er.files) -join ',') -eq 'Pune.eml,Delhi.eml') -and $emlText -like '*X-Unsent: 1*' -and $emlText -like '*To: pune@example.com*' -and $emlText -like '*Pune.xlsx*' -and (@($er.emails) -join ';') -like '*Mumbai|nobody|*not an email*') "files=$(@($er.files) -join ',') emails=$(@($er.emails) -join ';') $($er.error)"
    Remove-Item $mailDir -Recurse -Force -ErrorAction SilentlyContinue

    $st = $wb14.Worksheets.Add(); $st.Name = 'Statement'
    $st.Range('A1:E1').Value2 = [object[]]@('Date', 'Narration', 'Debit', 'Credit', 'Balance')
    $st.Range('A1:E1').Font.Bold = $true
    $stRows = @(@('2026-04-02', 'NEFT ASHA TRADERS', $null, 15000, 25000), @('2026-04-05', 'CHQ 001234 BALA', 2500, $null, 22500), @('2026-04-07', 'Bank charges', 250, $null, 22250), @('2026-04-10', 'UPI CHITRA STORES', $null, 1000, 23250))
    for ($r = 0; $r -lt 4; $r++) { $st.Cells($r + 2, 1).Value2 = ([datetime]$stRows[$r][0]).ToOADate(); $st.Cells($r + 2, 2).Value2 = $stRows[$r][1]; for ($c = 2; $c -lt 5; $c++) { if ($null -ne $stRows[$r][$c]) { $st.Cells($r + 2, $c + 1).Value2 = $stRows[$r][$c] } } }
    $st.Range('A2:A5').NumberFormat = 'dd-mm-yyyy'; $st.Range('C2:E5').NumberFormat = '#,##0.00'
    $st.Columns.Item(2).ColumnWidth = 30
    $pdfPath = Join-Path $env:TEMP 'ExcelAI-statement-test.pdf'
    if (Test-Path $pdfPath) { Remove-Item $pdfPath -Force }
    $st.ExportAsFixedFormat(0, $pdfPath)
    $pi = J $api.PdfImport($pdfPath, '')
    Check 'PDF import: table of a PDF statement read with dates and amounts (PdfPig loads in Excel)' ($pi.ok -and ((@($pi.headers) -join ',') -eq 'Date,Narration,Debit,Credit,Balance') -and @($pi.rows).Count -eq 4 -and (@($pi.rows)[0] -eq "$(([datetime]'2026-04-02').ToOADate())|NEFT ASHA TRADERS||15000|25000")) "headers=$(@($pi.headers) -join ',') rows=$(@($pi.rows) -join ' ; ') $($pi.error)"
    if ($pi.ok) {
        $ims = $wb14.Worksheets.Item($pi.sheet); $ilo = $ims.ListObjects.Item(1)
        Check 'PDF import: new sheet with real dates and numbers and the page of each row' ($ilo.ListRows.Count -eq 4 -and $ilo.DataBodyRange.Cells(1, 1).Value2 -eq ([datetime]'2026-04-02').ToOADate() -and $ilo.DataBodyRange.Cells(2, 3).Value2 -eq 2500 -and $ilo.DataBodyRange.Cells(1, 6).Value2 -eq 1) "rows=$($ilo.ListRows.Count) sheet=$($pi.sheet)"
    }
    Remove-Item $pdfPath -Force -ErrorAction SilentlyContinue
    $wb14.Close($false)

    # ---- Lookup, compare several sources, stock check, audit trail -----------------------------------
    $wb15 = $excel.Workbooks.Add()
    function Fill($ws, $headers, $rows) {
        $ws.Range($ws.Cells(1, 1), $ws.Cells(1, $headers.Count)).Value2 = [object[]]$headers
        for ($r = 0; $r -lt $rows.Count; $r++) { for ($c = 0; $c -lt $headers.Count; $c++) { if ($null -ne $rows[$r][$c]) { $ws.Cells($r + 2, $c + 1).Value2 = $rows[$r][$c] } } }
    }
    $d = { param($s) ([datetime]$s).ToOADate() }
    $bl = $wb15.Worksheets.Item(1); $bl.Name = 'Bills'
    Fill $bl @('Bill No', 'Bill Date', 'Center', 'Item', 'Qty') @(@('B1', (& $d '2026-01-05'), 'Pune', 'Cement', 10), @('B2', (& $d '2026-02-10'), 'pune ', 'CEMENT', 5), @('B3', (& $d '2026-01-15'), 'Delhi', 'Steel', 2), @('B4', (& $d '2026-01-20'), 'Mumbai', 'Sand', 8))
    $bl.Range('B2:B5').NumberFormat = 'dd-mm-yyyy'
    $rt = $wb15.Worksheets.Add(); $rt.Name = 'Rates'
    Fill $rt @('Center', 'Item', 'Effective From', 'Rate', 'Unit') @(@('Pune', 'Cement', (& $d '2026-01-01'), 380, 'Bag'), @('Pune', 'Cement', (& $d '2026-02-01'), 395, 'Bag'), @('Delhi', 'Steel', (& $d '2026-01-01'), 62000, 'Ton'), @('Delhi', 'Cement', (& $d '2026-01-01'), 400, 'Bag'))
    $rt.Range('C2:C5').NumberFormat = 'dd-mm-yyyy'
    $lk = J $api.Lookup('Bills', 'Rates', 'Center=Center|Item=Item', 'Rate|Unit', 'asof=Bill Date=Effective From;notfound=Not found')
    Check 'Lookup: two conditions plus the rate in force on the bill date (case and spaces ignored)' ($lk.ok -and $lk.matched -eq 3 -and ((@($lk.rows) -join ';') -eq '380|Bag;395|Bag;62000|Ton;Not found|Not found')) "rows=$(@($lk.rows) -join ';') $($lk.error) $($lk.message)"
    Check 'Lookup: values written as new columns next to the data' ($bl.Range('F1').Value2 -eq 'Rate' -and $bl.Range('G1').Value2 -eq 'Unit' -and $bl.Range('F3').Value2 -eq 395 -and $bl.Range('F5').Value2 -eq 'Not found' -and -not $bl.Range('F2').HasFormula) "F1=$($bl.Range('F1').Value2) F3=$($bl.Range('F3').Value2) F5=$($bl.Range('F5').Value2)"
    $lk2 = J $api.Lookup('Bills', 'Rates', 'Center=Center|Item=Item', 'Rate', 'formulas=1;replace=1;notfound=-')
    $f2 = [string]$bl.Range('F2').Formula
    Check 'Lookup: live XLOOKUP formulas replace the column after confirmation' ($lk2.ok -and $bl.Range('F2').HasFormula -and $f2 -like '*XLOOKUP*' -and $bl.Range('F2').Value2 -eq 380 -and $bl.Range('F4').Value2 -eq 62000 -and $bl.Range('F5').Value2 -eq '-' -and $bl.Range('H1').Value2 -ne 'Rate') "F2=$f2 v=$($bl.Range('F2').Value2) F5=$($bl.Range('F5').Value2) H1=$($bl.Range('H1').Value2) $($lk2.error)"
    $rt.Range('D2').Value2 = 385
    $excel.Calculate()
    Check 'Lookup: formula results follow a change in the rate sheet' ($bl.Range('F2').Value2 -eq 385) "F2=$($bl.Range('F2').Value2)"

    $m1 = $wb15.Worksheets.Add(); $m1.Name = 'Books'
    Fill $m1 @('Invoice No', 'Amount') @(@('INV1', 100), @('INV2', 200), @('INV3', 300), @('INV4', 400))
    $m2 = $wb15.Worksheets.Add(); $m2.Name = 'Portal'
    Fill $m2 @('Inv No', 'Taxable') @(@('INV1', 100), @('INV2', 250), @('INV3', 300), @('INV5', 50))
    $csvPath = Join-Path $env:TEMP 'ExcelAI-bank-test.csv'
    "Reference,Credit`r`nINV1,100`r`nINV2,200`r`nINV4,400`r`nINV5,50`r`n" | Set-Content -Path $csvPath -Encoding UTF8
    $cm = J $api.CompareMany("Books>Invoice No>Amount|Portal>Inv No>Taxable|$csvPath>Reference>Credit", 'tolerance=0.01')
    $cml = (@($cm.lines) | ForEach-Object { ($_ -split '\|')[0..1] -join '=' } | Sort-Object) -join ';'
    Check 'Compare 3 sources (2 sheets and a CSV file): missing where and values differ' ($cm.ok -and $cml -eq 'INV1=In all, values agree;INV2=In all, values differ;INV3=Missing in ExcelAI-bank-test;INV4=Missing in Portal;INV5=Missing in Books') "lines=$cml $($cm.error)"
    if ($cm.ok) {
        $cs = $wb15.Worksheets.Item($cm.sheet)
        Check 'Compare: result sheet with a table of every key' ($cs.ListObjects.Count -eq 1 -and $cs.ListObjects.Item(1).ListRows.Count -eq 5) "sheet=$($cm.sheet)"
    }
    $rc = J $api.Reconcile('Books', $csvPath, 'Invoice No=Reference', 'Amount=Credit', '', 0.01, '')
    Check 'Reconcile with a separate file (CSV) instead of a second sheet' ($rc.ok -and $rc.matched -eq 3 -and $rc.onlyInA -eq 1 -and $rc.onlyInB -eq 1) "matched=$($rc.matched) onlyA=$($rc.onlyInA) onlyB=$($rc.onlyInB) $($rc.message)"
    Remove-Item $csvPath -Force -ErrorAction SilentlyContinue

    $sb = $wb15.Worksheets.Add(); $sb.Name = 'Stock Ledger'
    Fill $sb @('Item Code', 'Item Name', 'Opening', 'Inward', 'Outward', 'Rate') @(@('C01', 'Cement bag', 100, 50, 40, 380), @('C01', 'Cement bag', $null, 10, $null, 380), @('S01', 'Steel rod', 20, 0, 5, 900), @('P01', 'Pipe', 30, 10, 10, 250), @('W01', 'Wire', 5, 0, 0, 1200))
    $pc = $wb15.Worksheets.Add(); $pc.Name = 'Physical'
    Fill $pc @('Code', 'Counted') @(@('C01', 110), @('C01', 8), @('S01', 15), @('P01', 32), @('X99', 4))
    $sk = J $api.StockCheck('Stock Ledger', 'Physical', 'item=Item Code;desc=Item Name;opening=Opening;inward=Inward;outward=Outward;rate=Rate;citem=Code;cqty=Counted')
    $skl = (@($sk.lines) | ForEach-Object { $x = $_ -split '\|'; "$($x[0])=$($x[1]):$($x[4]):$($x[5])" }) -join ';'
    Check 'Stock check: ledger summed per item vs physical count with valued differences' ($sk.ok -and $skl -like '*C01=Shortage:-2:-760*' -and $skl -like '*S01=Matched:0:0*' -and $skl -like '*P01=Excess:2:500*' -and $skl -like '*W01=Not counted:-5:-6000*' -and $skl -like '*X99=Not in books:4:*') "lines=$skl $($sk.error)"
    if ($sk.ok) {
        $ss = $wb15.Worksheets.Item($sk.sheet)
        Check 'Stock check: result sheet with a table' ($ss.ListObjects.Count -eq 1 -and $ss.ListObjects.Item(1).ListRows.Count -eq 5) "sheet=$($sk.sheet)"
    }

    $au = J $api.Audit('on')
    Check 'Audit trail: switched on for the workbook' ($au.ok -and $au.tracking) "$($au.message) $($au.error)"
    $bl.Activate()
    $bl.Range('E2').Select() | Out-Null
    $bl.Range('E2').Value2 = 12
    $bl.Range('E3').Select() | Out-Null
    $bl.Range('E3').Formula = '=E2*2'
    $au2 = J $api.Audit('status')
    $ae = @($au2.entries) -join ';'
    Check 'Audit trail: edits recorded with user, cell, old and new value (and formulas)' ($au2.tracking -and $ae -like "*|Bills|E2|10|12|*" -and $ae -like "*|Bills|E3|5|=E2*2|*" -and $ae -like "*$($env:USERNAME)*") "entries=$ae pending=$($au2.pending)"
    $auditBook = Join-Path $env:TEMP 'ExcelAI-audit-test.xlsx'
    if (Test-Path $auditBook) { Remove-Item $auditBook -Force }
    $wb15.SaveAs($auditBook, 51)
    $au3 = J $api.Audit('status')
    $logWs = $null; foreach ($w in $wb15.Worksheets) { if ($w.Name -eq 'ExcelAI Audit Log') { $logWs = $w } }
    Check 'Audit trail: log written to a very hidden sheet when the workbook is saved' ($null -ne $logWs -and $logWs.Visible -eq 2 -and $au3.pending -eq 0 -and $au3.total -ge 2) "total=$($au3.total) pending=$($au3.pending) visible=$($logWs.Visible)"
    $au4 = J $api.Audit('report')
    if ($au4.ok) { $ar = $wb15.Worksheets.Item($au4.sheet) }
    Check 'Audit trail: report sheet lists the changes' ($au4.ok -and $ar.ListObjects.Count -eq 1 -and $ar.ListObjects.Item(1).ListRows.Count -ge 2) "$($au4.message) $($au4.error)"
    $au5 = J $api.Audit('off')
    $bl.Range('E4').Value2 = 99
    $au6 = J $api.Audit('status')
    Check 'Audit trail: switched off, later edits are not recorded' (-not $au6.tracking -and -not ((@($au6.entries) -join ';') -like '*|E4|*')) "tracking=$($au6.tracking)"
    $wb15.Close($false)
    Remove-Item $auditBook -Force -ErrorAction SilentlyContinue

    # ---- Large dataset -----------------------------------------------------------------------------
    $wb2 = $excel.Workbooks.Add()
    $ws2 = $wb2.Worksheets.Item(1)
    $ws2.Name = 'Big'
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $chunk = 50000
    $big = New-TestData $LargeRows 11
    Write-Data $ws2 $big
    $sw.Stop()
    $ws2.Range('A2').Select() | Out-Null
    $sw2 = [Diagnostics.Stopwatch]::StartNew()
    $l = J $api.AnalyzeSelection()
    $sw2.Stop()
    Check "Large dataset: $LargeRows rows analyzed" ($l.ok -and $l.rows -eq $LargeRows) ("read+profile+recommend {0:N0} ms (profiling {1:N0} ms); workbook fill {2:N0} ms" -f $sw2.ElapsedMilliseconds, $l.elapsedMs, $sw.ElapsedMilliseconds)
    $wb2.Close($false)
}
catch {
    Check 'Unexpected failure' $false $_.Exception.Message
}
finally {
    try { $excel.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

$results | Format-Table -AutoSize -Wrap | Out-String -Width 220
$failed = @($results | Where-Object Result -eq 'FAIL').Count
"{0} passed, {1} failed" -f ($results.Count - $failed), $failed
if ($failed -gt 0) { exit 1 }
