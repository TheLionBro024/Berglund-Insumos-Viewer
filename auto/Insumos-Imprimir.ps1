# Builds the "Insumos" Excel report from a folder of CSVs and prints it.
# Sums Peso / Racao_decarregad per pileta (Acude), same as the web page.
#
#   .\Insumos-Imprimir.ps1 -Folder D:\DADOS\261216            # save + print
#   .\Insumos-Imprimir.ps1 -Folder D:\DADOS\261216 -NoPrint   # save only
#
# Outputs the full path of the saved .xlsx.

param(
    [Parameter(Mandatory)] [string] $Folder,
    [string] $OutDir = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Insumos Berglund'),
    [switch] $NoPrint
)

$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture

function Get-Num($s) {
    $v = 0.0
    if ([double]::TryParse("$s".Trim(), [Globalization.NumberStyles]::Float, $inv, [ref]$v)) { $v } else { 0.0 }
}

function Get-Date2($d, $t) {
    $p = "$d".Trim().Split('-')
    if ($p.Count -ne 3) { return $null }
    $h = "$t".Trim().Split(':') + @('0', '0', '0')
    try { [datetime]::new(2000 + [int]$p[2], [int]$p[1], [int]$p[0], [int]$h[0], [int]$h[1], [int]$h[2]) }
    catch { $null }
}

# ---------- Read CSVs ----------
$group = @{}
$min = $null; $max = $null; $count = 0

foreach ($file in Get-ChildItem -LiteralPath $Folder -Filter *.csv -File | Sort-Object Name) {
    if ($file.Length -eq 0) { continue }
    $lines = @(Get-Content -LiteralPath $file.FullName | Where-Object { $_.Trim() })
    if ($lines.Count -lt 2) { continue }

    $head = $lines[0].TrimStart([char]0xFEFF).Split(',') | ForEach-Object { $_.Trim().ToLower() }
    $iDate = [array]::FindIndex([string[]]$head, [Predicate[string]] { param($h) $h -like '*date*' -or $h -like '*fecha*' })
    $iTime = [array]::FindIndex([string[]]$head, [Predicate[string]] { param($h) $h -like '*time*' -or $h -like '*hora*' })
    $iPil  = [array]::FindIndex([string[]]$head, [Predicate[string]] { param($h) $h -like '*acude*' })
    $iPeso = [array]::IndexOf([string[]]$head, 'peso')
    $iDesc = [array]::IndexOf([string[]]$head, 'racao_decarregad')
    if ($iDate -lt 0 -or $iPil -lt 0) { continue }

    for ($i = 1; $i -lt $lines.Count; $i++) {
        $r = $lines[$i].Split(',')
        $dt = Get-Date2 $r[$iDate] $(if ($iTime -ge 0) { $r[$iTime] })
        if (-not $dt) { continue }
        $pil = $r[$iPil].Trim()
        if (-not $group.ContainsKey($pil)) { $group[$pil] = @{ peso = 0.0; desc = 0.0 } }
        if ($iPeso -ge 0) { $group[$pil].peso += Get-Num $r[$iPeso] }
        if ($iDesc -ge 0) { $group[$pil].desc += Get-Num $r[$iDesc] }
        if (-not $min -or $dt -lt $min) { $min = $dt }
        if (-not $max -or $dt -gt $max) { $max = $dt }
        $count++
    }
}

if ($count -eq 0) { throw "No se encontraron registros en $Folder" }

$piletas = $group.Keys | Sort-Object { $n = 0; if ([int]::TryParse($_, [ref]$n)) { $n } else { [int]::MaxValue } }, { $_ }

# ---------- Build Excel ----------
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$outFile = Join-Path $OutDir ("Insumos_{0:yyyy-MM-dd}_{1:yyyy-MM-dd}.xlsx" -f $min, $max)

# Excel colors are BGR integers
$BLACK = 0x111111; $WHITE = 0xFFFFFF; $GRAY = 0x767A7A; $STRIPE = 0xF4F6F6; $LINE = 0xDEE2E2
$CENTER = -4108; $LEFT = -4131; $RIGHT = -4152; $VCENTER = -4108
$xlEdgeTop = 8; $xlEdgeBottom = 9

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = 'Insumos'
    $ws.Cells.Font.Name = 'Calibri'
    $ws.Cells.Font.Size = 10
    $ws.Columns.Item(1).ColumnWidth = 14
    $ws.Columns.Item(2).ColumnWidth = 22
    $ws.Columns.Item(3).ColumnWidth = 22

    # Title
    $r = $ws.Range('A1:C1'); $r.Merge()
    $r.Value2 = 'Berglund S.A.'
    $r.Font.Size = 16; $r.Font.Bold = $true; $r.Font.Color = $BLACK
    $r.HorizontalAlignment = $CENTER; $r.VerticalAlignment = $VCENTER
    $ws.Rows.Item(1).RowHeight = 26

    # Date line
    $r = $ws.Range('A2:C2'); $r.Merge()
    $r.Value2 = 'Insumos balanceados del {0:dd/MM/yyyy} al {1:dd/MM/yyyy}' -f $min, $max
    $r.Font.Color = $GRAY
    $r.HorizontalAlignment = $CENTER; $r.VerticalAlignment = $VCENTER
    $ws.Rows.Item(2).RowHeight = 18
    $ws.Rows.Item(3).RowHeight = 8

    # Header
    $ws.Cells.Item(4, 1).Value2 = 'Pileta'
    $ws.Cells.Item(4, 2).Value2 = 'Peso esperado (kg)'
    $ws.Cells.Item(4, 3).Value2 = 'Peso descargado (kg)'
    $r = $ws.Range('A4:C4')
    $r.Font.Bold = $true; $r.Font.Color = $WHITE; $r.Interior.Color = $BLACK
    $r.VerticalAlignment = $VCENTER
    $ws.Rows.Item(4).RowHeight = 22

    # Data
    $row = 5
    $i = 0
    foreach ($p in $piletas) {
        $n = 0
        $ws.Cells.Item($row, 1).Value2 = $(if ([int]::TryParse($p, [ref]$n)) { $n } else { $p })
        $ws.Cells.Item($row, 2).Value2 = [double]$group[$p].peso
        $ws.Cells.Item($row, 3).Value2 = [double]$group[$p].desc
        $r = $ws.Range("A${row}:C${row}")
        $b = $r.Borders.Item($xlEdgeBottom); $b.LineStyle = 1; $b.Weight = 2; $b.Color = $LINE
        if ($i % 2 -eq 1) { $r.Interior.Color = $STRIPE }
        $ws.Rows.Item($row).RowHeight = 18
        $row++; $i++
    }
    $last = $row - 1

    # Totals
    $ws.Cells.Item($row, 1).Value2 = 'Total'
    $ws.Cells.Item($row, 2).Formula = "=SUM(B5:B$last)"
    $ws.Cells.Item($row, 3).Formula = "=SUM(C5:C$last)"
    $r = $ws.Range("A${row}:C${row}")
    $r.Font.Bold = $true
    $b = $r.Borders.Item($xlEdgeTop); $b.LineStyle = 1; $b.Weight = 2; $b.Color = $BLACK
    $b = $r.Borders.Item($xlEdgeBottom); $b.LineStyle = -4119; $b.Color = $BLACK
    $ws.Rows.Item($row).RowHeight = 22

    # Alignment + number formats for the table
    $r = $ws.Range("A4:A$row"); $r.HorizontalAlignment = $LEFT;  $r.IndentLevel = 1
    $r = $ws.Range("B4:C$row"); $r.HorizontalAlignment = $RIGHT; $r.IndentLevel = 1
    $ws.Range("A5:C$row").VerticalAlignment = $VCENTER
    $ws.Range("B5:B$row").NumberFormat = '#,##0'
    $ws.Range("C5:C$row").NumberFormat = '#,##0.00'

    # View + print layout
    try {
        $xl.ActiveWindow.DisplayGridlines = $false
        $xl.ActiveWindow.SplitRow = 4
        $xl.ActiveWindow.FreezePanes = $true
    } catch { }
    try {
        $ps = $ws.PageSetup
        $ps.PaperSize = 9            # A4
        $ps.Orientation = 1          # portrait
        $ps.Zoom = $false
        $ps.FitToPagesWide = 1
        $ps.FitToPagesTall = $false
        $ps.CenterHorizontally = $true
        $ps.PrintTitleRows = '$4:$4'
    } catch { }

    if (Test-Path -LiteralPath $outFile) { Remove-Item -LiteralPath $outFile -Force }
    $wb.SaveAs($outFile, 51)         # .xlsx

    if (-not $NoPrint) { $ws.PrintOut() | Out-Null }

    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

$outFile
