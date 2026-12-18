# Hoàn thiện Bao_Cao_Funnel_RFM.xlsx bằng Excel COM, theo executive_design_standard.md:
#   - Font Segoe UI cho toàn workbook, căn lưới và định dạng biểu đồ trên Dashboard
#   - Chèn PivotTable + PivotChart + Slicer (sheet Pivot_Analysis)
# Chạy sau build_dashboard.py. Đóng file Excel trước khi chạy.
#   powershell -ExecutionPolicy Bypass -File .\add_pivot.ps1 [-Path <file.xlsx>]
param([string]$Path = (Join-Path $PSScriptRoot 'Bao_Cao_Funnel_RFM.xlsx'))

$ErrorActionPreference = 'Stop'
$Path = (Resolve-Path $Path).Path

function C([string]$hex) {   # 'RRGGBB' -> màu BGR của Excel
    $r = [Convert]::ToInt32($hex.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($hex.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($hex.Substring(4, 2), 16)
    return $r + 256 * $g + 65536 * $b
}
$INK = C '0F172A'; $SLATE7 = C '334155'; $SLATE6 = C '475569'; $SLATE5 = C '64748B'
$SLATE3 = C 'CBD5E1'; $LINE = C 'E2E8F0'; $ROWLINE = C 'F1F5F9'; $WHITE = C 'FFFFFF'

function Format-Chart($ch, [string]$title) {
    $ch.ChartArea.RoundedCorners = $false
    $ch.ChartArea.Format.Fill.Visible = $true
    $ch.ChartArea.Format.Fill.Solid()
    $ch.ChartArea.Format.Fill.ForeColor.RGB = $WHITE
    $ch.ChartArea.Format.Line.Visible = $true
    $ch.ChartArea.Format.Line.ForeColor.RGB = $LINE
    $ch.ChartArea.Format.Line.Weight = 0.75
    $ch.ChartArea.Format.Shadow.Visible = $false
    $ch.PlotArea.Format.Fill.Visible = $false
    $ch.ChartArea.Font.Name = 'Segoe UI'
    $ch.ChartArea.Font.Size = 9
    $ch.ChartArea.Font.Color = $SLATE6
    if ($title) { $ch.HasTitle = $true; $ch.ChartTitle.Text = $title }
    if ($ch.HasTitle) {
        $f = $ch.ChartTitle.Format.TextFrame2.TextRange.Font
        $f.Name = 'Segoe UI Semibold'; $f.Size = 11; $f.Bold = 0
        $f.Fill.ForeColor.RGB = $INK
        $ch.ChartTitle.Left = 10
    }
    if ($ch.HasLegend) { $ch.Legend.Font.Color = $SLATE6; $ch.Legend.Font.Size = 9 }
    foreach ($axType in 1, 2) {
        try {
            $ax = $ch.Axes($axType)
            $ax.Format.Line.ForeColor.RGB = $LINE
            $ax.TickLabels.Font.Color = $SLATE6
            $ax.MajorTickMark = -4142   # xlNone
            if ($ax.HasMajorGridlines) { $ax.MajorGridlines.Format.Line.ForeColor.RGB = $ROWLINE }
        } catch {}
    }
    for ($i = 1; $i -le $ch.SeriesCollection().Count; $i++) {
        $s = $ch.SeriesCollection($i)
        if ($s.HasDataLabels) { $s.DataLabels().Font.Color = $SLATE7; $s.DataLabels().Font.Size = 9 }
    }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path)
    foreach ($s in @($wb.Worksheets)) {
        if ($s.Name -eq 'Pivot_Analysis') { throw 'File đã có sheet Pivot_Analysis. Chạy lại phase1_funnel_rfm.py và build_dashboard.py trước.' }
    }

    # --- Font mặc định: Segoe UI 10 --------------------------------------------
    $normal = $wb.Styles.Item('Normal')
    $normal.Font.Name = 'Segoe UI'
    $normal.Font.Size = 10

    # --- Dashboard: căn lưới biểu đồ theo thẻ KPI, định dạng tối giản -------------
    $d = $wb.Worksheets.Item('Dashboard')
    $left = $d.Range('B1').Left
    $right = $d.Range('O1').Left + $d.Range('O1').Width
    $gap = $d.Range('D1').Width
    $w3 = ($right - $left - 2 * $gap) / 3
    $top1 = $d.Range('B11').Top; $h1 = $d.Range('B27').Top - $top1 - 4
    $top2 = $d.Range('B30').Top; $h2 = $d.Range('B49').Top - $top2 - 4
    $slots = @(
        @($left, $top1, $w3, $h1),
        @(($left + $w3 + $gap), $top1, $w3, $h1),
        @(($left + 2 * ($w3 + $gap)), $top1, $w3, $h1),
        @($left, $top2, (2 * $w3 + $gap), $h2),
        @(($left + 2 * ($w3 + $gap)), $top2, $w3, $h2)
    )
    $i = 0
    foreach ($co in @($d.ChartObjects())) {
        if ($i -lt $slots.Count) {
            $co.Left = $slots[$i][0]; $co.Top = $slots[$i][1]
            $co.Width = $slots[$i][2]; $co.Height = $slots[$i][3]
        }
        Format-Chart $co.Chart $null
        if ($co.Chart.ChartType -eq -4120) {   # xlDoughnut: nhãn trên phần nhấn màu trắng
            for ($k = 1; $k -le $co.Chart.SeriesCollection().Count; $k++) { $co.Chart.SeriesCollection($k).Points(1).DataLabel.Font.Color = $WHITE }
        }
        $i++
    }

    # --- Pivot_Analysis ----------------------------------------------------------
    $ws = $wb.Worksheets.Add([Type]::Missing, $d)
    $ws.Name = 'Pivot_Analysis'
    $ws.Tab.Color = $SLATE3
    $xl.ActiveWindow.DisplayGridlines = $false
    $band = $ws.Range('A1:T2')
    $band.Interior.Color = $INK
    $ws.Rows(1).RowHeight = 30; $ws.Rows(2).RowHeight = 18
    $ws.Range('B1').Value2 = 'Pivot Analysis · lọc theo Danh mục và Nhóm RFM'
    $ws.Range('B1').Font.Name = 'Segoe UI Semibold'; $ws.Range('B1').Font.Size = 14; $ws.Range('B1').Font.Color = $WHITE
    $ws.Range('B1').VerticalAlignment = -4107   # xlBottom
    $ws.Range('B2').Value2 = 'Hai slicer điều khiển cả 4 PivotTable. Nguồn: bảng tblPivotData (sheet Data_For_Pivot); Data > Refresh All khi dữ liệu thay đổi.'
    $ws.Range('B2').Font.Size = 10; $ws.Range('B2').Font.Color = $SLATE3
    $ws.Columns('A').ColumnWidth = 2
    $ws.Columns('B:D').ColumnWidth = 8.5

    # Kiểu PivotTable tối giản: header chữ Semibold slate, kẻ ngang mảnh
    $ts = $wb.TableStyles.Add('Executive Slate Pivot')
    $ts.ShowAsAvailablePivotTableStyle = $true
    $ts.ShowAsAvailableTableStyle = $false
    $whole = $ts.TableStyleElements.Item(0)     # xlWholeTable
    $whole.Borders.Item(12).Color = $ROWLINE    # xlInsideHorizontal
    $whole.Borders.Item(9).Color = $LINE        # xlEdgeBottom
    $hdr = $ts.TableStyleElements.Item(1)       # xlHeaderRow
    $hdr.Font.Color = $SLATE6
    $hdr.Font.Bold = $true
    $hdr.Borders.Item(9).Color = $SLATE3

    $pc = $wb.PivotCaches().Create(1, 'tblPivotData', 6)   # xlDatabase, version 2016

    function Add-Sum($pt, $field, $caption, $fmt) {
        $df = $pt.AddDataField($pt.PivotFields($field), $caption, -4157)   # xlSum
        $df.NumberFormat = $fmt
    }
    function Set-Style($pt) {
        $pt.TableStyle2 = 'Executive Slate Pivot'
        $pt.RowAxisLayout(1)   # xlTabularRow
        $pt.ShowTableStyleRowStripes = $false
        $pt.HasAutoFormat = $false
    }

    $pt1 = $pc.CreatePivotTable($ws.Range('F5'), 'ptFunnelCategory')
    $pt1.PivotFields('main_category').Orientation = 1
    $pt1.PivotFields('main_category').Caption = 'Danh mục'
    Add-Sum $pt1 'views' 'Views ' '#,##0'
    Add-Sum $pt1 'carts' 'Carts ' '#,##0'
    Add-Sum $pt1 'purchases' 'Purchases ' '#,##0'
    Add-Sum $pt1 'revenue' 'Revenue ' '#,##0'
    [void]$pt1.CalculatedFields().Add('ViewToCart', '=IF(views>0,carts/views,0)')
    [void]$pt1.CalculatedFields().Add('Conversion', '=IF(views>0,purchases/views,0)')
    Add-Sum $pt1 'ViewToCart' 'View → Cart %' '0.0%'
    Add-Sum $pt1 'Conversion' 'Overall Conv. %' '0.00%'
    $pt1.PivotFields('Danh mục').AutoSort(2, 'Views ')
    Set-Style $pt1

    $pt2 = $pc.CreatePivotTable($ws.Range('F24'), 'ptRFM')
    $pt2.PivotFields('rfm_segment').Orientation = 1
    $pt2.PivotFields('rfm_segment').Caption = 'Nhóm RFM'
    Add-Sum $pt2 'revenue' 'Revenue  ' '#,##0'
    $df = $pt2.AddDataField($pt2.PivotFields('revenue'), '% Doanh thu', -4157)
    $df.Calculation = 8   # xlPercentOfTotal
    $df.NumberFormat = '0.0%'
    Add-Sum $pt2 'purchases' 'Purchases  ' '#,##0'
    $pt2.PivotFields('Nhóm RFM').AutoSort(2, 'Revenue  ')
    Set-Style $pt2

    $pt3 = $pc.CreatePivotTable($ws.Range('F40'), 'ptConversionChart')
    $pt3.PivotFields('main_category').Orientation = 1
    $pt3.PivotFields('main_category').Caption = 'Danh mục '
    Add-Sum $pt3 'Conversion' 'Overall Conv. % ' '0.00%'
    $pt3.PivotFields('Danh mục ').AutoSort(2, 'Overall Conv. % ')
    Set-Style $pt3

    $pt4 = $pc.CreatePivotTable($ws.Range('F58'), 'ptRFMChart')
    $pt4.PivotFields('rfm_segment').Orientation = 1
    $pt4.PivotFields('rfm_segment').Caption = 'Nhóm RFM '
    Add-Sum $pt4 'revenue' 'Revenue   ' '#,##0'
    $pt4.PivotFields('Nhóm RFM ').AutoSort(2, 'Revenue   ')
    Set-Style $pt4

    $ws.Columns('F').ColumnWidth = 20
    foreach ($pt in @($pt1, $pt2, $pt3, $pt4)) {
        $tr = $pt.TableRange1
        $gt = $tr.Rows($tr.Rows.Count)
        $gt.Font.Bold = $true
        $gt.Font.Color = $INK
        $gt.Borders.Item(8).Color = $SLATE3
    }
    [void]$ws.Columns('G:M').AutoFit()

    # PivotCharts: một màu slate, không legend, nút field ẩn
    $cl = $ws.Range('O5').Left
    $ch1 = $ws.Shapes.AddChart2(216, 57, $cl, $ws.Range('O5').Top, 460, 300).Chart   # xlBarClustered
    $ch1.SetSourceData($pt3.TableRange1)
    $ch1.HasLegend = $false
    $ch1.FullSeriesCollection(1).Format.Fill.ForeColor.RGB = $SLATE5
    $ch1.Axes(1).ReversePlotOrder = $true
    $ch1.ShowAllFieldButtons = $false
    Format-Chart $ch1 'Overall Conversion theo danh mục'

    $ch2 = $ws.Shapes.AddChart2(201, 51, $cl, $ws.Range('O28').Top, 460, 300).Chart   # xlColumnClustered
    $ch2.SetSourceData($pt4.TableRange1)
    $ch2.HasLegend = $false
    $ch2.FullSeriesCollection(1).Format.Fill.ForeColor.RGB = $SLATE5
    $ch2.ShowAllFieldButtons = $false
    Format-Chart $ch2 'Doanh thu theo nhóm RFM'

    # Slicers
    $sc1 = $wb.SlicerCaches.Add2($pt1, 'main_category')
    $sl1 = $sc1.Slicers.Add($ws, [Type]::Missing, 'slMainCategory', 'Danh mục', $ws.Range('B5').Top, $ws.Range('B5').Left, 150, 330)
    $sc2 = $wb.SlicerCaches.Add2($pt1, 'rfm_segment')
    $sl2 = $sc2.Slicers.Add($ws, [Type]::Missing, 'slRFMSegment', 'Nhóm RFM', $ws.Range('B28').Top, $ws.Range('B28').Left, 150, 280)
    foreach ($sl in @($sl1, $sl2)) { $sl.Style = 'SlicerStyleOther1' }
    foreach ($sc in @($sc1, $sc2)) {
        $sc.PivotTables.AddPivotTable($pt2)
        $sc.PivotTables.AddPivotTable($pt3)
        $sc.PivotTables.AddPivotTable($pt4)
    }

    $d.Activate()
    $d.Range('A1').Select()
    $wb.Save()
    $wb.Close($true)
    Write-Output 'OK: đã hoàn thiện Dashboard và thêm Pivot_Analysis (4 PivotTable, 2 PivotChart, 2 Slicer).'
}
finally {
    $xl.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
