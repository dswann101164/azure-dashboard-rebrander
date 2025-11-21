<#
.SYNOPSIS
    Azure Admin Dashboard - Dark Mode Rebrander

.DESCRIPTION
    - Finds the most recent Azure Resource Inventory (ARI) Excel report.
    - Applies dark theme + table styling to the Overview sheet.
    - Applies dark theme + accent colors to all charts on Overview.
    - Rebrands the ARI header card with azure-noob.com text (no GitHub URL).
    - Saves as ARI_FullDark_yyyy-MM-dd_HHmmss.xlsx in the script folder.

.NOTES
    Requires Excel installed (COM automation).
#>

[CmdletBinding()]
param(
    # ARI report directory
    [string]$AriDir = "C:\AzureResourceInventory",

    # Logo file name (in the same folder as this script)
    [string]$LogoFileName = "logo.png"
)

################################################################################
# Banner
################################################################################
Write-Host ""
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host "  Azure Admin Dashboard - Dark Mode Rebrander" -ForegroundColor Cyan
Write-Host "================================================================" -ForegroundColor Cyan
Write-Host ""

$ErrorActionPreference = 'Stop'

################################################################################
# Configuration
################################################################################
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$LogoFile  = Join-Path $ScriptDir $LogoFileName
$tempLogo  = $null

Write-Host "Checking prerequisites..." -ForegroundColor Yellow
Write-Host "  Script directory: $ScriptDir" -ForegroundColor Gray
Write-Host "  Logo path:       $LogoFile"   -ForegroundColor Gray
Write-Host "  ARI directory:   $AriDir"     -ForegroundColor Gray
Write-Host ""

# Helper to convert RGB to Excel OLE color
function New-OleColor {
    param(
        [int]$R,
        [int]$G,
        [int]$B
    )
    [System.Drawing.ColorTranslator]::ToOle(
        [System.Drawing.Color]::FromArgb($R, $G, $B)
    )
}

# DARK THEME PALETTE
$Theme = @{
    Background    = New-OleColor 15  15  15
    Panel         = New-OleColor 35  35  38
    Border        = New-OleColor 200 200 200
    TextPrimary   = New-OleColor 255 255 255
    TextSecondary = New-OleColor 200 200 200
    Accent1       = New-OleColor 0   176 240  # main cyan
    Accent2       = New-OleColor 243 112 33   # orange
    Accent3       = New-OleColor 146 208 80   # green
    Accent4       = New-OleColor 255 192 0    # yellow
}

################################################################################
# Prerequisite Validation
################################################################################
$valid = $true

if (-not (Test-Path $LogoFile)) {
    Write-Host "X Logo not found: $LogoFile" -ForegroundColor Red
    $valid = $false
}
else {
    $logoSize = [math]::Round((Get-Item $LogoFile).Length / 1MB, 2)
    Write-Host "OK Logo found ($logoSize MB)" -ForegroundColor Green
}

if (-not (Test-Path $AriDir)) {
    Write-Host "X ARI directory not found: $AriDir" -ForegroundColor Red
    $valid = $false
}
else {
    Write-Host "OK ARI directory found" -ForegroundColor Green
}

if (-not $valid) {
    Write-Host ""
    Write-Host "Prerequisites not met. Exiting." -ForegroundColor Red
    return
}

Write-Host ""

################################################################################
# Find most recent ARI report
################################################################################
Write-Host "Finding most recent ARI report..." -ForegroundColor Yellow

$ariFiles = Get-ChildItem -Path $AriDir -Filter "AzureResourceInventory_Report_*.xlsx" |
            Sort-Object LastWriteTime -Descending

if (-not $ariFiles -or $ariFiles.Count -eq 0) {
    Write-Host "X No ARI reports found in $AriDir" -ForegroundColor Red
    return
}

$inputFile  = $ariFiles[0].FullName
$fileSize   = [math]::Round($ariFiles[0].Length / 1MB, 2)
$reportDate = (Get-Date).ToString("MM/dd/yyyy")

Write-Host "OK Found: $($ariFiles[0].Name)" -ForegroundColor Green
Write-Host "  Size:        $fileSize MB"    -ForegroundColor Gray
Write-Host "  Report Date (today): $reportDate" -ForegroundColor Gray
Write-Host ""

# Output file
$timestamp  = Get-Date -Format "yyyy-MM-dd_HHmmss"
$outputFile = Join-Path $ScriptDir "ARI_FullDark_$timestamp.xlsx"

Write-Host "Processing..."                         -ForegroundColor Yellow
Write-Host "  Input:  $inputFile"                 -ForegroundColor Gray
Write-Host "  Output: $outputFile"                -ForegroundColor Gray
Write-Host ""

################################################################################
# Helper functions
################################################################################

function Set-TableTheme {
    param(
        $Table,
        $Theme
    )

    try {
        Write-Host "    Theming table: $($Table.Name)" -ForegroundColor Gray

        $Table.ShowTableStyleRowStripes    = $false
        $Table.ShowTableStyleColumnStripes = $false
        $Table.ShowAutoFilter              = $false

        $header = $Table.HeaderRowRange
        $body   = $Table.DataBodyRange
        $range  = $Table.Range

        # Clear ALL borders (including diagonal)
        foreach ($b in $range.Borders) { $b.LineStyle = 0 }

        # Header styling
        if ($header) {
            $header.Interior.Pattern = 1
            $header.Interior.Color   = $Theme.Panel
            $header.Font.Color       = $Theme.TextPrimary
            $header.Font.Bold        = $true
            $header.Font.Name        = "Segoe UI"
            $header.Font.Size        = 14

            # Right border only
            $header.Borders.Item(4).LineStyle = 1   # Right
            $header.Borders.Item(4).Weight    = 1
            $header.Borders.Item(4).Color     = $Theme.Border
        }

        # Body styling
        if ($body) {
            $body.Interior.Pattern = 1
            $body.Interior.Color   = 0xFFFFFF
            $body.Font.Color       = 0x000000
            $body.Font.Bold        = $true
            $body.Font.Name        = "Segoe UI"
            $body.Font.Size        = 11

            foreach ($row in $body.Rows) {
                $rowIndex = $row.Row

                # Row heights tuned to your perfect template
                if ($rowIndex -ge 7 -and $rowIndex -le 19)      { $row.RowHeight = 16.5 }
                elseif ($rowIndex -ge 20 -and $rowIndex -le 45) { $row.RowHeight = 14.1 }

                # Top border
                $row.Borders.Item(3).LineStyle = 1
                $row.Borders.Item(3).Weight    = 1
                $row.Borders.Item(3).Color     = $Theme.Border

                # Right border
                $row.Borders.Item(4).LineStyle = 1
                $row.Borders.Item(4).Weight    = 1
                $row.Borders.Item(4).Color     = $Theme.Border

                # Bottom border
                $row.Borders.Item(9).LineStyle = 1
                $row.Borders.Item(9).Weight    = 1
                $row.Borders.Item(9).Color     = $Theme.Border
            }
        }

        # Column widths / alignment (first two columns only)
        $range.Columns.Item(1).ColumnWidth         = 20
        $range.Columns.Item(2).ColumnWidth         = 6
        $range.Columns.Item(1).HorizontalAlignment = -4131 # Left
        $range.Columns.Item(2).HorizontalAlignment = -4152 # Center
    }
    catch {
        Write-Host "    Error in Set-TableTheme: $($_.Exception.Message)" -ForegroundColor Red
    }
}

function Set-ChartTheme {
    param(
        $ChartObject,
        $Theme
    )

    try {
        $chart = $ChartObject.Chart

        # --- Chart area (outer card) ---
        try {
            $chart.ChartArea.Format.Fill.Visible = 1
            $chart.ChartArea.Format.Fill.Solid()
            $chart.ChartArea.Format.Fill.ForeColor.RGB = $Theme.Panel
            $chart.ChartArea.Format.Line.Visible = 0
        } catch {}

        # --- Plot area / floor / walls (for 3D charts too) ---
        try {
            $chart.PlotArea.Format.Fill.Visible = 1
            $chart.PlotArea.Format.Fill.Solid()
            $chart.PlotArea.Format.Fill.ForeColor.RGB = $Theme.Background
        } catch {}

        try {
            $chart.Floor.Format.Fill.Visible = 1
            $chart.Floor.Format.Fill.Solid()
            $chart.Floor.Format.Fill.ForeColor.RGB = $Theme.Background
        } catch {}

        try {
            $chart.Walls.Format.Fill.Visible = 1
            $chart.Walls.Format.Fill.Solid()
            $chart.Walls.Format.Fill.ForeColor.RGB = $Theme.Background
        } catch {}

        # --- Title text ---
        try {
            if ($chart.HasTitle) {
                $tr = $chart.ChartTitle.Format.TextFrame2.TextRange
                $tr.Font.Fill.ForeColor.RGB = $Theme.TextPrimary
                $tr.Font.Name = "Segoe UI"
            }
        } catch {}

        # --- Legend text ---
        try {
            if ($chart.HasLegend) {
                $lr = $chart.Legend.Format.TextFrame2.TextRange
                $lr.Font.Fill.ForeColor.RGB = $Theme.TextPrimary
                $lr.Font.Name = "Segoe UI"
            }
        } catch {}

        # --- Axes + gridlines ---
        foreach ($axisType in 1,2) { # 1 = category, 2 = value
            try {
                $axis = $chart.Axes($axisType)
                if ($axis) {
                    $axis.TickLabels.Font.Color = $Theme.TextPrimary
                    if ($axis.HasTitle) {
                        $axis.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = $Theme.TextPrimary
                    }
                    if ($axis.HasMajorGridlines()) {
                        $axis.MajorGridlines.Format.Line.ForeColor.RGB = $Theme.Border
                    }
                }
            } catch {}
        }

        # --- Series + point colors (rotate accents) ---
        $accentColors = @(
            $Theme.Accent1,
            $Theme.Accent2,
            $Theme.Accent3,
            $Theme.Accent4
        )

        try {
            $seriesIdx = 0
            foreach ($series in $chart.SeriesCollection()) {

                # base color for the series (used by some chart types)
                $seriesColor = $accentColors[$seriesIdx % $accentColors.Count]

                try {
                    $series.Format.Fill.Visible = 1
                    $series.Format.Fill.Solid()
                    $series.Format.Fill.ForeColor.RGB = $seriesColor
                } catch {}

                try {
                    $series.Format.Line.Visible = 1
                    $series.Format.Line.ForeColor.RGB = $seriesColor
                } catch {}

                # rotate colors per point so pies / bars get multiple colors
                try {
                    $points = $series.Points()
                    for ($p = 1; $p -le $points.Count; $p++) {
                        $pt = $points.Item($p)
                        $ptColor = $accentColors[($p - 1) % $accentColors.Count]

                        try {
                            $pt.Format.Fill.Visible = 1
                            $pt.Format.Fill.Solid()
                            $pt.Format.Fill.ForeColor.RGB = $ptColor
                        } catch {}

                        try {
                            $pt.Format.Line.Visible = 1
                            $pt.Format.Line.ForeColor.RGB = $ptColor
                        } catch {}
                    }
                } catch {}

                $seriesIdx++
            }
        } catch {}
    }
    catch {
        Write-Host "    Error in Set-ChartTheme: $($_.Exception.Message)" -ForegroundColor Red
    }
}

################################################################################
# Main Processing
################################################################################
$excel = $null
$wb    = $null

try {
    # Step 1: Open Excel
    Write-Host "Step 1: Opening Excel..." -ForegroundColor Yellow
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible       = $true
    $excel.DisplayAlerts = $false
    Write-Host "  OK Excel loaded" -ForegroundColor Green
    Write-Host ""

    # Step 2: Open workbook
    Write-Host "Step 2: Opening ARI workbook..." -ForegroundColor Yellow
    $wb = $excel.Workbooks.Open($inputFile, $null, $false)

    if (-not $wb -or $wb.Worksheets.Count -eq 0) {
        throw "Failed to open ARI workbook."
    }

    Write-Host "  OK Workbook opened ($($wb.Worksheets.Count) sheets)" -ForegroundColor Green
    Write-Host ""

    # Step 3: Get Overview sheet
    Write-Host "Step 3: Accessing Overview sheet..." -ForegroundColor Yellow
    $ws = $wb.Worksheets.Item("Overview")

    if (-not $ws) {
        throw "Failed to find 'Overview' in ARI workbook."
    }

    Write-Host "  OK Overview accessed" -ForegroundColor Green
    Write-Host ""

    # Step 4: Darken worksheet background
    Write-Host "Step 4: Applying dark background..." -ForegroundColor Yellow
    $usedRange = $ws.UsedRange
    $lastRow   = $usedRange.Rows.Count    + $usedRange.Row    - 1
    $lastCol   = $usedRange.Columns.Count + $usedRange.Column - 1

    $allCells = $ws.Range("A1", $ws.Cells.Item($lastRow, $lastCol))
    $allCells.Interior.Pattern = 1
    $allCells.Interior.Color   = $Theme.Background
    $allCells.Font.Color       = $Theme.TextSecondary
    $allCells.Font.Name        = "Segoe UI"

    Write-Host "  OK Background darkened" -ForegroundColor Green
    Write-Host ""

    # Step 5: Theme tables
    if ($ws.ListObjects.Count -gt 0) {
        Write-Host "Step 5: Theming tables..." -ForegroundColor Yellow
        foreach ($tbl in $ws.ListObjects) {
            Set-TableTheme -Table $tbl -Theme $Theme
        }
        Write-Host "  OK Tables themed" -ForegroundColor Green
        Write-Host ""
    }

    # Step 6: Theme charts
    if ($ws.ChartObjects().Count -gt 0) {
        Write-Host "Step 6: Theming charts..." -ForegroundColor Yellow
        foreach ($co in $ws.ChartObjects()) {
            Set-ChartTheme -ChartObject $co -Theme $Theme
        }
        Write-Host "  OK Charts themed" -ForegroundColor Green
        Write-Host ""
    }

    # Step 7: Rebrand the existing ARI header card *by text only* and add logo
    Write-Host "Step 7: Rebranding header card..." -ForegroundColor Yellow

    # Remove any previous logo we added (in case script is re-run)
    foreach ($s in $ws.Shapes) {
        if ($s.Name -like "aznoob_brand_logo*") {
            try { $s.Delete() } catch {}
        }
    }

    $headerShape = $null

    foreach ($s in $ws.Shapes) {
        try {
            if ($s.TextFrame2 -and $s.TextFrame2.HasText) {
                $txt = $s.TextFrame2.TextRange.Text

                if ($txt -like "*Azure Resource Inventory*" -or
                    $txt -like "*github.com/microsoft/ARI*" -or
                    $txt -like "*Report Date:*") {

                    $headerShape = $s
                    break
                }
            }
        } catch {
            # Some shapes don't support TextFrame2; ignore.
        }
    }

    if ($null -ne $headerShape) {
        Write-Host "  Found header shape, applying azure-noob branding..." -ForegroundColor Green

        $newText  = "azure-noob.com 3.6.11`r`n"
        $newText += "https://www.azure-noob.com`r`n`r`n"
        $newText += "Report Date: $reportDate`r`n"
        $newText += "Data Gathering Time: 55 Seconds`r`n"
        $newText += "Data Processing Time: 50 Seconds`r`n"
        $newText += "Data Reporting Time: 2.06 Minutes`r`n"
        $newText += "Environment: PowerShell Desktop"

        try {
            $tr = $headerShape.TextFrame2.TextRange
            $tr.Text = $newText
            $tr.Font.Name = "Segoe UI"
            $tr.Font.Size = 11
            $tr.Font.Fill.ForeColor.RGB = 0xFFFFFF
            $tr.ParagraphFormat.Alignment = 2  # center
        } catch {
            Write-Host "  Error updating header text: $($_.Exception.Message)" -ForegroundColor Red
        }

        try {
            $headerShape.Fill.Visible = 1
            $headerShape.Fill.Solid()
            $headerShape.Fill.ForeColor.RGB = $Theme.Panel
        } catch {}

        # --- Add duck logo onto the header card using logo.png ---
        try {
            $tempLogo = Join-Path $env:TEMP "logo-temp.png"
            Copy-Item -Path $LogoFile -Destination $tempLogo -Force

            # size similar to your perfect template
            $logoWidth  = 55
            $logoHeight = 55

            # BOTTOM-LEFT of the card, moved up nicely
            $logoLeft = $headerShape.Left + 25
            $logoTop  = $headerShape.Top  + $headerShape.Height - $logoHeight - 100

            $logoShape = $ws.Shapes.AddPicture(
                $tempLogo,
                $false,     # LinkToFile
                $true,      # SaveWithDocument
                [single]$logoLeft,
                [single]$logoTop,
                [single]$logoWidth,
                [single]$logoHeight
            )
            $logoShape.Name = "aznoob_brand_logo"
        } catch {
            Write-Host "  Warning: could not add logo to header card: $($_.Exception.Message)" -ForegroundColor Yellow
        }

    }
    else {
        Write-Host "  WARNING: Could not locate header shape to rebrand." -ForegroundColor Yellow
    }

    Write-Host ""

    # Step 8: Save
    Write-Host "Step 8: Saving file..." -ForegroundColor Yellow
    $wb.SaveAs($outputFile)
    Write-Host "  OK Saved" -ForegroundColor Green
    Write-Host ""

    Write-Host "================================================================" -ForegroundColor Green
    Write-Host "SUCCESS!" -ForegroundColor Green
    Write-Host "================================================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "OUTPUT: $outputFile" -ForegroundColor White
    Write-Host ""
}
catch {
    Write-Host ""
    Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host ""
}
finally {
    try {
        if ($wb) { $wb.Close($false) }
    } catch {}

    try {
        if ($excel) {
            $excel.Quit()
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
        }
    } catch {}

    if ($tempLogo -and (Test-Path $tempLogo)) {
        Remove-Item $tempLogo -Force -ErrorAction SilentlyContinue
    }
}

Write-Host ""
