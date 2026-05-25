#Requires -Version 5.1
<#
.SYNOPSIS
    Tutor session logger with sequential archiving.
.DESCRIPTION
    Logs tutor attendance to SalarySheet.xlsx, updates tracking formulas,
    and performs rollover with archiving when a payment cycle is cleared.
#>

$ErrorActionPreference = 'Stop'

if ([System.Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') {
    & powershell.exe -STA -NoProfile -WindowStyle Hidden -File "`"$PSCommandPath`""
    exit
}

$ProjectRoot   = if ($PSScriptRoot) { $PSScriptRoot } else { 'C:\Tutor-Tracker' }
$MasterPath    = Join-Path $ProjectRoot 'SalarySheet.xlsx'
$ArchivePrefix = 'SalarySheet_Archive_Index_'

# ---------------------------------------------------------------
# UI
# ---------------------------------------------------------------

function Show-YesNoDialog {
    param(
        [string]$Message,
        [string]$Title = 'Tutor Tracker'
    )
    try {
        Add-Type -AssemblyName PresentationFramework
        Add-Type -AssemblyName PresentationCore

        $xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="$Title"
        WindowStartupLocation="Manual"
        ResizeMode="NoResize"
        WindowStyle="None"
        AllowsTransparency="True"
        Background="Transparent"
        Width="350"
        Height="60"
        Topmost="True">
    <Border CornerRadius="10"
            Background="#F9C74F">
        <DockPanel LastChildFill="True"
                   Margin="10 0 2 0">
            <StackPanel DockPanel.Dock="Right"
                        Orientation="Horizontal"
                        VerticalAlignment="Center">
                <Button Name="NoButton"
                        Content="No"
                        Width="45" Height="20"
                        FontFamily="Segoe UI Semibold"
                        FontSize="12"
                        FontWeight="600"
                        Foreground="#5C4000"
                        Background="Transparent"
                        BorderThickness="0"
                        Cursor="Hand">
                    <Button.Template>
                        <ControlTemplate TargetType="Button">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"/>
                        </ControlTemplate>
                    </Button.Template>
                </Button>
                <Button Name="YesButton"
                        Content="Yes"
                        Width="45" Height="20"
                        Margin="2 0 0 0"
                        FontFamily="Segoe UI Semibold"
                        FontSize="12"
                        FontWeight="600"
                        Foreground="#5C4000"
                        Background="Transparent"
                        BorderThickness="0"
                        Cursor="Hand">
                    <Button.Template>
                        <ControlTemplate TargetType="Button">
                            <ContentPresenter HorizontalAlignment="Center"
                                              VerticalAlignment="Center"/>
                        </ControlTemplate>
                    </Button.Template>
                </Button>
            </StackPanel>
            <TextBlock Text="$Message"
                       HorizontalAlignment="Left"
                       VerticalAlignment="Center"
                       FontFamily="Segoe UI Semibold"
                       FontSize="13"
                       FontWeight="600"
                       Foreground="#5C4000"
                       TextTrimming="CharacterEllipsis"/>
        </DockPanel>
    </Border>
</Window>
"@

        $reader = [System.Xml.XmlReader]::Create([System.IO.StringReader] $xaml)
        $window = [System.Windows.Markup.XamlReader]::Load($reader)

        $yesButton = $window.FindName('YesButton')
        $noButton  = $window.FindName('NoButton')

        $yesButton.Add_Click({ $window.DialogResult = $true;  $window.Close() })
        $noButton.Add_Click( { $window.DialogResult = $false; $window.Close() })

        $workArea = [System.Windows.SystemParameters]::WorkArea
        $window.Left = $workArea.Width  - 350
        $window.Top  = $workArea.Height - 60 - 60

        $window.ShowDialog() | Out-Null
        return $window.DialogResult
    }
    catch {
        return $false
    }
}

function Release-ComObject {
    param([object]$ComObject)
    if ($null -ne $ComObject) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
    }
}

# ---------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------

function Get-NextArchiveIndex {
    $maxIndex = 0
    $files = Get-ChildItem -Path $ProjectRoot -Filter ($ArchivePrefix + '*.xlsx') -ErrorAction SilentlyContinue
    foreach ($file in $files) {
        if ($file.Name -match [regex]::Escape($ArchivePrefix) + '(\d+)\.xlsx$') {
            $idx = [int]$Matches[1]
            if ($idx -gt $maxIndex) { $maxIndex = $idx }
        }
    }
    return $maxIndex + 1
}

function Get-FirstEmptyRowInColumn {
    param(
        $Worksheet,
        [int]$ColumnNumber,
        [int]$StartRow = 2
    )
    $row = $StartRow
    while ($true) {
        $value = $Worksheet.Cells.Item($row, $ColumnNumber).Text
        if ([string]::IsNullOrWhiteSpace($value)) {
            return $row
        }
        $row++
    }
}

function Get-NumericCellValue {
    param($Worksheet, [string]$Address)
    $Worksheet.Application.CalculateFull()
    $raw = $Worksheet.Range($Address).Value2
    if ($null -eq $raw -or ($raw -is [string] -and [string]::IsNullOrWhiteSpace($raw))) {
        return 0
    }
    return [double]$raw
}

# ---------------------------------------------------------------
# Worksheet management
# ---------------------------------------------------------------

function Initialize-FreshWorksheet {
    param($Worksheet)

    $Worksheet.Cells.Item(1, 1).Value2 = 'Did your tutor come?'
    $Worksheet.Cells.Item(1, 2).Value2 = 'Date'
    $Worksheet.Cells.Item(1, 3).Value2 = 'Overdue Bucket'
    $Worksheet.Cells.Item(1, 4).Value2 = 'Total Sessions:'
    $Worksheet.Cells.Item(1, 5).Value2 = 'Total Overdue:'

    $Worksheet.Range('D2').Formula = '=COUNTA(B:B)-1'
}

function Set-FormulaCells {
    param($Worksheet)
    $Worksheet.Range('D2').Formula = '=COUNTA(B:B)-1'

    $e2 = $Worksheet.Range('E2')
    $hasOverflow = $false
    $row = 2
    while ($true) {
        $val = $Worksheet.Cells.Item($row, 3).Text
        if ([string]::IsNullOrWhiteSpace($val)) { break }
        $hasOverflow = $true
        $row++
    }

    if ($hasOverflow) {
        $e2.Formula = '=COUNTA(C:C)-1'
        $e2.Interior.ColorIndex = 3
    } else {
        $e2.Clear()
    }
}

function Get-OverflowDates {
    param($Worksheet)

    $dates = [System.Collections.Generic.List[string]]::new()
    $usedRows = $Worksheet.UsedRange.Rows.Count
    for ($row = 2; $row -le $usedRows; $row++) {
        $text = $Worksheet.Cells.Item($row, 3).Text
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            $dates.Add($text.Trim())
        }
    }
    return $dates.ToArray()
}

function Restore-OverflowDatesToTimeline {
    param(
        $Worksheet,
        [string[]]$OverflowDates
    )
    if ($null -eq $OverflowDates -or $OverflowDates.Count -eq 0) {
        return
    }
    $row = 2
    foreach ($dateStr in $OverflowDates) {
        $Worksheet.Cells.Item($row, 1).Value2 = 'Yes'
        $Worksheet.Cells.Item($row, 2).Value2 = $dateStr
        $row++
    }
}

# ---------------------------------------------------------------
# Main
# ---------------------------------------------------------------

$excel = $null
$workbook = $null
$worksheet = $null

try {
    if (-not (Show-YesNoDialog -Message 'Did your tutor come today?')) {
        exit 0
    }

    $today = (Get-Date).ToString('MM/dd/yyyy')

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    if (Test-Path -LiteralPath $MasterPath) {
        $workbook = $excel.Workbooks.Open($MasterPath)
    }
    else {
        $workbook = $excel.Workbooks.Add()
        $worksheet = $workbook.Worksheets.Item(1)
        Initialize-FreshWorksheet -Worksheet $worksheet
        $workbook.SaveAs($MasterPath)
    }

    $worksheet = $workbook.Worksheets.Item(1)
    Set-FormulaCells -Worksheet $worksheet
    $targetRow = Get-FirstEmptyRowInColumn -Worksheet $worksheet -ColumnNumber 2 -StartRow 2

    $worksheet.Cells.Item($targetRow, 1).Value2 = 'Yes'
    $worksheet.Cells.Item($targetRow, 2).Value2 = $today

    $sessionCount = Get-NumericCellValue -Worksheet $worksheet -Address 'D2'

    if ($sessionCount -gt 12) {
        $worksheet.Cells.Item($targetRow, 3).Value2 = $today
        $e2 = $worksheet.Range('E2')
        $e2.Formula = '=COUNTA(C:C)-1'
        $e2.Interior.ColorIndex = 3
    }

    $sessionCount = Get-NumericCellValue -Worksheet $worksheet -Address 'D2'

    if ($sessionCount -lt 12) {
        $workbook.Save()
        exit 0
    }

    $paid = Show-YesNoDialog -Message '12 or more sessions reached! Has the tutor been paid for this cycle?'

    if (-not $paid) {
        $workbook.Save()
        exit 0
    }

    # --- Rollover: state-preserving handover ---

    # Step A: capture overflow dates from Column C into memory
    $OverflowDates = Get-OverflowDates -Worksheet $worksheet

    # Step B: hard archive with indexing
    $nextIndex = Get-NextArchiveIndex
    $archivePath = Join-Path $ProjectRoot ($ArchivePrefix + $nextIndex + '.xlsx')

    if (Test-Path -LiteralPath $archivePath) {
        Remove-Item -LiteralPath $archivePath -Force
    }

    $workbook.SaveAs($archivePath)
    Release-ComObject -ComObject $worksheet | Out-Null
    $worksheet = $null
    $workbook.Close($false)
    Release-ComObject -ComObject $workbook | Out-Null
    $workbook = $null

    # Step C & D: fresh re-initialization
    if (Test-Path -LiteralPath $MasterPath) {
        Remove-Item -LiteralPath $MasterPath -Force
    }

    $workbook = $excel.Workbooks.Add()
    $worksheet = $workbook.Worksheets.Item(1)
    Initialize-FreshWorksheet -Worksheet $worksheet

    # Step E: loop reset — restore overflow dates into Column B, leave Column C blank
    Restore-OverflowDatesToTimeline -Worksheet $worksheet -OverflowDates $OverflowDates

    # Step F: final commit
    $workbook.SaveAs($MasterPath)
    $workbook.Save()
}

# ---------------------------------------------------------------
# Cleanup
# ---------------------------------------------------------------

finally {
    if ($null -ne $worksheet) {
        Release-ComObject -ComObject $worksheet | Out-Null
        $worksheet = $null
    }
    if ($null -ne $workbook) {
        try { $workbook.Close($true) } catch { }
        Release-ComObject -ComObject $workbook | Out-Null
        $workbook = $null
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { }
        Release-ComObject -ComObject $excel | Out-Null
        $excel = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
