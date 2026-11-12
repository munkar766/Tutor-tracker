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
    & powershell.exe -STA -NoProfile -File "$PSCommandPath"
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
        Title="$Title" WindowStartupLocation="Manual" ResizeMode="NoResize"
        WindowStyle="None" AllowsTransparency="True" Background="Transparent"
        Width="350" Height="60" Topmost="True">
    <Window.Resources>
        <Style x:Key="FlatBtn" TargetType="Button">
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>
    <Border CornerRadius="16" Background="#F9C74F">
        <DockPanel LastChildFill="True" Margin="10,0,2,0">
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
                <Button Name="NoButton"  Content="No"  Width="45" Height="20"
                        Style="{StaticResource FlatBtn}"
                        FontFamily="Segoe UI Semibold" FontSize="12" FontWeight="600"
                        Foreground="#5C4000" Cursor="Hand"/>
                <Button Name="YesButton" Content="Yes" Width="45" Height="20" Margin="2,0,0,0"
                        Style="{StaticResource FlatBtn}"
                        FontFamily="Segoe UI Semibold" FontSize="12" FontWeight="600"
                        Foreground="#5C4000" Cursor="Hand"/>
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
        Write-Warning "GUI dialog failed: $_"
        $response = Read-Host "$Message (y/n)"
        return ($response -eq 'y' -or $response -eq 'yes')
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
    foreach ($file in Get-ChildItem -Path $ProjectRoot -Filter "${ArchivePrefix}*.xlsx" -ErrorAction SilentlyContinue) {
        if ($file.Name -match [regex]::Escape($ArchivePrefix) + '(\d+)\.xlsx$') {
            $maxIndex = [Math]::Max($maxIndex, [int]$Matches[1])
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

    $e2 = $Worksheet.Range('E2')
    $e2.Formula = '=COUNTA(C:C)-1'
    $e2.Interior.ColorIndex = 3
}

function Get-OverflowDates {
    param($Worksheet)

    $dates = [System.Collections.Generic.List[string]]::new()
    $usedRows = $Worksheet.UsedRange.Rows.Count
    for ($row = 2; $row -le $usedRows; $row++) {
        # Read the underlying value (not .Text) so a narrow column showing '########' can't corrupt the date
        $raw = $Worksheet.Cells.Item($row, 3).Value2
        if ($null -eq $raw) { continue }
        if ($raw -is [double]) {
            $dates.Add([DateTime]::FromOADate($raw).ToString('MM/dd/yyyy', [System.Globalization.CultureInfo]::InvariantCulture))
        }
        elseif (-not [string]::IsNullOrWhiteSpace([string]$raw)) {
            $dates.Add(([string]$raw).Trim())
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
    $targetRow = Get-FirstEmptyRowInColumn -Worksheet $worksheet -ColumnNumber 2 -StartRow 2

    $worksheet.Cells.Item($targetRow, 1).Value2 = 'Yes'
    $worksheet.Cells.Item($targetRow, 2).Value2 = $today

    $sessionCount = Get-NumericCellValue -Worksheet $worksheet -Address 'D2'

    if ($sessionCount -gt 12) {
        $worksheet.Cells.Item($targetRow, 3).Value2 = $today
    }

    if ($sessionCount -lt 12) {
        $workbook.Save()
        exit 0
    }

    $paid = Show-YesNoDialog -Message 'Did you pay the tutor?'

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
    Release-ComObject -ComObject $worksheet
    $worksheet = $null
    $workbook.Close($false)
    Release-ComObject -ComObject $workbook
    $workbook = $null

    try { $excel.Quit() } catch { }
    Release-ComObject -ComObject $excel
    $excel = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    # Step C & D: fresh re-initialization
    $retries = 5
    while ((Test-Path -LiteralPath $MasterPath) -and $retries-- -gt 0) {
        try { Remove-Item -LiteralPath $MasterPath -Force; break }
        catch { Start-Sleep -Milliseconds 200 }
    }

    # New Excel instance for fresh workbook
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    $workbook = $excel.Workbooks.Add()
    $worksheet = $workbook.Worksheets.Item(1)
    Initialize-FreshWorksheet -Worksheet $worksheet

    # Step E: loop reset — restore overflow dates into Column B, leave Column C blank
    Restore-OverflowDatesToTimeline -Worksheet $worksheet -OverflowDates $OverflowDates

    # Step F: final commit
    $workbook.SaveAs($MasterPath)
}
catch {
    Write-Warning "Tutor Tracker error: $_"
    [System.Windows.MessageBox]::Show("An error occurred: $_", "Tutor Tracker")
}

# ---------------------------------------------------------------
# Cleanup
# ---------------------------------------------------------------

finally {
    if ($null -ne $worksheet) {
        Release-ComObject -ComObject $worksheet
        $worksheet = $null
    }
    if ($null -ne $workbook) {
        try { $workbook.Close($true) } catch { }
        Release-ComObject -ComObject $workbook
        $workbook = $null
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { }
        Release-ComObject -ComObject $excel
        $excel = $null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
