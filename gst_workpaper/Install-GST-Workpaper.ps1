<#
.SYNOPSIS
    Installs the GST workpaper macros into the generated workbook.

.DESCRIPTION
    Opens the workbook, imports the VBA modules from .\vba, adds the workbook
    events, optionally stores the LLM API key, and saves a macro-enabled
    .xlsm. The original .xlsx is left untouched.

    Requires Excel on Windows. Excel blocks programmatic access to the VBA
    project until "Trust access to the VBA project object model" is on; run
    this script once with -EnableTrustAccess (current user only, no admin) or
    tick the setting in Trust Center.

.EXAMPLE
    .\Install-GST-Workpaper.ps1 -ApiKey "sk-..." -EnableTrustAccess

.EXAMPLE
    .\Install-GST-Workpaper.ps1 -Workbook "C:\Work\GST_Workpaper_Acme.xlsx"
#>
[CmdletBinding()]
param(
    [string]$Workbook = "",
    [string]$ApiKey = "",
    [switch]$EnableTrustAccess,
    [string]$Output = ""
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$vbaDir = Join-Path $root "vba"

if (-not (Test-Path $vbaDir)) {
    throw "The vba folder is missing next to this script. Unzip the whole kit first."
}

if (-not $Workbook) {
    $candidate = Get-ChildItem -Path $root -Filter "*.xlsx" | Select-Object -First 1
    if (-not $candidate) { throw "No .xlsx workbook found next to the installer. Pass -Workbook <path>." }
    $Workbook = $candidate.FullName
}
if (-not (Test-Path $Workbook)) { throw "Workbook not found: $Workbook" }

if (-not $Output) { $Output = [System.IO.Path]::ChangeExtension($Workbook, ".xlsm") }

if ($EnableTrustAccess) {
    foreach ($version in @("16.0", "15.0", "14.0")) {
        $key = "HKCU:\Software\Microsoft\Office\$version\Excel\Security"
        if (Test-Path $key) {
            Set-ItemProperty -Path $key -Name "AccessVBOM" -Value 1 -Type DWord
            Write-Host "Enabled VBA project access for Excel $version (current user)."
        }
    }
}

$excel = $null
$book = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3   # msoAutomationSecurityForceDisable: no macro runs during the build

    $book = $excel.Workbooks.Open($Workbook)

    # Re-running the installer must replace, not duplicate, the modules.
    foreach ($component in @($book.VBProject.VBComponents)) {
        if ($component.Name -like "modGSTW_*") {
            $book.VBProject.VBComponents.Remove($component)
        }
    }

    foreach ($module in Get-ChildItem -Path $vbaDir -Filter "*.bas") {
        [void]$book.VBProject.VBComponents.Import($module.FullName)
        Write-Host "Imported $($module.Name)"
    }

    $classFile = Join-Path $vbaDir "ThisWorkbook.cls"
    if (Test-Path $classFile) {
        $code = (Get-Content $classFile -Raw) -replace '(?m)^Attribute .*(\r?\n)', ''
        $book.VBProject.VBComponents.Item("ThisWorkbook").CodeModule.AddFromString($code)
        Write-Host "Added workbook events"
    }

    if ($ApiKey) {
        $book.Names.Item("Cfg_LLMKey").RefersToRange.Value2 = $ApiKey
        Write-Host "Stored the API key on the Setup sheet"
    }

    # 52 = xlOpenXMLWorkbookMacroEnabled
    $book.SaveAs($Output, 52)
    Write-Host ""
    Write-Host "Saved $Output"
}
catch {
    Write-Host ""
    Write-Host "Could not add the macros." -ForegroundColor Red
    Write-Host "Open Excel > File > Options > Trust Center > Trust Center Settings > Macro Settings," -ForegroundColor Yellow
    Write-Host "tick 'Trust access to the VBA project object model', then run this script again." -ForegroundColor Yellow
    Write-Host "Or run: .\Install-GST-Workpaper.ps1 -EnableTrustAccess" -ForegroundColor Yellow
    throw
}
finally {
    if ($book) {
        try { $book.Close($false) } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($book)
    }
    if ($excel) {
        try { $excel.Quit() } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
