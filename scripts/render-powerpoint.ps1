[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InputPptx,
    [Parameter(Mandatory = $true)][string]$OutputDir,
    [ValidateRange(320, 7680)][int]$Width = 1600,
    [switch]$Pdf
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

function Release-ComObject($Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Value)
    }
}

if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
    throw 'This renderer requires desktop Microsoft PowerPoint on Windows.'
}
$shellSession = (Get-Process -Id $PID).SessionId
if (-not [Environment]::UserInteractive -or $shellSession -eq 0) {
    throw 'Run this script from a signed-in Windows desktop session with PowerPoint installed.'
}

$source = Get-Item -LiteralPath $InputPptx
if ($source.PSIsContainer -or $source.Extension -ne '.pptx' -or $source.Length -eq 0) {
    throw 'InputPptx must identify an existing, nonempty .pptx file.'
}
$out = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputDir)
[void][IO.Directory]::CreateDirectory($out)
$stage = Join-Path $out ('.render-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($stage)

$existing = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue |
    Where-Object { $_.SessionId -eq $shellSession })
$application = $presentations = $presentation = $slides = $page = $null
$savedAlerts = $savedSecurity = $null
$published = @()
try {
    $application = New-Object -ComObject PowerPoint.Application
    $savedAlerts = $application.DisplayAlerts
    $savedSecurity = $application.AutomationSecurity
    $application.DisplayAlerts = 1  # ppAlertsNone
    $application.AutomationSecurity = 3  # msoAutomationSecurityForceDisable

    $presentations = $application.Presentations
    # Read-only, untitled copy, no window.
    $presentation = $presentations.Open($source.FullName, -1, -1, 0)
    $application.AutomationSecurity = $savedSecurity
    $savedSecurity = $null
    $slides = $presentation.Slides
    $count = [int]$slides.Count
    if ($count -lt 1) {
        throw 'PowerPoint opened a presentation with no slides.'
    }

    $page = $presentation.PageSetup
    $height = [Math]::Max(1, [int][Math]::Round($Width * $page.SlideHeight / $page.SlideWidth))
    $names = @(for ($i = 1; $i -le $count; $i++) { 'slide-{0:D3}.png' -f $i })
    if ($Pdf) { $names += 'preview.pdf' }
    foreach ($name in $names) {
        if (Test-Path -LiteralPath (Join-Path $out $name)) {
            throw "Output already exists: $name. Use a fresh preview directory."
        }
    }

    for ($i = 1; $i -le $count; $i++) {
        $slide = $slides.Item($i)
        try {
            $slide.Export((Join-Path $stage $names[$i - 1]), 'PNG', $Width, $height)
        }
        finally {
            Release-ComObject $slide
        }
    }
    if ($Pdf) {
        $presentation.SaveAs((Join-Path $stage 'preview.pdf'), 32)  # ppSaveAsPDF
    }
    foreach ($name in $names) {
        $file = Get-Item -LiteralPath (Join-Path $stage $name)
        if ($file.Length -eq 0) { throw "PowerPoint wrote an empty preview: $name" }
    }
    foreach ($name in $names) {
        $destination = Join-Path $out $name
        [IO.File]::Copy((Join-Path $stage $name), $destination, $false)
        $published += $destination
    }
    [pscustomobject]@{
        renderer = 'Microsoft PowerPoint'
        slideCount = $count
        width = $Width
        height = $height
        outputDirectory = $out
        files = $published
    } | ConvertTo-Json -Depth 2
}
catch {
    foreach ($path in $published) { Remove-Item -LiteralPath $path -ErrorAction SilentlyContinue }
    throw "PowerPoint preview export failed: $($_.Exception.Message)"
}
finally {
    Release-ComObject $page
    Release-ComObject $slides
    if ($null -ne $presentation) {
        try { $presentation.Close() }
        catch { Write-Warning 'PowerPoint could not close the preview copy.' }
        Release-ComObject $presentation
    }
    if ($null -ne $application) {
        try {
            if ($null -ne $savedSecurity) { $application.AutomationSecurity = $savedSecurity }
            if ($null -ne $savedAlerts) { $application.DisplayAlerts = $savedAlerts }
            if ($existing.Count -eq 0 -and $null -ne $presentations -and $presentations.Count -eq 0) {
                $application.Quit()
            }
        }
        catch { Write-Warning 'PowerPoint did not finish cleanup. Check the desktop for an open preview window.' }
    }
    Release-ComObject $presentations
    Release-ComObject $application
    try {
        foreach ($tempFile in (Get-ChildItem -LiteralPath $stage -File -Force)) {
            Remove-Item -LiteralPath $tempFile.FullName -Force
        }
        [IO.Directory]::Delete($stage)
    }
    catch { Write-Warning "Could not remove the preview staging directory: $stage" }
}
