param(
    [string]$Pptx,
    [string]$OutDir,
    [int]$Width = 1600,
    [int]$Height = 900
)
$ErrorActionPreference = "Stop"
# PowerPoint is single-instance: if the user already has decks open, leave them open.
$ppt = New-Object -ComObject PowerPoint.Application
$others = $ppt.Presentations.Count
try {
    $pres = $ppt.Presentations.Open($Pptx, $true, $false, $false)
    if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Path $OutDir | Out-Null }
    $pres.Export($OutDir, "PNG", $Width, $Height)
    $pres.Close()
} finally {
    if ($others -eq 0) { $ppt.Quit() }
}
Write-Output "exported ($others other presentation(s) were left open)"
