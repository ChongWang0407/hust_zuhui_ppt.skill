param(
    [Parameter(Mandatory = $true)]
    [string]$PptxPath,
    [Parameter(Mandatory = $true)]
    [string]$OutDir
)

$ErrorActionPreference = "Stop"
$absPptx = (Resolve-Path $PptxPath).Path
if (Test-Path $OutDir) {
    Remove-Item -Recurse -Force $OutDir
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$absOut = (Resolve-Path $OutDir).Path

$ppt = New-Object -ComObject PowerPoint.Application
try {
    $pres = $ppt.Presentations.Open($absPptx, $true, $false, $false)
    $pres.SaveCopyAs((Join-Path $absOut "slide.png"), 18)
    $pres.Close()
} finally {
    $ppt.Quit()
}

Get-ChildItem $absOut -Recurse -Filter "*.PNG" | Select-Object FullName
