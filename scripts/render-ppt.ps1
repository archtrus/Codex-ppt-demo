param(
  [string]$PptxPath = "output\ai-automation-consulting-womens-bag-shop.pptx",
  [string]$RenderDir = "output\rendered-slides"
)

$ErrorActionPreference = "Stop"
$root = (Resolve-Path ".").Path
$pptxFull = (Resolve-Path $PptxPath).Path
$renderFull = Join-Path $root $RenderDir
New-Item -ItemType Directory -Force -Path $renderFull | Out-Null

$powerpoint = New-Object -ComObject PowerPoint.Application
$presentation = $null
try {
  $presentation = $powerpoint.Presentations.Open($pptxFull, $true, $false, $false)
  $presentation.Export($renderFull, "PNG", 1600, 900)
}
finally {
  if ($presentation -ne $null) { $presentation.Close() }
  $powerpoint.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($powerpoint) | Out-Null
}

Get-ChildItem -Path $renderFull -Filter "*.PNG" | Sort-Object Name | Select-Object FullName, Length

