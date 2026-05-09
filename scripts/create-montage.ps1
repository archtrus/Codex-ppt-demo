param(
  [string]$RenderDir = "output\rendered-slides",
  [string]$OutPath = "output\review-montage.png"
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$renderFull = (Resolve-Path $RenderDir).Path
$outFull = Join-Path (Resolve-Path ".").Path $OutPath
$files = Get-ChildItem -Path $renderFull -Filter "*.PNG" | Sort-Object {
  if ($_.BaseName -match '(\d+)') { [int]$matches[1] } else { 0 }
}
if (@($files).Count -ne 10) {
  throw "Expected 10 slide images, found $(@($files).Count)"
}

$thumbW = 400
$thumbH = 225
$pad = 28
$labelH = 24
$cols = 2
$rows = 5
$canvasW = $cols * $thumbW + ($cols + 1) * $pad
$canvasH = $rows * ($thumbH + $labelH) + ($rows + 1) * $pad

$bitmap = New-Object System.Drawing.Bitmap $canvasW, $canvasH
$graphics = [System.Drawing.Graphics]::FromImage($bitmap)
$graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
$graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$graphics.Clear([System.Drawing.ColorTranslator]::FromHtml("#f2f0eb"))

$font = New-Object System.Drawing.Font("Arial", 13, [System.Drawing.FontStyle]::Bold)
$brush = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#1E3932"))
$pen = New-Object System.Drawing.Pen([System.Drawing.ColorTranslator]::FromHtml("#DAD7D0"), 1)

try {
  for ($i = 0; $i -lt $files.Count; $i++) {
    $col = $i % $cols
    $row = [math]::Floor($i / $cols)
    $x = $pad + $col * ($thumbW + $pad)
    $y = $pad + $row * ($thumbH + $labelH + $pad)
    $graphics.DrawString(("Slide {0:D2}" -f ($i + 1)), $font, $brush, $x, $y)
    $img = [System.Drawing.Image]::FromFile($files[$i].FullName)
    try {
      $graphics.DrawImage($img, $x, $y + $labelH, $thumbW, $thumbH)
    }
    finally {
      $img.Dispose()
    }
    $graphics.DrawRectangle($pen, $x, $y + $labelH, $thumbW, $thumbH)
  }
  $bitmap.Save($outFull, [System.Drawing.Imaging.ImageFormat]::Png)
}
finally {
  $pen.Dispose()
  $brush.Dispose()
  $font.Dispose()
  $graphics.Dispose()
  $bitmap.Dispose()
}

Write-Output $outFull
