param(
  [string]$BeforeDir = "output\before-review-slides",
  [string]$AfterDir = "output\rendered-slides",
  [string]$OutPath = "output\before-after-review.png"
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

$beforeFull = (Resolve-Path $BeforeDir).Path
$afterFull = (Resolve-Path $AfterDir).Path
$outFull = Join-Path (Resolve-Path ".").Path $OutPath
$slideNums = @(2,3,4,5,6,7,8,9)

$thumbW = 360
$thumbH = 203
$pad = 24
$labelH = 30
$cols = 2
$rows = $slideNums.Count
$canvasW = $cols * $thumbW + ($cols + 1) * $pad
$canvasH = $rows * ($thumbH + $labelH) + ($rows + 1) * $pad

$bitmap = New-Object System.Drawing.Bitmap $canvasW, $canvasH
$graphics = [System.Drawing.Graphics]::FromImage($bitmap)
$graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
$graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
$graphics.Clear([System.Drawing.ColorTranslator]::FromHtml("#f2f0eb"))

$font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$brush = New-Object System.Drawing.SolidBrush([System.Drawing.ColorTranslator]::FromHtml("#1E3932"))
$pen = New-Object System.Drawing.Pen([System.Drawing.ColorTranslator]::FromHtml("#DAD7D0"), 1)

function Find-SlideImage($dir, $num) {
  $file = Get-ChildItem -Path $dir -Filter "*.PNG" | Where-Object {
    $_.BaseName -match '(\d+)' -and [int]$matches[1] -eq $num
  } | Select-Object -First 1
  if ($null -eq $file) { throw "Slide $num image not found in $dir" }
  return $file.FullName
}

try {
  for ($i = 0; $i -lt $slideNums.Count; $i++) {
    $num = $slideNums[$i]
    $y = $pad + $i * ($thumbH + $labelH + $pad)
    $beforePath = Find-SlideImage $beforeFull $num
    $afterPath = Find-SlideImage $afterFull $num
    $pairs = @(
      @{ Label = "Before - Slide $num"; Path = $beforePath; X = $pad },
      @{ Label = "After - Slide $num"; Path = $afterPath; X = $pad * 2 + $thumbW }
    )
    foreach ($p in $pairs) {
      $graphics.DrawString($p.Label, $font, $brush, $p.X, $y)
      $img = [System.Drawing.Image]::FromFile($p.Path)
      try {
        $graphics.DrawImage($img, $p.X, $y + $labelH, $thumbW, $thumbH)
      }
      finally {
        $img.Dispose()
      }
      $graphics.DrawRectangle($pen, $p.X, $y + $labelH, $thumbW, $thumbH)
    }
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

