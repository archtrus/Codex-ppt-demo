param(
  [string]$PptxPath = "output\ai-automation-consulting-womens-bag-shop.pptx"
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

$full = (Resolve-Path $PptxPath).Path
$zip = [System.IO.Compression.ZipFile]::OpenRead($full)
try {
  $slides = $zip.Entries | Where-Object { $_.FullName -match '^ppt/slides/slide\d+\.xml$' }
  $media = $zip.Entries | Where-Object { $_.FullName -match '^ppt/media/' }
  $result = [ordered]@{
    pptxPath = $full
    pptxSize = (Get-Item $full).Length
    slideCount = @($slides).Count
    mediaCount = @($media).Count
    hasExpectedSlideCount = (@($slides).Count -eq 10)
    media = @($media | ForEach-Object { $_.FullName })
  }
  $result | ConvertTo-Json -Depth 4
}
finally {
  $zip.Dispose()
}

