param(
  [Parameter(Mandatory=$true)][string]$PptxPath,
  [Parameter(Mandatory=$true)][string]$OutDir,
  [int]$Width = 1280,
  [int]$Height = 720
)
$ErrorActionPreference = "Stop"
$PptxPath = (Resolve-Path -LiteralPath $PptxPath).Path
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$ppt = New-Object -ComObject PowerPoint.Application
try {
  $pres = $ppt.Presentations.Open($PptxPath, $true, $true, $false)
  $count = $pres.Slides.Count
  Write-Output ("Opened slides=" + $count)
  for ($i = 1; $i -le $count; $i++) {
    $png = Join-Path $OutDir ("slide{0:D2}.png" -f $i)
    $pres.Slides.Item($i).Export($png, "PNG", $Width, $Height)
  }
  $pres.Close()
} finally {
  $ppt.Quit()
  [Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
}
Write-Output ("Exported " + $count + " slides -> " + $OutDir)
