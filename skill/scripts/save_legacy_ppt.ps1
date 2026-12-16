param(
  [Parameter(Mandatory=$true)][string]$PptxPath,
  [Parameter(Mandatory=$true)][string]$OutDir,
  [switch]$KeepRoundtripPptx
)
$ErrorActionPreference = 'Stop'
$PptxPath = (Resolve-Path -LiteralPath $PptxPath).Path
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$base = [System.IO.Path]::GetFileNameWithoutExtension($PptxPath)
$pptPath = Join-Path $OutDir ($base + '_legacy.ppt')
$rtPath  = Join-Path $OutDir ($base + '_roundtrip.pptx')
if (Test-Path -LiteralPath $pptPath) { Remove-Item -LiteralPath $pptPath -Force }
if (Test-Path -LiteralPath $rtPath) { Remove-Item -LiteralPath $rtPath -Force }
$ppt = New-Object -ComObject PowerPoint.Application
$result = [ordered]@{ source=$PptxPath; ppt=$pptPath; roundtrip_pptx=$rtPath; powerpoint_version=$ppt.Version; powerpoint_build=$ppt.Build }
try {
  $ppt.DisplayAlerts = 1
  $p = $ppt.Presentations.Open($PptxPath, $false, $false, $false)
  $result['source_slides'] = $p.Slides.Count
  $p.SaveAs($pptPath, 1)                     # ppSaveAsPresentation (PowerPoint 97-2003 .ppt)
  $p.Close()
  $p2 = $ppt.Presentations.Open($pptPath, $true, $false, $false)
  $result['ppt_slides'] = $p2.Slides.Count
  $tables = 0; $shapes = 0; $pics = 0; $textboxes = 0
  foreach ($s in $p2.Slides) {
    foreach ($sh in $s.Shapes) {
      $shapes++
      if ($sh.HasTable -eq -1) { $tables++ }
      if ($sh.Type -eq 13) { $pics++ }
      if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) { $textboxes++ }
    }
  }
  $result['ppt_shapes'] = $shapes; $result['ppt_tables'] = $tables; $result['ppt_pictures'] = $pics; $result['ppt_text_shapes'] = $textboxes
  $p2.SaveAs($rtPath, 24)                   # ppSaveAsOpenXMLPresentation (.pptx)
  $p2.Close()
  $p3 = $ppt.Presentations.Open($rtPath, $true, $false, $false)
  $result['roundtrip_slides'] = $p3.Slides.Count
  $t3 = 0; $s3 = 0; foreach ($s in $p3.Slides) { foreach ($sh in $s.Shapes) { $s3++; if ($sh.HasTable -eq -1) { $t3++ } } }
  $result['roundtrip_shapes'] = $s3; $result['roundtrip_tables'] = $t3
  $p3.Close()
  $result['status'] = 'ok'
} catch {
  $result['status'] = 'failed'; $result['error'] = $_.Exception.Message
} finally {
  $ppt.Quit()
  [Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
}
$json = $result | ConvertTo-Json -Depth 5
$json | Out-File -LiteralPath (Join-Path $OutDir 'legacy_roundtrip.json') -Encoding utf8
Write-Output $json
if ($result.status -ne 'ok') { exit 1 }
