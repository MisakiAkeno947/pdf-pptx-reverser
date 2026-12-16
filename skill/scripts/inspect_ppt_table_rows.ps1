param([string]$PptxPath)
$ErrorActionPreference='Stop'
$ppt = New-Object -ComObject PowerPoint.Application
try {
  $pres = $ppt.Presentations.Open($PptxPath, $true, $true, $false)
  Write-Output ('slides=' + $pres.Slides.Count)
  foreach ($slide in $pres.Slides) {
    foreach ($sh in $slide.Shapes) {
      if ($sh.HasTable -eq -1) {
        Write-Output ('table ' + $sh.Name + ' top=' + $sh.Top + ' height=' + $sh.Height + ' left=' + $sh.Left + ' width=' + $sh.Width)
        $t = $sh.Table
        $hs=@(); for ($i=1; $i -le $t.Rows.Count; $i++) { $hs += [math]::Round($t.Rows.Item($i).Height,2) }
        Write-Output ('rows=' + $t.Rows.Count + ' cols=' + $t.Columns.Count)
        Write-Output ('heights=' + ($hs -join ','))
      }
    }
  }
  $pres.Close()
} finally { $ppt.Quit(); [Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null }
