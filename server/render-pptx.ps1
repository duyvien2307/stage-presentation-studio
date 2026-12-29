param(
  [Parameter(Mandatory = $true)][string]$InputPath,
  [Parameter(Mandatory = $true)][string]$OutDir
)

$ErrorActionPreference = "Stop"
if (-not (Test-Path $OutDir)) {
  New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}
Unblock-File -Path $InputPath -ErrorAction SilentlyContinue

$ppt = $null
$pres = $null
$wasRunning = $false
try {
  try {
    $ppt = [System.Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
    $wasRunning = $true
  } catch {
    $ppt = New-Object -ComObject PowerPoint.Application
  }
  $pres = $ppt.Presentations.Open($InputPath, -1, 0, 0)
  $w = [double]$pres.PageSetup.SlideWidth
  $h = [double]$pres.PageSetup.SlideHeight
  if ($w -le 0 -or $h -le 0) {
    $w = 960
    $h = 540
  }
  $exportW = 1920
  $exportH = [int][Math]::Round($exportW * ($h / $w))
  $count = [int]$pres.Slides.Count
  for ($i = 1; $i -le $count; $i++) {
    $slide = $pres.Slides.Item($i)
    $outFile = Join-Path $OutDir ("slide-$i.png")
    $slide.Export($outFile, "PNG", $exportW, $exportH)
  }
  @{
    width = $w
    height = $h
    count = $count
  } | ConvertTo-Json -Compress
} finally {
  if ($pres) {
    try { $pres.Close() } catch {}
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
  }
  if ($ppt) {
    if (-not $wasRunning -and $ppt.Presentations.Count -eq 0) {
      try { $ppt.Quit() } catch {}
    }
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
