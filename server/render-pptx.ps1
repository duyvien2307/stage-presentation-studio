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
$workPath = Join-Path $OutDir "_work.pptx"
Copy-Item -Path $InputPath -Destination $workPath -Force
try {
  try {
    $ppt = [System.Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
    $wasRunning = $true
  } catch {
    $ppt = New-Object -ComObject PowerPoint.Application
  }
  $pres = $ppt.Presentations.Open($workPath, 0, 0, 0)
  $w = [double]$pres.PageSetup.SlideWidth
  $h = [double]$pres.PageSetup.SlideHeight
  if ($w -le 0 -or $h -le 0) {
    $w = 960
    $h = 540
  }
  $exportW = 1920
  $exportH = [int][Math]::Round($exportW * ($h / $w))
  $count = [int]$pres.Slides.Count
  $transitions = @()
  $steps = @()

  function Map-StepEffect([int]$effType) {
    switch ($effType) {
      1   { return "appear" }
      2   { return "fade" }
      3   { return "wipe" }
      4   { return "zoom" }
      5   { return "wipe" }
      6   { return "zoom" }
      8   { return "zoom" }
      9   { return "fade" }
      10  { return "fade" }
      12  { return "fade" }
      14  { return "wipe" }
      16  { return "wipe" }
      17  { return "wipe" }
      19  { return "wipe" }
      22  { return "wipe" }
      23  { return "zoom" }
      26  { return "zoom" }
      default { return "fade" }
    }
  }

  function Index-ShapeRecursive($shape, $byId, $byName) {
    try { $byId[[string]$shape.Id] = $shape } catch {}
    try { $byName[[string]$shape.Name] = $shape } catch {}
    try {
      if ([int]$shape.Type -eq 6) {
        foreach ($child in $shape.GroupItems) {
          Index-ShapeRecursive $child $byId $byName
        }
      }
    } catch {}
  }

  for ($i = 1; $i -le $count; $i++) {
    $slide = $pres.Slides.Item($i)
    $outFile = Join-Path $OutDir ("slide-$i.png")
    $slide.Export($outFile, "PNG", $exportW, $exportH)

    $stepCount = 0
    $stepEffects = @()
    try {
      $seq = $slide.TimeLine.MainSequence
      if ($seq -and $seq.Count -gt 0) {
        $clickGroups = @()
        $currentGroup = $null
        $entranceKeys = @{}
        for ($e = 1; $e -le $seq.Count; $e++) {
          $eff = $seq.Item($e)
          $trigger = 1
          try { $trigger = [int]$eff.Timing.TriggerType } catch {}
          $isExit = $false
          try { $isExit = [bool]$eff.Exit } catch {}
          $effType = 0
          try { $effType = [int]$eff.EffectType } catch {}
          $effDurMs = 280
          try {
            $d = [double]$eff.Timing.Duration
            if ($d -gt 0 -and $d -le 5) { $effDurMs = [int][Math]::Round($d * 1000) }
          } catch {}
          $shape = $null
          try { $shape = $eff.Shape } catch {}
          if ($null -eq $shape) { continue }
          $shapeId = ""
          $shapeName = ""
          try { $shapeId = [string]$shape.Id } catch {}
          try { $shapeName = [string]$shape.Name } catch {}
          $key = if ($shapeId) { "id:$shapeId" } elseif ($shapeName) { "name:$shapeName" } else { "" }
          if (-not $key) { continue }
          $isEntrance = (-not $isExit) -and ($effType -lt 54 -or $effType -ge 150)
          if ($isEntrance) {
            $entranceKeys[$key] = $true
          }
          if ($trigger -eq 1 -or $null -eq $currentGroup) {
            $currentGroup = @{
              actions = @()
              effect = (Map-StepEffect $effType)
              duration = $effDurMs
            }
            $clickGroups += ,$currentGroup
          }
          $currentGroup.actions += @{
            id = $shapeId
            name = $shapeName
            key = $key
            isExit = $isExit
          }
        }
        if ($clickGroups.Count -gt 0 -and $clickGroups.Count -le 25 -and $entranceKeys.Count -gt 0) {
          $dup = $null
          try {
            $dup = $slide.Duplicate().Item(1)
            $dupById = @{}
            $dupByName = @{}
            foreach ($ds in $dup.Shapes) {
              Index-ShapeRecursive $ds $dupById $dupByName
            }
            $resolveDupShape = {
              param($id, $name)
              if ($id -and $dupById.ContainsKey($id)) { return $dupById[$id] }
              if ($name -and $dupByName.ContainsKey($name)) { return $dupByName[$name] }
              return $null
            }
            foreach ($grp in $clickGroups) {
              foreach ($act in $grp.actions) {
                if ($entranceKeys.ContainsKey($act.key)) {
                  $ds = & $resolveDupShape $act.id $act.name
                  if ($ds) { try { $ds.Visible = 0 } catch {} }
                }
              }
            }
            $step0File = Join-Path $OutDir ("slide-$i-step-0.png")
            $dup.Export($step0File, "PNG", $exportW, $exportH)
            $stepIdx = 0
            foreach ($grp in $clickGroups) {
              $stepIdx += 1
              foreach ($act in $grp.actions) {
                $ds = & $resolveDupShape $act.id $act.name
                if ($ds) {
                  try {
                    if ($act.isExit) { $ds.Visible = 0 }
                    else { $ds.Visible = -1 }
                  } catch {}
                }
              }
              $stepFile = Join-Path $OutDir ("slide-$i-step-$stepIdx.png")
              $dup.Export($stepFile, "PNG", $exportW, $exportH)
              $stepEffects += @{
                effect = $grp.effect
                duration = $grp.duration
              }
            }
            $stepCount = $clickGroups.Count
          } finally {
            if ($dup) {
              try { $dup.Delete() } catch {}
              [System.Runtime.InteropServices.Marshal]::ReleaseComObject($dup) | Out-Null
            }
          }
        }
      }
    } catch {
      [Console]::Error.WriteLine("[slide-$i] step export warning: $($_.Exception.Message)")
    }
    $steps += @{ count = $stepCount; effects = $stepEffects }

    $tr = $null
    try {
      $sst = $slide.SlideShowTransition
      $eff = [int]$sst.EntryEffect
      if ($eff -ne 0) {
        $dur = [double]$sst.Duration
        $durMs = if ($dur -gt 0 -and $dur -le 10) { [int][Math]::Round($dur * 1000) } else { 600 }
        $effectName = "fade"
        $dir = "r"
        $orient = "horz"
        switch ($eff) {
          3844 { $effectName = "fade" }
          3845 { $effectName = "fade" }
          3852 { $effectName = "push"; $dir = "d" }
          3853 { $effectName = "push"; $dir = "l" }
          3854 { $effectName = "push"; $dir = "r" }
          3855 { $effectName = "push"; $dir = "u" }
          2817 { $effectName = "wipe"; $dir = "d" }
          2818 { $effectName = "wipe"; $dir = "l" }
          2819 { $effectName = "wipe"; $dir = "r" }
          2820 { $effectName = "wipe"; $dir = "u" }
          1281 { $effectName = "cover"; $dir = "d" }
          1282 { $effectName = "cover"; $dir = "l" }
          1283 { $effectName = "cover"; $dir = "r" }
          1284 { $effectName = "cover"; $dir = "u" }
          2049 { $effectName = "pull"; $dir = "d" }
          2050 { $effectName = "pull"; $dir = "l" }
          2051 { $effectName = "pull"; $dir = "r" }
          2052 { $effectName = "pull"; $dir = "u" }
          3585 { $effectName = "split"; $orient = "horz" }
          3586 { $effectName = "split"; $orient = "horz" }
          3587 { $effectName = "split"; $orient = "vert" }
          3588 { $effectName = "split"; $orient = "vert" }
          1537 { $effectName = "dissolve" }
          257  { $effectName = "blinds"; $orient = "horz" }
          258  { $effectName = "blinds"; $orient = "vert" }
          1025 { $effectName = "checker"; $orient = "horz" }
          1026 { $effectName = "checker"; $orient = "vert" }
          3329 { $effectName = "zoom" }
          3330 { $effectName = "zoom" }
          3331 { $effectName = "zoom" }
          3332 { $effectName = "zoom" }
          3846 { $effectName = "circle" }
          3851 { $effectName = "diamond" }
          3856 { $effectName = "wedge" }
          3857 { $effectName = "plus" }
          3858 { $effectName = "newsflash" }
          { $_ -ge 3859 -and $_ -le 3863 } { $effectName = "wheel" }
        }
        $tr = @{
          effect = $effectName
          direction = $dir
          orientation = $orient
          duration = $durMs
        }
      }
    } catch {}
    $transitions += $tr
  }
  @{
    version = 2
    width = $w
    height = $h
    count = $count
    transitions = $transitions
    steps = $steps
  } | ConvertTo-Json -Depth 5 -Compress
} finally {
  if ($pres) {
    try { $pres.Close() } catch {}
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null
  }
  if (Test-Path $workPath) {
    Remove-Item -Path $workPath -Force -ErrorAction SilentlyContinue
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
