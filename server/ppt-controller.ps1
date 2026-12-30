# Stage Presentation Studio - PowerPoint COM Controller (Stage 1)
# Communicates via UTF-8 JSON lines over stdin / stdout.

[Console]::InputEncoding  = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:ppt = $null
$script:wasRunning = $false
$script:pres = $null
$script:openedPath = $null
$script:previousAutomationSecurity = $null
$script:isBlack = $false

function Write-JsonLine($obj) {
  $json = $obj | ConvertTo-Json -Depth 6 -Compress
  [Console]::Out.WriteLine($json)
  [Console]::Out.Flush()
}

function Get-ScreenBoundsPoints([int]$monitorIndex = -1) {
  $screens = [System.Windows.Forms.Screen]::AllScreens
  $target = $null
  if ($monitorIndex -ge 0 -and $monitorIndex -lt $screens.Length) {
    $target = $screens[$monitorIndex]
  } else {
    $target = $screens | Where-Object { -not $_.Primary } | Select-Object -First 1
    if (-not $target) {
      $target = [System.Windows.Forms.Screen]::PrimaryScreen
    }
  }
  $dpi = 96.0
  try {
    $g = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
    $dpi = [double]$g.DpiX
    $g.Dispose()
  } catch {}
  $scale = 72.0 / $dpi
  return @{
    Left = [double]($target.Bounds.Left * $scale)
    Top = [double]($target.Bounds.Top * $scale)
    Width = [double]($target.Bounds.Width * $scale)
    Height = [double]($target.Bounds.Height * $scale)
    DeviceName = $target.DeviceName
    PixelWidth = $target.Bounds.Width
    PixelHeight = $target.Bounds.Height
  }
}

function Ensure-PowerPoint {
  if ($script:ppt) {
    try {
      $null = $script:ppt.Version
      return
    } catch {
      $script:ppt = $null
      $script:pres = $null
    }
  }
  try {
    $script:ppt = [System.Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
    $script:wasRunning = $true
  } catch {
    $script:ppt = New-Object -ComObject PowerPoint.Application
    $script:wasRunning = $false
  }
  try {
    $script:previousAutomationSecurity = $script:ppt.AutomationSecurity
    # 3 = msoAutomationSecurityForceDisable (disable all macros)
    $script:ppt.AutomationSecurity = 3
  } catch {}
  try {
    # 1 = ppAlertsNone (prevent modal dialogs from blocking COM)
    $script:ppt.DisplayAlerts = 1
  } catch {}
}

function Get-VisibleSlideNumbers {
  $list = @()
  if (-not $script:pres) { return $list }
  $count = [int]$script:pres.Slides.Count
  for ($i = 1; $i -le $count; $i++) {
    $s = $script:pres.Slides.Item($i)
    $isHidden = $false
    try {
      $isHidden = ([int]$s.SlideShowTransition.Hidden -eq -1)
    } catch {}
    if (-not $isHidden) {
      $list += $i
    }
  }
  return $list
}

function Get-ShowView {
  if (-not $script:pres) { return $null }
  try {
    $sw = $script:pres.SlideShowWindow
    if ($sw -and $sw.View) {
      return $sw.View
    }
  } catch {}
  return $null
}

function Get-ControllerStatus([bool]$finished = $false, [string]$errorMsg = $null) {
  $slideCount = 0
  $slideIndex = 0
  $animationStep = 0
  $totalSteps = 0
  $state = "idle"
  $hiddenSlides = @()

  if ($script:pres) {
    try {
      $slideCount = [int]$script:pres.Slides.Count
      $state = "loaded"
      for ($i = 1; $i -le $slideCount; $i++) {
        try {
          if ([int]$script:pres.Slides.Item($i).SlideShowTransition.Hidden -eq -1) {
            $hiddenSlides += ($i - 1)
          }
        } catch {}
      }
      $view = Get-ShowView
      if ($view) {
        $viewState = [int]$view.State
        $state = if ($viewState -eq 3) { "black" } elseif ($viewState -eq 2) { "paused" } else { "presenting" }
        $script:isBlack = ($viewState -eq 3)
        try { $slideIndex = [Math]::Max(0, ([int]$view.CurrentShowPosition) - 1) } catch {}
        try { $animationStep = [Math]::Max(0, [int]$view.GetClickIndex()) } catch {}
        try { $totalSteps = [Math]::Max(0, [int]$view.GetClickCount()) } catch {}
      }
    } catch {
      $state = "closed"
      if (-not $errorMsg) { $errorMsg = "PowerPoint presentation was closed or disconnected." }
    }
  }

  return @{
    ok = [string]::IsNullOrEmpty($errorMsg)
    state = $state
    slideIndex = $slideIndex
    slideCount = $slideCount
    animationStep = $animationStep
    totalSteps = $totalSteps
    hiddenSlides = $hiddenSlides
    black = $script:isBlack
    finished = $finished
    file = $script:openedPath
    error = $errorMsg
  }
}

function Close-OpenedPresentation {
  if ($script:pres) {
    try {
      $sw = $script:pres.SlideShowWindow
      if ($sw) { try { $sw.View.Exit() } catch {} }
    } catch {}
    try { $script:pres.Close() } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:pres) | Out-Null } catch {}
    $script:pres = $null
  }
  $script:openedPath = $null
  $script:isBlack = $false
}

function Handle-Command($cmd) {
  $action = [string]$cmd.action
  switch ($action) {
    "open" {
      $path = [string]$cmd.path
      if (-not $path -or -not (Test-Path -LiteralPath $path)) {
        return Get-ControllerStatus $false "File not found: $path"
      }
      Ensure-PowerPoint
      Close-OpenedPresentation
      $fullPath = (Resolve-Path -LiteralPath $path).Path
      # ReadOnly = -1 (msoTrue), Untitled = 0, WithWindow = 0
      $script:pres = $script:ppt.Presentations.Open($fullPath, -1, 0, 0)
      $script:openedPath = $fullPath
      return Get-ControllerStatus
    }

    "start" {
      if (-not $script:pres) {
        return Get-ControllerStatus $false "No presentation is open."
      }
      $monitorIdx = if ($null -ne $cmd.monitorIndex) { [int]$cmd.monitorIndex } else { -1 }
      $bounds = Get-ScreenBoundsPoints $monitorIdx
      $settings = $script:pres.SlideShowSettings
      $settings.ShowType = 1
      $settings.LoopUntilStopped = 0
      $settings.ShowWithNarration = -1
      $settings.ShowWithAnimation = -1
      $settings.AdvanceMode = 2
      $sw = $settings.Run()
      if ($sw) {
        try {
          $sw.Left = $bounds.Left
          $sw.Top = $bounds.Top
          $sw.Width = $bounds.Width
          $sw.Height = $bounds.Height
        } catch {}
        if ($null -ne $cmd.slideIndex) {
          $targetSlide = [int]$cmd.slideIndex + 1
          if ($targetSlide -ge 1 -and $targetSlide -le [int]$script:pres.Slides.Count) {
            try { $sw.View.GotoSlide($targetSlide) } catch {}
          }
        }
      }
      $script:isBlack = $false
      $status = Get-ControllerStatus
      $status.monitor = $bounds.DeviceName
      return $status
    }

    "next" {
      $view = Get-ShowView
      if (-not $view) {
        return Get-ControllerStatus $false "Slideshow is not running."
      }
      $visible = Get-VisibleSlideNumbers
      if ($visible.Count -eq 0) {
        return Get-ControllerStatus $true $null
      }
      $lastVisible = $visible[$visible.Count - 1]
      $curPos = [int]$view.CurrentShowPosition
      $clickIdx = 0
      $clickCnt = 0
      try { $clickIdx = [int]$view.GetClickIndex() } catch {}
      try { $clickCnt = [int]$view.GetClickCount() } catch {}

      if ($curPos -ge $lastVisible -and $clickIdx -ge $clickCnt) {
        return Get-ControllerStatus $true $null
      }
      if ($clickIdx -lt $clickCnt) {
        $view.Next()
      } else {
        $nextVisible = $visible | Where-Object { $_ -gt $curPos } | Select-Object -First 1
        if (-not $nextVisible) {
          return Get-ControllerStatus $true $null
        }
        if ($nextVisible -eq ($curPos + 1)) {
          $view.Next()
        } else {
          $view.GotoSlide($nextVisible)
        }
      }
      return Get-ControllerStatus $false $null
    }

    "previous" {
      $view = Get-ShowView
      if (-not $view) {
        return Get-ControllerStatus $false "Slideshow is not running."
      }
      $visible = Get-VisibleSlideNumbers
      if ($visible.Count -eq 0) {
        return Get-ControllerStatus $false $null
      }
      $firstVisible = $visible[0]
      $curPos = [int]$view.CurrentShowPosition
      $clickIdx = 0
      try { $clickIdx = [int]$view.GetClickIndex() } catch {}

      if ($curPos -le $firstVisible -and $clickIdx -le 0) {
        return Get-ControllerStatus $false $null
      }
      if ($clickIdx -gt 0) {
        $view.Previous()
      } else {
        $prevVisible = $visible | Where-Object { $_ -lt $curPos } | Select-Object -Last 1
        if (-not $prevVisible) {
          return Get-ControllerStatus $false $null
        }
        if ($prevVisible -eq ($curPos - 1)) {
          $view.Previous()
        } else {
          $view.GotoSlide($prevVisible)
        }
      }
      return Get-ControllerStatus $false $null
    }

    "goto" {
      $view = Get-ShowView
      if (-not $view) {
        return Get-ControllerStatus $false "Slideshow is not running."
      }
      $target = ([int]$cmd.slideIndex) + 1
      $count = [int]$script:pres.Slides.Count
      if ($target -lt 1 -or $target -gt $count) {
        return Get-ControllerStatus $false "Slide index out of range."
      }
      $view.GotoSlide($target)
      return Get-ControllerStatus $false $null
    }

    "black" {
      $view = Get-ShowView
      if (-not $view) {
        return Get-ControllerStatus $false "Slideshow is not running."
      }
      $wantBlack = if ($null -ne $cmd.enabled) { [bool]$cmd.enabled } else { -not $script:isBlack }
      # 3 = ppSlideShowBlackScreen, 1 = ppSlideShowRunning
      $view.State = if ($wantBlack) { 3 } else { 1 }
      $script:isBlack = $wantBlack
      return Get-ControllerStatus $false $null
    }

    "stop" {
      Close-OpenedPresentation
      return Get-ControllerStatus $false $null
    }

    "status" {
      return Get-ControllerStatus $false $null
    }

    "quit" {
      Close-OpenedPresentation
      return @{ ok = $true; state = "quit" }
    }

    default {
      return Get-ControllerStatus $false "Unknown action: $action"
    }
  }
}

try {
  Write-JsonLine @{ ok = $true; state = "ready" }
  while ($true) {
    $line = [Console]::In.ReadLine()
    if ($null -eq $line) { break }
    $trimmed = $line.Trim()
    if (-not $trimmed) { continue }
    try {
      $cmd = $trimmed | ConvertFrom-Json
      $res = Handle-Command $cmd
      Write-JsonLine $res
      if ($cmd.action -eq "quit") { break }
    } catch {
      Write-JsonLine @{
        ok = $false
        state = "error"
        error = $_.Exception.Message
      }
    }
  }
} finally {
  Close-OpenedPresentation
  if ($script:ppt) {
    if ($null -ne $script:previousAutomationSecurity) {
      try { $script:ppt.AutomationSecurity = $script:previousAutomationSecurity } catch {}
    }
    if (-not $script:wasRunning) {
      try {
        if ($script:ppt.Presentations.Count -eq 0) {
          $script:ppt.Quit()
        }
      } catch {}
    }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:ppt) | Out-Null } catch {}
  }
}
