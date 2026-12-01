param(
  [Parameter(Mandatory=$true)][string]$InputPath,
  [Parameter(Mandatory=$true)][string]$OutputDir,
  [int]$TargetWidth = 1600
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
$prePids = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$ppt = $null
$pres = $null

try {
  $ppt = New-Object -ComObject PowerPoint.Application

  # Security hardening: force-disable VBA/macros BEFORE opening any untrusted file (msoAutomationSecurityForceDisable = 3)
  try {
    $ppt.AutomationSecurity = 3
  } catch {
    throw "Failed to enforce PowerPoint AutomationSecurity=3 (macros disabled); aborting conversion."
  }
  if ([int]$ppt.AutomationSecurity -ne 3) {
    throw "PowerPoint AutomationSecurity could not be locked to ForceDisable (3); aborting conversion."
  }
  try { $ppt.DisplayAlerts = 1 } catch {}

  # Open(FileName, ReadOnly=msoTrue(-1), Untitled=msoFalse(0), WithWindow=msoFalse(0))
  $pres = $ppt.Presentations.Open($InputPath, -1, 0, 0)

  $slideW = [double]$pres.PageSetup.SlideWidth
  $slideH = [double]$pres.PageSetup.SlideHeight
  if ($slideW -le 0) { $slideW = 960 }
  if ($slideH -le 0) { $slideH = 540 }
  $exportW = [int]$TargetWidth
  $exportH = [int][Math]::Round($exportW * ($slideH / $slideW))
  if ($exportH -lt 200) { $exportH = 900 }

  $slides = @()
  $count = $pres.Slides.Count
  for ($i = 1; $i -le $count; $i++) {
    $slide = $pres.Slides.Item($i)
    try {
      $fileName = ("slide_{0:D3}.png" -f $i)
      $outPng = Join-Path $OutputDir $fileName
      $slide.Export($outPng, "PNG", $exportW, $exportH)

      $title = ""
      try {
        if ($slide.Shapes.HasTitle -eq -1) {
          $title = [string]$slide.Shapes.Title.TextFrame.TextRange.Text
        }
      } catch {}

      $notes = ""
      try {
        foreach ($sh in $slide.NotesPage.Shapes) {
          if ($sh.PlaceholderFormat.Type -eq 2 -and $sh.HasTextFrame -eq -1) {
            $t = [string]$sh.TextFrame.TextRange.Text
            if ($t) { $notes = $t; break }
          }
        }
      } catch {}

      $texts = New-Object System.Collections.Generic.List[string]
      try {
        foreach ($sh in $slide.Shapes) {
          if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
            $txt = [string]$sh.TextFrame.TextRange.Text
            if ($txt) { $texts.Add($txt.Trim()) }
          }
        }
      } catch {}

      $slides += [ordered]@{
        index = $i
        file = $fileName
        title = ($title -replace "[\r\n]+", " ").Trim()
        notes = ($notes -replace "\r\n?", "`n").Trim()
        searchText = (($texts -join " ") -replace "\s+", " ").Trim()
      }
    } finally {
      try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($slide) } catch {}
    }
  }

  $manifest = [ordered]@{
    engine = "powerpoint-com"
    width = $exportW
    height = $exportH
    slideWidthPt = $slideW
    slideHeightPt = $slideH
    slideCount = $count
    slides = $slides
  }
  $manifestPath = Join-Path $OutputDir "manifest.json"
  [System.IO.File]::WriteAllText($manifestPath, ($manifest | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
  Write-Output "OK"
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
  }
  if ($ppt -ne $null) {
    # Only quit PowerPoint if we spawned the process AND no other presentation is currently open
    $newPids = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue | Where-Object { $prePids -notcontains $_.Id })
    if ($prePids.Count -eq 0 -and $newPids.Count -gt 0) {
      $remaining = 0
      try { $remaining = [int]$ppt.Presentations.Count } catch { $remaining = 0 }
      if ($remaining -eq 0) {
        try { $ppt.Quit() } catch {}
      }
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
