param(
  [Parameter(Mandatory=$true)][string]$InputPath,
  [Parameter(Mandatory=$true)][string]$OutputPdf
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$outDir = Split-Path -Parent $OutputPdf
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

$prePids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$word = $null
$doc = $null

try {
  $word = New-Object -ComObject Word.Application

  # Security hardening: force-disable VBA/macros BEFORE opening any untrusted file (msoAutomationSecurityForceDisable = 3)
  try {
    $word.AutomationSecurity = 3
  } catch {
    throw "Failed to enforce Word AutomationSecurity=3 (macros disabled); aborting conversion."
  }
  if ([int]$word.AutomationSecurity -ne 3) {
    throw "Word AutomationSecurity could not be locked to ForceDisable (3); aborting conversion."
  }

  $word.Visible = $false
  $word.DisplayAlerts = 0
  try { $word.Options.UpdateLinksAtOpen = $false } catch {}

  $missing = [Type]::Missing
  # Open(FileName, ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false, ..., Visible=false, OpenAndRepair=false, ..., NoEncodingDialog=true)
  $doc = $word.Documents.Open(
    $InputPath,
    $false,
    $true,
    $false,
    $missing,
    $missing,
    $false,
    $missing,
    $missing,
    $missing,
    $missing,
    $false,
    $false,
    $missing,
    $true
  )
  # 17 = wdExportFormatPDF
  $doc.ExportAsFixedFormat($OutputPdf, 17)
  Write-Output "OK"
} finally {
  if ($doc -ne $null) {
    try { $doc.Close($false) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
  }
  if ($word -ne $null) {
    $newPids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $prePids -notcontains $_.Id })
    if ($newPids.Count -gt 0) {
      $remaining = 0
      try { $remaining = [int]$word.Documents.Count } catch { $remaining = 0 }
      if ($remaining -eq 0) {
        try { $word.Quit($false) } catch {}
      }
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
