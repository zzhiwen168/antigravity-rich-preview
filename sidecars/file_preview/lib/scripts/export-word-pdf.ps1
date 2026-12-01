param(
  [Parameter(Mandatory=$true)][string]$InputPath,
  [Parameter(Mandatory=$true)][string]$OutputPdf
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$outDir = Split-Path -Parent $OutputPdf
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

$prePids = @(Get-Process -Name WINWORD, wps -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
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

  # Open(FileName, ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false)
  # Avoid [Type]::Missing in late-bound PowerShell COM (Variant parameters reject [Type]::Missing with bool coercion errors).
  try {
    $doc = $word.Documents.Open($InputPath, $false, $true, $false)
  } catch {
    # Fallback for strict early-bound Office PIA signatures requiring [ref][object]
    $pFile = [object]$InputPath
    $pConfirm = [object]$false
    $pReadOnly = [object]$true
    $pAddRecent = [object]$false
    $doc = $word.Documents.Open([ref]$pFile, [ref]$pConfirm, [ref]$pReadOnly, [ref]$pAddRecent)
  }

  # 17 = wdExportFormatPDF
  $doc.ExportAsFixedFormat($OutputPdf, 17)
  Write-Output "OK"
} finally {
  if ($doc -ne $null) {
    try { $doc.Close($false) } catch { try { $pSave = [object]0; $doc.Close([ref]$pSave) } catch {} }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
  }
  if ($word -ne $null) {
    $newPids = @(Get-Process -Name WINWORD, wps -ErrorAction SilentlyContinue | Where-Object { $prePids -notcontains $_.Id })
    if ($newPids.Count -gt 0) {
      $remaining = 0
      try { $remaining = [int]$word.Documents.Count } catch { $remaining = 0 }
      if ($remaining -eq 0) {
        try { $word.Quit($false) } catch { try { $word.Quit() } catch {} }
      }
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
