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
$origVisible = $null
$origAutomationSecurity = $null
$origDisplayAlerts = $null
$origUpdateLinks = $null

try {
  $word = New-Object -ComObject Word.Application

  # Security hardening: force-disable VBA/macros BEFORE opening any untrusted file (msoAutomationSecurityForceDisable = 3)
  try {
    $origAutomationSecurity = $word.AutomationSecurity
    $word.AutomationSecurity = 3
  } catch {
    throw "Failed to enforce Word AutomationSecurity=3 (macros disabled); aborting conversion."
  }
  if ([int]$word.AutomationSecurity -ne 3) {
    throw "Word AutomationSecurity could not be locked to ForceDisable (3); aborting conversion."
  }

  try {
    $origVisible = $word.Visible
    if ($prePids.Count -eq 0) {
      $word.Visible = $false
    }
  } catch {}
  try {
    $origDisplayAlerts = $word.DisplayAlerts
    $word.DisplayAlerts = 0
  } catch {}
  try {
    $origUpdateLinks = $word.Options.UpdateLinksAtOpen
    $word.Options.UpdateLinksAtOpen = $false
    if ([bool]$word.Options.UpdateLinksAtOpen -ne $false) {
      throw "Word UpdateLinksAtOpen readback remained True."
    }
  } catch {
    throw "Failed to disable Word UpdateLinksAtOpen; aborting conversion."
  }

  # Open(FileName, ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false)
  try {
    $doc = $word.Documents.Open($InputPath, $false, $true, $false)
  } catch {
    $errMsg = "$($_.Exception.Message) $($_.Exception.InnerException.Message)"
    if ($errMsg -match 'Cannot convert|DISP_E_TYPEMISMATCH|0x80020005|0x80020008|Type mismatch|无法将.*转换为') {
      $pFile = [object]$InputPath
      $pConfirm = [object]$false
      $pReadOnly = [object]$true
      $pAddRecent = [object]$false
      $doc = $word.Documents.Open([ref]$pFile, [ref]$pConfirm, [ref]$pReadOnly, [ref]$pAddRecent)
    } else {
      throw
    }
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
    if ($origUpdateLinks -ne $null) {
      try { $word.Options.UpdateLinksAtOpen = $origUpdateLinks } catch {}
    }
    if ($origDisplayAlerts -ne $null) {
      try { $word.DisplayAlerts = $origDisplayAlerts } catch {}
    }
    if ($origAutomationSecurity -ne $null) {
      try { $word.AutomationSecurity = $origAutomationSecurity } catch {}
    }
    if ($origVisible -ne $null) {
      try { $word.Visible = $origVisible } catch {}
    }
    $newPids = @(Get-Process -Name WINWORD, wps -ErrorAction SilentlyContinue | Where-Object { $prePids -notcontains $_.Id })
    $remaining = -1
    try { $remaining = [int]$word.Documents.Count } catch { $remaining = -1 }
    # Only quit when no Word/WPS existed beforehand, exactly one new instance appeared, AND Documents.Count is verified 0
    if ($prePids.Count -eq 0 -and $newPids.Count -eq 1 -and $remaining -eq 0) {
      try { $word.Quit($false) } catch { try { $word.Quit() } catch {} }
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
