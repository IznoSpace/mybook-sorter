<#
.SYNOPSIS
  MyBook (D:) hoard-drive sorter — rule-sorts the easy 80%, leaves judgment calls alone.

.DESCRIPTION
  Three modes, always in this order:
    -Plan   Scan the scoped areas of the drive and write a plan CSV. NO changes made.
    -Apply  Execute the newest plan (only rows marked AUTO). Every move is written to an
            undo log first, so everything is reversible. Files are MOVED (same drive =
            instant rename), never copied, never deleted.
    -Undo   Replay the newest undo log in reverse — puts every file back where it was.

  Sorting rules (precedence order):
    1. SENSITIVE keywords  -> PERSONAL\_Sensitive-REVIEW  (bitlocker, paycheck, ssn, ...)
    2. Business keywords   -> BUSINESS\Iznozy | BUSINESS\ROA | BUSINESS\Billing-Estimates
    3. Course keywords     -> COURSES
    4. Brand keywords      -> BUSINESS\Brand-Assets
    5. Extension rules     -> SOFTWARE\Installers | SOFTWARE\WordPress | MEDIA\{Audio,Video,Images}
    6. Everything else     -> REVIEW (left in place, listed in the plan for Rey to decide)

  Folders are treated as whole units — classified by folder NAME only, moved intact or
  marked REVIEW. The script never reaches inside a project folder and scatters it.

  Scope (what it touches): loose files at D:\ root, plus the contents of:
    1.HD Desktop, 2.HD Documents, 3.HD Pictures, 4.HD Videos,
    Sorting vault\1.Organize Folder For Better Management!!!!!!!!!!!
  It NEVER touches: Vault (already organized), _SORTED, $RECYCLE.BIN, System Volume Information.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\Sort-MyBook.ps1 -Plan
  powershell -ExecutionPolicy Bypass -File .\Sort-MyBook.ps1 -Apply
  powershell -ExecutionPolicy Bypass -File .\Sort-MyBook.ps1 -Undo
#>

[CmdletBinding()]
param(
  [switch]$Plan,
  [switch]$Apply,
  [switch]$Undo,
  [string]$Root = "D:\",
  [string]$PlanFile = ""   # optional: apply a specific plan csv instead of the newest
)

$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------- paths ----
$SortedRoot = Join-Path $Root "_SORTED"
$LogDir     = Join-Path $SortedRoot "_logs"

$ScopeDirs = @(
  (Join-Path $Root "1.HD Desktop"),
  (Join-Path $Root "2.HD Documents"),
  (Join-Path $Root "3.HD Pictures"),
  (Join-Path $Root "4.HD Videos"),
  (Join-Path $Root "Sorting vault\1.Organize Folder For Better Management!!!!!!!!!!!")
)

$NeverTouch = @("_SORTED", "Vault", "Sorting vault", "1.HD Desktop", "2.HD Documents",
                "3.HD Pictures", "4.HD Videos", "`$RECYCLE.BIN", "System Volume Information")

# ------------------------------------------------------------- rule sets ----
# checked against the lowercase file/folder name; first match wins
$Rules = @(
  @{ Cat = "PERSONAL\_Sensitive-REVIEW"; Why = "sensitive keyword";
     Kw = @("bitlocker","recovery key","paycheck","paystub","pay stub","w-2","w2 ","ssn",
            "passport","eligibilityresults","bank statement","tax return") },
  @{ Cat = "BUSINESS\Iznozy"; Why = "iznozy keyword";
     Kw = @("iznozy","izno ","iznolab","iznobase","hostnozy") },
  @{ Cat = "BUSINESS\ROA"; Why = "restoration/ROA keyword";
     Kw = @("restoration","resofam","care program","care 360","care360","careone","dryout",
            "drylog","water resto","remediation","abatement","xactimate","adjuster",
            "biocide","dehumidifier","iicrc","mold report") },
  @{ Cat = "BUSINESS\Billing-Estimates"; Why = "billing/estimate keyword";
     Kw = @("invoice","estimate","billing","quote sheet","proposal ") },
  @{ Cat = "COURSES"; Why = "course keyword";
     Kw = @("course","udemy","freecourseweb","masterclass","tutorial","training","ce_",
            "hr post licensing","syllabus") },
  @{ Cat = "BUSINESS\Brand-Assets"; Why = "brand/logo keyword";
     Kw = @("logo","brand","dall","icon pack","banner","artboard","mockup") }
)

$ExtRules = @{
  # installers / disk images
  ".exe" = "SOFTWARE\Installers"; ".msi" = "SOFTWARE\Installers"; ".iso" = "SOFTWARE\Installers"
  # media
  ".mp3" = "MEDIA\Audio"; ".wav" = "MEDIA\Audio"; ".flac" = "MEDIA\Audio"; ".m4a" = "MEDIA\Audio"
  ".mp4" = "MEDIA\Video"; ".mov" = "MEDIA\Video"; ".avi" = "MEDIA\Video"; ".mkv" = "MEDIA\Video"; ".webm" = "MEDIA\Video"; ".focusee" = "MEDIA\Video"
  ".png" = "MEDIA\Images"; ".jpg" = "MEDIA\Images"; ".jpeg" = "MEDIA\Images"; ".webp" = "MEDIA\Images"; ".gif" = "MEDIA\Images"; ".svg" = "MEDIA\Images"; ".psd" = "MEDIA\Images"; ".ai" = "MEDIA\Images"; ".heic" = "MEDIA\Images"
}

# zip archives whose NAME suggests a WordPress plugin/theme
$WpZipKw = @("plugin","theme","wp-","wp_","-pro","dokan","wolmart","brizy","elementor",
             "adminify","security-ninja","webhooks","admin-columns")

function Get-Classification {
  param([string]$Name, [bool]$IsFolder)
  $n = $Name.ToLowerInvariant()

  foreach ($r in $Rules) {
    foreach ($k in $r.Kw) {
      if ($n.Contains($k)) { return @{ Cat = $r.Cat; Why = "$($r.Why) '$k'" } }
    }
  }
  if ($IsFolder) { return $null }   # unmatched folders -> REVIEW

  $ext = [System.IO.Path]::GetExtension($n)
  if ($ext -eq ".zip" -or $ext -eq ".rar" -or $ext -eq ".7z") {
    foreach ($k in $WpZipKw) {
      if ($n.Contains($k)) { return @{ Cat = "SOFTWARE\WordPress"; Why = "wp-zip keyword '$k'" } }
    }
    return $null                     # unmatched archives -> REVIEW
  }
  if ($ExtRules.ContainsKey($ext)) {
    return @{ Cat = $ExtRules[$ext]; Why = "extension $ext" }
  }
  return $null                       # everything else -> REVIEW
}

function Get-ScopedItems {
  $items = @()
  # loose FILES at drive root only (never root folders except via ScopeDirs)
  $items += Get-ChildItem -LiteralPath $Root -File -Force -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -ne "desktop.ini" }
  # contents (files + first-level folders) of each scope dir
  foreach ($d in $ScopeDirs) {
    if (Test-Path -LiteralPath $d) {
      $items += Get-ChildItem -LiteralPath $d -Force -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -ne "desktop.ini" -and $_.Name -notin $NeverTouch }
    }
  }
  return $items
}

function New-PlanRows {
  $rows = @()
  $seen = @{}   # for duplicate detection: basename-without-(n) + size
  foreach ($it in Get-ScopedItems) {
    $isFolder = $it.PSIsContainer
    $sizeMB = if ($isFolder) { "" } else { [math]::Round($it.Length / 1MB, 2) }
    $cls = Get-Classification -Name $it.Name -IsFolder $isFolder

    $dupNote = ""
    if (-not $isFolder) {
      $baseKey = ($it.BaseName -replace '\s*\(\d+\)\s*$','').ToLowerInvariant() + "|" + $it.Length
      if ($seen.ContainsKey($baseKey)) { $dupNote = "possible duplicate of: $($seen[$baseKey])" }
      else { $seen[$baseKey] = $it.Name }
    }

    if ($null -ne $cls) {
      $dest = Join-Path (Join-Path $SortedRoot $cls.Cat) $it.Name
      $rows += [pscustomobject]@{
        Action = "AUTO"; Type = ($(if ($isFolder) {"Folder"} else {"File"}))
        Source = $it.FullName; SizeMB = $sizeMB
        Category = $cls.Cat; Destination = $dest
        Reason = $cls.Why; Note = $dupNote
      }
    } else {
      $rows += [pscustomobject]@{
        Action = "REVIEW"; Type = ($(if ($isFolder) {"Folder"} else {"File"}))
        Source = $it.FullName; SizeMB = $sizeMB
        Category = ""; Destination = ""
        Reason = "no confident rule match — Rey decides"; Note = $dupNote
      }
    }
  }
  return $rows
}

function Resolve-Collision {
  param([string]$Dest)
  if (-not (Test-Path -LiteralPath $Dest)) { return $Dest }
  $dir  = Split-Path $Dest -Parent
  $base = [System.IO.Path]::GetFileNameWithoutExtension($Dest)
  $ext  = [System.IO.Path]::GetExtension($Dest)
  $i = 2
  while ($true) {
    $cand = Join-Path $dir "$base ($i)$ext"
    if (-not (Test-Path -LiteralPath $cand)) { return $cand }
    $i++
  }
}

# ------------------------------------------------------------------ main ----
if (-not ($Plan -or $Apply -or $Undo)) {
  Write-Host "Pick a mode: -Plan (safe scan), -Apply (execute newest plan), -Undo (reverse newest apply)."
  exit 1
}

New-Item -ItemType Directory -Force -Path $LogDir | Out-Null
$stamp = Get-Date -Format "yyyyMMdd-HHmmss"

if ($Plan) {
  $rows = New-PlanRows
  $planPath = Join-Path $LogDir "plan-$stamp.csv"
  $rows | Export-Csv -LiteralPath $planPath -NoTypeInformation -Encoding UTF8
  $auto = @($rows | Where-Object Action -eq "AUTO")
  $rev  = @($rows | Where-Object Action -eq "REVIEW")
  Write-Host "PLAN written: $planPath"
  Write-Host ("  AUTO   : {0} items ({1} files, {2} folders)" -f $auto.Count,
    @($auto | Where-Object Type -eq "File").Count, @($auto | Where-Object Type -eq "Folder").Count)
  Write-Host ("  REVIEW : {0} items left in place for Rey" -f $rev.Count)
  Write-Host ""
  Write-Host "AUTO by category:"
  $auto | Group-Object Category | Sort-Object Count -Descending |
    ForEach-Object { Write-Host ("  {0,4}  {1}" -f $_.Count, $_.Name) }
}

if ($Apply) {
  if ($PlanFile) { $planPath = $PlanFile }
  else {
    $latest = Get-ChildItem -LiteralPath $LogDir -Filter "plan-*.csv" | Sort-Object Name -Descending | Select-Object -First 1
    if (-not $latest) { Write-Host "No plan found — run -Plan first."; exit 1 }
    $planPath = $latest.FullName
  }
  $rows = Import-Csv -LiteralPath $planPath | Where-Object Action -eq "AUTO"
  $undoPath = Join-Path $LogDir "undo-$stamp.csv"
  "Moved,Original" | Out-File -LiteralPath $undoPath -Encoding UTF8
  $ok = 0; $fail = 0
  foreach ($r in $rows) {
    try {
      if (-not (Test-Path -LiteralPath $r.Source)) { continue }   # already moved / gone
      $destDir = Split-Path $r.Destination -Parent
      New-Item -ItemType Directory -Force -Path $destDir | Out-Null
      $dest = Resolve-Collision -Dest $r.Destination
      Move-Item -LiteralPath $r.Source -Destination $dest
      # append to undo log immediately after each successful move
      ('"' + $dest.Replace('"','""') + '","' + $r.Source.Replace('"','""') + '"') |
        Out-File -LiteralPath $undoPath -Encoding UTF8 -Append
      $ok++
    } catch {
      $fail++
      Write-Host "FAILED: $($r.Source) -> $($r.Destination) : $($_.Exception.Message)"
    }
  }
  Write-Host "APPLY done from $planPath"
  Write-Host "  moved: $ok   failed: $fail"
  Write-Host "  undo log: $undoPath   (run -Undo to reverse)"
}

if ($Undo) {
  $latest = Get-ChildItem -LiteralPath $LogDir -Filter "undo-*.csv" | Sort-Object Name -Descending | Select-Object -First 1
  if (-not $latest) { Write-Host "No undo log found."; exit 1 }
  $moves = Import-Csv -LiteralPath $latest.FullName
  [array]::Reverse($moves)
  $ok = 0; $fail = 0
  foreach ($m in $moves) {
    try {
      if (-not (Test-Path -LiteralPath $m.Moved)) { continue }
      $origDir = Split-Path $m.Original -Parent
      New-Item -ItemType Directory -Force -Path $origDir | Out-Null
      Move-Item -LiteralPath $m.Moved -Destination (Resolve-Collision -Dest $m.Original)
      $ok++
    } catch { $fail++; Write-Host "FAILED undo: $($m.Moved) : $($_.Exception.Message)" }
  }
  Write-Host "UNDO done from $($latest.Name)   restored: $ok   failed: $fail"
}
