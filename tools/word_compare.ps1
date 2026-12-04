# word_compare.ps1 - tracked-changes copy: version 0 against the delivered version, through Word.
# Usage (from the report folder, Windows PowerShell 5.1):
#   powershell -NoProfile -File ..\_tools\word_compare.ps1 -Original WORK\REF<epoch>_<short>.docx -Revised WORK\WORD\vNN.docx -Out DELIVERY\REVIEW_TRACKED\<short>_TRACKED_v0_vs_vNN.docx [-Unwrap]
# Word comparison, word level, text only (formatting comparison off), author "Editor".
# The three Word settings below are what keeps the SAVE fast (1 s instead of 2 h+ on FAO27112026):
# repagination off, Draft view, markup hidden before SaveAs2. Do not remove them.
# Starts its own hidden Word instance and quits only that one; never kills other Word windows.
# -Unwrap (retro row 18, VGGT D106): text boxes are unwrapped into ordinary paragraphs (unwrap_textboxes.py) in temp
#   copies of both inputs before the compare. Use it when the coverage check found text boxes.
# Writes <Out>.json beside the copy (retro row 17): sha256 of -Original and -Revised (the files given, not the temp
#   copies) and the revision count. package_delivery.py --tracked refuses unless the Revised hash is the delivered file's.
param(
  [Parameter(Mandatory)][string]$Original,
  [Parameter(Mandatory)][string]$Revised,
  [Parameter(Mandatory)][string]$Out,
  [string]$Author = "Editor",
  [switch]$Unwrap
)
$ErrorActionPreference = "Stop"
$Original = (Resolve-Path $Original).Path
$Revised  = (Resolve-Path $Revised).Path
$outDir = Split-Path -Parent ([IO.Path]::GetFullPath($Out))
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }
$Out = Join-Path (Resolve-Path $outDir).Path (Split-Path -Leaf $Out)
function L($m) { Write-Host ("{0} {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$inOrig = $Original; $inRev = $Revised; $tmp = $null
if ($Unwrap) {
  $tmp = Join-Path ([IO.Path]::GetTempPath()) ("wcmp_" + [guid]::NewGuid().ToString("N"))
  New-Item -ItemType Directory -Path $tmp | Out-Null
  $py = Join-Path $PSScriptRoot "unwrap_textboxes.py"
  $inOrig = Join-Path $tmp "original_unwrapped.docx"; $inRev = Join-Path $tmp "revised_unwrapped.docx"
  & python -I -X utf8 $py $Original $inOrig
  if ($LASTEXITCODE -ne 0) { throw "unwrap_textboxes.py failed on $Original" }
  & python -I -X utf8 $py $Revised $inRev
  if ($LASTEXITCODE -ne 0) { throw "unwrap_textboxes.py failed on $Revised" }
}
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  foreach ($o in "Pagination", "SaveInterval") { try { $word.Options.$o = 0 } catch { L "option $o not set" } }
  $d1 = $word.Documents.Open($inOrig, $false, $true, $false)
  $d2 = $word.Documents.Open($inRev,  $false, $true, $false)
  L "opened"
  # destination 2 = new document; granularity 1 = word level; compareFormatting = $false
  $cmp = $word.CompareDocuments($d1, $d2, 2, 1, $false, $true, $true, $true, $true, $true, $true, $true, $true, $true, $Author, $false)
  $n = $cmp.Revisions.Count
  L "compared, revisions=$n"
  $cmp.ActiveWindow.View.Type = 3                       # Draft
  $cmp.ActiveWindow.View.ShowRevisionsAndComments = $false
  $cmp.SaveAs2($Out, 16)                                # wdFormatXMLDocument
  L "saved $Out"
  $side = [ordered]@{
    original = $Original; original_sha256 = (Get-FileHash -Algorithm SHA256 $Original).Hash.ToLower()
    revised = $Revised; revised_sha256 = (Get-FileHash -Algorithm SHA256 $Revised).Hash.ToLower()
    revisions = $n; unwrapped = [bool]$Unwrap; written = (Get-Date -Format s)
  }
  [IO.File]::WriteAllText("$Out.json", ($side | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))
  L "sidecar $Out.json"
  "REVISIONS=$n"
}
finally {
  try { $word.Quit(0) } catch {}
  if ($tmp) { Remove-Item -Recurse -Force -LiteralPath $tmp -ErrorAction SilentlyContinue }
}
