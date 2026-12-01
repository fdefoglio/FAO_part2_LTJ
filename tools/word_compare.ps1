# word_compare.ps1 - tracked-changes review copy: version 0 against the delivered version, through Word.
# Usage (from the report folder, Windows PowerShell 5.1):
#   powershell -NoProfile -File ..\_tools\word_compare.ps1 -Original WORK\REF<epoch>_<short>.docx -Revised WORK\WORD\vNN.docx -Out DELIVERY\REVIEW_TRACKED\<short>_TRACKED_v0_vs_vNN.docx
# Word comparison, word level, text only (formatting comparison off), author "Editor".
# The three Word settings below are what keeps the SAVE fast (1 s instead of 2 h+ on FAO27112026):
# repagination off, Draft view, markup hidden before SaveAs2. Do not remove them.
# Starts its own hidden Word instance and quits only that one; never kills other Word windows.
param(
  [Parameter(Mandatory)][string]$Original,
  [Parameter(Mandatory)][string]$Revised,
  [Parameter(Mandatory)][string]$Out,
  [string]$Author = "Editor"
)
$ErrorActionPreference = "Stop"
$Original = (Resolve-Path $Original).Path
$Revised  = (Resolve-Path $Revised).Path
$outDir = Split-Path -Parent ([IO.Path]::GetFullPath($Out))
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }
$Out = Join-Path (Resolve-Path $outDir).Path (Split-Path -Leaf $Out)
function L($m) { Write-Host ("{0} {1}" -f (Get-Date -Format HH:mm:ss), $m) }
$word = New-Object -ComObject Word.Application
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  foreach ($o in "Pagination", "SaveInterval") { try { $word.Options.$o = 0 } catch { L "option $o not set" } }
  $d1 = $word.Documents.Open($Original, $false, $true, $false)
  $d2 = $word.Documents.Open($Revised,  $false, $true, $false)
  L "opened"
  # destination 2 = new document; granularity 1 = word level; compareFormatting = $false
  $cmp = $word.CompareDocuments($d1, $d2, 2, 1, $false, $true, $true, $true, $true, $true, $true, $true, $true, $true, $Author, $false)
  $n = $cmp.Revisions.Count
  L "compared, revisions=$n"
  $cmp.ActiveWindow.View.Type = 3                       # Draft
  $cmp.ActiveWindow.View.ShowRevisionsAndComments = $false
  $cmp.SaveAs2($Out, 16)                                # wdFormatXMLDocument
  L "saved $Out"
  "REVISIONS=$n"
}
finally { try { $word.Quit(0) } catch {} }
