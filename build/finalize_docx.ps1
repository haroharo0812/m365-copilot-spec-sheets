# Word COM で目次フィールドを更新して保存し、必要なら PDF を書き出す
param(
  [Parameter(Mandatory = $true)][string]$Path,
  [string]$Pdf = ""
)
$full = (Resolve-Path $Path).Path
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  $doc = $w.Documents.Open($full, $false, $false)
  for ($i = 0; $i -lt 2; $i++) {
    try { $doc.TablesOfContents.Item(1).Update() | Out-Null } catch { Write-Output "toc-update skipped: $($_.Exception.Message)" }
    try { $doc.Fields.Update() | Out-Null } catch { Write-Output "field-update skipped: $($_.Exception.Message)" }
  }
  try { $doc.Repaginate() } catch { Write-Output "repaginate skipped" }
  $doc.Save()
  try {
    $pages = $doc.ComputeStatistics(2)
    $words = $doc.ComputeStatistics(0)
    Write-Output ("pages={0} words={1} tables={2}" -f $pages, $words, $doc.Tables.Count)
  } catch { Write-Output "stats skipped" }
  if ($Pdf -ne "") {
    try { $doc.ExportAsFixedFormat($Pdf, 17); Write-Output ("pdf={0}" -f $Pdf) }
    catch { Write-Output "pdf export failed: $($_.Exception.Message)" }
  }
  $doc.Close(0)
} catch {
  Write-Output "ERR: $($_.Exception.Message)"
} finally {
  $w.Quit()
}
