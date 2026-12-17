param([string]$In, [string]$Out, [string]$Pdf)
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($In, $false, $false)
    $doc.Fields.Update() | Out-Null
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) { $toc.UpdatePageNumbers() | Out-Null }
    $doc.SaveAs2($Out, 16)
    $doc.SaveAs2($Pdf, 17)
    "pages: " + $doc.ComputeStatistics(2)
    "tocs: " + $doc.TablesOfContents.Count
    $doc.Close($false)
} finally {
    $word.Quit()
}
