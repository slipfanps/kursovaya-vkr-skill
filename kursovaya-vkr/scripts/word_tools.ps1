# Word через COM (только Windows с установленным Microsoft Word): статистика и экспорт в PDF.
# Зачем: число страниц и вёрстку видит только Word; PDF нужен, чтобы посмотреть страницы глазами
# (render_pdf_pages.ps1) после каждой правки.
#
# ВАЖНО: перед запуском попросить пользователя ЗАКРЫТЬ Word. COM-сеанс может закрыть или заблокировать
# открытый у пользователя документ. Документ открывается только для чтения и закрывается без сохранения.
#
# Примеры:
#   powershell -NoProfile -ExecutionPolicy Bypass -File word_tools.ps1 -Doc "C:\work\kursovaya.docx" -Stats
#   powershell -NoProfile -ExecutionPolicy Bypass -File word_tools.ps1 -Doc "C:\work\kursovaya.docx" -Pdf "C:\tmp\kursovaya.pdf"
#   (оба ключа можно дать вместе; -Json "C:\tmp\stats.json" — записать статистику в файл)
param(
  [Parameter(Mandatory=$true)][string]$Doc,
  [string]$Pdf,
  [switch]$Stats,
  [string]$Json
)
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  $d = $w.Documents.Open($Doc, $false, $true, $false)
  if ($Stats -or $Json) {
    $s = [ordered]@{
      Pages = $d.ComputeStatistics(2); Words = $d.ComputeStatistics(0); Characters = $d.ComputeStatistics(3)
      CharactersWithSpaces = $d.ComputeStatistics(5); Paragraphs = $d.ComputeStatistics(4); Lines = $d.ComputeStatistics(1)
    }
    $s | Format-Table -AutoSize | Out-String | Write-Output
    if ($Json) { $s | ConvertTo-Json | Out-File -Encoding ascii $Json }
  }
  if ($Pdf) {
    $d.SaveAs2($Pdf, 17)
    "PDF: $Pdf (страниц: $($d.ComputeStatistics(2)))"
  }
  $d.Close(0)
}
finally {
  $w.Quit()
}
