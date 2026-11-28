# Рендерит выбранные страницы PDF в PNG средствами Windows (Windows.Data.Pdf), чтобы посмотреть страницу глазами
# (скан, колонтитул с печатным номером, таблица, формула) или подать картинку на OCR.
# Пути передавать с обратными слешами (C:\...): WinRT не принимает прямые.
# Пример: powershell -NoProfile -ExecutionPolicy Bypass -File render_pdf_pages.ps1 -Src "C:\src\book.pdf" -Prefix book -Pages "15,16,17" -Width 1200 -OutDir "C:\tmp\render"
# Номера страниц здесь — страницы PDF (не печатные). Не Windows: pdftoppm -f N -l N -png file.pdf out

param(
  [Parameter(Mandatory=$true)][string]$Src,
  [Parameter(Mandatory=$true)][string]$Prefix,
  [Parameter(Mandatory=$true)][string]$Pages,
  [int]$Width = 800,
  [string]$OutDir = (Join-Path $env:TEMP 'render_pdf_pages')
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($op, [Type]$t) { $m = $asTaskGeneric.MakeGenericMethod($t); $task = $m.Invoke($null, @($op)); $task.Wait(); $task.Result }
$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]
function AwaitAction($op) { $task = $asTaskAction.Invoke($null, @($op)); $task.Wait() }
$outDir = $OutDir
"папка для картинок: $outDir"
New-Item -ItemType Directory -Force $outDir | Out-Null
$folder = Await ([Windows.Storage.StorageFolder]::GetFolderFromPathAsync($outDir)) ([Windows.Storage.StorageFolder])
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Src)) ([Windows.Storage.StorageFile])
$doc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
"total pages: $($doc.PageCount)"
foreach ($p in ($Pages -split ',')) {
  $n = [int]$p
  if ($n -lt 1 -or $n -gt $doc.PageCount) { continue }
  $page = $doc.GetPage($n - 1)
  $name = "{0}_p{1:D3}.png" -f $Prefix, $n
  $out = Await ($folder.CreateFileAsync($name, [Windows.Storage.CreationCollisionOption]::ReplaceExisting)) ([Windows.Storage.StorageFile])
  $stream = Await ($out.OpenAsync([Windows.Storage.FileAccessMode]::ReadWrite)) ([Windows.Storage.Streams.IRandomAccessStream])
  $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
  $opts.DestinationWidth = $Width
  AwaitAction ($page.RenderToStreamAsync($stream, $opts))
  $stream.Dispose()
  "$name  size=$($page.Size.Width)x$($page.Size.Height)"
}
