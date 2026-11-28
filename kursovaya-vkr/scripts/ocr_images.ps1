# Распознаёт все PNG/JPG из папки встроенным OCR Windows (Windows.Media.Ocr) и пишет по одному .txt на картинку.
# Язык -Lang: по умолчанию ru-RU; для иноязычного текста en-US, de-DE, fr-FR и т. п. (должен быть установлен
# языковой пакет Windows с распознаванием текста). Рукописи и дореформенную орфографию OCR не читает:
# такие листы студент расшифровывает сам, неясное помечается «[нрзб.]», а не достраивается.
# Лимит Windows OCR — около 10 000 пикселей по высоте: длинные картинки сначала резать (extract_strips.py).
# Пример: powershell -NoProfile -ExecutionPolicy Bypass -File ocr_images.ps1 -InDir "C:\tmp\render" -OutDir "C:\tmp\ocr" -Lang ru-RU
# После OCR текст ОБЯЗАТЕЛЬНО сверить со страницей глазами: буквы (ä/ö/ü/ß, ё, й) и цифры путаются.

param(
  [Parameter(Mandatory=$true)][string]$InDir,
  [Parameter(Mandatory=$true)][string]$OutDir,
  [string]$Lang = 'ru-RU'
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.RandomAccessStreamReference, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($op, [Type]$t) { $m = $asTaskGeneric.MakeGenericMethod($t); $task = $m.Invoke($null, @($op)); $task.Wait(); $task.Result }

New-Item -ItemType Directory -Force $OutDir | Out-Null
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage([Windows.Globalization.Language]::new($Lang))
if ($null -eq $engine) { throw "OCR language $Lang not available" }

Get-ChildItem -Path (Join-Path $InDir '*') -Include *.png,*.jpg,*.jpeg | Sort-Object Name | ForEach-Object {
  $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($_.FullName)) ([Windows.Storage.StorageFile])
  $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
  $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
  $bmp = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
  $res = Await ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
  $lines = ($res.Lines | ForEach-Object { $_.Text }) -join "`n"
  [System.IO.File]::WriteAllText((Join-Path $OutDir ($_.BaseName + '.txt')), $lines, (New-Object System.Text.UTF8Encoding($false)))
  $bmp.Dispose(); $stream.Dispose()
  "{0}  {1}x{2}  chars={3}" -f $_.Name, $decoder.PixelWidth, $decoder.PixelHeight, $lines.Length
}
