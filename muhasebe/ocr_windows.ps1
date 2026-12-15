# Windows'un yerleşik OCR motoruyla (Windows.Media.Ocr) görsellerdeki metni okur. Ağ bağlantısı kullanmaz.
# Kullanım: powershell -File ocr_windows.ps1 -Dil tr resim1.png resim2.png
# Çıktı: her görsel için "===SAYFA===" satırı ve ardından okunan satırlar (UTF-8).
param([string]$Dil = "tr", [Parameter(ValueFromRemainingArguments = $true)][string[]]$Dosyalar)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.IRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrResult, Windows.Foundation, ContentType = WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
        $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Bekle($islem, [Type]$tip) {
    $gorev = $asTaskGeneric.MakeGenericMethod($tip).Invoke($null, @($islem))
    $null = $gorev.Wait(-1)
    return $gorev.Result
}

$motor = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage([Windows.Globalization.Language]::new($Dil))
if ($null -eq $motor) { $motor = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
if ($null -eq $motor) { Write-Error "Windows OCR dili bulunamadı"; exit 2 }

foreach ($yol in $Dosyalar) {
    $dosya = Bekle ([Windows.Storage.StorageFile]::GetFileFromPathAsync((Resolve-Path $yol).Path)) ([Windows.Storage.StorageFile])
    $akis = Bekle ($dosya.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $cozucu = Bekle ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($akis)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $resim = Bekle ($cozucu.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $sonuc = Bekle ($motor.RecognizeAsync($resim)) ([Windows.Media.Ocr.OcrResult])
    Write-Output "===SAYFA==="
    foreach ($satir in $sonuc.Lines) { Write-Output $satir.Text }
    $akis.Dispose()
}
