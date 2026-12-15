# Projeyi başka bilgisayara taşımak için tek bir zip dosyası yapar (önbellek ve geçici dosyalar hariç).
# Kullanım: paketle.bat dosyasına çift tıklayın. Zip masaüstüne yazılır.
param([string]$Hedef = "")
$ErrorActionPreference = "Stop"
$Proje = Split-Path -Parent $PSScriptRoot
if (-not $Hedef) { $Hedef = Join-Path ([Environment]::GetFolderPath("Desktop")) "MuhasebeAsistani.zip" }
$gecici = Join-Path $env:TEMP ("muhasebe_paket_" + [guid]::NewGuid().ToString("N"))
$kok = Join-Path $gecici "MuhasebeAsistani"
New-Item -ItemType Directory -Force $kok | Out-Null
$haric = @("__pycache__", "cikti", "venv")
# Gizli klasörler (.git, önbellekler, araç ayarları) pakete girmez; yalnızca uygulama ayarı (.streamlit) girer.
function Test-PaketDisi($oge) {
    ($haric -contains $oge.Name) -or ($oge.PSIsContainer -and $oge.Name.StartsWith(".") -and $oge.Name -ne ".streamlit")
}
Get-ChildItem -LiteralPath $Proje -Force | Where-Object { -not (Test-PaketDisi $_) } | ForEach-Object {
    Copy-Item -LiteralPath $_.FullName -Destination $kok -Recurse -Force
}
Get-ChildItem -LiteralPath $kok -Recurse -Directory -Force | Where-Object { $haric -contains $_.Name } |
    Remove-Item -Recurse -Force
if (Test-Path $Hedef) { Remove-Item -LiteralPath $Hedef -Force }
Compress-Archive -Path $kok -DestinationPath $Hedef
Remove-Item -LiteralPath $gecici -Recurse -Force
Write-Host "Paket hazır: $Hedef" -ForegroundColor Green
