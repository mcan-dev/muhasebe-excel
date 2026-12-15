# Muhasebe Asistanı – yeni bir bilgisayara kurulum (Windows 10/11).
# Bir kez çalıştırılır; tekrar çalıştırmak zararsızdır (eksik olanı tamamlar).
# Kullanım: kurulum.bat dosyasına çift tıklayın.
param(
    [string]$OrtamKlasoru = "C:\venvs\muhasebe",   # Python ortamı (kısa yol: OneDrive yolu pip için çok uzun)
    [string]$Model = "qwen3:8b",
    [switch]$KisayolYok,                           # masaüstü kısayolu oluşturma
    [switch]$Otomatik                              # soruları "evet" kabul et
)
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$Proje = Split-Path -Parent $PSScriptRoot
function Adim($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Tamam($m) { Write-Host "    [tamam] $m" -ForegroundColor Green }
function Uyari($m) { Write-Host "    [!] $m" -ForegroundColor Yellow }
function Sor($m) {
    if ($Otomatik) { return $true }
    $c = Read-Host "    $m (E/H)"
    return $c -match '^(e|E|evet|y)'
}

Write-Host "Muhasebe Asistanı kurulumu" -ForegroundColor White
Write-Host "Proje klasörü: $Proje"

# 1) Python 3.11 / 3.12
Adim "Python kontrol ediliyor"
$py = $null
foreach ($v in @("3.11", "3.12")) {
    try { & py "-$v" -c "import sys" 2>$null; if ($LASTEXITCODE -eq 0) { $py = @("py", "-$v"); break } } catch {}
}
if (-not $py) {
    Uyari "Python 3.11 bulunamadı. https://www.python.org/downloads/release/python-3119/ adresinden 'Windows installer (64-bit)' indirip kurun (kurulumda 'Add python.exe to PATH' kutusunu işaretleyin), sonra bu kurulumu tekrar çalıştırın."
    exit 1
}
Tamam ("Python bulundu: " + (& $py[0] $py[1] --version))

# 2) Python ortamı ve paketler
Adim "Python ortamı hazırlanıyor ($OrtamKlasoru)"
$pyOrtam = Join-Path $OrtamKlasoru "Scripts\python.exe"
if (-not (Test-Path $pyOrtam)) {
    & $py[0] $py[1] -m venv $OrtamKlasoru
    if ($LASTEXITCODE -ne 0) { throw "Python ortamı oluşturulamadı." }
}
& $pyOrtam -m pip install --upgrade pip --quiet --disable-pip-version-check
& $pyOrtam -m pip install -r (Join-Path $Proje "requirements.txt") --quiet --disable-pip-version-check
if ($LASTEXITCODE -ne 0) { throw "Paketler kurulamadı. İnternet bağlantısını kontrol edin; ortam klasörü yolu uzunsa kısa bir yol kullanın (varsayılan: C:\venvs\muhasebe)." }
& $pyOrtam -c "import streamlit, pandas, openpyxl, pdfplumber, docx, pycel, ollama"
if ($LASTEXITCODE -ne 0) { throw "Paket kontrolü başarısız." }
Tamam "Paketler kurulu"

# 3) Ollama ve yapay zekâ modeli
Adim "Yapay zekâ (Ollama) kontrol ediliyor"
$ollama = Get-Command ollama -ErrorAction SilentlyContinue
if (-not $ollama) {
    Uyari "Ollama kurulu değil. https://ollama.com/download adresinden Windows sürümünü indirip kurun (ya da: winget install Ollama.Ollama), sonra bu kurulumu tekrar çalıştırın."
    exit 1
}
Tamam "Ollama kurulu"
$liste = (& ollama list) -join "`n"
if ($liste -match [regex]::Escape($Model)) {
    Tamam "Model hazır: $Model"
} else {
    Uyari "Model ($Model) bu bilgisayarda yok. İndirmesi yaklaşık 5,2 GB'tır ve internet gerektirir (bir kez)."
    if (Sor "Şimdi indirilsin mi?") {
        & ollama pull $Model
        if ($LASTEXITCODE -ne 0) { throw "Model indirilemedi." }
        Tamam "Model indirildi"
    } else {
        Uyari "Model indirilmedi; sohbet çalışmaz. Sonra şu komutla indirebilirsiniz: ollama pull $Model"
    }
}

# 4) Taranmış PDF / fotoğraf için Windows Türkçe metin tanıma (OCR)
Adim "Türkçe metin tanıma (OCR) kontrol ediliyor"
try {
    $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
    $diller = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object { $_.LanguageTag }
    if ($diller -contains "tr" -or ($diller | Where-Object { $_ -like "tr*" })) { Tamam "Türkçe OCR var" }
    else { Uyari "Türkçe OCR dil paketi yok. Taranmış PDF/fotoğraf okumak için: Ayarlar > Saat ve dil > Dil > Türkçe > Dil seçenekleri > 'Optik karakter tanıma' indirin. (Word/PDF/Excel için gerekmez.)" }
} catch { Uyari "OCR kontrol edilemedi; taranmış belgeler okunamayabilir." }

# 5) Masaüstü kısayolu
if (-not $KisayolYok) {
    Adim "Masaüstü kısayolu oluşturuluyor"
    $masaustu = [Environment]::GetFolderPath("Desktop")
    $kabuk = New-Object -ComObject WScript.Shell
    $kisayol = $kabuk.CreateShortcut((Join-Path $masaustu "Muhasebe Asistanı.lnk"))
    $kisayol.TargetPath = Join-Path $Proje "Muhasebe Asistani.bat"
    $kisayol.WorkingDirectory = $Proje
    $kisayol.Description = "Muhasebe Asistanı (yerel)"
    $kisayol.Save()
    Tamam "Masaüstünde 'Muhasebe Asistanı' kısayolu var"
}

Write-Host "`nKurulum tamamlandı. Uygulamayı açmak için masaüstündeki 'Muhasebe Asistanı' kısayoluna (ya da proje klasöründeki 'Muhasebe Asistani.bat' dosyasına) çift tıklayın." -ForegroundColor Green
