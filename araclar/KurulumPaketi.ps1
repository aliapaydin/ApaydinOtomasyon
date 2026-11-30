# Apaydın Otomasyon - fabrika kurulum paketini hazırlar.
# Önce SurumHazirla.vbs çalıştırılmış olmalıdır (dagitim\<sürüm>\ altında .accde ve .accdb).
# Kullanım:  powershell -ExecutionPolicy Bypass -File araclar\KurulumPaketi.ps1 [-Surum 3.5.2] [-Kilavuz yol.pdf]
# Çıktı:     dagitim\<sürüm>\ApaydinOtomasyon_Kurulum_<sürüm>.zip
# Geliştirici anahtarı (*.anahtar) pakete asla girmez.
param([string]$Surum, [string]$Kilavuz)
$ErrorActionPreference = 'Stop'
$kok = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)

if (-not $Surum) {
    $m = Select-String -Path "$kok\kaynak\vba\modOrtak.bas" -Pattern 'URUN_SURUM\s+As\s+String\s*=\s*"([^"]+)"' | Select-Object -First 1
    if (-not $m) { throw 'URUN_SURUM bulunamadı' }
    $Surum = $m.Matches[0].Groups[1].Value
}
$dagitim = "$kok\dagitim\$Surum"
foreach ($f in 'ApaydinOtomasyon.accde', 'ApaydinOtomasyon.accdb') {
    if (-not (Test-Path "$dagitim\$f")) { throw "$dagitim\$f yok. Önce SurumHazirla.vbs'yi çalıştırın." }
}
if (-not $Kilavuz) { $Kilavuz = "$kok\docs\kilavuz\Apaydin_Otomasyon_Kilavuz.pdf" }

$ad = "ApaydinOtomasyon_Kurulum_$Surum"
$gecici = Join-Path $env:TEMP "apaydin_paket_$([guid]::NewGuid().ToString('N'))"
$p = "$gecici\$ad"
$k = "$p\_kurulum"
New-Item -ItemType Directory -Path "$k\program", "$k\Gorseller", "$k\ornek" | Out-Null

Copy-Item "$kok\araclar\kurulum\KURULUM.bat" $p
Copy-Item "$kok\araclar\kurulum\Kurulum.ps1" $k
Set-Content -Path "$k\surum.txt" -Value $Surum -Encoding ASCII
Copy-Item "$dagitim\ApaydinOtomasyon.accde", "$dagitim\ApaydinOtomasyon.accdb" "$k\program"
Copy-Item "$kok\Gorseller\*" "$k\Gorseller" -Recurse
Copy-Item "$kok\ornek\ApaydinVeri_ornek.accdb" "$k\ornek"
if (Test-Path $Kilavuz) { Copy-Item $Kilavuz $p } else { Write-Warning "Kılavuz PDF bulunamadı: $Kilavuz (paket kılavuzsuz hazırlanıyor)" }

$anahtar = @(Get-ChildItem $p -Recurse -Filter '*.anahtar')
if ($anahtar.Count -gt 0) { Remove-Item $gecici -Recurse -Force; throw 'Pakette geliştirici anahtarı bulundu; durduruldu.' }

$zip = "$dagitim\$ad.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::CreateFromDirectory($p, $zip, [IO.Compression.CompressionLevel]::Optimal, $true)
Remove-Item $gecici -Recurse -Force
Write-Host "Hazır: $zip  ($([math]::Round((Get-Item $zip).Length / 1MB, 1)) MB)"
