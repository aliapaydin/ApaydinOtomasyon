# Apaydın Otomasyon - fabrika kurulumu
# KURULUM.bat tarafından çalıştırılır. Bu dosya kurulum paketindeki _kurulum klasöründe durur.
#
# Yaptıkları:
#   1. Bilgisayardaki Access'i (tam sürüm ya da ücretsiz Runtime) ve bit sayısını bulur.
#      64 bit Access -> ApaydinOtomasyon.accde, 32 bit Access -> ApaydinOtomasyon.accdb
#   2. Programı seçilen klasöre kopyalar (varsayılan C:\ApaydinOtomasyon).
#      Klasörde kurulum varsa eski program dosyasını Yedek'e alır; Veri klasörüne dokunmaz.
#   3. İsteğe bağlı: elinizdeki yedek veri dosyasını Veri\ApaydinVeri.accdb olarak koyar.
#   4. Klasörü Access'in güvenilen konumlarına ekler, internetten inme işaretini kaldırır.
#   5. Masaüstüne "Apaydın Otomasyon" kısayolu koyar.
# Geliştirici anahtarı paketle gelmez ve kurulum klasörüne yazılmaz.

$ErrorActionPreference = 'Stop'
$paket = Split-Path -Parent $MyInvocation.MyCommand.Path
try { $Host.UI.RawUI.WindowTitle = 'Apaydın Otomasyon - Kurulum' } catch {}

function Baslik([string]$t) { Write-Host ''; Write-Host "  $t" -ForegroundColor Yellow }
function Bilgi([string]$t)  { Write-Host "    $t" }
function Tamam([string]$t)  { Write-Host "    [OK] $t" -ForegroundColor Green }
function Uyari([string]$t)  { Write-Host "    [!] $t" -ForegroundColor Red }
function Bitir([int]$kod) {
    Write-Host ''
    [void](Read-Host '  Pencereyi kapatmak için Enter tuşuna basın')
    exit $kod
}
function Sor([string]$soru, [bool]$varsayilanEvet) {
    $ek = if ($varsayilanEvet) { '(E/h)' } else { '(e/H)' }
    $c = (Read-Host "    $soru $ek").Trim().ToLower()
    if ($c -eq '') { return $varsayilanEvet }
    return ($c -eq 'e' -or $c -eq 'evet' -or $c -eq 'y')
}

$surum = '?'
if (Test-Path (Join-Path $paket 'surum.txt')) { $surum = (Get-Content (Join-Path $paket 'surum.txt') -TotalCount 1).Trim() }

Clear-Host
Write-Host ''
Write-Host '  =====================================================' -ForegroundColor DarkYellow
Write-Host "    APAYDIN OTOMASYON  -  Zeytinyağı Üretim Otomasyonu" -ForegroundColor White
Write-Host "    Kurulum  (sürüm $surum)" -ForegroundColor White
Write-Host '  =====================================================' -ForegroundColor DarkYellow

try {
    # ---------------------------------------------------------------- 1. Access
    Baslik '1/5  Microsoft Access aranıyor'
    $aday = @()
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\MSACCESS.EXE',
                   'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\MSACCESS.EXE') {
        try { $aday += (Get-ItemProperty $k -ErrorAction Stop).'(default)' } catch {}
    }
    foreach ($pf in $env:ProgramFiles, ${env:ProgramFiles(x86)}) {
        if ($pf) {
            $aday += "$pf\Microsoft Office\root\Office16\MSACCESS.EXE"
            $aday += "$pf\Microsoft Office\Office16\MSACCESS.EXE"
            $aday += "$pf\Microsoft Office\root\Office15\MSACCESS.EXE"
            $aday += "$pf\Microsoft Office\Office15\MSACCESS.EXE"
        }
    }
    $access = $aday | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
    if (-not $access) {
        Uyari 'Bu bilgisayarda Microsoft Access bulunamadı.'
        Bilgi 'Önce Access kurulmalıdır. Office yoksa Microsoft''un ücretsiz'
        Bilgi '"Microsoft 365 Access Runtime" (64 bit önerilir) kurulabilir.'
        Bilgi 'Ayrıntı: kılavuzdaki "Kurulumdan önce" bölümü. Kurulumdan sonra'
        Bilgi 'KURULUM.bat dosyasını yeniden çalıştırın.'
        Bitir 1
    }
    $fs = [IO.File]::OpenRead($access)
    try { $buf = New-Object byte[] 4096; [void]$fs.Read($buf, 0, 4096) } finally { $fs.Close() }
    $pe = [BitConverter]::ToInt32($buf, 0x3C)
    $bit64 = ([BitConverter]::ToUInt16($buf, $pe + 4) -eq 0x8664)
    $runtime = $false
    try {
        $c2r = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction Stop
        if ($c2r.ProductReleaseIds -match 'AccessRuntime' -and $c2r.ProductReleaseIds -notmatch 'Access(Retail|Volume|20\d\d)|O365|ProPlus|Professional') { $runtime = $true }
    } catch {}
    $ad = if ($bit64) { '64 bit' } else { '32 bit' }
    if ($runtime) { $ad += ' (Runtime)' }
    Tamam "Access bulundu: $ad"
    Bilgi $access

    $dosyaAdi = if ($bit64) { 'ApaydinOtomasyon.accde' } else { 'ApaydinOtomasyon.accdb' }
    $programKaynak = Join-Path $paket "program\$dosyaAdi"
    if (-not (Test-Path -LiteralPath $programKaynak)) { throw "Paket eksik: program\$dosyaAdi bulunamadı. Zip dosyasını yeniden çıkarın." }

    # ---------------------------------------------------------------- 2. Klasör
    Baslik '2/5  Kurulum klasörü'
    $varsayilan = 'C:\ApaydinOtomasyon'
    Bilgi "Program ve veriler bu klasörde durur. Boş bırakırsanız: $varsayilan"
    $hedef = (Read-Host '    Klasör').Trim().Trim('"')
    if ($hedef -eq '') { $hedef = $varsayilan }
    $hedef = [IO.Path]::GetFullPath($hedef).TrimEnd('\')
    if ($hedef -like "$env:ProgramFiles*" -or (${env:ProgramFiles(x86)} -and $hedef -like "${env:ProgramFiles(x86)}*")) {
        Uyari 'Program Files altına kurulursa program yedek alamaz ve kendini güncelleyemez.'
        if (-not (Sor 'Yine de bu klasöre kurulsun mu?' $false)) { Bitir 1 }
    }
    if ($hedef.StartsWith($paket, [StringComparison]::OrdinalIgnoreCase)) { throw 'Program kurulum paketinin içine kurulamaz; başka bir klasör seçin.' }

    $veriDosya = Join-Path $hedef 'Veri\ApaydinVeri.accdb'
    $eskiProgramlar = @(@('ApaydinOtomasyon.accde', 'ApaydinOtomasyon.accdb') | ForEach-Object { Join-Path $hedef $_ } | Where-Object { Test-Path -LiteralPath $_ })
    $guncellemeKurulumu = ($eskiProgramlar.Count -gt 0) -or (Test-Path -LiteralPath $veriDosya)
    if ($guncellemeKurulumu) {
        Bilgi 'Bu klasörde mevcut bir kurulum var.'
        Bilgi 'Program dosyası yenilenir; Veri klasörü (müşteriler, hareketler, ayarlar) KORUNUR.'
        if (-not (Sor 'Devam edilsin mi?' $true)) { Bitir 1 }
    }
    $kilitli = @(Get-ChildItem -LiteralPath $hedef -Recurse -Filter '*.laccdb' -ErrorAction SilentlyContinue)
    if ($kilitli.Count -gt 0) {
        Uyari 'Program şu anda açık görünüyor (kilit dosyası var):'
        $kilitli | ForEach-Object { Bilgi $_.FullName }
        Bilgi 'Programı kapatıp KURULUM.bat''ı yeniden çalıştırın.'
        Bitir 1
    }

    # ---------------------------------------------------------------- 3. Kopyalama
    Baslik '3/5  Dosyalar kopyalanıyor'
    foreach ($k in $hedef, (Join-Path $hedef 'Yedek'), (Join-Path $hedef 'Veri')) {
        if (-not (Test-Path -LiteralPath $k)) { [void](New-Item -ItemType Directory -Path $k) }
    }
    $ts = Get-Date -Format 'yyyyMMdd_HHmmss'
    foreach ($e in $eskiProgramlar) {
        $y = Join-Path $hedef ("Yedek\" + [IO.Path]::GetFileNameWithoutExtension($e) + "_eski_$ts" + [IO.Path]::GetExtension($e))
        Move-Item -LiteralPath $e -Destination $y
        Tamam "Eski program yedeklendi: Yedek\$([IO.Path]::GetFileName($y))"
    }
    $programHedef = Join-Path $hedef $dosyaAdi
    Copy-Item -LiteralPath $programKaynak -Destination $programHedef -Force
    Tamam $dosyaAdi
    foreach ($k in 'Gorseller', 'ornek') {
        $kk = Join-Path $paket $k
        if (Test-Path -LiteralPath $kk) {
            $kh = Join-Path $hedef $k
            if (-not (Test-Path -LiteralPath $kh)) { [void](New-Item -ItemType Directory -Path $kh) }
            Copy-Item -Path (Join-Path $kk '*') -Destination $kh -Recurse -Force
            Tamam "$k klasörü"
        }
    }
    $kilavuz = Get-ChildItem -LiteralPath (Split-Path -Parent $paket) -Filter '*.pdf' -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($kilavuz) { Copy-Item -LiteralPath $kilavuz.FullName -Destination $hedef -Force; Tamam $kilavuz.Name }

    if (-not (Test-Path -LiteralPath $veriDosya)) {
        Write-Host ''
        Bilgi 'Veri dosyası henüz yok. Seçenekler:'
        Bilgi '  - Yeni fabrika ya da deneme: Enter''a basın. Program ilk açılışta sorar'
        Bilgi '    (Evet = boş veri, Hayır = örnek verili deneme).'
        Bilgi '  - Başka bilgisayardan taşıma: yedek dosyanın yolunu yazın'
        Bilgi '    (ör. E:\ApaydinYedek\ApaydinVeri_20261130_1800.accdb).'
        $yedekYol = (Read-Host '    Yedek dosyası').Trim().Trim('"')
        if ($yedekYol -ne '') {
            if (-not (Test-Path -LiteralPath $yedekYol -PathType Leaf)) { Uyari "Dosya bulunamadı: $yedekYol  (veri koyulmadı, program ilk açılışta soracak)" }
            elseif ([IO.Path]::GetExtension($yedekYol) -notin '.accdb', '.mdb') { Uyari 'Bu bir Access veri dosyası değil (veri koyulmadı).' }
            else {
                Copy-Item -LiteralPath $yedekYol -Destination $veriDosya
                Tamam "Yedek, Veri\ApaydinVeri.accdb olarak koyuldu"
            }
        }
    }

    # ---------------------------------------------------------------- 4. Güven ayarları
    Baslik '4/5  Güvenlik ayarları'
    Get-ChildItem -LiteralPath $hedef -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
    Tamam 'İnternetten inme işaretleri kaldırıldı'
    $surumler = @('16.0')
    foreach ($v in '15.0', '14.0') { if (Test-Path "HKCU:\Software\Microsoft\Office\$v\Access") { $surumler += $v } }
    foreach ($v in $surumler) {
        $k = "HKCU:\Software\Microsoft\Office\$v\Access\Security\Trusted Locations\ApaydinOtomasyon"
        if (-not (Test-Path $k)) { [void](New-Item -Path $k -Force) }
        Set-ItemProperty -Path $k -Name 'Path' -Value ($hedef + '\') -Type String
        Set-ItemProperty -Path $k -Name 'AllowSubfolders' -Value 1 -Type DWord
        Set-ItemProperty -Path $k -Name 'Description' -Value 'Apaydin Otomasyon' -Type String
    }
    Tamam "Klasör Access güvenilen konumlarına eklendi ($hedef)"

    # ---------------------------------------------------------------- 5. Kısayol
    Baslik '5/5  Masaüstü kısayolu'
    $sh = New-Object -ComObject WScript.Shell
    $masa = [Environment]::GetFolderPath('Desktop')
    # Bu klasördeki eski program dosyasını gösteren kısayolları kaldır (yenisi aşağıda)
    foreach ($l in Get-ChildItem -LiteralPath $masa -Filter '*.lnk' -ErrorAction SilentlyContinue) {
        try {
            $t = $sh.CreateShortcut($l.FullName).TargetPath
            if ($t -and ($eskiProgramlar -contains $t) -and $t -ne $programHedef) { Remove-Item -LiteralPath $l.FullName -Force }
        } catch {}
    }
    $lnk = $sh.CreateShortcut((Join-Path $masa 'Apaydın Otomasyon.lnk'))
    $lnk.TargetPath = $programHedef        # doğrudan program dosyası: otomatik güncelleme kısayolu kendisi çevirir
    $lnk.WorkingDirectory = $hedef
    $ico = Join-Path $hedef 'Gorseller\apaydin.ico'
    if (Test-Path -LiteralPath $ico) { $lnk.IconLocation = "$ico,0" }
    $lnk.Description = 'Apaydın Otomasyon - Zeytinyağı Üretim Otomasyonu'
    $lnk.Save()
    Tamam 'Masaüstüne "Apaydın Otomasyon" kısayolu koyuldu'

    Write-Host ''
    Write-Host '  =====================================================' -ForegroundColor DarkYellow
    Write-Host '    KURULUM TAMAMLANDI' -ForegroundColor Green
    Write-Host '  =====================================================' -ForegroundColor DarkYellow
    Bilgi "Klasör   : $hedef"
    Bilgi "Program  : $dosyaAdi"
    Bilgi 'İlk giriş: Yönetici / 1234  (ilk girişte şifreyi değiştirin)'
    Bilgi 'Program internete bağlanıp lisans kontrolü yapar; en az 7 günde bir'
    Bilgi 'internete bağlı açılmalıdır.'
    Write-Host ''
    if (Sor 'Program şimdi açılsın mı?' $true) { Start-Process -FilePath $access -ArgumentList ('"' + $programHedef + '"') -WorkingDirectory $hedef }
    exit 0
}
catch {
    Write-Host ''
    Uyari 'Kurulum tamamlanamadı:'
    Bilgi $_.Exception.Message
    Bilgi 'Yardım için kılavuzdaki iletişim bilgilerini kullanın.'
    Bitir 1
}
