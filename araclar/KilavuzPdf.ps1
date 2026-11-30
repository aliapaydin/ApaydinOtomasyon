# docs\kilavuz\kilavuz.html -> docs\kilavuz\Apaydin_Otomasyon_Kilavuz.pdf (Microsoft Edge ile)
$ErrorActionPreference = 'Stop'
$kok = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$html = "$kok\docs\kilavuz\kilavuz.html"
$pdf  = "$kok\docs\kilavuz\Apaydin_Otomasyon_Kilavuz.pdf"
$edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") |
        Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $edge) { throw 'Microsoft Edge bulunamadı' }
if (Test-Path $pdf) { Remove-Item $pdf -Force }
$profil = Join-Path $env:TEMP "apaydin_edge_$([guid]::NewGuid().ToString('N'))"
$adres = ([Uri]$html).AbsoluteUri
$p = Start-Process -FilePath $edge -PassThru -Wait -WindowStyle Hidden -ArgumentList @(
    '--headless', '--disable-gpu', '--no-pdf-header-footer', "--user-data-dir=`"$profil`"",
    "--print-to-pdf=`"$pdf`"", $adres)
Remove-Item $profil -Recurse -Force -ErrorAction SilentlyContinue
if (-not (Test-Path $pdf)) { throw 'PDF oluşturulamadı' }
Write-Host "Hazır: $pdf  ($([math]::Round((Get-Item $pdf).Length / 1KB)) KB)"
