# Xamir sanagichni Windows 10/11 ga o'rnatadi (administrator huquqi bilan ishlaydi).
$ErrorActionPreference = "Stop"
$dir = Join-Path $env:ProgramFiles "XamirSanagich"
$task = "XamirSanagich"

function Check($what) { if ($LASTEXITCODE -ne 0) { throw "$what bajarilmadi (kod $LASTEXITCODE)" } }

Write-Host "1/4 Python o'rnatilmoqda..."
$py = Join-Path $env:ProgramFiles "Python312\python.exe"
if (-not (Test-Path $py)) {
    # winget ba'zi Windows'larda (masalan LTSC) yo'q, shuning uchun rasmiy fayl yuklab olinadi
    $setup = Join-Path $env:TEMP "python-3.12.10-amd64.exe"
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $ProgressPreference = "SilentlyContinue"
    Invoke-WebRequest "https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe" -OutFile $setup -UseBasicParsing
    $sign = Get-AuthenticodeSignature $setup
    if ($sign.Status -ne "Valid" -or $sign.SignerCertificate.Subject -notlike "*Python Software Foundation*") { throw "Python fayli tekshiruvdan o'tmadi." }
    Start-Process $setup -Wait -ArgumentList "/quiet InstallAllUsers=1 PrependPath=0 Include_launcher=0 Include_test=0"
    if (-not (Test-Path $py)) { throw "Python o'rnatilmadi. Internetni tekshirib, qaytadan urinib ko'ring." }
}

Write-Host "2/4 Dastur nusxalanmoqda..."
if (Get-ScheduledTask -TaskName $task -ErrorAction SilentlyContinue) { Stop-ScheduledTask -TaskName $task }
New-Item -ItemType Directory -Force $dir | Out-Null
Copy-Item (Join-Path $PSScriptRoot "sanagich.py") $dir -Force
$venv = Join-Path $dir "venv\Scripts\python.exe"
if (-not (Test-Path $venv)) { & $py -m venv (Join-Path $dir "venv"); Check "Python muhiti" }
& $venv -m pip install --quiet --disable-pip-version-check numpy imageio-ffmpeg; Check "Kutubxonalarni o'rnatish"
# Parol saqlanadigan papkani faqat tizim va administrator o'qiy oladi
icacls $dir /inheritance:r /grant "*S-1-5-18:(OI)(CI)F" "*S-1-5-32-544:(OI)(CI)F" | Out-Null; Check "Papkani himoyalash"

Write-Host "3/4 Kamera va bot..."
do { $site = Read-Host "Sex raqami (1, 2 yoki 3)" } until ($site -in "1", "2", "3")
& $venv (Join-Path $dir "sanagich.py") --sozlash --sex $site; Check "Sozlash"

Write-Host "4/4 Avtomatik ishga tushirish..."
powercfg /change standby-timeout-ac 0
powercfg /change hibernate-timeout-ac 0
powercfg /change standby-timeout-dc 0
powercfg /change hibernate-timeout-dc 0
# Noutbuk qopqog'i yopilsa ham ishlayveradi
powercfg /setacvalueindex SCHEME_CURRENT SUB_BUTTONS LIDACTION 0
powercfg /setdcvalueindex SCHEME_CURRENT SUB_BUTTONS LIDACTION 0
powercfg /setactive SCHEME_CURRENT
$action = New-ScheduledTaskAction -Execute $venv -Argument "`"$dir\sanagich.py`"" -WorkingDirectory $dir
$trigger = New-ScheduledTaskTrigger -AtStartup
$settings = New-ScheduledTaskSettingsSet -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 999 -RestartInterval (New-TimeSpan -Minutes 1) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
Register-ScheduledTask -TaskName $task -Action $action -Trigger $trigger -Settings $settings -User "SYSTEM" -RunLevel Highest -Force | Out-Null
Start-ScheduledTask -TaskName $task
Copy-Item (Join-Path $dir "kamera.jpg") (Join-Path ([Environment]::GetFolderPath("Desktop")) "kamera.jpg") -Force
Write-Host "`nTAYYOR. Sanagich ishlayapti va kompyuter har yonganda o'zi ishga tushadi."
Write-Host "Ish stolidagi kamera.jpg rasmida ikkala qorg'ich ko'rinishini tekshiring."
