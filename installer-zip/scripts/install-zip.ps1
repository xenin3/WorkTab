param(
    [Parameter(Mandatory=$true)]
    [string]$SourceRoot
)
$ErrorActionPreference = 'Stop'

$running = Get-Process -Name WINWORD, EXCEL, POWERPNT -ErrorAction SilentlyContinue
if ($running) {
    Write-Host "[!] Tutup semua jendela Microsoft Word, Excel, dan PowerPoint terlebih dahulu!" -ForegroundColor Yellow
    $running | Select-Object ProcessName, Id | Format-Table -AutoSize
    exit 1
}

function Detect-OfficeArch {
    foreach ($view in @([Microsoft.Win32.RegistryView]::Registry64, [Microsoft.Win32.RegistryView]::Registry32)) {
        try {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, $view)
            $key = $base.OpenSubKey('SOFTWARE\Microsoft\Office\ClickToRun\Configuration')
            if ($key) {
                $plat = $key.GetValue('Platform')
                if ($plat -eq 'x86') { return 'x86' }
                if ($plat -eq 'x64') { return 'x64' }
            }
        } catch {}
    }
    if (Test-Path "$env:ProgramFiles\Microsoft Office\root\Office16\WINWORD.EXE") { return 'x64' }
    if (Test-Path "$env:ProgramFiles\Microsoft Office\root\Office16\EXCEL.EXE") { return 'x64' }
    if (Test-Path "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\WINWORD.EXE") { return 'x86' }
    if (Test-Path "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\EXCEL.EXE") { return 'x86' }
    if ([Environment]::Is64BitOperatingSystem) { return 'x64' }
    return 'x86'
}

$arch = Detect-OfficeArch
Write-Host "Arsitektur Office terdeteksi: $arch" -ForegroundColor Cyan

$srcDll = Join-Path $SourceRoot "$arch\openOfficetab.dll"
if (-not (Test-Path -LiteralPath $srcDll)) {
    throw "File DLL tidak ditemukan: $srcDll. Pastikan seluruh isi ZIP sudah diekstrak sebelum menjalankan Install.cmd."
}

$destDir = Join-Path $env:LOCALAPPDATA "openOfficetab\bin\v0.3.1\$arch"
New-Item -ItemType Directory -Force -Path $destDir | Out-Null
$destDll = Join-Path $destDir 'openOfficetab.dll'

Copy-Item -LiteralPath $srcDll -Destination $destDll -Force
try { Unblock-File -LiteralPath $destDll } catch {}

$regsvr = Join-Path $env:WINDIR ($(if ($arch -eq 'x64') { 'System32' } else { 'SysWOW64' }) + '\regsvr32.exe')
$proc = Start-Process -FilePath $regsvr -ArgumentList @('/s', '/n', '/i:user', ('"' + $destDll + '"')) -WindowStyle Hidden -Wait -PassThru
if ($proc.ExitCode -ne 0) {
    throw "Registrasi COM gagal (kode keluar: $($proc.ExitCode))."
}

foreach ($app in 'Word', 'Excel', 'PowerPoint') {
    $key = "HKCU:\Software\Microsoft\Office\$app\Addins\openOfficetab.Connect"
    if (-not (Test-Path -LiteralPath $key)) { New-Item -Path $key -Force | Out-Null }
    Set-ItemProperty -LiteralPath $key -Name LoadBehavior -Value 3 -Type DWord
}

Write-Host ""
Write-Host "[OK] openOfficeTab v0.3.1 ($arch) berhasil dipasang!" -ForegroundColor Green
Write-Host "Lokasi: $destDll"
Write-Host "Silakan buka Word, Excel, atau PowerPoint Anda."
