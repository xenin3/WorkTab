param(
    [Parameter(Mandatory=$true)]
    [string]$DllPath
)
$ErrorActionPreference = 'Stop'

if (-not (Test-Path $DllPath)) {
    throw "File DLL tidak ditemukan: $DllPath"
}

$running = Get-Process -Name WINWORD, EXCEL, POWERPNT -ErrorAction SilentlyContinue
if ($running) {
    Write-Warning "Tutup semua jendela Word, Excel, dan PowerPoint terlebih dahulu sebelum mengganti DLL."
    $running | Select-Object ProcessName, Id | Format-Table -AutoSize
    exit 1
}

$binRoot = Join-Path $env:LOCALAPPDATA 'openOfficetab\bin'
$targets = Get-ChildItem -Path $binRoot -Filter 'openOfficetab.dll' -Recurse -ErrorAction SilentlyContinue | Where-Object { $_.Directory.Name -eq 'x64' }

if (-not $targets) {
    throw "Tidak ditemukan instalasi openOfficetab.dll (x64) di $binRoot"
}

foreach ($t in $targets) {
    $backup = "$($t.FullName).orig.bak"
    if (-not (Test-Path $backup)) {
        Copy-Item -Path $t.FullName -Destination $backup -Force
        Write-Host "Backup DLL asli dibuat: $backup"
    }
    Copy-Item -Path $DllPath -Destination $t.FullName -Force
    Write-Host "Berhasil mengganti: $($t.FullName)" -ForegroundColor Green
}

Write-Host "`nSelesai! Silakan buka kembali Excel / Word / PowerPoint untuk melihat tampilan barunya." -ForegroundColor Cyan
