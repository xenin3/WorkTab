$ErrorActionPreference = 'Stop'

$running = Get-Process -Name WINWORD, EXCEL, POWERPNT -ErrorAction SilentlyContinue
if ($running) {
    Write-Host "[!] Tutup semua jendela Microsoft Word, Excel, dan PowerPoint terlebih dahulu!" -ForegroundColor Yellow
    $running | Select-Object ProcessName, Id | Format-Table -AutoSize
    exit 1
}

$candidates = @(
    @{ Root = 'WorkTab\bin\v1.0.3'; Dll = 'WorkTab.dll' },
    @{ Root = 'WorkTab\bin\v1.0.2'; Dll = 'WorkTab.dll' },
    @{ Root = 'WorkTab\bin\v1.0.1'; Dll = 'WorkTab.dll' },
    @{ Root = 'WorkTab\bin\v1.0.0'; Dll = 'WorkTab.dll' },
    @{ Root = 'openOfficetab\bin\v0.3.1'; Dll = 'openOfficetab.dll' },
    @{ Root = 'openOfficetab\bin\custom-officetab'; Dll = 'openOfficetab.dll' }
)

foreach ($c in $candidates) {
    $rootDir = Join-Path $env:LOCALAPPDATA $c.Root
    foreach ($arch in @('x64', 'x86')) {
        $dllPath = Join-Path $rootDir "$arch\$($c.Dll)"
        if (Test-Path -LiteralPath $dllPath) {
            $regsvr = Join-Path $env:WINDIR ($(if ($arch -eq 'x64') { 'System32' } else { 'SysWOW64' }) + '\regsvr32.exe')
            try { Start-Process -FilePath $regsvr -ArgumentList @('/s', '/u', '/n', '/i:user', ('"' + $dllPath + '"')) -WindowStyle Hidden -Wait | Out-Null } catch {}
        }
    }
    if (Test-Path -LiteralPath $rootDir) {
        try { Remove-Item -LiteralPath $rootDir -Recurse -Force } catch {}
    }
}

foreach ($app in 'Word', 'Excel', 'PowerPoint') {
    $key = "HKCU:\Software\Microsoft\Office\$app\Addins\openOfficetab.Connect"
    if (Test-Path -LiteralPath $key) {
        try { Remove-Item -LiteralPath $key -Recurse -Force } catch {}
    }
}

Write-Host "[OK] WorkTab berhasil dihapus dari Word, Excel, dan PowerPoint." -ForegroundColor Green
