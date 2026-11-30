# 卸载 Litchi PPT Tool 插件：删除注册表登记和已复制的 DLL。
$ErrorActionPreference = 'Stop'
$progId = 'PptSelectionExport.Connect'
$clsid  = '{A0181EA2-7061-43C3-9086-B72894478235}'

if (Get-Process POWERPNT -ErrorAction SilentlyContinue) {
    Write-Host '检测到 PowerPoint 正在运行，请先关闭所有 PowerPoint 窗口，然后重新运行卸载。' -ForegroundColor Yellow
    Write-Host 'PowerPoint is running. Close every PowerPoint window, then run the uninstaller again.' -ForegroundColor Yellow
    exit 1
}

$keys = @(
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$progId",
    "HKCU:\Software\Classes\$progId",
    "HKCU:\Software\Classes\CLSID\$clsid",
    "HKCU:\Software\Classes\Wow6432Node\CLSID\$clsid",
    # the symbol library's task pane
    'HKCU:\Software\Classes\PptSelectionExport.SymbolPane',
    'HKCU:\Software\Classes\CLSID\{5E7C2A94-3B1F-4D6A-8E0C-9F41B7D2A6C3}',
    'HKCU:\Software\Classes\Wow6432Node\CLSID\{5E7C2A94-3B1F-4D6A-8E0C-9F41B7D2A6C3}',
    'HKCU:\Software\PptSelectionExport'
)
foreach ($k in $keys) {
    if (Test-Path $k) { Remove-Item -Path $k -Recurse -Force }
}

foreach ($name in 'Litchi Tool', 'PptSelectionExport') {   # the second is where versions before 1.4.1 lived
    $target = Join-Path $env:LOCALAPPDATA $name
    if (Test-Path $target) { Remove-Item -Path $target -Recurse -Force }
}

Write-Host '已卸载。 / Uninstalled.' -ForegroundColor Green
