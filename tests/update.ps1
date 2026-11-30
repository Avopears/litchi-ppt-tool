# Tests of updating from inside PowerPoint (Check for Updates): versions, what GitHub answers, downloading and
# checking the installer. Needs the Internet; does not need PowerPoint and installs nothing.
# Usage: powershell -ExecutionPolicy Bypass -File tests\update.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)

$csc = @("$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe", "$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe") |
    Where-Object { Test-Path $_ } | Select-Object -First 1
$out = Join-Path $root 'tests\out'
New-Item -ItemType Directory -Force $out | Out-Null
$exe = Join-Path $out 'UpdateTests.exe'
& $csc /nologo /codepage:65001 /target:exe "/out:$exe" /r:System.dll /r:System.Core.dll /r:System.Web.Extensions.dll `
    (Join-Path $root 'src\Updater.cs') (Join-Path $root 'src\Strings.cs') (Join-Path $root 'tests\UpdateTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }

$version = [regex]::Match((Get-Content (Join-Path $root 'src\Connect.cs') -Raw -Encoding UTF8), 'AssemblyVersion\("(\d+\.\d+\.\d+)').Groups[1].Value
& $exe $version
exit $LASTEXITCODE
