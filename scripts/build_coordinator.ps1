$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$out = Join-Path $root 'output'
$null = New-Item -ItemType Directory -Force -Path $out
$csc = @('Framework64', 'Framework') | ForEach-Object {
    Join-Path $env:SystemRoot "Microsoft.NET\$_\v4.0.30319\csc.exe"
} | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
$framework = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -Name Release -ErrorAction SilentlyContinue
if (!$csc -or $framework.Release -lt 378389) { throw 'Building the coordinator requires .NET Framework 4.5 or later and its C# 5 compiler.' }
$sources = @(Get-ChildItem -LiteralPath "$PSScriptRoot\Coordinator" -Filter '*.cs' | ForEach-Object FullName)
$exe = Join-Path $out 'Coordinator.exe'
& $csc /nologo /target:exe /langversion:5 /warnaserror+ /optimize+ /reference:System.ServiceProcess.dll "/out:$exe" @sources
if ($LASTEXITCODE) { throw "Coordinator compilation failed ($LASTEXITCODE)." }
Copy-Item -LiteralPath "$PSScriptRoot\Coordinator\coordinator.json" -Destination $out -Force
& $exe --help
if ($LASTEXITCODE) { throw "Coordinator help check failed ($LASTEXITCODE)." }
