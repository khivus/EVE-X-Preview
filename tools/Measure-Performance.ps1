<#
.SYNOPSIS
Measures runtime loading, editor service work, group entry and repeated cycling.
.DESCRIPTION
Run from the repository with AutoHotkey v2. Use -Source to compare a trusted
checkout of an earlier revision with the same benchmark. Optional -Config
is read only. The runner creates temporary copies under .vs and removes them
when finished. Ten hidden windows simulate the last ten online group members.
No focus changes are requested. Timings exclude actual Windows activation,
rendering and .NET process startup.
.EXAMPLE
.\tools\Measure-Performance.ps1 -Source . -Config .\EVE-X-Preview.json
#>
param(
    [string]$Source = (Split-Path $PSScriptRoot),
    [string]$Config,
    [string]$Interpreter = 'C:\Program Files\AutoHotkey\v2\AutoHotkey64.exe'
)
$ErrorActionPreference = 'Stop'
$stage = Join-Path $PSScriptRoot "..\.vs\perf-$([guid]::NewGuid())"
New-Item -ItemType Directory -Path "$stage\tests" -Force | Out-Null
$stage = (Resolve-Path $stage).Path
try {
    foreach ($item in 'Main.ahk','Version.ahk','src','Lib','res') {
        Copy-Item -LiteralPath (Join-Path $Source $item) -Destination $stage -Recurse
    }
    Copy-Item "$PSScriptRoot\..\tests\Performance_Benchmark.ahk" "$stage\tests"
    $runtime = Join-Path $stage 'src\Main_Class.ahk'
    $code = [IO.File]::ReadAllText($runtime).Replace('exefile.exe',[IO.Path]::GetFileName($Interpreter))
    [IO.File]::WriteAllText($runtime,$code)
    $arguments = @('/ErrorStdOut', "$stage\tests\Performance_Benchmark.ahk")
    if ($Config) { $arguments += (Resolve-Path -LiteralPath $Config).Path }
    $process = Start-Process -FilePath $Interpreter -ArgumentList ($arguments | ForEach-Object { '"' + $_ + '"' }) -WindowStyle Hidden -Wait -PassThru -RedirectStandardOutput "$stage\out" -RedirectStandardError "$stage\err"
    Get-Content "$stage\out","$stage\err"
    if ($process.ExitCode) { throw "Benchmark failed ($($process.ExitCode))" }
} finally {
    $parent = (Resolve-Path "$PSScriptRoot\..\.vs").Path
    if ((Split-Path $stage) -eq $parent -and (Split-Path $stage -Leaf) -match '^perf-[a-f0-9-]{36}$') {
        Remove-Item -LiteralPath $stage -Recurse -Force
    }
}
