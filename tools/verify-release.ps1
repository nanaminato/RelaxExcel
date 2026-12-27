#Requires -Version 7.3
param(
    [switch]$Package,
    [switch]$Excel,
    [switch]$Greenshot,
    [string]$RelaxPackRoot = $env:RELAXPACK_ROOT
)
$ErrorActionPreference = 'Stop'
$PSNativeCommandUseErrorActionPreference = $true
$root = Split-Path $PSScriptRoot
$run = Join-Path $root ("artifacts/verification/" + [guid]::NewGuid().ToString('N'))
New-Item -Path $run -ItemType Directory | Out-Null
Write-Host "Verification directory $run"
Push-Location $root
try {
    python tools/verify-localization.py
    python tools/verify-architecture.py
    dotnet build RelaxExcel.sln -c Release -v minimal
    # A low-integrity testhost cannot subscribe to its parent's exit event.
    # Run only the built test output in a per-invocation, normal user temp directory.
    $test = [IO.Directory]::CreateTempSubdirectory('RelaxExcel-tests-')
    try {
        Copy-Item -Path 'tests/RelaxExcel.Core.Tests/bin/Release/net10.0/*' -Destination $test.FullName -Recurse
        dotnet vstest "$($test.FullName)/RelaxExcel.Core.Tests.dll" "--ResultsDirectory:$run" "--Logger:trx;LogFileName=core.trx"
    } finally {
        $resolved = (Resolve-Path -LiteralPath $test.FullName).Path
        if ($resolved -eq $test.FullName -and $test.Parent.FullName -eq [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetTempPath()) -and
            $test.Name.StartsWith('RelaxExcel-tests-')) {
            Remove-Item -LiteralPath $resolved -Recurse -Force
        }
    }
    $smoke = Join-Path $root 'tests/RelaxExcel.App.SmokeTests/bin/Release/net10.0-windows/RelaxExcel.App.SmokeTests.dll'
    $flags = @()
    if ($Excel) { $flags += '--excel' }
    if ($Greenshot) { $flags += '--greenshot' }
    Set-Location $run
    dotnet $smoke @flags
    dotnet $smoke --gallery-benchmark

    # Distinct style identities collapse only in the explicitly lossy synthetic run.
    $cli = Join-Path $root 'tools/RelaxExcel.ExcelTool/bin/Release/net10.0/RelaxExcel.ExcelTool.dll'
    python "$PSScriptRoot/generate-destructive-style-benchmark.py" --styles 2048 --rows 12000 --output input.xlsx
    $before = (Get-FileHash input.xlsx).Hash
    $measurements = foreach ($mode in 'default','lossy') {
        $options = @()
        if ($mode -eq 'lossy') { $options += '--destructive-styles' }
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $report = dotnet $cli optimize input.xlsx -o "$mode.xlsx" --json @options | ConvertFrom-Json
        $watch.Stop()
        if (!$report.Verified -or $report.IsLossy -ne ($mode -eq 'lossy') -or
            $before -ne (Get-FileHash input.xlsx).Hash -or !(Test-Path "$mode.xlsx")) {
            throw "Unexpected $mode benchmark result"
        }
        if ($mode -eq 'lossy' -and $report.OutputCellXfCount -ge $report.InputCellXfCount) {
            throw 'Synthetic style collapse did not reduce the format count'
        }
        [pscustomobject]@{ mode = $mode; elapsedMs = $watch.ElapsedMilliseconds
            inputXfs = $report.InputCellXfCount; outputXfs = $report.OutputCellXfCount
            verified = $report.Verified; scope = $report.VerificationScope }
    }
    $measurements | ConvertTo-Json | Set-Content -LiteralPath "$run/workbooks.json"
    $measurements | Format-Table
    Set-Location $root
    if ($Package) { & "$PSScriptRoot/package-win-x64.ps1" -RelaxPackRoot $RelaxPackRoot }
    Write-Host "Verified release checks in $run"
} finally { Pop-Location }
