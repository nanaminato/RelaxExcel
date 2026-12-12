#Requires -Version 7.0
param(
    [string]$RelaxPackRoot = $env:RELAXPACK_ROOT,
    [string]$Version
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
if (!$RelaxPackRoot) { $RelaxPackRoot = 'E:\Projects\RelaxPack' }
$cli = (Get-Item "$RelaxPackRoot/src/RelaxPack.Cli/bin/Release/net11.0/RelaxPack.Cli.exe").FullName
$engine = (Get-Item "$RelaxPackRoot/src/RelaxPack.Bootstrapper/bin/Release/net11.0/win-x64/native/RelaxPack.Bootstrapper.exe").FullName
$project = "$root/src/RelaxCat.App/RelaxCat.App.csproj"
if (!$Version -and (Get-Command git -ErrorAction SilentlyContinue)) {
    $tags = @(git -C $root tag --points-at HEAD 2>$null | Where-Object { $_ -match '^v\d+\.\d+\.\d+$' })
    if ($tags.Count -gt 1) { throw 'Multiple release tags. Specify -Version.' }
    if ($tags.Count) { $Version = $tags[0].Substring(1) }
}
if (!$Version) { $Version = ([xml](Get-Content $project -Raw)).Project.PropertyGroup.Version }
if ($Version -notmatch '^\d+\.\d+\.\d+$') { throw 'Expected version X.Y.Z' }

$work = "$root/artifacts/relaxpack/$([guid]::NewGuid())"
$payload = "$work/payload"
$output = "$work/win-x64"
dotnet publish $project -c Release -r win-x64 --self-contained false -p:DebugType=None "-p:Version=$Version" -o $payload
if ($LASTEXITCODE) { throw 'Publish failed' }
if (Get-ChildItem $payload -Recurse -Filter *.pdb) { throw 'Unexpected debug symbols' }
$options = (Get-Content "$payload/RelaxCat.App.runtimeconfig.json" -Raw | ConvertFrom-Json).runtimeOptions
if ($options.framework.name -ne 'Microsoft.NETCore.App' -or $options.framework.version -notlike '10.*' -or
    $options.includedFrameworks -or (Test-Path "$payload/coreclr.dll")) { throw 'Expected framework-dependent .NET 10' }
$greenshot = "$payload/Providers/Greenshot"
if ((Get-FileHash "$greenshot/portable.zip").Hash -ne (Get-Content "$greenshot/dependency.json" -Raw | ConvertFrom-Json).sha256) {
    throw 'Greenshot checksum mismatch'
}
foreach ($file in Get-ChildItem "$root/src/RelaxCat.App/Localization/*.json") {
    Get-Item "$payload/Localization/$($file.Name)" | Out-Null
}
Copy-Item "$root/LICENSE" $payload
$manifest = Get-Content "$PSScriptRoot/relaxpack.json" -Raw | ConvertFrom-Json
$manifest.product.version = $Version
$manifest | ConvertTo-Json -Depth 10 | Set-Content "$work/project.json"
& $cli compile "$work/project.json" $engine $output
if ($LASTEXITCODE) { throw 'RelaxPack compile failed' }

$setup = Get-Item "$output/RelaxCat-$Version-Setup.exe"
$zip = Get-Item "$output/RelaxCat-$Version-portable.zip"
$archive = [IO.Compression.ZipFile]::OpenRead($zip.FullName)
try {
    $files = Get-ChildItem $payload -File -Recurse | ForEach-Object { [IO.Path]::GetRelativePath($payload, $_.FullName).Replace('\','/') }
    if (Compare-Object $files $archive.Entries.FullName -CaseSensitive) { throw 'ZIP file list mismatch' }
    foreach ($entry in $archive.Entries) {
        $stream = $entry.Open()
        try {
            if ((Get-FileHash -InputStream $stream).Hash -ne (Get-FileHash "$payload/$($entry.FullName)").Hash) {
                throw "ZIP mismatch: $($entry.FullName)"
            }
        } finally { $stream.Dispose() }
    }
} finally { $archive.Dispose() }
$checksums = Get-Content "$output/SHA256SUMS.txt"
foreach ($package in $setup, $zip) {
    if ($checksums -notcontains "$((Get-FileHash $package.FullName).Hash) *$($package.Name)") {
        throw "Checksum mismatch: $($package.Name)"
    }
}
Write-Host "Verified packages in $output"
