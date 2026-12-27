#Requires -Version 7.0
param(
    [string]$RelaxPackRoot = $env:RELAXPACK_ROOT,
    [string]$Version,
    [string]$OutputRoot
)
$ErrorActionPreference = 'Stop'

# Read only the mandatory integrity label. Get-Acl's default DACL doesn't include it.
if (-not ('RelaxCat.PackageLabel' -as [type])) {
    Add-Type -Namespace RelaxCat -Name PackageLabel -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("advapi32.dll", SetLastError=true, CharSet=System.Runtime.InteropServices.CharSet.Unicode)]
public static extern bool GetFileSecurity(string path, uint info, byte[] descriptor, uint size, out uint needed);
'@
}
function Test-LowIntegrityLabel([string]$Path) {
    $bytes = [byte[]]::new(1024)
    [uint32]$needed = 0
    # LABEL_SECURITY_INFORMATION returns just the integrity ACE, without audit privileges.
    if (![RelaxCat.PackageLabel]::GetFileSecurity($Path, 0x10, $bytes, $bytes.Length, [ref]$needed)) {
        throw [ComponentModel.Win32Exception]::new([Runtime.InteropServices.Marshal]::GetLastWin32Error())
    }
    $descriptor = [Security.AccessControl.RawSecurityDescriptor]::new($bytes, 0)
    foreach ($ace in $descriptor.SystemAcl) {
        # SYSTEM_MANDATORY_LABEL_ACE is a CustomAce with a DWORD mask followed by the SID.
        if ([int]$ace.AceType -ne 0x11) { continue }
        $sid = [Security.Principal.SecurityIdentifier]::new($ace.GetOpaque(), 4)
        if ($sid.Value -in 'S-1-16-0', 'S-1-16-4096') { return $true }
    }
    return $false
}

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

$buildId = [guid]::NewGuid().ToString()
$work = "$root/artifacts/relaxpack/$buildId"
$payload = "$work/payload"
dotnet publish $project -c Release -r win-x64 --self-contained false -p:DebugType=None "-p:Version=$Version" -o $payload
if ($LASTEXITCODE) { throw 'Publish failed' }
if (Get-ChildItem $payload -Recurse -Filter *.pdb) { throw 'Unexpected debug symbols' }
$options = (Get-Content "$payload/RelaxCat.App.runtimeconfig.json" -Raw | ConvertFrom-Json).runtimeOptions
if ($options.framework.name -ne 'Microsoft.NETCore.App' -or $options.framework.version -notlike '10.*' -or
    $options.includedFrameworks -or (Test-Path "$payload/coreclr.dll")) { throw 'Expected framework-dependent .NET 10' }
foreach ($module in 'App', 'Application', 'Core', 'Excel', 'Infrastructure.Windows') {
    Get-Item -LiteralPath "$payload/RelaxCat.$module.dll" | Out-Null
}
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
# A low-integrity Setup cannot create its transaction lock in LocalAppData\Programs.
# Compile directly into a fresh directory so Windows applies the destination's label.
if (!$OutputRoot -and (Test-LowIntegrityLabel "$payload/RelaxCat.App.exe")) {
    $OutputRoot = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'RelaxCat-Builds'
    Write-Host "Low-integrity build directory. Packaging under $OutputRoot"
}
$output = if ($OutputRoot) {
    Join-Path ([IO.Path]::GetFullPath($OutputRoot, $PWD.Path)) "$Version-$buildId/win-x64"
} else { "$work/win-x64" }
& $cli compile "$work/project.json" $engine $output
if ($LASTEXITCODE) { throw 'RelaxPack compile failed' }

$setup = Get-Item "$output/RelaxCat-$Version-Setup.exe"
if (Test-LowIntegrityLabel $setup.FullName) {
    throw 'Setup has low integrity and cannot install to the user Programs folder. Choose a normal user directory with -OutputRoot.'
}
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
