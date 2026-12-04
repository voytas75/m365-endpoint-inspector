[CmdletBinding()]
param(
    [string] $RepositoryRoot = '',
    [string] $OutputRoot = '',
    [string] $ProductVersion = ''
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if (-not $RepositoryRoot) { $RepositoryRoot = Split-Path -Parent $PSScriptRoot }
if (-not $OutputRoot) { $OutputRoot = Join-Path $PSScriptRoot 'output' }
$RepositoryRoot = (Resolve-Path -LiteralPath $RepositoryRoot).ProviderPath
$OutputRoot = [IO.Path]::GetFullPath($OutputRoot)
$publish = Join-Path $OutputRoot 'publish'
$packageOut = Join-Path $OutputRoot 'msi'
$project = Join-Path $RepositoryRoot 'src\M365.EndpointInspector.Wpf\M365.EndpointInspector.Wpf.csproj'
$wixProject = Join-Path $PSScriptRoot 'M365.EndpointInspector.Installer.wixproj'

if (-not $ProductVersion) {
    $propsXml = Get-Content -LiteralPath (Join-Path $RepositoryRoot 'src\Directory.Build.props') -Raw -ErrorAction Stop
    $ProductVersion = ([xml]$propsXml).Project.PropertyGroup.Version
}
if ($ProductVersion -notmatch '^\d+\.\d+\.\d+(\.\d+)?$') { throw "Invalid MSI ProductVersion: $ProductVersion" }

New-Item -ItemType Directory -Force -Path $OutputRoot, $publish, $packageOut | Out-Null
Get-ChildItem -LiteralPath $publish -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force
Get-ChildItem -LiteralPath $packageOut -Force -ErrorAction SilentlyContinue | Remove-Item -Recurse -Force

& dotnet publish $project --configuration Release --runtime win-x64 --self-contained true `
    --output $publish -p:Version=$ProductVersion -p:ContinuousIntegrationBuild=true
if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed ($LASTEXITCODE)" }

Copy-Item -LiteralPath (Join-Path $RepositoryRoot 'LICENSE') -Destination (Join-Path $publish 'LICENSE')
Copy-Item -LiteralPath (Join-Path $RepositoryRoot 'README.md') -Destination (Join-Path $publish 'README.md')
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'THIRD-PARTY-NOTICES.txt') -Destination (Join-Path $publish 'THIRD-PARTY-NOTICES.txt')

# dotnet publish does not copy the license files from the runtime packs.
$deps = Get-Content -LiteralPath (Join-Path $publish 'M365.EndpointInspector.Wpf.deps.json') -Raw | ConvertFrom-Json
$assets = Get-Content -LiteralPath (Join-Path (Split-Path -Parent $project) 'obj\project.assets.json') -Raw | ConvertFrom-Json
foreach ($pack in @(
    @{ Name = 'Microsoft.NETCore.App.Runtime.win-x64'; Files = @('LICENSE.TXT', 'THIRD-PARTY-NOTICES.TXT') },
    @{ Name = 'Microsoft.WindowsDesktop.App.Runtime.win-x64'; Files = @('LICENSE') }
)) {
    $prefix = "runtimepack.$($pack.Name)/"
    $matches = @($deps.libraries.PSObject.Properties.Name | Where-Object { $_.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase) })
    if ($matches.Count -ne 1) { throw "Expected one published runtime pack: $($pack.Name)" }
    $version = $matches[0].Substring($prefix.Length)
    $relative = "$($pack.Name.ToLowerInvariant())\$version"
    $source = $assets.packageFolders.PSObject.Properties.Name | ForEach-Object { Join-Path $_ $relative } |
        Where-Object { Test-Path -LiteralPath $_ -PathType Container } | Select-Object -First 1
    if (-not $source) { throw "Restored runtime pack not found: $relative" }
    $destination = Join-Path $publish "Licenses\$($pack.Name)\$version"
    New-Item -ItemType Directory -Path $destination -Force | Out-Null
    foreach ($file in $pack.Files) { Copy-Item -LiteralPath (Join-Path $source $file) -Destination $destination }
}

if (-not (Test-Path -LiteralPath (Join-Path $publish 'M365.EndpointInspector.Wpf.exe'))) {
    throw 'Published application executable not found.'
}
if (-not (Test-Path -LiteralPath (Join-Path $publish 'Demo\synthetic-2.json'))) {
    throw 'Published demo snapshot missing; the MSI must contain the full publish output.'
}

& dotnet build $wixProject --configuration Release --output $packageOut `
    "-p:PublishDir=$($publish)\" "-p:ProductVersion=$ProductVersion" `
    -p:Platform=x64 -p:ContinuousIntegrationBuild=true
if ($LASTEXITCODE -ne 0) { throw "WiX MSI build failed ($LASTEXITCODE)" }

$msi = Join-Path $packageOut 'M365.EndpointInspector.msi'
if (-not (Test-Path -LiteralPath $msi)) { throw "Expected MSI not produced: $msi" }
Get-FileHash -LiteralPath $msi -Algorithm SHA256 | Format-List
Write-Output "MSI: $msi"
Write-Output "Version: $ProductVersion"
Write-Output "Publish directory: $publish"