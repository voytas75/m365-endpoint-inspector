[CmdletBinding()]
param([string] $PackagingRoot = '')

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
if (-not $PackagingRoot) { $PackagingRoot = $PSScriptRoot }
$project = Get-Content -LiteralPath (Join-Path $PackagingRoot 'M365.EndpointInspector.Installer.wixproj') -Raw
$authoring = Get-Content -LiteralPath (Join-Path $PackagingRoot 'Package.wxs') -Raw
$build = Get-Content -LiteralPath (Join-Path $PackagingRoot 'Build-Msi.ps1') -Raw
$notices = Get-Content -LiteralPath (Join-Path $PackagingRoot 'THIRD-PARTY-NOTICES.txt') -Raw
$assertions = [ordered]@{
    'WiX SDK is exactly pinned to 7.0.1' = $project.Contains('WixToolset.Sdk/7.0.1')
    'WiX EULA is explicitly accepted as wix7' = $project.Contains('<AcceptEula>wix7</AcceptEula>')
    'MSI is versioned from ProductVersion property' = $authoring.Contains('$(var.ProductVersion)')
    'Upgrade code is stable' = $authoring.Contains('A9E83C98-8C99-4B2C-9C95-FF7B94321951')
    'MSI is x64' = $project.Contains('<Platform>x64</Platform>')
    'MSI installs full self-contained publish output' = $build.Contains('--self-contained true') -and $authoring.Contains('<Files Include="$(var.PublishDir)**\*"')
    'App and runtime notices are staged for the payload' = $build.Contains("'LICENSE'") -and $build.Contains("'THIRD-PARTY-NOTICES.TXT'") -and $authoring.Contains('ComponentGroupRef Id="Payload"')
    'Notices avoid blanket runtime license assertion' = $notices.Contains('exact runtime notices applicable to this build')
    'Script checks app and required sample payload' = $build.Contains("Demo\synthetic-2.json")
    'Script refuses invalid MSI versions' = $build.Contains("Invalid MSI ProductVersion")
}
$errors = @($assertions.GetEnumerator() | Where-Object { -not $_.Value })
foreach ($item in $assertions.GetEnumerator()) {
    Write-Output ("{0}: {1}" -f $(if ($item.Value) { 'PASS' } else { 'FAIL' }), $item.Key)
}
if ($errors.Count) { throw "$($errors.Count) packaging contract assertion(s) failed." }

$parseErrors = $null
$null = [System.Management.Automation.Language.Parser]::ParseFile(
    (Join-Path $PackagingRoot 'Build-Msi.ps1'), [ref]$null, [ref]$parseErrors)
if ($parseErrors.Count) { throw ($parseErrors -join "`n") }
Write-Output 'PASS: PowerShell script parser accepted build script.'