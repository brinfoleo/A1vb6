# Raises the last number of the version by one and publishes, into "publish", only the files the server needs.
$ErrorActionPreference = 'Stop'
Set-Location $PSScriptRoot

$props = Join-Path $PSScriptRoot 'Directory.Build.props'
$original = [IO.File]::ReadAllText($props)
$match = [regex]::Match($original, '<Version>(\d+)\.(\d+)\.(\d+)</Version>')
if (-not $match.Success) { throw "No <Version>x.y.z</Version> in $props" }
$version = '{0}.{1}.{2}' -f $match.Groups[1].Value, $match.Groups[2].Value, ([int]$match.Groups[3].Value + 1)

# Settings and logs left by running the program from "publish" are kept.
if (Test-Path publish) {
    Get-ChildItem publish -Force | Where-Object { $_.Name -ne 'logs' -and $_.Extension -ne '.cfg' } |
        Remove-Item -Recurse -Force
}

[IO.File]::WriteAllText($props, $original.Replace($match.Value, "<Version>$version</Version>"))
$published = $false
try {
    dotnet publish src/A1.Desktop -c Release -o publish -p:DebugType=none -p:DebugSymbols=false
    $published = $LASTEXITCODE -eq 0
}
finally {
    # A failed build does not use up a version number.
    if (-not $published) { [IO.File]::WriteAllText($props, $original) }
}
if (-not $published) { throw 'The build failed; the version was not changed.' }

if (Get-ChildItem publish -Force | Where-Object { $_.Name -eq 'logs' -or $_.Extension -eq '.cfg' }) {
    Write-Warning 'publish holds settings or logs from a local run: do not copy them to the server.'
}
Write-Host "Version $version published to $(Join-Path $PSScriptRoot 'publish')"
