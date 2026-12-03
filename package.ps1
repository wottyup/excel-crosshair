$ErrorActionPreference = 'Stop'
$version = '0.4.0-beta.1'
$exeName = "excel-crosshair-$version.exe"
$exePath = Join-Path $PSScriptRoot $exeName
$archiveFolder = Join-Path $PSScriptRoot 'dist'
$archivePath = Join-Path $archiveFolder "ExcelCrosshair-$version-portable.zip"

if (Test-Path -LiteralPath $archivePath) {
    throw "Package already exists; preserve it and increment the version: $archivePath"
}
if (!(Test-Path -LiteralPath $exePath)) {
    & (Join-Path $PSScriptRoot 'build.bat')
    if ($LASTEXITCODE -ne 0) { throw 'GUI build failed.' }
}
& icacls.exe $exePath /setintegritylevel M | Out-Null
if ($LASTEXITCODE -ne 0) { throw "Cannot set ordinary execution integrity: $exePath" }
$builtVersion = [Diagnostics.FileVersionInfo]::GetVersionInfo($exePath).ProductVersion
if ($builtVersion -ne $version) { throw "Version mismatch: $builtVersion" }

$temporaryRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
$stagingPath = Join-Path $temporaryRoot ('crosshair-package-' + [Guid]::NewGuid().ToString('N'))
try {
    New-Item -ItemType Directory -Path $stagingPath | Out-Null
    Copy-Item -LiteralPath $exePath -Destination (Join-Path $stagingPath $exeName)
    Copy-Item -LiteralPath (Join-Path $PSScriptRoot '使用说明.txt') -Destination $stagingPath
    New-Item -ItemType Directory -Force -Path $archiveFolder | Out-Null
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [IO.Compression.ZipFile]::CreateFromDirectory($stagingPath, $archivePath)
    & icacls.exe $archivePath /setintegritylevel M | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "Cannot set ordinary execution integrity: $archivePath" }
    Write-Output "OK: $archivePath"
    Get-FileHash -LiteralPath $exePath, $archivePath -Algorithm SHA256 | Format-Table -AutoSize
}
finally {
    if (Test-Path -LiteralPath $stagingPath) {
        $resolvedStage = (Resolve-Path -LiteralPath $stagingPath).Path
        if ($resolvedStage -ne [IO.Path]::GetFullPath($stagingPath) -or !$resolvedStage.StartsWith($temporaryRoot, [StringComparison]::OrdinalIgnoreCase)) {
            throw "Unexpected staging path; cleanup stopped: $resolvedStage"
        }
        Remove-Item -LiteralPath $resolvedStage -Recurse -Force
    }
}
