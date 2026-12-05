param(
    [Parameter(Mandatory = $true)][string]$FFmpeg,
    [string]$Python = 'python',
    [string]$Dist = '.\dist',
    [string]$BuildDir = '.\build'
)

$ErrorActionPreference = 'Stop'
$ffmpegFile = (Resolve-Path -LiteralPath $FFmpeg).Path
$distPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Dist)
$buildPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($BuildDir)
$license = Join-Path (Split-Path (Split-Path $ffmpegFile)) 'LICENSE'
$upstreamReadme = Join-Path (Split-Path (Split-Path $ffmpegFile)) 'README.txt'
$icon = Join-Path $PSScriptRoot 'converter.ico'
$meta = @()
if (Test-Path -LiteralPath $license) { $meta += @('--add-data', "${license}:media") }
if (Test-Path -LiteralPath $upstreamReadme) { $meta += @('--add-data', "${upstreamReadme}:media") }

& $Python (Join-Path $PSScriptRoot 'create_icon.py')
if ($LASTEXITCODE -ne 0) { throw 'Icon generation failed.' }

$arguments = @(
    '-m', 'PyInstaller', '--noconfirm', '--clean', '--onefile', '--windowed', '--noupx',
    '--name', 'Offline Convert', '--icon', $icon, '--distpath', $distPath,
    '--workpath', (Join-Path $buildPath 'pyinstaller'), '--specpath', $buildPath,
    '--add-data', "${icon}:.", '--add-data', "${ffmpegFile}:media",
    '--collect-data', 'pypdfium2', '--collect-data', 'pypdfium2_raw',
    '--collect-binaries', 'pypdfium2_raw', '--collect-binaries', 'pillow_heif', '--collect-binaries', 'PIL'
) + $meta + @((Join-Path $PSScriptRoot 'app.py'))
& $Python @arguments
if ($LASTEXITCODE -ne 0) { throw 'Executable build failed.' }
