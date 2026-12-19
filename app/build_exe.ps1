# Build the single-file Windows executable with PyInstaller.
# Usage:
#   1. Put ffmpeg.exe (and its DLLs, if any) into .\ffmpeg_bin\
#   2. pip install -r requirements.txt
#   3. powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
param(
    [string]$FfmpegDir = (Join-Path $PSScriptRoot 'ffmpeg_bin')
)
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$outRoot = Join-Path $here 'dist'

if (-not (Test-Path (Join-Path $FfmpegDir 'ffmpeg.exe'))) {
    throw "ffmpeg.exe not found in $FfmpegDir. Download a Windows ffmpeg build and place ffmpeg.exe (plus any DLLs) there."
}

$pyiArgs = @(
    '-m', 'PyInstaller', '--noconfirm', '--clean', '--onefile', '--windowed',
    '--name', 'DrumScoreGenerator',
    '--icon', (Join-Path $here 'icon.ico'),
    '--distpath', $outRoot,
    '--workpath', (Join-Path $here 'build'),
    '--specpath', (Join-Path $here 'build'),
    '--collect-data', 'docx',
    '--hidden-import', 'docx', '--hidden-import', 'fitz',
    '--hidden-import', 'numpy', '--hidden-import', 'PIL',
    '--add-data', "$(Join-Path $here 'app.ico');."
)
Get-ChildItem -LiteralPath $FfmpegDir -File | Where-Object { $_.Extension -in '.exe', '.dll' } | ForEach-Object {
    $pyiArgs += @('--add-binary', "$($_.FullName);ffmpeg")
}
$pyiArgs += (Join-Path $here 'drumscore.py')

& python @pyiArgs
if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed" }
Write-Host "Built: $(Join-Path $outRoot 'DrumScoreGenerator.exe')"
