# Build a Windows x64 ZIP with Python and the PDF tools bundled together.
# Use a Python 3.13 x64 environment with requirements.txt and PyInstaller 6.22.3 installed.
# Place these upstream downloads in build\portable-deps or pass -AssetsDirectory.
# https://github.com/ArtifexSoftware/ghostpdl-downloads/releases/download/gs10080/gs10080w64.exe
# https://codeload.github.com/coherentgraphics/cpdf-binaries/zip/refs/tags/v2.8.1 (cpdf-2.8.1-binaries.zip)
# https://github.com/fhanau/Efficient-Compression-Tool/releases/download/v0.9.5/ect-0.9.5-win64.zip
# https://codeload.github.com/fhanau/Efficient-Compression-Tool/zip/refs/tags/v0.9.5 (ect-0.9.5-source.zip)
[CmdletBinding()]
param(
    [string]$Python = "$PSScriptRoot\build\release-venv\Scripts\python.exe",
    [string]$AssetsDirectory = "$PSScriptRoot\build\portable-deps",
    [string]$SevenZip = "$env:ProgramFiles\7-Zip\7z.exe",
    [string]$CrtDirectory
)

$ErrorActionPreference = 'Stop'
$Python = (Resolve-Path -LiteralPath $Python).Path
$AssetsDirectory = (Resolve-Path -LiteralPath $AssetsDirectory).Path
$SevenZip = (Resolve-Path -LiteralPath $SevenZip).Path

if (-not $CrtDirectory) {
    $crt = Get-ChildItem -Path "$env:ProgramFiles\Microsoft Visual Studio\*\*\VC\Redist\MSVC\*\x64\Microsoft.VC*.CRT\msvcp140.dll" -File |
        Sort-Object { [version]$_.VersionInfo.FileVersionRaw } -Descending |
        Select-Object -First 1
    if (-not $crt) {
        throw 'Pass -CrtDirectory with the x64 Visual C++ CRT redistributable directory from Visual Studio.'
    }
    $CrtDirectory = $crt.DirectoryName
}

$crtFiles = 'msvcp140.dll', 'vcruntime140.dll', 'vcruntime140_1.dll' |
    ForEach-Object { (Resolve-Path -LiteralPath (Join-Path $CrtDirectory $_)).Path }
$gsInstaller = (Resolve-Path -LiteralPath "$AssetsDirectory\gs10080w64.exe").Path
if ((Get-FileHash -Algorithm SHA256 -LiteralPath $gsInstaller).Hash -ne '52a91b8bf09298788d7a57b9206127026c23eacd75405f0a131e26dc381dce50') {
    throw 'The Ghostscript installer checksum differs from the official Windows x64 release.'
}

Push-Location -LiteralPath $PSScriptRoot
$previousCache = $env:PYINSTALLER_CONFIG_DIR
try {
    $version = & $Python -B -c 'from constants import APP_VERSION; print(APP_VERSION)'
    if ($LASTEXITCODE -ne 0 -or $version -notmatch '^\d+\.\d+\.\d+$') {
        throw 'Could not read the app version from constants.py.'
    }
    $outputDirectory = New-Item -ItemType Directory -Path 'dist' -Force
    $zipName = "MinimalPDF-Compress-v$version-win-x64-compact.zip"
    $outputZip = Join-Path $outputDirectory.FullName $zipName
    if (Test-Path -LiteralPath $outputZip) {
        throw "Move the existing $zipName before making a replacement."
    }

    $buildName = 'build\portable-' + [guid]::NewGuid().ToString('N').Substring(0, 8)
    $work = (New-Item -ItemType Directory -Path $buildName).FullName
    $env:PYINSTALLER_CONFIG_DIR = "$work\pyinstaller-cache"
    $gs = "$work\Ghostscript"
    # The official Ghostscript build embeds its fonts, CMaps and ICC profiles in the DLL.
    & $SevenZip x $gsInstaller -y '-bso0' '-bsp0' "-o$gs" 'bin/gswin64c.exe' 'bin/gsdll64.dll' 'doc/COPYING'
    if ($LASTEXITCODE -ne 0) {
        throw 'Could not extract the Ghostscript runtime.'
    }
    Expand-Archive -LiteralPath "$AssetsDirectory\cpdf-2.8.1-binaries.zip" -DestinationPath "$work\cpdf"
    Expand-Archive -LiteralPath "$AssetsDirectory\ect-0.9.5-win64.zip" -DestinationPath "$work\ect"
    Expand-Archive -LiteralPath "$AssetsDirectory\ect-0.9.5-source.zip" -DestinationPath "$work\ect-source"

    $pikeDlls = & $Python -B -c 'from pathlib import Path; import sysconfig; print(Path(sysconfig.get_path("platlib")) / "pikepdf.libs")'
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $pikeDlls -PathType Container)) {
        throw 'The build environment is missing the Windows pikepdf wheel.'
    }
    $icon = Join-Path $PSScriptRoot 'pdf.ico'
    & $Python -m PyInstaller --onedir --windowed --noupx --name MinimalPDF-Compress `
        --icon $icon --add-data "${icon}:." --add-binary "${pikeDlls}:pikepdf.libs" `
        --collect-data pikepdf --copy-metadata pikepdf --copy-metadata Pillow `
        --copy-metadata lxml --copy-metadata packaging --copy-metadata windnd --copy-metadata pyinstaller `
        --distpath "$work\dist" --workpath "$work\pyi" --specpath $work main.py
    if ($LASTEXITCODE -ne 0) {
        throw 'PyInstaller could not build the app.'
    }

    $bundle = "$work\dist\MinimalPDF-Compress"
    $runtime = "$bundle\_internal"
    foreach ($required in "$bundle\MinimalPDF-Compress.exe", "$runtime\python313.dll", "$runtime\_tcl_data\init.tcl", "$runtime\_tk_data\tk.tcl") {
        if (-not (Test-Path -LiteralPath $required -PathType Leaf)) {
            throw "The PyInstaller output is missing $required. Check the Python and Tcl/Tk installation."
        }
    }

    $cpdf = "$work\cpdf\cpdf-binaries-2.8.1"
    $ectSource = "$work\ect-source\Efficient-Compression-Tool-0.9.5"
    $bin = (New-Item -ItemType Directory -Path "$runtime\bin").FullName
    Copy-Item -LiteralPath "$gs\bin\gswin64c.exe", "$gs\bin\gsdll64.dll", "$cpdf\Windows64bit\cpdf.exe", "$work\ect\ect.exe" -Destination $bin
    Copy-Item -LiteralPath $crtFiles -Destination $bin

    $licenses = (New-Item -ItemType Directory -Path "$bundle\licenses").FullName
    Copy-Item -LiteralPath "$gs\doc\COPYING" -Destination "$licenses\Ghostscript-AGPL-3.0.txt"
    Copy-Item -LiteralPath "$cpdf\LICENSE.md" -Destination "$licenses\Coherent-PDF-AGPL-3.0.txt"
    Copy-Item -LiteralPath "$cpdf\ACKNOWLEDGEMENTS.md" -Destination "$licenses\Coherent-PDF-Acknowledgements.txt"
    Copy-Item -LiteralPath "$ectSource\licenses" -Destination "$licenses\ECT" -Recurse
    Copy-Item -LiteralPath "$ectSource\License.txt" -Destination "$licenses\ECT\ECT-License.txt"

    if (Test-Path -LiteralPath "$PSScriptRoot\LICENSE" -PathType Leaf) {
        Copy-Item -LiteralPath "$PSScriptRoot\LICENSE" -Destination $bundle
    }
    $pythonHome = & $Python -B -c 'import sys; print(sys.base_prefix)'
    Copy-Item -LiteralPath "$pythonHome\LICENSE.txt" -Destination "$licenses\Python-LICENSE.txt"
    Get-ChildItem -LiteralPath "$pythonHome\tcl" -Directory | ForEach-Object {
        $terms = Join-Path $_.FullName 'license.terms'
        if (Test-Path -LiteralPath $terms -PathType Leaf) {
            Copy-Item -LiteralPath $terms -Destination "$licenses\$($_.Name)-license.terms"
        }
    }
    @'
Ghostscript 10.08.0 (GNU AGPL v3)
https://github.com/ArtifexSoftware/ghostpdl-downloads/releases/download/gs10080/ghostscript-10.08.0.tar.xz

Coherent PDF 2.8.1 (GNU AGPL v3)
https://github.com/johnwhitington/cpdf-source/tree/v2.8.1
https://github.com/johnwhitington/camlpdf/tree/v2.8.1

Efficient Compression Tool 0.9.5
https://github.com/fhanau/Efficient-Compression-Tool/tree/v0.9.5

Microsoft Visual C++ Redistributable (x64)
https://learn.microsoft.com/en-us/cpp/windows/redistributing-visual-cpp-files

Python package notices are in the corresponding _internal/*.dist-info directories.
'@ | Set-Content -LiteralPath "$licenses\Third-Party-Sources.txt" -Encoding UTF8

    $stagedZip = Join-Path $work $zipName
    [IO.Compression.ZipFile]::CreateFromDirectory($bundle, $stagedZip, [IO.Compression.CompressionLevel]::Optimal, $true)
    Move-Item -LiteralPath $stagedZip -Destination $outputZip
    Get-FileHash -Algorithm SHA256 -LiteralPath $outputZip
} finally {
    $env:PYINSTALLER_CONFIG_DIR = $previousCache
    Pop-Location
}
