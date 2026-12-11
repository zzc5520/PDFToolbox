param([string]$OutputName = 'PDFToolbox.exe')

$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$project = Split-Path -Parent $PSScriptRoot
$output = Join-Path $project $OutputName
$libraryDir = Join-Path $PSScriptRoot 'lib'
$pdfLibrary = Join-Path $libraryDir 'PdfSharp-gdi.dll'
$license = Join-Path $libraryDir 'ThirdPartyNotices.txt'
$compilerArgs = @(
    '/nologo', '/target:winexe', '/platform:x64', '/optimize+', '/codepage:65001'
    "/win32manifest:$PSScriptRoot\App.manifest", "/out:$output"
    '/reference:System.Windows.Forms.dll', '/reference:System.Drawing.dll', '/reference:Microsoft.CSharp.dll'
    '/reference:System.IO.Compression.dll', '/reference:System.IO.Compression.FileSystem.dll'
    '/reference:System.Xml.Linq.dll', '/reference:System.Web.Extensions.dll'
    "/reference:$pdfLibrary", "/resource:$license,ExcelToPdf.ThirdPartyNotices.txt"
    "/resource:$PSScriptRoot\native\pdfium.dll,ExcelToPdf.Native.pdfium.dll"
    "/resource:$PSScriptRoot\RecognizePages.ps1,ExcelToPdf.RecognizePages.ps1"
)

$nativeNotices = Join-Path $PSScriptRoot 'native\Notices.txt'
$compilerArgs += "/resource:$nativeNotices,ExcelToPdf.Native.Notices.txt"

foreach ($library in Get-ChildItem -LiteralPath $libraryDir -Filter '*.dll') {
    $compilerArgs += "/resource:$($library.FullName),ExcelToPdf.Libraries.$($library.Name)"
}

foreach ($source in Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.cs') {
    $compilerArgs += $source.FullName
}

& $compiler @compilerArgs
if ($LASTEXITCODE -ne 0) {
    throw 'PDFToolbox build failed.'
}
