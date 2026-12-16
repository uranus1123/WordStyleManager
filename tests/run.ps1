$ErrorActionPreference = 'Stop'
Push-Location (Split-Path $PSScriptRoot -Parent)
try {
    New-Item -ItemType Directory -Force bin | Out-Null
    $compiler = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    & $compiler /nologo /codepage:65001 /out:bin\CatalogTests.exe /reference:System.IO.Compression.dll,System.IO.Compression.FileSystem.dll Catalog.cs tests\CatalogTests.cs
    if ($LASTEXITCODE) { throw 'Compilation failed' }
    & .\bin\CatalogTests.exe
    if ($LASTEXITCODE) { throw 'Catalog tests failed' }
} finally {
    Pop-Location
}
