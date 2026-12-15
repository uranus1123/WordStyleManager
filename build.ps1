$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$csc="$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$office=(Get-ChildItem "$env:WINDIR\assembly\GAC_MSIL\office\15*\office.dll" | Select-Object -First 1).FullName
if(!$office){throw 'Office PIA required'}
New-Item -ItemType Directory -Force bin | Out-Null
& $csc /nologo /codepage:65001 /target:library /out:bin\StyleManager.dll /link:$office /reference:System.IO.Compression.dll,System.IO.Compression.FileSystem.dll Addin.cs Catalog.cs Panel.cs
if($LASTEXITCODE){throw 'Add-in build failed'}
& $csc /nologo /codepage:65001 /target:winexe /platform:x64 /out:bin\WordStyleManager-Setup.exe /resource:bin\StyleManager.dll,plugin Setup.cs Diagnostics.cs
if($LASTEXITCODE){throw 'Setup build failed'}
& $csc /nologo /codepage:65001 /target:winexe /platform:x64 /out:bin\WordStyleManager-Standalone.exe /reference:System.IO.Compression.dll,System.IO.Compression.FileSystem.dll Standalone.cs Catalog.cs Panel.cs
if($LASTEXITCODE){throw 'Standalone build failed'}
& $csc /nologo /codepage:65001 /out:bin\Smoke.exe /reference:bin\StyleManager.dll /reference:System.IO.Compression.dll,System.IO.Compression.FileSystem.dll Smoke.cs
if($LASTEXITCODE){throw 'Tests build failed'}
