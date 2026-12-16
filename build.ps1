$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$csc="$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$office=(Get-ChildItem "$env:WINDIR\assembly\GAC_MSIL\office\15*\office.dll" | Select-Object -First 1).FullName
if(!$office){throw 'Office PIA required'}
New-Item -ItemType Directory -Force bin | Out-Null
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\ilasm.exe" /dll /x64 /pe64 /output=bin\WordBridge.dll WordBridge.il
if($LASTEXITCODE){throw "Bridge build failed"}
& $csc /nologo /codepage:65001 /target:library /out:bin\StyleManager.dll /link:$office /reference:System.IO.Compression.dll,System.IO.Compression.FileSystem.dll WordFactory.cs Addin.cs Catalog.cs Panel.cs Cleanup.cs
if($LASTEXITCODE){throw 'Add-in build failed'}
& $csc /nologo /codepage:65001 /target:winexe /platform:x64 /out:bin\WordStyleManager-Setup.exe /resource:bin\WordBridge.dll,bridge /resource:bin\StyleManager.dll,plugin Setup.cs Diagnostics.cs
if($LASTEXITCODE){throw 'Setup build failed'}
& $csc /nologo /codepage:65001 /target:winexe /platform:x64 /out:bin\WordStyleManager-Standalone.exe /reference:System.IO.Compression.dll,System.IO.Compression.FileSystem.dll Standalone.cs Catalog.cs Panel.cs Cleanup.cs
if($LASTEXITCODE){throw 'Standalone build failed'}
& $csc /nologo /codepage:65001 /out:bin\Smoke.exe /reference:$office /reference:bin\StyleManager.dll /reference:System.IO.Compression.dll,System.IO.Compression.FileSystem.dll Smoke.cs
if($LASTEXITCODE){throw 'Tests build failed'}
& .\bin\Smoke.exe --ribbon
if($LASTEXITCODE){throw 'Invalid ribbon layout'}
