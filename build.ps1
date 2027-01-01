[CmdletBinding()]
param(
    [string]$Office15Path = (Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Shared\Visual Studio Tools for Office\PIA\Office15'),
    [string]$ExtensibilityPath = (Join-Path ${env:ProgramFiles(x86)} 'Common Files\microsoft shared\MSEnv\PublicAssemblies\extensibility.dll'),
    [switch]$SkipPackage,
    [switch]$TestOutlook,
    [switch]$TestLive
)

$ErrorActionPreference = 'Stop'
Push-Location -LiteralPath $PSScriptRoot
try {
    $locator = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
    $msbuild = & $locator -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
    if (!$msbuild) { throw 'Visual Studio MSBuild was not found.' }
    $sdk = Join-Path ${env:ProgramFiles(x86)} 'Microsoft SDKs\Windows\v10.0A\bin'
    $sn = Get-ChildItem -Path "$sdk\NETFX * Tools\sn.exe" | Sort-Object FullName -Descending | Select-Object -First 1 -ExpandProperty FullName
    if (!$sn) { throw 'Install .NET Framework SDK tools for sn.exe.' }
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    $office = Join-Path $Office15Path 'Office.dll'
    $outlook = Join-Path $Office15Path 'Microsoft.Office.Interop.Outlook.dll'
    foreach ($pia in @($office, $outlook)) {
        if ([Reflection.AssemblyName]::GetAssemblyName($pia).Version.Major -ne 15) { throw "Expected version 15 Office interop assembly at $pia" }
    }
    if (!(Test-Path -LiteralPath 'SpamBayes\SpamBayes.snk')) {
        & $sn -q -k SpamBayes\SpamBayes.snk
        if ($LASTEXITCODE) { throw 'Unable to create the local strong-name key.' }
    }
    & $msbuild SpamBayes.sln /nologo /v:minimal /t:Rebuild /p:Configuration=Release /p:Platform=x64 /p:UseSharedCompilation=false "/p:Office15Path=$Office15Path" "/p:ExtensibilityPath=$ExtensibilityPath"
    if ($LASTEXITCODE) { throw 'Add-in build failed.' }
    $bin = Join-Path $PSScriptRoot 'SpamBayes\bin\Release'
    $dll = Join-Path $bin 'SpamBayes.Outlook.dll'
    & $sn -q -vf $dll
    if ($LASTEXITCODE) { throw 'Invalid assembly strong name.' }
    $setup = Join-Path $bin 'Setup.exe'
    $references = @("/link:$office", "/link:$ExtensibilityPath")
    & $csc /nologo /warnaserror /optimize /target:winexe /platform:x64 "/out:$setup" "/reference:$dll" @references Setup.cs OutlookHost.cs
    if ($LASTEXITCODE) { throw 'Setup build failed.' }
    $testSetup = Start-Process -FilePath $setup -ArgumentList '/check' -WindowStyle Hidden -Wait -PassThru
    if ($testSetup.ExitCode) { throw 'Setup check failed.' }
    Write-Output 'Setup registration plan verified without installation.'
    # Standalone offline updater. Share the add-in's file format and tokenizer
    # and the read-only PST reader without loading Outlook or the add-in DLL.
    $refresh = Join-Path $bin 'RefreshTraining.exe'
    $sources = @('SpamBayes\Classifier.cs','SpamBayes\TrainingStore.cs','SpamBayes\Settings.cs',
                 'SpamBayes\Tokenizer.cs','SpamBayes\HeaderTokenizer.cs','PstFind\PstFile.cs',
                 'PstFind\Properties.cs','RefreshTraining\HeaderRefresh.cs','RefreshTraining\Program.cs')
    # The CLI only deserializes the shared Settings fields (CS0649).
    & $csc /nologo /warnaserror /nowarn:0649 /optimize /target:exe /platform:x64 "/out:$refresh" "/link:$outlook" /r:System.Runtime.Serialization.dll @sources
    if ($LASTEXITCODE) { throw 'RefreshTraining build failed.' }
    & $refresh --help | Out-Null
    if ($LASTEXITCODE) { throw 'RefreshTraining startup check failed.' }
    # Activate the built add-in from test processes without writing HKCU or launching Outlook.
    $token = [BitConverter]::ToString([Reflection.AssemblyName]::GetAssemblyName($dll).GetPublicKeyToken()).Replace('-', '').ToLowerInvariant()
    $identity = "<assemblyIdentity name=""SpamBayes.Outlook"" version=""1.0.0.0"" publicKeyToken=""$token"" type=""win32"" />"
    $manifest = Join-Path $bin 'Tests.manifest'
    @"
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <assemblyIdentity name="SpamBayes.Tests" version="1.0.0.0" type="win32" />
  <dependency><dependentAssembly>$identity</dependentAssembly></dependency>
</assembly>
"@ | Set-Content -LiteralPath $manifest -Encoding ASCII
    @"
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  $identity
  <clrClass clsid="{DA39067B-C085-473A-B782-49ECEC64E1D7}" progid="SpamBayes.Outlook2021"
            name="SpamBayes.AddIn" threadingModel="Both" runtimeVersion="v4.0.30319" />
</assembly>
"@ | Set-Content -LiteralPath (Join-Path $bin 'SpamBayes.Outlook.manifest') -Encoding ASCII
    $test = Join-Path $bin 'Tests-x64.exe'
    & $csc /nologo /warnaserror /target:exe "/win32manifest:$manifest" /platform:x64 "/out:$test" @references "/link:$outlook" /r:System.Runtime.Serialization.dll /resource:SpamBayes\Ribbon.xml,SpamBayes.Ribbon.xml SpamBayes\*.cs Tests\*.cs OutlookHost.cs
    if ($LASTEXITCODE) { throw 'Test compilation failed.' }
    $testArgs = @($dll)
    if ($TestOutlook -or $TestLive) { $testArgs += '/outlook' }
    if ($TestLive) { $testArgs += '/live' }
    & $test @testArgs
    if ($LASTEXITCODE) { throw 'Tests failed for x64.' }
    if (!$SkipPackage) {
        New-Item -ItemType Directory -Force -Path dist | Out-Null
        # Keep the directly runnable installer in sync with the ZIP.
        Copy-Item -LiteralPath @($dll, $setup, $refresh, 'README.md') -Destination 'dist' -Force
        $package = @('dist\SpamBayes.Outlook.dll', 'dist\Setup.exe', 'dist\RefreshTraining.exe', 'dist\README.md')
        Compress-Archive -LiteralPath $package -DestinationPath 'dist\SpamBayes-Outlook2021-x64.zip' -Force
        Write-Output 'Built dist\SpamBayes-Outlook2021-x64.zip'
    }
}
finally { Pop-Location }
