$ErrorActionPreference = 'Stop'
Push-Location -LiteralPath $PSScriptRoot
try {
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    New-Item -ItemType Directory -Force -Path '..\dist' | Out-Null
    & $compiler /nologo /target:exe /platform:x64 /optimize+ /warnaserror /out:..\dist\PstFind.exe Program.cs Properties.cs PstFile.cs
    if ($LASTEXITCODE) { throw 'PstFind compilation failed.' }
    Write-Output 'Built dist\PstFind.exe'
}
finally { Pop-Location }
