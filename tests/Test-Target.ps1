param([string] $Filter = (Join-Path $PSScriptRoot '..\Filter.cs'))
$ErrorActionPreference='Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$exe = Join-Path $PSScriptRoot ("TargetCheck-$PID.exe")
try {
    & $compiler /nologo /target:exe /platform:x64 /codepage:65001 /warnaserror+ "/out:$exe" $Filter "$PSScriptRoot\TargetCheck.cs"
    if ($LASTEXITCODE -ne 0) {throw 'Failed to build TargetCheck'}
    & $exe
    if ($LASTEXITCODE -ne 0) {throw 'TargetCheck failed'}
} finally {
    if (Test-Path -LiteralPath $exe) {Remove-Item -LiteralPath $exe}
}
