param(
    [ValidateSet('Both','Word','Excel')][string] $App='Both',
    [switch] $CompileOnly
)
$ErrorActionPreference='Stop'
$root=Split-Path -Parent $PSScriptRoot
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$ext = Join-Path $env:WINDIR 'assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll'
$pia = Join-Path $env:WINDIR 'assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL'
$exe=Join-Path $PSScriptRoot ("FocusCheck-$PID.exe")
try {
    & $compiler /nologo /target:exe /platform:x64 /optimize+ /codepage:65001 /warn:4 /warnaserror+ "/out:$exe" "/reference:$ext" "/reference:$pia" "/resource:$root\Night32.png,Night32.png" "$root\OfficeAddin.cs" "$root\Filter.cs" "$root\RibbonPicture.cs" "$PSScriptRoot\FocusCheck.cs"
    if ($LASTEXITCODE -ne 0) {throw 'Failed to build FocusCheck'}
    if ($CompileOnly) {Write-Output 'FocusCheck compiled';return}
    $failed=@()
    foreach ($hostName in 'Word','Excel') {
        if ($App -ne 'Both' -and $App -ne $hostName) {continue}
        & $exe $hostName
        if ($LASTEXITCODE -ne 0) {$failed += $hostName}
    }
    if ($failed.Count -gt 0) {throw ("FocusCheck failed for " + ($failed -join ', '))}
} finally {
    if (Test-Path -LiteralPath $exe) {Remove-Item -LiteralPath $exe}
}
