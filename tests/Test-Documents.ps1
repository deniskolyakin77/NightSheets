param(
    [ValidateSet('Word','Excel','Both')][string] $App = 'Both',
    [string] $OutputDirectory = (Join-Path $env:TEMP ('NightSheets-' + [Guid]::NewGuid().ToString('N'))),
    [switch] $ComparePdf,
    [switch] $CompileOnly
)
$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$exe = Join-Path $PSScriptRoot ("DocumentCheck-$PID.exe")
try {
    & $compiler /nologo /target:exe /platform:x64 /optimize+ /codepage:65001 /warn:4 /warnaserror+ "/out:$exe" "$PSScriptRoot\DocumentCheck.cs"
    if ($LASTEXITCODE -ne 0) {throw 'Failed to build DocumentCheck'}
    if ($CompileOnly) {Write-Output 'DocumentCheck compiled'; return}
    if ($ComparePdf) {$poppler = (Get-Command pdftoppm.exe -CommandType Application -ErrorAction Stop | Select-Object -First 1).Source}
    if (Test-Path -LiteralPath $OutputDirectory) {throw 'Choose a new test directory'}
    $output = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
    Write-Output "Only test files in $output will be used. Keep this directory private."
    foreach ($hostName in 'Word','Excel') {
        if ($App -ne 'Both' -and $App -ne $hostName) {continue}
        $dir = Join-Path $output $hostName
        & $exe $hostName $dir
        if ($LASTEXITCODE -ne 0) {throw "Document test failed for $hostName"}
        if ($ComparePdf) {
            $hashes = foreach ($mode in 'light','dark') {
                $base = Join-Path $dir "$hostName-$mode"
                & $poppler -r 144 -png "$base.pdf" "$base"
                if ($LASTEXITCODE -ne 0) {throw 'PDF rendering failed'}
                $pages = @(Get-ChildItem -LiteralPath $dir -Filter "$hostName-$mode-*.png" | Sort-Object Name)
                if ($pages.Count -eq 0) {throw 'Missing PDF pages'}
                ($pages | ForEach-Object {(Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash}) -join ','
            }
            if ($hashes[0] -ne $hashes[1]) {throw "PDF renderings differ for $hostName"}
            Write-Output "PASS $hostName PDF comparison at 144 dpi $($hashes[0])"
        }
    }
} finally {
    if (Test-Path -LiteralPath $exe) {Remove-Item -LiteralPath $exe}
}
