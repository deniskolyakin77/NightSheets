param(
    [string] $DllPath = (Join-Path $PSScriptRoot '..\NightSheets.Office.dll')
)
$ErrorActionPreference = 'Stop'
$file = (Resolve-Path -LiteralPath $DllPath).Path
$identity = [Reflection.AssemblyName]::GetAssemblyName($file).FullName
if ($identity -ne 'NightSheets.Office, Version=2.0.5.0, Culture=neutral, PublicKeyToken=null') {
    throw "Wrong .NET assembly identity: $identity"
}
Add-Type -AssemblyName System.IO.Compression.FileSystem
Push-Location -LiteralPath $PSScriptRoot
$previousTemp = $env:TEMP
$previousTmp = $env:TMP
try {
    $env:TEMP = $PSScriptRoot
    $env:TMP = $PSScriptRoot
    $package = Join-Path $PSScriptRoot 'wix.3.14.1.nupkg'
    if (-not (Test-Path -LiteralPath $package)) {
        Invoke-WebRequest -UseBasicParsing -Uri 'https://api.nuget.org/v3-flatcontainer/wix/3.14.1/wix.3.14.1.nupkg' -OutFile $package
    }
    if ((Get-FileHash -LiteralPath $package -Algorithm SHA256).Hash -ne '15D50463C73DCE31FBEA5440AC33AF47E92D54D4188166D207E9E39577B8FE0F') {
        throw 'WiX package checksum mismatch'
    }
    if (-not (Test-Path -LiteralPath 'wix\tools\light.exe')) {
        [IO.Compression.ZipFile]::ExtractToDirectory($package, (Join-Path $PSScriptRoot 'wix'))
    }
    & '.\wix\tools\candle.exe' -nologo -arch x64 "-dDllPath=$file" -out 'Office.wixobj' 'Office.wxs'
    if ($LASTEXITCODE -ne 0) {throw 'WiX compilation failed'}
    & '.\wix\tools\light.exe' -nologo -cultures:ru-ru -ext 'WixUIExtension' -out 'NightSheets-Office-2.0.5-x64.msi' 'Office.wixobj'
    if ($LASTEXITCODE -ne 0) {throw 'WiX linking failed'}
    Get-FileHash -LiteralPath 'NightSheets-Office-2.0.5-x64.msi' -Algorithm SHA256
} finally {
    $env:TEMP = $previousTemp
    $env:TMP = $previousTmp
    Pop-Location
}
