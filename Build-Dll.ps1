$ErrorActionPreference='Stop'
$root = $PSScriptRoot
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$ext = Join-Path $env:WINDIR 'assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll'
$pia = Join-Path $env:WINDIR 'assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL'
foreach($ref in $compiler,$ext,$pia) {
    if (!(Test-Path -LiteralPath $ref)) {throw "Missing build dependency $ref"}
}
& $compiler /nologo /target:library /platform:x64 /optimize+ /codepage:65001 /warn:4 /warnaserror+ "/out:$root\NightSheets.Office.dll" "/reference:$ext" "/reference:$pia" "/resource:$root\Night32.png,Night32.png" "$root\OfficeAddin.cs" "$root\Filter.cs" "$root\RibbonPicture.cs"
if ($LASTEXITCODE -ne 0) {throw 'Failed to build add-in'}
[Reflection.AssemblyName]::GetAssemblyName("$root\NightSheets.Office.dll").FullName
