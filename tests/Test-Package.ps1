param([string] $Msi = (Join-Path $PSScriptRoot '..\msi\NightSheets-Office-2.0.5-x64.msi'))
$ErrorActionPreference = 'Stop'
# Inspect the MSI database read-only. This test never executes the installer.
$path = (Resolve-Path -LiteralPath $Msi).Path
$m = New-Object -ComObject WindowsInstaller.Installer
$db = $m.GetType().InvokeMember('OpenDatabase','InvokeMethod',$null,$m,@($path,0))
function Get-NightSheetsRows([string]$sql,[int]$count) {
    $v = $db.GetType().InvokeMember('OpenView','InvokeMethod',$null,$db,@($sql))
    try {
        $null = $v.GetType().InvokeMember('Execute','InvokeMethod',$null,$v,$null)
        while ($true) {
            $r = $v.GetType().InvokeMember('Fetch','InvokeMethod',$null,$v,$null)
            if (!$r) {break}
            $values = for ($k=1;$k -le $count;$k++) {
                $r.GetType().InvokeMember('StringData','GetProperty',$null,$r,@($k))
            }
            $values -join '|'
        }
    } finally {
        $null = $v.GetType().InvokeMember('Close','InvokeMethod',$null,$v,$null)
    }
}
$props = @(Get-NightSheetsRows 'SELECT `Property`,`Value` FROM `Property`' 2)
foreach ($entry in 'ProductVersion|2.0.5','Manufacturer|NightSheets','REBOOT|ReallySuppress','MSIRESTARTMANAGERCONTROL|DisableShutdown') {
    if ($props -notcontains $entry) {throw "Missing property $entry"}
}
if ($props -match '^ALLUSERS\|[12]') {throw 'Expected per-user installation'}
$files = @(Get-NightSheetsRows 'SELECT `File`,`FileName`,`Version` FROM `File`' 3)
if ($files.Count -ne 1 -or $files[0] -notmatch '^AddinFile\|([^|]+\|)?NightSheets\.Office\.dll\|2\.0\.5\.0$') {
    throw 'Unexpected installer payload'
}
$reg = @(Get-NightSheetsRows 'SELECT `Root`,`Key`,`Name`,`Value` FROM `Registry`' 4)
if (!$reg.Count -or ($reg -notmatch '^1\|')) {throw 'Expected only HKCU entries'}
foreach ($hostName in 'Word','Excel') {
    $entry = "1|Software\Microsoft\Office\$hostName\Addins\NightSheets.Office|LoadBehavior|#3"
    if ($reg -notcontains $entry) {throw "Missing $hostName COM registration"}
}
if ($reg -notcontains '1|Software\Classes\CLSID\{26F710B5-C718-4BDF-BAD8-35269F69AF60}\InprocServer32|CodeBase|file:///[#AddinFile]') {
    throw 'Missing COM assembly location'
}
$actions = @(Get-NightSheetsRows 'SELECT `Action`,`Type`,`Source` FROM `CustomAction`' 3)
if ($actions.Count -ne 7 -or ($actions -notmatch '^[^|]+\|51\|Saved(Word|Excel)(Style|Enabled|Gutters)$')) {
    throw 'Unexpected custom actions'
}
Write-Output 'PASS MSI 2.0.5, per-user registration, one add-in DLL, preference setters only'
Get-FileHash -LiteralPath $path -Algorithm SHA256
