$ErrorActionPreference='Stop'
$asm=[Reflection.Assembly]::LoadFile((Resolve-Path -LiteralPath "$PSScriptRoot\..\NightSheets.Office.dll").Path)
$impl=$asm.GetType('NightSheets.OfficeAddin')
$instance=[Activator]::CreateInstance($impl)
foreach ($hostName in 'Word','Excel'){
    $impl.GetField('excel','NonPublic, Instance').SetValue($instance,($hostName -eq 'Excel'))
    [xml]$xml=$instance.GetCustomUI('Microsoft.'+$hostName+'.Document')
    $tabs=@($xml.customUI.ribbon.tabs.tab)
    if($tabs.Count -ne 2){throw 'Wrong tabs count'}
    if($tabs[0].idMso -ne 'TabHome' -or $tabs[1].idMso -ne 'TabView'){throw 'Wrong tab placement'}
    $ids=@($xml.SelectNodes('//*[@id]') | Foreach-Object {$_.id})
    if(($ids|Sort-Object -Unique).Count -ne $ids.Count){throw 'Duplicate id'}
    foreach($tab in $tabs){
       $control=$tab.group.toggleButton
       $msg=$hostName+' '+$tab.idMso+' '+$control.label+' '+$control.getPressed+' '+$control.onAction
       if($control.onAction -ne 'SetDark' -or $control.getPressed -ne 'IsDark'){throw $msg}
       $msg
    }
    if(($null -eq $tabs[1].group.checkBox) -ne ($hostName -eq 'Excel')){throw 'Wrong gutter option'}
    if($null -eq $instance.GetNightImage($null)){throw 'image missing'}
}
