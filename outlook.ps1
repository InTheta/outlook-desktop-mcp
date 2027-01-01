$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName UIAutomationClient
$a=[System.Windows.Automation.AutomationElement]
$ids=@(Get-Process olk -ErrorAction SilentlyContinue | ForEach-Object {$_.Id})
$windows=@($a::RootElement.FindAll('Children',[System.Windows.Automation.Condition]::TrueCondition) | Where-Object {$_.Current.ProcessId -in $ids -and $_.Current.Name})
$items=foreach($w in $windows){
  $id=$w.Current.NativeWindowHandle
  if($args.Count -eq 0){[pscustomobject]@{handle=$id;title=$w.Current.Name};continue}
  if($id -ne [int64]$args[0]){continue}
  foreach($e in $w.FindAll('Descendants',[System.Windows.Automation.Condition]::TrueCondition)){
    try{
      $c=$e.Current
      $kind=$c.ControlType.ProgrammaticName
      if(!$c.IsOffscreen -and $c.Name -and $kind -in 'ControlType.Text','ControlType.ListItem','ControlType.Document','ControlType.DataItem','ControlType.Hyperlink','ControlType.TreeItem'){
        [pscustomobject]@{kind=$kind;text=$c.Name.Substring(0,[Math]::Min(1800,$c.Name.Length))}
      }
    }catch{}
  }
}
ConvertTo-Json -InputObject @($items) -Compress
