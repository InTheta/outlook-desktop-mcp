param([int]$Handle,[string]$Subject,[string]$Mode)
$ErrorActionPreference='Stop'
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$a=[System.Windows.Automation.AutomationElement];$t=[System.Windows.Automation.ControlType];$w=$a::FromHandle([IntPtr]$Handle)
function Ui($type,$pat){$w.FindAll('Descendants',[System.Windows.Automation.PropertyCondition]::new($a::ControlTypeProperty,$type))|Where-Object {$_.Current.Name -match $pat}}
$val=[System.Windows.Automation.ValuePattern]::Pattern
$tp=[System.Windows.Automation.TextPattern]
$body=Ui $t::Edit '^Message body$'

Add-Type 'using System;using System.Runtime.InteropServices; public static class NativeFocus { [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow(); }'

if((Get-Process -Id $w.Current.ProcessId).ProcessName -ne 'olk'){throw 'Wrong process'}
if($Mode -eq 'activate'){
 if($body){return}
 $button=@(Ui $t::Button '^Continue editing$')
 if($Subject -notmatch '^MCP rich test [a-f0-9]{8}$' -or @(Ui $t::Text ('^'+$Subject+'$')).Count -ne 1 -or $button.Count -ne 1){throw 'Wrong preview'}
 $button[0].GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
 Start-Sleep -Milliseconds 850
 return
}
if((Ui $t::Edit '^Subject$').GetCurrentPattern($val).Current.Value -cne $Subject -or $Subject -notmatch '^MCP rich test [a-f0-9]{8}$'){throw 'Wrong fixture'}
$p=$body.GetCurrentPattern($tp::Pattern)
$before="Before Target after`nFixture signature"
$after="Before Updated after`nFixture signature"
if($Mode -eq 'style'){
 if(!$p.DocumentRange.GetText(-1).Trim().Equals($before)){throw 'Unexpected fixture'}
 Add-Type -AssemblyName System.Windows.Forms
 foreach($word in 'Target','Fixture signature'){
  $bold=$word -eq 'Target'
  $body.SetFocus()
  Start-Sleep -Milliseconds 260
  $q=$p.DocumentRange.FindText($word,$false,$false)
  if(!$q -or !$p.DocumentRange.GetText(-1).Trim().Equals($before)){throw 'Fixture changed'}
  if($bold -and $q.GetAttributeValue($tp::FontWeightAttribute) -eq 700){continue}
  if(!$bold -and $q.GetAttributeValue($tp::IsItalicAttribute) -eq $true){continue}
  $q.Select()
  Start-Sleep -Milliseconds 240
  if(!$p.GetSelection()[0].GetText(-1).Equals($word) -or !$body.Current.HasKeyboardFocus -or [NativeFocus]::GetForegroundWindow().ToInt64() -ne $Handle){throw 'Focus changed'}
  if($bold){[System.Windows.Forms.SendKeys]::SendWait('^b')}else{[System.Windows.Forms.SendKeys]::SendWait('^i')}
  Start-Sleep -Milliseconds 450
 }
}
$r=$p.DocumentRange
$word=if($Mode -in 'style','baseline','original'){'Target'}else{'Updated'}
if(!$r.GetText(-1).Trim().Equals($before.Replace('Target',$word)) -or $r.FindText($word,$false,$false).GetAttributeValue($tp::FontWeightAttribute) -ne 700 -or $r.FindText('signature',$false,$false).GetAttributeValue($tp::IsItalicAttribute) -ne $true -or $r.FindText('Fixture',$false,$false).GetAttributeValue($tp::IsItalicAttribute) -ne $true -or $r.FindText('Before',$false,$false).GetAttributeValue($tp::FontWeightAttribute) -ne 400){throw 'Unexpected style'}
if($Mode -in 'close','baseline'){
 for($i=0;$i -lt 100 -and !(Ui $t::Text '^Draft saved');$i++){Start-Sleep -Milliseconds 500}
 if(!(Ui $t::Text '^Draft saved')){throw 'Unsaved'}
 if($Mode -eq 'close' -and !(Ui $t::TabItem '^Editing ')){return}
 $close=@(Ui $t::Button ('^Editing '+$Subject+' Close$'))
 if($close.Count -ne 1){throw 'Wrong tab'}
 $close[0].GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
}
