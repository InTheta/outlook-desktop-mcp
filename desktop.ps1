$ErrorActionPreference='Stop'
[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$req=[Console]::ReadLine()|ConvertFrom-Json
$a=[System.Windows.Automation.AutomationElement]
$t=[System.Windows.Automation.ControlType]
$walk=[System.Windows.Automation.TreeWalker]::ControlViewWalker
$ex=[System.Windows.Automation.ExpandCollapsePattern]::Pattern
$sel=[System.Windows.Automation.SelectionItemPattern]::Pattern
$w=$a::FromHandle([IntPtr][long]$req.handle)
if((Get-Process -Id $w.Current.ProcessId).ProcessName -ne 'olk' -or $w.Current.NativeWindowHandle -ne $req.handle){throw 'Window changed'}
function Find-Elements($parent,$type){
 $parent.FindAll('Descendants',[System.Windows.Automation.PropertyCondition]::new($a::ControlTypeProperty,$type))
}
function Get-Roots {
 foreach($tree in (Find-Elements $w $t::Tree)){
  foreach($item in (Find-Elements $tree $t::TreeItem)){
   if($item.Current.AutomationId -match '^(primary|shared)MailboxRoot_'){ $item }
  }
 }
}
function Get-Folders($r){
 if($r.GetCurrentPattern($ex).Current.ExpandCollapseState -ne 'Expanded'){return}
 $group=$walk.GetNextSibling($r)
 if(!$group -or $group.Current.ControlType -ne $t::Group){throw 'Folder group unavailable'}
 foreach($e in (Find-Elements $group $t::TreeItem)){
  $p=$null
  if($e.TryGetCurrentPattern($sel,[ref]$p)){
   $label=$e.Current.Name
   $name=$label -replace '( selected)?( \[?[\d,]+\]? (unread|items?))?$',''
   [pscustomobject]@{name=$name;label=$label;selected=$p.Current.IsSelected;element=$e}
  }
 }
}
function Get-Root {
 $match=@(Get-Roots | Where-Object {$_.Current.AutomationId -ceq $req.mailbox})
 if($match.Count -ne 1){throw 'Refresh mailboxes'}
 $match[0]
}
function Get-Folder {
 $f=@(Get-Folders (Get-Root) | Where-Object {$_.name -eq $req.folder})
 if($f.Count -ne 1){throw 'Folder unavailable or ambiguous'}
 $f[0]
}
function Get-Control($type,$id,$name){
 $found=@(Find-Elements $w $type|Where-Object {(!$id -or $_.Current.AutomationId -ceq $id) -and (!$name -or $_.Current.Name -eq $name)})
 if($found.Count -ne 1){throw "Expected unique control at line $($MyInvocation.ScriptLineNumber)"}
 $found[0]
}
function Invoke-Search {
 if($root.Current.Name -eq 'All Accounts'){throw 'Choose one mailbox'}
 $s=Get-Control $t::ComboBox 'topSearchInput' ''
 $v=$s.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern)
 if($v.Current.Value){throw 'Clear active search'}
 $inv=[System.Windows.Automation.InvokePattern]::Pattern
 $s.SetFocus()
 Start-Sleep -Milliseconds 400
 try{
  $null=Get-Control $t::Button 'searchScopeButtonId' 'Current mailbox'
  $v.SetValue($req.contains)
  Start-Sleep -Milliseconds 450
  if($v.Current.Value -cne $req.contains -or !(Get-Folder).selected){throw 'Search context changed'}
  $null=Get-Control $t::Button 'searchScopeButtonId' 'Current mailbox'
  (Get-Control $t::Button '' 'Search').GetCurrentPattern($inv).Invoke()
  for($i=0;$i -lt 12;$i++){
   Start-Sleep -Milliseconds 500
   $labels=@(Find-Elements $w $t::Text|ForEach-Object {$_.Current.Name})
   if($labels -contains 'Results'){
    if($labels -contains "We didn't find anything."){$rows=@();break}
    $lists=@(Find-Elements $w $t::List|Where-Object {$_.Current.Name -match '^Message list( |$)'})
    if($lists.Count -ne 1){continue}
    $list=$lists[0]
    $rows=@(foreach($item in (Find-Elements $list $t::ListItem)){
     $n=$item.Current.Name
     if($n){$n.Substring(0,[Math]::Min(1800,$n.Length))}
    })
    if($rows.Count -or $labels -contains "We didn't find anything."){break}
   }
  }
  if($i -ge 12 -or $v.Current.Value -cne $req.contains){throw 'Unverified results'}
  $null=Get-Control $t::Button 'searchScopeButtonId' 'Current mailbox'
  return @{mailbox=$req.mailbox;scope='Outlook Current mailbox, first rendered results only';items=@($rows|Select-Object -First 30);rendered=$rows.Count}
 }finally{
  if($v.Current.Value -ceq $req.contains -or !$v.Current.Value){
   (Get-Control $t::Button '' 'Exit search').GetCurrentPattern($inv).Invoke()
  }
 }
}
function Invoke-Desktop {
 if($req.action -eq 'accounts'){
  $boxes=@(foreach($r in (Get-Roots)){
   [pscustomobject]@{mailbox=$r.Current.AutomationId;account=$r.Current.Name;expanded=($r.GetCurrentPattern($ex).Current.ExpandCollapseState -eq 'Expanded');selected=@(Get-Folders $r|Where-Object selected|ForEach-Object {$_.name})}
  })
  if(!$boxes.Count){throw 'Open Mail and show folder pane'}
  return @{mailboxes=$boxes}
 }
 $root=Get-Root
 $p=$root.GetCurrentPattern($ex)
 if($req.action -eq 'collapse'){
  if($p.Current.ExpandCollapseState -eq 'Expanded'){$p.Collapse()}
  Start-Sleep -Milliseconds 250
  return @{collapsed=((Get-Root).GetCurrentPattern($ex).Current.ExpandCollapseState -eq 'Collapsed')}
 }
 if($p.Current.ExpandCollapseState -eq 'Collapsed'){$p.Expand();Start-Sleep -Milliseconds 450}
 if($req.action -eq 'folders'){
  return @{folders=@(Get-Folders (Get-Root)|Select-Object name,label,selected)}
 }
 $searchBox=Get-Control $t::ComboBox 'topSearchInput' ''
 if($searchBox.GetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern).Current.Value){throw 'Active search'}
 $f=Get-Folder
 if(!$f.selected -and $req.action -notin 'messages','search'){throw 'Select folder before scrolling'}
 if(!$f.selected){
  $f.element.GetCurrentPattern($sel).Select()
  Start-Sleep -Milliseconds 1000
 }
 if(!(Get-Folder).selected){throw 'Selection changed'}
 if($req.action -eq 'search'){return Invoke-Search}
 $lists=@(Find-Elements $w $t::List|Where-Object {$_.Current.Name -match '^Message list( |$)'})
 if(!$lists.Count -and $req.action -eq 'messages' -and $f.name -eq 'Drafts' -and
    (Match-UI $t::Text '^Nothing in Drafts$') -and (Get-Folder).selected){
  return @{row_ids=@();mailbox=$req.mailbox;folder=$f.name;selected=$true;scope='Outlook reports empty Drafts';matches=0;items=@()}
 }
 if($lists.Count -ne 1){throw 'No unique message list'}
 if($req.action -in 'next','previous'){
  $parent=@(Find-Elements $lists[0] $t::ListItem)[0]
  $scroll=$null
  for($i=0;$i -lt 5;$i++){
   $parent=$walk.GetParent($parent)
   if(!$parent -or $parent.Current.ControlType -eq $t::List){break}
   $candidate=$null
   if($parent.TryGetCurrentPattern([System.Windows.Automation.ScrollPattern]::Pattern,[ref]$candidate) -and $candidate.Current.VerticallyScrollable){
    $scroll=$candidate
    break
   }
  }
  if(!$scroll){throw 'Message list does not scroll'}
  $before=$scroll.Current.VerticalScrollPercent
  if($req.action -eq 'next'){$scroll.Scroll('NoAmount','LargeIncrement')}else{$scroll.Scroll('NoAmount','LargeDecrement')}
  Start-Sleep -Milliseconds 600
  $after=$scroll.Current.VerticalScrollPercent
 }

 $ids=New-Object System.Collections.ArrayList
 $rows=@(foreach($e in (Find-Elements $lists[0] $t::ListItem)){
   $n=$e.Current.Name
   if($n -and $n.IndexOf([string]$req.contains,[StringComparison]::OrdinalIgnoreCase) -ge 0){[void]$ids.Add($e.Current.AutomationId);$n.Substring(0,[Math]::Min(1800,$n.Length))}
 })
 if(!(Get-Folder).selected){throw 'Selection changed'}
 return @{row_ids=@($ids|Select-Object -Skip $req.offset -First 30);scrollBefore=$before;scrollAfter=$after;mailbox=$req.mailbox;folder=$f.name;selected=$true;scope='Rendered rows only, may still be syncing';matches=$rows.Count;items=@($rows|Select-Object -Skip $req.offset -First 30)}
}


$inv=[System.Windows.Automation.InvokePattern]::Pattern
$val=[System.Windows.Automation.ValuePattern]::Pattern
$tog=[System.Windows.Automation.TogglePattern]::Pattern
$txt=[System.Windows.Automation.TextPattern]::Pattern
function Only($elements){
 $items=@($elements|Where-Object {$_})
 if($items.Count -ne 1){throw "Expected one exact match at $($MyInvocation.ScriptLineNumber)"}
 $items[0]
}
function Match-UI($type,$regex,$base=$w){
 Find-Elements $base $type | Where-Object {$_.Current.Name -match $regex}
}
function Button($name){ Get-Control $t::Button '' $name }
function Click($e){
 (Only $e).GetCurrentPattern($inv).Invoke()
 Start-Sleep -Milliseconds 600
}
function Expand($e){
 (Only $e).GetCurrentPattern($ex).Expand()
 Start-Sleep -Milliseconds 400
}
function Field($name){Get-Control $t::Edit '' $name}
function Get-Value($e){$e.GetCurrentPattern($val).Current.Value}
function Set-Value($e,$value){
 $e.GetCurrentPattern($val).SetValue($value)
 Start-Sleep -Milliseconds 200
 $actual=(Get-Value $e) -replace '\r\n?',"`n"
 $expected=$value -replace '\r\n?',"`n"
 if($actual.TrimEnd() -cne $expected.TrimEnd()){throw 'Editor rejected value'}
}
function Assert-Mail {
 $r=Get-Root
 if($r.Current.Name -notmatch '^[^\s@]+@[^\s@]+$' -or !(Get-Folder).selected){throw 'Select an individual mailbox folder first'}
 if(Get-Value (Get-Control $t::ComboBox 'topSearchInput' '')){throw 'Active search'}
 return $r.Current.Name
}
function Get-DraftAccount {
 # Detached editors have no mailbox tree. Resolve the ID only against
 # Mail windows owned by this same Outlook process.
 $owner=$w.Current.ProcessId
 $names=@(foreach($candidate in $a::RootElement.FindAll('Children',[System.Windows.Automation.PropertyCondition]::new($a::ProcessIdProperty,$owner))){
  if($candidate.Current.Name -notmatch ' - Outlook$' -and $candidate.Current.NativeWindowHandle -ne $req.handle){continue}
  foreach($tree in (Find-Elements $candidate $t::Tree)){
   foreach($item in (Find-Elements $tree $t::TreeItem)){
    if($item.Current.AutomationId -cmatch '^(primary|shared)MailboxRoot_' -and $item.Current.AutomationId -ceq $req.mailbox){$item.Current.Name}
   }
  }
 })
 $account=Only ($names|Sort-Object -Unique)
 if($account -notmatch '^[^\s@]+@[^\s@]+$'){throw 'Unknown draft account'}
 return $account
}
function Assert-Draft {
 $account=Get-DraftAccount
 $from=Only (Match-UI $t::Button '^From: ' | Where-Object {$_.Current.AutomationId -match '_FROM$'})
 $subject=Field 'Subject'
 if($from.Current.Name -ine ('From: '+$account) -or (Get-Value $subject) -cne $req.subject){throw 'Draft changed'}
 if($subject.Current.AutomationId -cne ($from.Current.AutomationId -creplace '_FROM$','_SUBJECT')){throw 'Mixed editors'}
 $null=Field 'Message body'
 $null=Get-Control $t::Button 'recipient-well-label-to' 'To'
}
function Get-Attachments {
 foreach($l in (Match-UI $t::List 'attachments')){
  foreach($item in (Find-Elements $l $t::ListItem)){$item}
 }
}
function Get-Attachment {
 Only (Get-Attachments | Where-Object {$_.Current.Name -ceq $req.attachment})
}
function Start-File($button){
 $attachButton=Button $button
 if($attachButton.GetCurrentPattern($ex).Current.ExpandCollapseState -ne 'Expanded'){Expand $attachButton}
 for($i=0;$i -lt 10 -and !(Match-UI $t::MenuItem '^Browse this computer$');$i++){Start-Sleep -Milliseconds 150}
 Click (Get-Control $t::MenuItem '' 'Browse this computer')
 return @{dialog='Open'}
}
. (Join-Path $PSScriptRoot 'rich.ps1')
function Invoke-Compose {
 if($req.action -eq 'compose'){
  $account=Assert-Mail
  if((Match-UI $t::Edit '^Subject$') -or (Match-UI $t::TabItem '^Editing ')){throw 'Existing draft'}
  Click (Only (Match-UI $t::Button '^New (email|mail)$'))
  Start-Sleep -Milliseconds 850
  $from=Only (Match-UI $t::Button '^From: ' | Where-Object {$_.Current.AutomationId -match '_FROM$'})
  if($from.Current.Name -ine ('From: '+$account)){
   Expand $from
   Click (Get-Control $t::RadioButton '' $account)
   Start-Sleep -Milliseconds 550
  }
  $null=Button ('From: '+$account)
  if(Get-Value (Field 'Subject')){throw 'Not a blank draft'}
  Set-Value (Field 'Subject') $req.subject
  Assert-Draft
  Set-Value (Field 'Message body') $req.body
 }elseif($req.action -eq 'changeDraft'){
  Assert-Draft
  Edit-Span
 }elseif($req.action -eq 'recipient'){
  Assert-Draft
  $to=Get-Control $t::Group '' 'To'
  $to.SetFocus()
  Start-Sleep -Milliseconds 300
  if(!$to.Current.HasKeyboardFocus -or $req.address -notmatch '^[A-Za-z0-9._+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$'){throw 'Invalid recipient or focus'}
  Add-Type -AssemblyName System.Windows.Forms
  [System.Windows.Forms.SendKeys]::SendWait($req.address.Replace('+','{+}')+';')
  Start-Sleep -Milliseconds 600
  Assert-Draft
  $null=Only (Find-Elements $w $t::Group|Where-Object {$_.Current.AutomationId -match '^REK' -and $_.Current.Name -eq $req.address})
  return @{added=$true}
 }elseif($req.action -eq 'discard'){
  Assert-Draft
  Click (Get-Control $t::Button 'discardCompose' 'Discard')
  for($i=0;$i -lt 10 -and !(Match-UI $t::Text '^Discard message$');$i++){Start-Sleep -Milliseconds 160}
  $null=Get-Control $t::Text '' 'Discard message'
  $null=Get-Control $t::Text '' 'Are you sure you want to discard this draft?'
  Click (Button 'OK')
  return @{closed=!(Match-UI $t::Edit '^Subject$')}
 }elseif($req.action -eq 'attach'){
  Assert-Draft
  return Start-File 'Attach file'
 }elseif($req.action -eq 'remove'){
  Assert-Draft
  $e=Get-Attachment
  Expand (Match-UI $t::Button '^More actions$' $e)
  Click (Get-Control $t::MenuItem '' 'Remove attachment')
 }elseif($req.action -eq 'saveDraftAttachment'){
  Assert-Draft
  return Save-File
 }
 Assert-Draft
 $body=Get-Value (Field 'Message body')
 return @{from=(Get-DraftAccount);subject=$req.subject;body=$body;attachments=@(Get-Attachments|ForEach-Object {$_.Current.Name});savedIndicator=[bool](Match-UI $t::Text '^Draft saved');state='open unsent draft'}
}
function Save-File {
 $e=Get-Attachment
 Expand (Match-UI $t::Button '^More actions$' $e)
 Click (Only (Match-UI $t::MenuItem '^Save as$'))
 return @{dialog='Save'}
}
function Get-Row {
 $list=Only (Match-UI $t::List '^Message list( |$)')
 $rows=@(Find-Elements $list $t::ListItem)
 $row=Only ($rows|Where-Object {$_.Current.AutomationId -ceq $req.row})
 if(!$row.GetCurrentPattern($sel).Current.IsSelected -or @($rows|Where-Object {$_.GetCurrentPattern($sel).Current.IsSelected}).Count -ne 1){throw 'Need one selected message'}
 return $row
}
function Invoke-Message {
 $null=Assert-Mail
 if((Match-UI $t::Edit '^Subject$') -and $req.action -notin 'markRead','markUnread'){throw 'Active composer'}
 if($req.action -eq 'read'){
  $list=Only (Match-UI $t::List '^Message list( |$)')
  $row=Only (Find-Elements $list $t::ListItem|Where-Object {$_.Current.AutomationId -ceq $req.row})
  $row.GetCurrentPattern($sel).Select()
  Start-Sleep -Milliseconds 1200
 }
 $row=Get-Row
 if($req.action -eq 'saveMessageAttachment'){return Save-File}
 if($req.action -eq 'read'){
  $parts=@(foreach($d in (Match-UI $t::Document '^Message body$')){
   $lines=@(Find-Elements $d $t::Text | ForEach-Object {$_.Current.Name})
   $lines -join [Environment]::NewLine
  })
  $null=Assert-Mail
  $null=Get-Row
  return @{row=$req.row;summary=$row.Current.Name;rendered_bodies=$parts;attachments=@(Get-Attachments|ForEach-Object {$_.Current.Name})}
 }
 $action=$req.action
 if($action -in 'markRead','markUnread'){
  $label=if($action -eq 'markRead'){'Mark as read'}else{'Mark as unread'}
  Click (Find-Elements $row $t::Button|Where-Object {$_.Current.Name -eq $label})
  $inverse=if($action -eq 'markRead'){'Mark as unread'}else{'Mark as read'}
  $list=Only (Match-UI $t::List '^Message list( |$)')
  $current=Only (Find-Elements $list $t::ListItem|Where-Object {$_.Current.AutomationId -ceq $req.row})
  return @{requested=$action;verified=[bool](Find-Elements $current $t::Button|Where-Object {$_.Current.Name -eq $inverse})}
 }elseif($action -eq 'move'){
  Expand (Get-Control $t::Button 'RibbonOverflowMenu-overflow' '')
  Expand (Get-Control $t::MenuItem '' 'Move to')
  $null=Only (Get-Folders (Get-Root)|Where-Object {$_.name -ceq $req.destination})
  $target=Get-Control $t::MenuItem '' $req.destination
  if(!$target.Current.IsEnabled){throw 'Action unavailable'}
  $null=Get-Row
  Click $target
 }elseif($action -in 'archive','delete','toggleFlag'){
  if($action -eq 'delete' -and $req.folder -in 'Deleted Items','Trash','Deleted','Junk Email'){throw 'Permanent deletion is unavailable'}
  $control=@{archive=@('505','Archive');delete=@('519','Delete');toggleFlag=@('','Flag / Unflag')}[$action]
  $target=Get-Control $t::Button $control[0] $control[1]
  if(!$target.Current.IsEnabled){throw 'Action unavailable'}
  $null=Get-Row
  Click $target
 }else{throw 'Unknown message action'}
 return @{requested=$action;verified=$false;note='Refresh the folder and verify before any retry. Outlook may apply to a conversation.'}
}


function Get-Editors {
 $a::RootElement.FindAll('Children',[System.Windows.Automation.Condition]::TrueCondition)|Where-Object {
  $_.Current.ProcessId -eq $w.Current.ProcessId -and $_.Current.Name -match ' - Calendar - ' -and $_.Current.NativeWindowHandle -ne $w.Current.NativeWindowHandle
 }
}
function Get-Events {
 Match-UI $t::Button '\d{1,2}:\d{2}( AM| PM)? to \d{1,2}:\d{2}|All day,'|Where-Object {$_.Current.AutomationId -notmatch '^selectedInterval'}
}
function Calendar-View {
 $accounts=@(Find-Elements $w $t::Button|Where-Object {$_.Current.AutomationId -match '^calendarAccountGroupHeader'}|ForEach-Object {$_.Current.Name})
 if(!$accounts.Count){throw 'Open Calendar'}
 return @{accounts=$accounts;events=@(Get-Events|ForEach-Object {$_.Current.Name});dates=@(Match-UI $t::Text '^Selected date'|ForEach-Object {$_.Current.Name});scope='Rendered calendar, selected calendars only'}
}
function Assert-Solo {
 $att=Get-Control $t::Group '' 'Invite required attendees'
 if($att.GetCurrentPattern($txt).DocumentRange.GetText(-1) -ne 'Invite required attendees' -or (Match-UI $t::Button '^(Send|Cancel event|Cancel meeting|Respond|Join|Accept|Decline)') -or (Match-UI $t::Group 'optional attendees')){throw 'Not an empty personal appointment'}
 if(!$w.Current.Name.EndsWith(' - Calendar - '+$req.account,[StringComparison]::OrdinalIgnoreCase)){throw 'Wrong account'}
}
function Choose-Option($pattern,$label){
 Expand (Match-UI $t::Button $pattern)
 (Get-Control $t::CheckBox '' $label).GetCurrentPattern($tog).Toggle()
 Start-Sleep -Milliseconds 400
}
function Choose-CalendarItemWrapper($it){
Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class OutlookPointer {
[DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
[DllImport("user32.dll")] public static extern void mouse_event(uint f,uint x,uint y,uint d,UIntPtr extra);
}
"@
Add-Type -AssemblyName System.Windows.Forms
function Choose-CalendarItem($it) {
 $pt=$it.GetClickablePoint()
 if([OutlookPointer]::GetForegroundWindow().ToInt64() -ne $w.Current.NativeWindowHandle){throw 'Calendar not active'}
 $old=[System.Windows.Forms.Cursor]::Position
 try{
  [System.Windows.Forms.Cursor]::Position=[System.Drawing.Point]::new([int]$pt.X,[int]$pt.Y)
  Start-Sleep -Milliseconds 150
  $hit=$a::FromPoint($pt)
  if(!$a::Equals($hit,$it) -and !$a::Equals($walk.GetParent($hit),$it)){throw 'Calendar option obscured'}
  [OutlookPointer]::mouse_event(6,0,0,0,[UIntPtr]::Zero)
  Start-Sleep -Milliseconds 750
 }finally{[System.Windows.Forms.Cursor]::Position=$old}
}


Choose-CalendarItem $it
}
function Set-Schedule {
 Expand (Match-UI $t::Button '\d{4}-\d\d-\d\d \d{1,2}:\d\d')
 foreach($key in 'Start date','Start time','End time'){
  $box=Get-Control $t::ComboBox '' $key
  $box.SetFocus()
  $box.GetCurrentPattern($val).SetValue($req.schedule.$key)
  Start-Sleep -Milliseconds 300
 }
 $box=Get-Control $t::ComboBox '' 'Start date'
 $box.SetFocus()
 Start-Sleep -Milliseconds 250
 if(!$box.Current.HasKeyboardFocus){throw 'Calendar time focus changed'}
 Add-Type -AssemblyName System.Windows.Forms
 [System.Windows.Forms.SendKeys]::SendWait('{ESC}')
 Start-Sleep -Milliseconds 500
 if(Match-UI $t::ComboBox '^Start date$'){
  $box=Get-Control $t::ComboBox '' 'Start date'
  $box.SetFocus()
  Start-Sleep -Milliseconds 300
  if(!$box.Current.HasKeyboardFocus){throw 'Calendar focus changed'}
  [System.Windows.Forms.SendKeys]::SendWait('{ESC}')
  Start-Sleep -Milliseconds 650
 }
 $expected=$req.schedule.'Start date'+' '+$req.schedule.'Start time'+' - '+$req.schedule.'End time'
 $null=Only (Find-Elements $w $t::Button|Where-Object {($_.Current.Name -replace ' \(UTC[^)]*\)$','').EndsWith($expected)})
}
function Invoke-Calendar {
 if($req.action -eq 'switch'){
  if((Match-UI $t::Edit '^Subject$') -or (Get-Editors)){throw 'Finish editing first'}
  $b=Only (Match-UI $t::Button $req.target|Where-Object {$_.Current.AutomationId -match '^[a-f0-9-]{36}$'})
  if($b.GetCurrentPattern($tog).Current.ToggleState -ne 'On'){$b.GetCurrentPattern($tog).Toggle();Start-Sleep -Milliseconds 1300}
  return @{view=$req.target;handle=$req.handle}
 }
 if($req.action -eq 'calendar'){return Calendar-View}
 if($req.action -in 'previousWeek','nextWeek','today'){
  $pattern=@{previousWeek='^Go to previous week ';nextWeek='^Go to next week ';today='^Go to today '}[$req.action]
  Click (Match-UI $t::Button $pattern)
  return Calendar-View
 }
 if($req.action -eq 'newEvent'){
  if((Get-Editors) -or $req.account -notin (Calendar-View).accounts){throw 'Check account and open editors'}
  Click (Button 'New event')
  for($i=0;$i -lt 15;$i++){if(Get-Editors){break};Start-Sleep -Milliseconds 300}
  $w=Only (Get-Editors)
  Start-Sleep -Milliseconds 1200
  $c=Only (Match-UI $t::ComboBox '^Calendar .*@')
  if($c.Current.Name -ine ('Calendar '+$req.account)){
   Expand $c
   $g=Get-Control $t::Group '' $req.account
   Choose-CalendarItemWrapper (Only (Match-UI $t::ListItem '^Calendar$' $g))
  }
  if((Only (Match-UI $t::ComboBox '^Calendar .*@')).Current.Name -notin @(('Calendar '+$req.account),('Calendar ('+$req.account+')'))){throw 'Wrong calendar'}
  if(Get-Value (Field 'Add title')){throw 'Unexpected existing event'}
  Set-Schedule
  if(!(Match-UI $t::Button "^Reminder, Don't remind me selected$")){Choose-Option '^Reminder,' "Don't remind me"}
  if(!(Match-UI $t::Button '^Free$')){Choose-Option '^Busy$' 'Free'}
  if(!(Match-UI $t::Button '^Private$')){Choose-Option '^Not private$' 'Private'}
  $null=Button 'Free'
  $null=Button 'Private'
  $null=Button "Reminder, Don't remind me selected"
  Set-Value (Field 'Add title') $req.title
  Set-Value (Field 'Event body') $req.body
  if((Only (Match-UI $t::ComboBox '^Calendar .*@')).Current.Name -notin @(('Calendar '+$req.account),('Calendar ('+$req.account+')'))){throw 'Wrong calendar'}
 }elseif($req.action -eq 'openEvent'){
  if(Get-Editors){throw 'Close event editor first'}
  $item=Only (Get-Events|Where-Object {$_.Current.Name -ceq $req.event})
  for($i=0;$i -lt 3;$i++){
   if(Match-UI $t::Text ('^'+[regex]::Escape($req.title)+'$')){break}
   $item=Only (Get-Events|Where-Object {$_.Current.Name -ceq $req.event})
   Click $item
   Start-Sleep -Milliseconds 400
  }
  $null=Get-Control $t::Text '' $req.title
  $null=Get-Control $t::Text '' $req.account
  Click (Button 'Edit')
  Start-Sleep -Milliseconds 1300
  $w=Only (Get-Editors)
 }else{
  if($w.Current.Name -notmatch ' - Calendar - '){throw 'Expected event editor'}
  if((Get-Value (Field 'Add title')) -cne $req.title){throw 'Event changed'}
  if($req.action -eq 'closeEvent'){
   Click (Get-Control $t::Button 'windowIconClose' 'Close')
   return @{state='close requested; inspect any prompt'}
  }
  Assert-Solo
  if($req.action -eq 'deleteEvent'){
   Click (Button 'Delete')
   $null=Get-Control $t::Text '' 'Delete event'
   $null=Get-Control $t::Text '' 'Are you sure you want to delete this event?'
   Click (Match-UI $t::Button '^Delete$'|Where-Object {$_.Current.AutomationId -match '^ok-\d+$'})
   return @{state='delete requested; verify calendar'}
  }
  if($req.action -eq 'editEvent'){
   if($req.schedule){Set-Schedule}
   Set-Value (Field 'Event body') $req.body
   Set-Value (Field 'Add title') $req.newTitle
  }
  if($req.action -eq 'attachEvent'){return Start-File 'Attach'}
  if($req.action -eq 'saveEventAttachment'){return Save-File}
  if($req.action -eq 'saveEvent'){
   $b=Button 'Save'
   Assert-Solo
   Click $b
   return @{state='save requested; verify calendar'}
  }
 }
 return @{handle=$w.Current.NativeWindowHandle;title=(Get-Value (Field 'Add title'));body=(Get-Value (Field 'Event body'));time=@(Match-UI $t::Button '\d{4}-\d\d-\d\d \d{1,2}:\d\d'|ForEach-Object {$_.Current.Name});attachments=@(Get-Attachments|ForEach-Object {$_.Current.Name});state='editor open'}
}
function Dispatch {
 switch($req.action){
  {$_ -in 'accounts','collapse','folders','messages','search','next','previous'}{return Invoke-Desktop}
  {$_ -in 'compose','recipient','changeDraft','discard','attach','remove','saveDraftAttachment','draftInfo'}{return Invoke-Compose}
  {$_ -in 'read','markRead','markUnread','move','archive','delete','toggleFlag','saveMessageAttachment'}{return Invoke-Message}
  default{return Invoke-Calendar}
 }
}
try {Dispatch | ConvertTo-Json -Depth 8 -Compress} catch {
 $lines=[regex]::Matches($_.ScriptStackTrace,'line (\d+)')|ForEach-Object {$_.Groups[1].Value}
 if($_.Exception.Message -in 'Action unavailable','Permanent deletion is unavailable'){
  [Console]::Error.WriteLine('Action unavailable')
 }else{[Console]::Error.WriteLine('UI checks '+($lines -join ','))}
 exit 1
}
