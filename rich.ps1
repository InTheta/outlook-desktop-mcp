# Restrict edits to one unambiguous, uniformly formatted span. Never fall
# back to ValuePattern.SetValue, paste, or a select-all shortcut.
function Get-EditPlan([string]$old,[string]$next){
 $next=$next -replace '\r\n?',"`n"
 if($old.Equals($next)){return}
 $left=0
 $end=[Math]::Min($old.Length,$next.Length)
 while($left -lt $end -and $old[$left] -ceq $next[$left]){$left++}
 $right=0
 while($right -lt $end-$left -and $old[$old.Length-1-$right] -ceq $next[$next.Length-1-$right]){$right++}
 # Include a neighbour for pure insertion/deletion. This also gives
 # Outlook a style to inherit without using Delete or Backspace.
 if($left+$right -eq $end){
  if($left -and $old[$left-1] -ne "`n"){$left--}
  elseif($right){$right--}else{throw 'No style anchor'}
 }
 $find=$old.Substring($left,$old.Length-$left-$right)
 $put=$next.Substring($left,$next.Length-$left-$right)
 if(!$find.Length -or !$put.Length -or $put.Length -gt 1024 -or
   ($find+$put) -match '[\p{Cc}\p{Cs}\u2028\u2029\ufffc]' -or
   $old.IndexOf($find,[StringComparison]::Ordinal) -ne $old.LastIndexOf($find,[StringComparison]::Ordinal)){
   throw 'Use one unique inline change'
 }
 [pscustomobject]@{find=$find;put=$put;start=$left;expected=$next}
}
function Get-Style($range){
 $attrs='FontName','FontSize','FontWeight','IsItalic','UnderlineStyle','StrikethroughStyle','ForegroundColor','BackgroundColor','IsSuperscript','IsSubscript'
 foreach($attr in $attrs){
  $key=$attr+'Attribute'
  $value=$range.GetAttributeValue([System.Windows.Automation.TextPattern]::$key)
  if([object]::ReferenceEquals($value,[System.Windows.Automation.TextPattern]::MixedAttributeValue)){throw 'Mixed formatting'}
  if([object]::ReferenceEquals($value,[System.Windows.Automation.AutomationElement]::NotSupported)){
   if($attr -in 'FontName','FontWeight','IsItalic','UnderlineStyle'){throw 'Cannot verify style'}
   continue
  }
  "$attr=$value"
 }
}
function Edit-Span {
 $editor=Field 'Message body'
 $pattern=$editor.GetCurrentPattern([System.Windows.Automation.TextPattern]::Pattern)
 $doc=$pattern.DocumentRange
 $old=$doc.GetText(-1)
 $visible=(Get-Value $editor) -replace '\r\n?',"`n"
 if(!$old.Equals($visible)){throw 'Ambiguous editor representation'}
 $plan=Get-EditPlan $old $req.body
 if(!$plan){return}
 $range=$doc.FindText($plan.find,$false,$false)
 if(!$range -or !$range.GetText(-1).Equals($plan.find)){throw 'Range unavailable'}
 # Reject unsupported positions before typing. UIA character offsets can
 # differ from UTF-16 indices after emoji, objects or complex graphemes.
 $endpoint=[System.Windows.Automation.Text.TextPatternRangeEndpoint]
 $unit=[System.Windows.Automation.Text.TextUnit]::Character
 $position=$doc.Clone()
 if($position.MoveEndpointByUnit($endpoint::Start,$unit,$plan.start) -ne $plan.start -or
    $range.CompareEndpoints($endpoint::Start,$position,$endpoint::Start) -ne 0){throw 'Ambiguous edit offset'}
 $style=(Get-Style $range) -join ';'
 $labels=ConvertTo-Json -InputObject @(Get-Attachments|ForEach-Object {$_.Current.Name}) -Compress
 Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class OutlookInput {
 [StructLayout(LayoutKind.Sequential)] struct KEY {
  public ushort vk, scan;
  public uint flags, time;
  public UIntPtr extra;
 }
 [StructLayout(LayoutKind.Sequential)] struct MOUSE {
  public int x,y;
  public uint data,flags,time;
  public UIntPtr extra;
 }
 [StructLayout(LayoutKind.Explicit)] struct PAYLOAD {
  [FieldOffset(0)] public KEY keyboard;
  [FieldOffset(0)] public MOUSE mouse;
 }
 [StructLayout(LayoutKind.Sequential)] struct INPUT {
  public uint type;
  public PAYLOAD payload;
 }
 [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
 [DllImport("user32.dll")] static extern short GetAsyncKeyState(int key);
 [DllImport("user32.dll", SetLastError=true)] static extern uint SendInput(uint count,INPUT[] inputs,int size);
 public static void TypeText(long hwnd,string text) {
  var data=new INPUT[text.Length*2];
  for(int i=0;i<data.Length;i++){
   data[i].type=1;
   data[i].payload.keyboard.scan=text[i/2];
   data[i].payload.keyboard.flags=(uint)(4|(i%2)*2);
  }
  foreach(int key in new[]{16,17,18,91,92,1,2})
    if(GetAsyncKeyState(key)<0) throw new Exception("Modifier held");
  if(GetForegroundWindow().ToInt64()!=hwnd) throw new Exception("Focus changed");
  if(SendInput((uint)data.Length,data,Marshal.SizeOf(typeof(INPUT)))!=data.Length)
    throw new Exception("Incomplete input");
 }
}
"@
 $editor.SetFocus()
 Start-Sleep -Milliseconds 220
 $range.Select()
 Start-Sleep -Milliseconds 220
 Assert-Draft
 $currentLabels=ConvertTo-Json -InputObject @(Get-Attachments|ForEach-Object {$_.Current.Name}) -Compress
 if(!$labels.Equals($currentLabels)){throw 'Attachments changed'}
 $selection=Only ($pattern.GetSelection())
 if(!$pattern.DocumentRange.GetText(-1).Equals($old) -or !$selection.Compare($range) -or
    !$selection.GetText(-1).Equals($plan.find) -or !((Get-Style $selection) -join ';').Equals($style) -or
    !$editor.Current.HasKeyboardFocus){throw 'Selection changed'}
 [OutlookInput]::TypeText($req.handle,$plan.put)
 Start-Sleep -Milliseconds 700
 Assert-Draft
 $after=$pattern.DocumentRange
 if(!$after.GetText(-1).Equals($plan.expected)){throw 'Check edited text'}
 $tail=$after.Clone()
 if($tail.MoveEndpointByUnit($endpoint::Start,$unit,$plan.start) -ne $plan.start){throw 'Check edit position'}
 $changed=$tail.FindText($plan.put,$false,$false)
 if(!$changed -or ($changed.CompareEndpoints($endpoint::Start,$tail,$endpoint::Start) -ne 0) -or
   !((Get-Style $changed) -join ';').Equals($style)){throw 'Check edited style'}
 $newLabels=ConvertTo-Json -InputObject @(Get-Attachments|ForEach-Object {$_.Current.Name}) -Compress
 if(!$labels.Equals($newLabels)){throw 'Check attachments'}
}
