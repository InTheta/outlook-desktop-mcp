$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'rich.ps1')
function Check-Change($old,$next,$find,$put){
 $plan=Get-EditPlan $old $next
 if(!$plan.find.Equals($find) -or !$plan.put.Equals($put) -or
   !$old.Remove($plan.start,$find.Length).Insert($plan.start,$put).Equals($plan.expected)){
   throw 'Unexpected changed range'
 }
}
function Check-Refusal($old,$next){
 try{$null=Get-EditPlan $old $next}catch{
  if($_.Exception.Message -in 'No style anchor','Use one unique inline change'){return}
  throw
 }
 throw 'Unsafe range allowed'
}
Check-Change "Before Target after`nSignature" "Before Updated after`r`nSignature" Target Updated
Check-Change 'red' 'Red' r R
Check-Change 'abc' 'abxc' b bx
Check-Change 'abc' 'ac' ab a
Check-Change 'abc' 'abc!' c 'c!'
Check-Change 'abc' 'ab{ENTER}' c '{ENTER}'
Check-Change 'abc' ('ab'+[char]163) c ([string][char]163)
if($null -ne (Get-EditPlan "A`nB" "A`r`nB")){throw 'Unexpected no-op'}
Check-Refusal "Body`nSignature" 'Body'
Check-Refusal "Body`nSignature" "Updated`nOther"
Check-Refusal 'abc' "a`tb"
Check-Refusal 'abc' "abc`r`n"
Check-Refusal 'aaa' 'aba'
Check-Refusal 'abc' ''
Check-Refusal 'abc' ('x'*1025)
Check-Refusal 'abc' ('foo'+[char]0xfffc)

Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes
$range=[pscustomobject]@{Mixed=$false}
$range|Add-Member ScriptMethod GetAttributeValue {
 param($attr)
 if($this.Mixed){return [System.Windows.Automation.TextPattern]::MixedAttributeValue}
 if($attr -eq [System.Windows.Automation.TextPattern]::IsItalicAttribute){return $true}
 return 1
}
if('IsItalic=True' -notin (Get-Style $range)){throw 'Italic not detected'}
$range.Mixed=$true
try{$null=Get-Style $range;throw 'Mixed styles allowed'}catch{
 if($_.Exception.Message -ne 'Mixed formatting'){throw}
}
