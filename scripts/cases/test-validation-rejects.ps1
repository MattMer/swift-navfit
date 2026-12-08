param([Parameter(Mandatory=$true)][string]$BuildPath)
# Checks drawn from PERS-32 reject reasons (tests/ValidationRejectsHarness.bas).
$ErrorActionPreference='Stop';$root=Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
# The PERS-32 map in modValidationRejects names only checks and codes that the coverage
# table shows on the same row.
$source=Get-Content -LiteralPath (Join-Path $root 'src/modValidationRejects.bas') -Raw
$map=(([regex]::Matches($source,'(?m)^\s*t = (?:t & )?"([^"]*)"')|ForEach-Object{$_.Groups[1].Value}) -join '').TrimStart(';')
$rows=@(Get-Content -LiteralPath (Join-Path $root 'docs/PERS32_Reject_Coverage.md')|Where-Object{$_ -like '|*'})
if($map.Split(';').Count -lt 40){throw 'PERS-32 map not found in modValidationRejects.bas'}
foreach($entry in $map.Split(';')){
 $check,$codes=$entry.Split('=');$check=$check.Split('@')[0];$names=if($check -eq 'GROUP'){@('GROUP-OFFICER','GROUP-ENLISTED')}else{@($check)}
 $checkRows=@($rows|Where-Object{$row=$_;@($names|Where-Object{$row.Contains('`'+$_+'`')}).Count -gt 0})
 if(-not $checkRows){throw ('Coverage table has no row for '+$check)}
 foreach($code in @($codes.Replace('*','').Replace('!','').Split('|')|ForEach-Object{$_.Split(',')}|ForEach-Object{$_.Trim()}|Where-Object{$_})){
  if(-not @($checkRows|Where-Object{$_ -match ('(^|[|, ])'+[regex]::Escape($code)+'([ ,|(-]|$)')})){throw ('Coverage table does not give PERS-32 '+$code+' for '+$check)}
 }
}
$scratch=Join-Path $root ('build/tests/validation-rejects-'+[guid]::NewGuid()+'.accdb');Copy-Item -LiteralPath $BuildPath -Destination $scratch
$app=New-Object -ComObject Access.Application
try{
 $app.AutomationSecurity=1;$app.OpenCurrentDatabase($scratch,$true)
 $app.LoadFromText(5,'ValidationRejectsHarness',(Join-Path $root 'tests/ValidationRejectsHarness.bas'));$app.DoCmd.RunCommand(126)
 $result=[string]$app.Eval('TestValidationRejects()');Write-Output $result
 if($result -notlike 'PASS:*'){throw $result}
}finally{$app.Quit(2);[void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)}
