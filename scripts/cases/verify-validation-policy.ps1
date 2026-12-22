# Every quoted policy passage must be on its cited printed page of the in-app EVALMAN text.
param([string]$InstructionPath)
$ErrorActionPreference='Stop';$root=Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
$evalman=[IO.File]::ReadAllText((Join-Path $root 'src/evalman.json'),[Text.Encoding]::UTF8)|ConvertFrom-Json
$definitions=Get-Content (Join-Path $root 'src/modValidation.bas') -Raw
$expected=[regex]::Match($definitions,'NAVY_RULE_SOURCE_HASH As String = "([A-F0-9]+)"').Groups[1].Value
if($evalman.sourceSha256 -ne $expected){throw 'The rule source fingerprint differs from the EVALMAN text; reverify the citations.'}
if($InstructionPath -and (Get-FileHash -LiteralPath $InstructionPath).Hash -ne $expected){throw 'Instruction differs from the rule source fingerprint; reverify the citations.'}
function NormalizeQuote([string]$value){return (($value.Replace([string][char]0x201c,'"').Replace([string][char]0x201d,'"').Replace([string][char]0x2019,"'") -replace '\s+',' ').Trim())}
$pages=@{}
foreach($section in $evalman.sections){
 foreach($part in [regex]::Matches([string]$section.text,'(?s)\[(?:Page|PDF page) ([^\]]+)\](.*?)(?=\[(?:Page|PDF page) |$)')){$pages[$part.Groups[1].Value]=[string]$pages[$part.Groups[1].Value]+' '+$part.Groups[2].Value}
}
$count=0
foreach($name in 'modLiveValidation','modValidationReferences'){
 $source=[IO.File]::ReadAllText((Join-Path $root "src/$name.bas"),[Text.Encoding]::UTF8)
 foreach($line in $source -split "`r?`n"){
  $match=[regex]::Match($line,'excerpt = "((?:[^"]|"")*)"')
  if(-not $match.Success){continue}
  $label=[regex]::Match($line,'[ :]page = "([^"]+)"').Groups[1].Value
  $excerpt=NormalizeQuote ($match.Groups[1].Value.Replace('""','"'))
  $body=($label -split ' to '|ForEach-Object{[string]$pages[$_]}) -join ' '
  if(-not (NormalizeQuote $body).Contains($excerpt)){throw ('Excerpt is not on cited page '+$label+': '+$excerpt)}
  $count++
 }
}
if($count -lt 40){throw "Expected citation catalogue is incomplete: $count"}
Write-Output ('PASS: '+$count+' policy excerpts are on their cited pages of '+$evalman.change)
