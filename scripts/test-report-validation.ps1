param([Parameter(Mandatory=$true)][string]$BuildPath,[switch]$InstallSource,[string]$InstructionPath)
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot 'suite-common.ps1')
$buildHash=(Get-FileHash -LiteralPath $BuildPath).Hash
$caseArgs=@('-BuildPath',$BuildPath)
Invoke-CaseScript 'test-rules' $caseArgs
$caseArgs=@('-BuildPath',$BuildPath)
Invoke-CaseScript 'test-readiness' $caseArgs
$caseArgs=@('-BuildPath',$BuildPath)
Invoke-CaseScript 'test-validation-rejects' $caseArgs
$caseArgs=@('-BuildPath',$BuildPath)
if($PSBoundParameters.ContainsKey('InstallSource')){if($InstallSource){$caseArgs+='-InstallSource'}}
Invoke-CaseScript 'test-ux-validation' $caseArgs
$caseArgs=@();if($InstructionPath){$caseArgs=@('-InstructionPath',$InstructionPath)}
Invoke-CaseScript 'verify-validation-policy' $caseArgs
Complete-SuiteRun 'report-validation' $BuildPath $buildHash
