param([Parameter(Mandatory=$true)][string]$BuildPath)
# The saved design of frmUXEditorFields must match the EVAL Front Page, so the
# editor opens without moving those fields (scripts/bake-editor-layout.ps1).
$ErrorActionPreference='Stop'
& powershell.exe -NoProfile -File (Join-Path (Split-Path $PSScriptRoot -Parent) 'bake-editor-layout.ps1') -BuildPath $BuildPath -Check
if($LASTEXITCODE -ne 0){exit $LASTEXITCODE}
