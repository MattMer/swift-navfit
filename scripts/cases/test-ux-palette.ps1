param()
# The palette contract, read from source without Access. src/ux-palette.json is the
# one source of window colors: UXColor matches it, every color the app stores in a
# form is one of its roles, and no module or form code uses a color of its own.
# A copy of the source then proves that changing a role restamps only that role's
# colors, that changing it back restores every byte, and that strays are caught.
$ErrorActionPreference='Stop'
$root=Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
. (Join-Path (Split-Path $PSScriptRoot -Parent) 'ux-palette.ps1')
$sync=Join-Path (Split-Path $PSScriptRoot -Parent) 'sync-ux-palette.ps1'
$checks=0
function Check([bool]$ok,[string]$message){if(-not $ok){throw $message};$script:checks++}
function Fingerprint([string]$Folder){
    $sha=[Security.Cryptography.SHA256]::Create()
    (Get-ChildItem $Folder -Recurse -File|Sort-Object FullName|ForEach-Object{$_.FullName.Substring($Folder.Length)+'='+[BitConverter]::ToString($sha.ComputeHash([IO.File]::ReadAllBytes($_.FullName)))}) -join "`n"
}
function SetRole([string]$Folder,[string]$Role,[int[]]$Rgb){
    $path=Join-Path $Folder 'src/ux-palette.json';$text=ReadSwiftPaletteText $path
    $pattern='("Name": "'+$Role+'", "Rgb": )\[[^\]]*\]'
    Check ([regex]::IsMatch($text,$pattern)) ('Palette role not found for the test: '+$Role)
    WriteSwiftPaletteText $path ([regex]::Replace($text,$pattern,('${1}['+($Rgb -join ', ')+']')))
}
function RoleLines([string]$Folder,$Palette,[string]$Role){
    $n=0
    foreach($file in Get-ChildItem (Join-Path $Folder 'src/forms') -Filter '*.form.txt'){
        foreach($c in GetSwiftFormColorLines (ReadSwiftPaletteText $file.FullName)){
            $r=ResolveSwiftPaletteRole $Palette $c.Type $c.Property $c.Value
            if($null -ne $r -and $r.Name -eq $Role){$n++}
        }
    }
    $n
}

$failures=@(GetSwiftPaletteFailures $root)
Check ($failures.Count -eq 0) ('Palette contract: '+($failures -join ' | '))

$work=Join-Path $root ('build/tests/palette-'+[guid]::NewGuid().ToString('N').Substring(0,8))
try{
    [void](New-Item -ItemType Directory (Join-Path $work 'src/forms'))
    Copy-Item (Join-Path $root 'src/*.bas') (Join-Path $work 'src')
    Copy-Item (Join-Path $root 'src/ux-palette.json') (Join-Path $work 'src')
    Copy-Item (Join-Path $root 'src/forms/*.form.txt') (Join-Path $work 'src/forms')
    $original=Fingerprint $work
    $primary=RoleLines $work (GetSwiftPalette $work) 'Primary'
    Check ($primary -gt 0) 'No form uses Primary, so the restamp test proves nothing'

    # Unchanged palette: sync writes nothing.
    [void](& $sync -Root $work)
    Check ((Fingerprint $work) -ceq $original) 'Sync changed files with no palette change'

    # One role changed: only that role's lines move, and the contract holds again.
    SetRole $work 'Primary' @(40,95,150)
    $stale=@(GetSwiftPaletteFailures $work)
    Check (($stale -join '|') -like '*differs from src/ux-palette.json*') 'A palette edit without sync was not reported'
    $before=@{};foreach($file in Get-ChildItem (Join-Path $work 'src/forms') -Filter '*.form.txt'){$before[$file.Name]=(ReadSwiftPaletteText $file.FullName).Split("`n")}
    [void](& $sync -Root $work)
    $after=GetSwiftPalette $work
    Check ((RoleLines $work $after 'Primary') -eq $primary) 'Restamp lost or gained Primary colors'
    $moved=0
    foreach($file in Get-ChildItem (Join-Path $work 'src/forms') -Filter '*.form.txt'){
        $lines=(ReadSwiftPaletteText $file.FullName).Split("`n")
        Check ($lines.Count -eq $before[$file.Name].Count) ('Restamp changed the line count of '+$file.Name)
        for($i=0;$i -lt $lines.Count;$i++){
            if($lines[$i] -cne $before[$file.Name][$i]){
                $moved++
                Check ($lines[$i] -match ('=\s*'+(40+256*95+65536*150)+'\s*$')) ('Restamp changed a line that is not Primary: '+$file.Name+' line '+($i+1))
            }
        }
    }
    Check ($moved -eq $primary) ('Restamp moved '+$moved+' lines, expected '+$primary)
    Check ((ReadSwiftPaletteText (Join-Path $work 'src/modUXVisual.bas')).Contains('Case "Primary": UXColor = RGB(40, 95, 150)')) 'UXColor not regenerated'
    $after=@(GetSwiftPaletteFailures $work)
    Check ($after.Count -eq 0) ('Contract fails after a restamp: '+($after -join ' | '))

    # Changed back: every byte returns.
    SetRole $work 'Primary' @(36,91,143)
    [void](& $sync -Root $work)
    Check ((Fingerprint $work) -ceq $original) 'Restoring the palette did not restore every file'

    # Merge then retire a role: give it the other role's color with empty Uses, sync,
    # delete it, sync. Its lines end as the other role and the contract holds.
    $disabled=RoleLines $work (GetSwiftPalette $work) 'GroupBoxBorder'
    $muted=RoleLines $work (GetSwiftPalette $work) 'Border'
    Check ($disabled -gt 0) 'No form uses GroupBoxBorder, so the merge test proves nothing'
    $path=Join-Path $work 'src/ux-palette.json';$json=ReadSwiftPaletteText $path
    $line=[regex]::Match($json,'(?m)^\s*\{"Name": "GroupBoxBorder".*\r?\n').Value
    WriteSwiftPaletteText $path $json.Replace($line,'    {"Name": "GroupBoxBorder", "Rgb": [167, 184, 202], "Contrast": "WindowText", "Uses": []},'+"`n")
    [void](& $sync -Root $work)
    WriteSwiftPaletteText $path $json.Replace($line,'')
    [void](& $sync -Root $work)
    Check ((RoleLines $work (GetSwiftPalette $work) 'Border') -eq $muted+$disabled) 'Merging GroupBoxBorder into Border lost colors'
    $merged=@(GetSwiftPaletteFailures $work)
    Check ($merged.Count -eq 0) ('Contract fails after a merge: '+($merged -join ' | '))
    WriteSwiftPaletteText $path $json

    # Strays are caught.
    $form=Join-Path $work 'src/forms/frmLibrary.form.txt';$keep=ReadSwiftPaletteText $form
    WriteSwiftPaletteText $form ([regex]::Replace($keep,'(?m)^(\s*ForeColor\s*=\s*)4205854(\s*)$','${1}4205855${2}',[Text.RegularExpressions.RegexOptions]::None,[TimeSpan]::FromSeconds(5)))
    Check ((@(GetSwiftPaletteFailures $work) -join '|') -like '*4205855 is not a palette color*') 'A form color outside the palette was not reported'
    $refused=$false;try{[void](& $sync -Root $work)}catch{$refused=$_.Exception.Message -like '*not a palette color*'}
    Check $refused 'Sync applied a palette over an unknown form color'
    WriteSwiftPaletteText $form $keep
    $module=Join-Path $work 'src/modUXSurface.bas';$keep=ReadSwiftPaletteText $module
    WriteSwiftPaletteText $module ($keep+"`r`nPrivate Sub PaletteStray(ByVal c As Object)`r`n c.BackColor = RGB(1, 2, 3): c.ForeColor = 255: c.BorderColor = vbRed: c.BackColor = UXColor(""NoSuchRole"")`r`nEnd Sub`r`n")
    $stray=@(GetSwiftPaletteFailures $work) -join '|'
    Check ($stray -like '*RGB literal*' -and $stray -like '*numeric color*' -and $stray -like '*vbRed*' -and $stray -like '*NoSuchRole*') ('Module strays not all reported: '+$stray)
    WriteSwiftPaletteText $module $keep
    SetRole $work 'AltRow' @(255,255,255)
    $refused=$false;try{[void](GetSwiftPalette $work)}catch{$refused=$_.Exception.Message -like '*share a color*'}
    Check $refused 'Two roles sharing a color without Uses were accepted'
}finally{
    if(Test-Path -LiteralPath $work){Remove-Item -LiteralPath $work -Recurse -Force}
}
Write-Output ('PASS: '+$checks+' palette contract checks')
