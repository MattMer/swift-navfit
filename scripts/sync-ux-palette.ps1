param([string]$Root)
# Applies src/ux-palette.json. Each form color line is matched to its role by the
# colors stamped last time (UXColor in modUXVisual) and given the role's color from
# the palette; then UXColor is regenerated. With no palette change nothing is written.
# Run it after editing the palette; cases/test-ux-palette.ps1 fails until you do.
$ErrorActionPreference='Stop'
if(-not $Root){$Root=Split-Path $PSScriptRoot -Parent}
. (Join-Path $PSScriptRoot 'ux-palette.ps1')
$palette=GetSwiftPalette $Root
$vbaPath=Join-Path $Root 'src/modUXVisual.bas';$vba=ReadSwiftPaletteText $vbaPath
$byName=@{};foreach($r in $palette){$byName[$r.Name]=$r}
# A role deleted from the palette is no longer stamped: its lines match a current role.
$stamped=@(GetSwiftStampedPalette $vba $palette|Where-Object{$byName.ContainsKey($_.Name)})
$plan=New-Object Collections.Generic.List[object];$problems=New-Object Collections.Generic.List[string]
foreach($file in Get-ChildItem (Join-Path $Root 'src/forms') -Filter '*.form.txt'){
    $text=ReadSwiftPaletteText $file.FullName;$lines=$text.Split("`n");$changed=0
    foreach($c in GetSwiftFormColorLines $text){
        $old=ResolveSwiftPaletteRole $stamped $c.Type $c.Property $c.Value -Stamped
        if($null -eq $old){$old=ResolveSwiftPaletteRole $palette $c.Type $c.Property $c.Value}
        if($null -eq $old){$problems.Add($file.Name+' line '+($c.Line+1)+': '+$c.Type+' '+$c.Name+' '+$c.Property+' '+$c.Value+' is not a palette color');continue}
        if(-not $byName.ContainsKey($old.Name)){$problems.Add($file.Name+' line '+($c.Line+1)+': role '+$old.Name+' is no longer in the palette');continue}
        $new=$byName[$old.Name].Value
        if($new -ne $c.Value){$lines[$c.Line]=[regex]::Replace($lines[$c.Line],'(=\s*)-?\d+',('${1}'+$new));$changed++}
    }
    if($changed){$plan.Add([pscustomobject]@{Path=$file.FullName;Name=$file.Name;Text=($lines -join "`n");Count=$changed})}
}
if($problems.Count){throw ("Palette not applied; fix these first:`n"+($problems -join "`n"))}
foreach($p in $plan){WriteSwiftPaletteText $p.Path $p.Text;Write-Output ('Restamped '+$p.Count+' colors in '+$p.Name)}
$range=GetSwiftUXColorRange $vba
$source=NewSwiftUXColorSource $palette (GetSwiftEol $vba)
if($vba.Substring($range.Start,$range.End-$range.Start) -cne $source){
    WriteSwiftPaletteText $vbaPath ($vba.Substring(0,$range.Start)+$source+$vba.Substring($range.End))
    Write-Output 'Regenerated UXColor in modUXVisual.bas'
}
Write-Output ('Palette applied: '+$palette.Count+' roles, '+$plan.Count+' forms changed')
