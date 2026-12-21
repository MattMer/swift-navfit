# Shared palette helpers for sync-ux-palette.ps1 and cases/test-ux-palette.ps1.
# src/ux-palette.json is the one source of window colors. UXColor in modUXVisual
# and the color lines in src/forms are generated or stamped from it.
$script:SwiftPaletteContrast=@{Highlight='&H8000000D';HighlightText='&H8000000E';WindowText='&H80000008';Window='&H80000005'}
$script:SwiftPaletteSections=@('Section','FormHeader','FormFooter','PageHeader','PageFooter')
# Byte-preserving text: Latin-1 maps every byte to one character and back.
$script:SwiftPaletteEncoding=[Text.Encoding]::GetEncoding(28591)
function ReadSwiftPaletteText([string]$Path){$script:SwiftPaletteEncoding.GetString([IO.File]::ReadAllBytes($Path))}
function WriteSwiftPaletteText([string]$Path,[string]$Text){[IO.File]::WriteAllBytes($Path,$script:SwiftPaletteEncoding.GetBytes($Text))}

function GetSwiftPalette([string]$Root){
    $json=Get-Content -LiteralPath (Join-Path $Root 'src/ux-palette.json') -Raw|ConvertFrom-Json
    $roles=New-Object Collections.Generic.List[object];$names=@{};$defaults=@{}
    foreach($r in $json.Roles){
        if(-not $r.Name -or $r.Name -notmatch '^[A-Za-z]+$'){throw ('Palette role has no valid name: '+$r.Name)}
        if($names.ContainsKey($r.Name)){throw ('Palette role repeated: '+$r.Name)}
        $rgb=@($r.Rgb)
        if($rgb.Count -ne 3 -or @($rgb|Where-Object{$_ -isnot [int] -or $_ -lt 0 -or $_ -gt 255}).Count){throw ('Palette role '+$r.Name+' needs Rgb as three numbers 0-255')}
        if(-not $script:SwiftPaletteContrast.ContainsKey([string]$r.Contrast) -and $r.Contrast -ne 'None'){throw ('Palette role '+$r.Name+' has an unknown Contrast: '+$r.Contrast)}
        $value=[long]$rgb[0]+256L*$rgb[1]+65536L*$rgb[2]
        $hasUses=$r.PSObject.Properties.Name -contains 'Uses'
        if(-not $hasUses){
            if($defaults.ContainsKey($value)){throw ('Palette roles '+$defaults[$value]+' and '+$r.Name+' share a color and neither has Uses, so form colors cannot tell them apart')}
            $defaults[$value]=$r.Name
        }
        $names[$r.Name]=$true;$uses=$null;if($hasUses){$uses=[string[]]@($r.Uses)}
        $roles.Add([pscustomobject]@{Name=$r.Name;Rgb=$rgb;Value=$value;Contrast=[string]$r.Contrast;Uses=$uses})
    }
    if(-not $names.ContainsKey('White')){throw 'Palette needs a White role (the UXColor fallback)'}
    $roles
}

# The role of a form color line: a role whose Uses names the context wins, then the
# role with no Uses. $null when the color is not in the palette. With -Stamped, a
# color only one role has is that role's whatever its Uses (a role being merged).
function ResolveSwiftPaletteRole($Palette,[string]$Type,[string]$Property,[long]$Value,[switch]$Stamped){
    $context=$Type+'.'+$Property;$fallback=$null
    if($Stamped){$only=@($Palette|Where-Object{$_.Value -eq $Value});if($only.Count -eq 1){return $only[0]}}
    foreach($r in $Palette){
        if($r.Value -ne $Value){continue}
        if($null -eq $r.Uses){$fallback=$r}elseif($r.Uses -contains $context){return $r}
    }
    $fallback
}

# Color lines the app owns in one form's text. Skipped: Access's default control
# blocks, properties that follow an Office theme color, and the form's code.
function GetSwiftFormColorLines([string]$Text){
    $lines=$Text.Split("`n");$stack=New-Object Collections.Generic.List[object];$found=New-Object Collections.Generic.List[object]
    for($i=0;$i -lt $lines.Count;$i++){
        $s=$lines[$i].Trim()
        if($s.StartsWith('CodeBehindForm')){break}
        if($s -match '^Begin(?:\s+(\w+))?$'){$stack.Add([pscustomobject]@{Type=[string]$Matches[1];Props=@{};Colors=New-Object Collections.Generic.List[object]});continue}
        if($s -match '=\s*Begin$'){$stack.Add([pscustomobject]@{Type='#blob';Props=@{};Colors=New-Object Collections.Generic.List[object]});continue}
        if($s -eq 'End'){
            if(-not $stack.Count){continue}
            $block=$stack[$stack.Count-1];$stack.RemoveAt($stack.Count-1)
            if($block.Type -eq '#blob'){continue}
            $isDefault=($stack.Count -eq 2 -and $stack[1].Type -eq '' -and $script:SwiftPaletteSections -notcontains $block.Type)
            if($isDefault){continue}
            foreach($c in $block.Colors){
                $themeKey=$c.Property.Substring(0,$c.Property.Length-5)+'ThemeColorIndex'
                if($block.Props.ContainsKey($themeKey) -and [int]$block.Props[$themeKey] -ge 0){continue}
                $found.Add([pscustomobject]@{Line=$c.Line;Type=$block.Type;Name=[string]$block.Props['Name'];Property=$c.Property;Value=$c.Value})
            }
            continue
        }
        if($stack.Count -and $s -match '^(\w+)\s*=\s*(.*)$'){
            $key=$Matches[1];$raw=$Matches[2];$block=$stack[$stack.Count-1];$block.Props[$key]=$raw.Trim('"')
            if($key -like '*Color' -and $raw -match '^-?\d+$'){$block.Colors.Add([pscustomobject]@{Line=$i;Property=$key;Value=[long]$raw})}
        }
    }
    $found
}

# UXColor's place in modUXVisual: from its declaration to its End Function.
function GetSwiftUXColorRange([string]$Text){
    $start=$Text.IndexOf('Public Function UXColor(')
    if($start -lt 0){throw 'modUXVisual has no UXColor function'}
    $end=$Text.IndexOf('End Function',$start)
    [pscustomobject]@{Start=$start;End=$end+'End Function'.Length}
}

function NewSwiftUXColorSource($Palette,[string]$Eol){
    $l=New-Object Collections.Generic.List[string]
    $l.Add('Public Function UXColor(ByVal role As String) As Long')
    $l.Add(" ' Generated from src/ux-palette.json by scripts/sync-ux-palette.ps1: edit the palette, not this function.")
    $l.Add(' If Not contrastKnown Then contrastOn = UXHighContrast(): contrastKnown = True')
    $l.Add(' If contrastOn Then')
    $l.Add('  Select Case role')
    foreach($group in 'Highlight','HighlightText','WindowText'){
        $members=@($Palette|Where-Object{$_.Contrast -eq $group}|ForEach-Object{'"'+$_.Name+'"'})
        if($members.Count){$l.Add('   Case '+($members -join ', ')+': UXColor = '+$script:SwiftPaletteContrast[$group]+"  ' "+$group)}
    }
    foreach($r in @($Palette|Where-Object{$_.Contrast -eq 'None'})){$l.Add('   Case "'+$r.Name+'": UXColor = RGB('+($r.Rgb -join ', ')+')')}
    $l.Add('   Case Else: UXColor = '+$script:SwiftPaletteContrast['Window']+"  ' Window")
    $l.Add('  End Select')
    $l.Add('  Exit Function')
    $l.Add(' End If')
    $l.Add(' Select Case role')
    foreach($r in $Palette){$l.Add('  Case "'+$r.Name+'": UXColor = RGB('+($r.Rgb -join ', ')+')')}
    $white=@($Palette|Where-Object{$_.Name -eq 'White'})[0]
    $l.Add('  Case Else: UXColor = RGB('+($white.Rgb -join ', ')+')')
    $l.Add(' End Select')
    $l.Add('End Function')
    $l -join $Eol
}

# The colors UXColor returns now, as stamped into the forms by the last sync.
function GetSwiftStampedPalette([string]$VbaText,$Palette){
    $range=GetSwiftUXColorRange $VbaText;$body=$VbaText.Substring($range.Start,$range.End-$range.Start)
    $normal=$body.Substring($body.LastIndexOf('Select Case role'))
    $roles=New-Object Collections.Generic.List[object]
    foreach($m in [regex]::Matches($normal,'Case "(\w+)": UXColor = RGB\((\d+), (\d+), (\d+)\)')){
        $name=$m.Groups[1].Value;$rgb=@([int]$m.Groups[2].Value,[int]$m.Groups[3].Value,[int]$m.Groups[4].Value)
        $current=@($Palette|Where-Object{$_.Name -eq $name});$uses=$null;if($current.Count){$uses=$current[0].Uses}
        $roles.Add([pscustomobject]@{Name=$name;Rgb=$rgb;Value=[long]$rgb[0]+256L*$rgb[1]+65536L*$rgb[2];Contrast='';Uses=$uses})
    }
    $roles
}

function GetSwiftEol([string]$Text){if($Text.Contains("`r`n")){"`r`n"}else{"`n"}}

# Everything that keeps the palette from being the one source of colors.
function GetSwiftPaletteFailures([string]$Root){
    $failures=New-Object Collections.Generic.List[string]
    $palette=GetSwiftPalette $Root
    $names=@{};foreach($r in $palette){$names[$r.Name]=$true}
    $vbaPath=Join-Path $Root 'src/modUXVisual.bas';$vba=ReadSwiftPaletteText $vbaPath
    $range=GetSwiftUXColorRange $vba
    if($vba.Substring($range.Start,$range.End-$range.Start) -cne (NewSwiftUXColorSource $palette (GetSwiftEol $vba))){$failures.Add('UXColor in modUXVisual differs from src/ux-palette.json: run scripts/sync-ux-palette.ps1')}
    $code=New-Object Collections.Generic.List[object]
    foreach($file in Get-ChildItem (Join-Path $Root 'src/forms') -Filter '*.form.txt'){
        $text=ReadSwiftPaletteText $file.FullName;$lines=$text.Split("`n")
        foreach($c in GetSwiftFormColorLines $text){
            if($null -eq (ResolveSwiftPaletteRole $palette $c.Type $c.Property $c.Value)){
                $failures.Add($file.Name+' line '+($c.Line+1)+': '+$c.Type+' '+$c.Name+' '+$c.Property+' '+$c.Value+' is not a palette color')
            }
        }
        $split=$text.IndexOf("`nCodeBehindForm");if($split -ge 0){$code.Add([pscustomobject]@{Name=$file.Name;Text=$text.Substring($split)})}
    }
    foreach($file in Get-ChildItem (Join-Path $Root 'src') -Filter '*.bas'){
        $text=ReadSwiftPaletteText $file.FullName
        if($file.Name -eq 'modUXVisual.bas'){$text=$text.Remove($range.Start,$range.End-$range.Start)}
        $code.Add([pscustomobject]@{Name=$file.Name;Text=$text})
    }
    # A print surface keeps true white under a high-contrast theme, so it is not a screen role.
    $allowed=@('modPDFOutput.bas|vbWhite')
    foreach($c in $code){
        $n=0
        foreach($line in $c.Text.Split("`n")){
            $n++;$t=$line -replace '"[^"]*"','""' -replace "'.*$",''
            if($t -match '\bRGB\s*\('){$failures.Add($c.Name+' line '+$n+': RGB literal; use UXColor with a palette role')}
            if($t -match '\b\w*Color\s*=\s*(-?\d|&H)'){$failures.Add($c.Name+' line '+$n+': numeric color; use UXColor with a palette role')}
            foreach($m in [regex]::Matches($t,'\bvb(White|Black|Red|Green|Blue|Yellow|Magenta|Cyan)\b')){
                if($allowed -notcontains ($c.Name+'|'+$m.Value)){$failures.Add($c.Name+' line '+$n+': '+$m.Value+'; use UXColor with a palette role')}
            }
            foreach($m in [regex]::Matches($line,'UXColor\("(\w+)"\)')){
                if(-not $names.ContainsKey($m.Groups[1].Value)){$failures.Add($c.Name+' line '+$n+': UXColor("'+$m.Groups[1].Value+'") names no palette role')}
            }
        }
    }
    $failures
}
