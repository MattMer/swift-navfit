# Embed the application icon. SwiftApplyAppIcon writes it to disk at startup and
# points the AppIcon property at it, because Access reads the icon from a file path.
# The data is split across small procedures, like modNAVFITTemplate, to stay below VBA size limits.
# Keep the .ico small (16-48 px frames, about 4 KB): with the full 18 KB icon (up to 256 px)
# the built project failed to load modAppIcon when it was reopened.
$iconFile=Join-Path $root 'src/swift-navfit.ico'
$encoded=[Convert]::ToBase64String([IO.File]::ReadAllBytes($iconFile))
$iconCode=[Collections.Generic.List[string]]::new();$iconCode.Add('Attribute VB_Name = "modAppIcon"');$iconCode.Add('Option Explicit')
$iconCode.Add('Public Function AppIconHash() As String');$iconCode.Add(' AppIconHash = "'+(Get-FileHash -LiteralPath $iconFile).Hash+'"');$iconCode.Add('End Function')
$chunks=[int][math]::Ceiling($encoded.Length/8192)
$iconCode.Add('Public Function AppIconData() As String');$iconCode.Add(' Dim result As String')
for($i=0;$i -lt $chunks;$i++){$iconCode.Add(' result = result & AppIconChunk'+$i+'()')}
$iconCode.Add(' AppIconData = result');$iconCode.Add('End Function')
for($i=0;$i -lt $chunks;$i++){
 $part=$encoded.Substring($i*8192,[math]::Min(8192,$encoded.Length-$i*8192))
 $iconCode.Add('Private Function AppIconChunk'+$i+'() As String');$iconCode.Add(' Dim result As String')
 for($offset=0;$offset -lt $part.Length;$offset+=512){$iconCode.Add(' result = result & "'+$part.Substring($offset,[math]::Min(512,$part.Length-$offset))+'"')}
 $iconCode.Add(' AppIconChunk'+$i+' = result');$iconCode.Add('End Function')
}
$iconModule=Join-Path $root 'build/modAppIcon.bas';[IO.File]::WriteAllLines($iconModule,$iconCode,[Text.UTF8Encoding]::new($false));$app.LoadFromText(5,'modAppIcon',$iconModule)
