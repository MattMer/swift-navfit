param([Parameter(Mandatory=$true)][string]$BuildPath,[switch]$Check)
# The report editor lays out its page fields at run time, and Access charges for
# every property write, even an unchanged value. Saving the Front Page layout of a
# new EVAL report (FITREP uses the same geometry) in frmUXEditorFields' design lets
# the editor open without moving those fields. The run-time layout stays
# authoritative; a stale bake only costs speed. After a layout change
# (field-definitions.json fixedLayout, captions, fonts), rerun on a fresh build to
# rewrite src/forms/frmUXEditorFields.form.txt. -Check reports the properties whose
# saved design differs and fails; it changes nothing.
$ErrorActionPreference='Stop';$root=Split-Path $PSScriptRoot -Parent
$copy=Join-Path $root ('build/tests/bake-editor-'+[guid]::NewGuid()+'.accdb');Copy-Item -LiteralPath $BuildPath -Destination $copy
# A disposable helper module, loaded only into the copy.
$helper=@'
Attribute VB_Name = "EditorLayoutBake"
Option Explicit
Public Function BakeEditorLayout(ByVal apply As Boolean) As String
 Dim f As Access.Form, c As Access.Control, p As Variant, wanted As Object, tabs As Object, key As Variant, v As Variant, result As String, i As Long, n As Long, names() As String, order() As Long
 Set wanted = CreateObject("Scripting.Dictionary"): Set tabs = CreateObject("Scripting.Dictionary")
 'A new report opens as EVAL on its Front Page.
 DoCmd.OpenForm "frmEditor", , , , , , "0"
 If Forms!frmEditor!cboKind <> "EVAL" Then BakeEditorLayout = "FAIL: a new report did not open as EVAL": Exit Function
 Set f = Forms!frmEditor!uxFieldSurface.Form
 For Each c In f.Controls
  If c.Visible And c.Name <> "uxFocusAnchor" Then
   For Each p In Array("Left", "Top", "Width", "Height", "FontSize", "FontName", "Caption")
    v = Empty
    On Error Resume Next
    v = c.Properties(CStr(p)).Value
    On Error GoTo 0
    If Not IsEmpty(v) Then wanted(c.Name & "|" & p) = v
   Next
  End If
  v = Empty
  On Error Resume Next
  v = c.TabIndex
  On Error GoTo 0
  If Not IsEmpty(v) Then tabs(c.Name) = CLng(v)
 Next
 DoCmd.Close acForm, "frmEditor", acSaveNo
 DoCmd.OpenForm "frmUXEditorFields", acDesign
 Set f = Forms!frmUXEditorFields
 For Each key In wanted.Keys
  Set c = f.Controls(Split(key, "|")(0))
  If CStr(c.Properties(Split(key, "|")(1)).Value) <> CStr(wanted(key)) Then
   result = result & key & ": " & c.Properties(Split(key, "|")(1)).Value & " -> " & wanted(key) & vbLf: n = n + 1
   If apply Then c.Properties(Split(key, "|")(1)).Value = wanted(key)
  End If
 Next
 'Tab order as the Front Page leaves it, so fields keep their run-time order.
 ReDim names(tabs.Count - 1): ReDim order(tabs.Count - 1)
 For Each key In tabs.Keys: names(tabs(key)) = key: Next
 For i = 0 To tabs.Count - 1
  If f.Controls(names(i)).TabIndex <> i Then
   result = result & names(i) & "|TabIndex: " & f.Controls(names(i)).TabIndex & " -> " & i & vbLf: n = n + 1
   If apply Then f.Controls(names(i)).TabIndex = i
  End If
 Next
 DoCmd.Close acForm, "frmUXEditorFields", IIf(apply, acSaveYes, acSaveNo)
 BakeEditorLayout = "DIFFERENCES: " & n & vbLf & result
End Function
'@
$helperPath=$copy+'.bake.bas';[IO.File]::WriteAllText($helperPath,($helper -replace "`r?`n","`r`n"),[Text.Encoding]::ASCII)
$app=New-Object -ComObject Access.Application;$primary=$null;$result=''
try{
 $app.AutomationSecurity=1;$app.OpenCurrentDatabase($copy,$true)
 foreach($open in @($app.Forms|ForEach-Object {$_.Name})){$app.DoCmd.Close(2,$open,2)}
 $app.LoadFromText(5,'EditorLayoutBake',$helperPath)
 $result=[string]$app.Eval('BakeEditorLayout('+$(if($Check){'False'}else{'True'})+')')
 if(-not $Check){$app.DoCmd.DeleteObject(5,'EditorLayoutBake')}
}catch{$primary=$_;throw}finally{
 try{$app.Quit(2)}catch{if(-not $primary){throw}}
 [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
 Remove-Item -LiteralPath $helperPath -ErrorAction SilentlyContinue
}
if(-not $result.StartsWith('DIFFERENCES: ')){throw $result}
$count=[int](($result -split "`n")[0].Substring(13))
if($Check){
 Remove-Item -LiteralPath $copy
 if($count){($result -split "`n")|Select-Object -Skip 1 -First 20|ForEach-Object {Write-Output $_};throw ('Saved editor layout differs from the EVAL Front Page in '+$count+' properties: run scripts/bake-editor-layout.ps1 on this build')}
 Write-Output 'PASS: saved editor layout matches the EVAL Front Page'
}else{
 & powershell.exe -NoProfile -File (Join-Path $PSScriptRoot 'export-form-text.ps1') -BuildPath $copy -Form frmUXEditorFields
 if($LASTEXITCODE -ne 0){throw 'Form export failed'}
 Remove-Item -LiteralPath $copy
 Write-Output ('Baked '+$count+' property values into src/forms/frmUXEditorFields.form.txt')
}
