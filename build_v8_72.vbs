On Error Resume Next

Dim pp, pres, proj, comp
Dim i, basDir, basePptm, outPptm, rawPpam, tempRawPpam, moduleFiles, f
Dim createdPp, fso, tempFolder

basDir = "C:\Users\ac018\CurtainWallTool\vba\"
basePptm = "C:\Users\ac018\CurtainWallTool\CurtainWallTool_V8_71_subtract_result_fix.pptm"
outPptm = "C:\Users\ac018\CurtainWallTool\CurtainWallTool_V8_72_base_cell_opening_bbox.pptm"
rawPpam = "C:\Users\ac018\CurtainWallTool\CurtainWallTool_V8_72_base_cell_opening_bbox_raw.ppam"

Set pp = GetObject(, "PowerPoint.Application")
If Err.Number <> 0 Then
    Err.Clear
    Set pp = CreateObject("PowerPoint.Application")
    createdPp = True
End If
If Err.Number <> 0 Then
    WScript.Echo "ERROR launching PowerPoint: " & Err.Description
    WScript.Quit 1
End If
pp.Visible = True
pp.DisplayAlerts = False
Err.Clear

Set pres = pp.Presentations.Open(basePptm, False, False, True)
If Err.Number <> 0 Then
    WScript.Echo "ERROR opening " & basePptm & ": " & Err.Description
    If createdPp Then pp.Quit
    WScript.Quit 2
End If
Err.Clear
WScript.Echo "Opened base: " & basePptm

Set proj = pres.VBProject
If Err.Number <> 0 Then
    WScript.Echo "ERROR: Cannot access VBProject. Enable Trust access to the VBA project object model."
    pres.Saved = True
    pres.Close
    If createdPp Then pp.Quit
    WScript.Quit 3
End If
Err.Clear

For i = proj.VBComponents.Count To 1 Step -1
    Set comp = proj.VBComponents.Item(i)
    If comp.Type <> 100 Then
        proj.VBComponents.Remove comp
        Err.Clear
    End If
Next
WScript.Echo "Removed old standard modules/forms."

moduleFiles = Array( _
    "modUtils.bas", _
    "modShapeReader.bas", _
    "modGridCalc.bas", _
    "modJsonWriter.bas", _
    "modUnitExport.bas", _
    "modProtect.bas", _
    "modAutoTag.bas", _
    "modDraw.bas", _
    "modMain.bas", _
    "modTest.bas", _
    "frmConfig.frm" _
)

For Each f In moduleFiles
    proj.VBComponents.Import basDir & CStr(f)
    If Err.Number <> 0 Then
        WScript.Echo "ERROR importing " & CStr(f) & ": " & Err.Description
        pres.Saved = True
        pres.Close
        If createdPp Then pp.Quit
        WScript.Quit 4
    End If
    Err.Clear
    WScript.Echo "Imported " & CStr(f)
Next

pres.SaveAs outPptm, 25
If Err.Number <> 0 Then
    WScript.Echo "ERROR SaveAs pptm: " & Err.Description
    pres.Saved = True
    pres.Close
    If createdPp Then pp.Quit
    WScript.Quit 5
End If
Err.Clear
WScript.Echo "Saved pptm: " & outPptm

tempFolder = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%TEMP%")
If Len(tempFolder) = 0 Then tempFolder = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%USERPROFILE%") & "\AppData\Local\Temp"
tempRawPpam = tempFolder & "\CurtainWallTool_V8_72_base_cell_opening_bbox_raw_tmp.ppam"
Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FileExists(rawPpam) Then
    On Error Resume Next
    fso.DeleteFile rawPpam, True
    On Error GoTo 0
End If
If fso.FileExists(tempRawPpam) Then
    On Error Resume Next
    fso.DeleteFile tempRawPpam, True
    On Error GoTo 0
End If

pres.SaveAs tempRawPpam, 30
If Err.Number <> 0 Then
    WScript.Echo "ERROR SaveAs raw ppam: " & Err.Description
    pres.Saved = True
    pres.Close
    If createdPp Then pp.Quit
    WScript.Quit 6
End If
Err.Clear
WScript.Echo "Saved temp raw ppam: " & tempRawPpam

fso.CopyFile tempRawPpam, rawPpam, True
If Err.Number <> 0 Then
    WScript.Echo "ERROR copy raw ppam to target: " & Err.Description
    pres.Saved = True
    pres.Close
    If createdPp Then pp.Quit
    WScript.Quit 7
End If
Err.Clear
WScript.Echo "Saved raw ppam: " & rawPpam

pres.Saved = True
pres.Close
If createdPp Then pp.Quit

WScript.Echo "Done."
