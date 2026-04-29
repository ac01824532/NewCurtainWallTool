Attribute VB_Name = "modProtect"
Option Explicit

' ===========================================================================
' Lock / Unlock functions (late binding for Office 2016 compatibility)
' ===========================================================================

Public gCurtainRibbon As IRibbonUI

Public Sub RibbonOnLoad(ribbon As IRibbonUI)
    Set gCurtainRibbon = ribbon
End Sub

Public Sub RefreshCurtainRibbon()
    On Error Resume Next
    If Not gCurtainRibbon Is Nothing Then gCurtainRibbon.Invalidate
    On Error GoTo 0
End Sub

Public Sub ShowAddInsManager(control As IRibbonControl)
    If TryExecuteMso("PowerPointAddIns") Then Exit Sub
    If TryExecuteMso("AddInsDialog") Then Exit Sub
    If TryExecuteMso("AddInManager") Then Exit Sub
    If TryExecuteMso("ComAddInsDialog") Then Exit Sub

    MsgBox "Cannot open the PowerPoint Add-ins manager from this Office build." & vbCrLf & _
           "Use File > Options > Add-ins, or PowerPoint Options > Add-ins.", _
           vbExclamation, "Add-ins"
End Sub

Private Function TryExecuteMso(ByVal controlId As String) As Boolean
    On Error GoTo FAIL
    Application.CommandBars.ExecuteMso controlId
    TryExecuteMso = True
    Exit Function

FAIL:
    TryExecuteMso = False
    Err.Clear
End Function

Public Sub ToggleZoneLock(control As IRibbonControl)
    Dim prefix As String
    prefix = ZonePrefixFromControlId(control.id)
    If Len(prefix) = 0 Then Exit Sub

    Dim targetLocked As Boolean
    targetLocked = Not IsZoneFullyLocked(prefix)
    LockByRegionPrefix prefix, targetLocked
    RefreshCurtainRibbon
End Sub

Public Sub GetZoneLockButtonVisible(control As IRibbonControl, ByRef returnedVal)
    Dim prefix As String
    prefix = ZonePrefixFromControlId(control.id)
    If Len(prefix) = 0 Then
        returnedVal = False
        Exit Sub
    End If

    Dim lockedNow As Boolean
    lockedNow = IsZoneFullyLocked(prefix)

    If InStr(1, control.id, "Unlock", vbTextCompare) > 0 Then
        returnedVal = lockedNow
    Else
        returnedVal = Not lockedNow
    End If
End Sub

Public Sub LockClassUnits(control As IRibbonControl)
    LockGlassUnits control
End Sub

Public Sub LockGlassUnits(control As IRibbonControl)
    LockByRegionPrefix "R_glass_", True
End Sub

Public Sub UnlockGlassUnits(control As IRibbonControl)
    LockByRegionPrefix "R_glass_", False
End Sub

Public Sub LockAlumUnits(control As IRibbonControl)
    LockByRegionPrefix "R_alum_", True
End Sub

Public Sub UnlockAlumUnits(control As IRibbonControl)
    LockByRegionPrefix "R_alum_", False
End Sub

Public Sub LockSPGUnits(control As IRibbonControl)
    LockByRegionPrefix "R_spg_", True
End Sub

Public Sub UnlockSPGUnits(control As IRibbonControl)
    LockByRegionPrefix "R_spg_", False
End Sub

Public Sub LockOpenUnits(control As IRibbonControl)
    LockByRegionPrefix "R_open_", True
End Sub

Public Sub UnlockOpenUnits(control As IRibbonControl)
    LockByRegionPrefix "R_open_", False
End Sub

Public Sub LockLouverUnits(control As IRibbonControl)
    LockByRegionPrefix "R_louver_", True
End Sub

Public Sub UnlockLouverUnits(control As IRibbonControl)
    LockByRegionPrefix "R_louver_", False
End Sub

Public Sub LockAllUnits(control As IRibbonControl)
    LockAllGenerated True
    RefreshCurtainRibbon
End Sub

Public Sub UnlockAllUnits(control As IRibbonControl)
    LockAllGenerated False
    RefreshCurtainRibbon
End Sub

Public Sub LockShapes(control As IRibbonControl)
    SetSelectionLock True
    RefreshCurtainRibbon
End Sub

Public Sub UnlockShapes(control As IRibbonControl)
    SetSelectionLock False
    RefreshCurtainRibbon
End Sub

Public Sub UngroupGeneratedUnits(control As IRibbonControl)
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Select one or more OUT_GROUP_ generated groups first.", vbExclamation, "Ungroup Units"
        Exit Sub
    End If

    Dim oSel As ShapeRange
    Set oSel = ActiveWindow.Selection.ShapeRange

    Dim i As Long
    Dim cnt As Long
    Dim shp As Shape
    cnt = 0

    For i = oSel.count To 1 Step -1
        Set shp = oSel(i)
        If shp.name Like "OUT_GROUP_*" Then
            SetShapeLocked shp, False
            On Error Resume Next
            shp.Ungroup
            If Err.Number = 0 Then cnt = cnt + 1
            Err.Clear
            On Error GoTo 0
        End If
    Next i

    MsgBox "Ungrouped " & cnt & " generated group(s).", vbInformation, "Ungroup Units"
    RefreshCurtainRibbon
End Sub

Public Sub RegroupGeneratedUnits(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim regionName As String
    regionName = SelectedGeneratedRegionName()

    Dim cnt As Long
    If Len(regionName) > 0 Then
        cnt = RegroupOneRegion(oSlide, regionName)
    Else
        cnt = RegroupAllRegions(oSlide)
    End If

    MsgBox "Regrouped " & cnt & " generated region group(s).", vbInformation, "Regroup Units"
    RefreshCurtainRibbon
End Sub

' ===========================================================================
' ToggleSourceShapes - show/hide all R_ H_ V_ X_ shapes on active slide
' ===========================================================================
Public Sub ToggleSourceShapes(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim si As Long
    Dim tempShp As Shape
    Dim shpName As String
    Dim flatShapes() As Shape
    Dim flatCount As Long

    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    ' Find first source shape to determine current visibility
    Dim firstVis As MsoTriState
    firstVis = msoTrue
    For si = 0 To flatCount - 1
        Set tempShp = Nothing
        shpName = ""
        On Error Resume Next
        Set tempShp = flatShapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0
        If IsSourceShape(shpName) Then
            On Error Resume Next
            firstVis = tempShp.Visible
            On Error GoTo 0
            Exit For
        End If
    Next si

    Dim newVis As MsoTriState
    If firstVis = msoTrue Then newVis = msoFalse Else newVis = msoTrue

    ' Apply new visibility to all source shapes
    For si = 0 To flatCount - 1
        Set tempShp = Nothing
        shpName = ""
        On Error Resume Next
        Set tempShp = flatShapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0
        If IsSourceShape(shpName) Then
            On Error Resume Next
            tempShp.Visible = newVis
            On Error GoTo 0
        End If
    Next si
End Sub

' ===========================================================================
' Private helpers
' ===========================================================================

Private Sub LockByRegionPrefix(ByVal regionPrefix As String, ByVal lockVal As Boolean)
    Dim cnt As Long
    cnt = ApplyLockByPattern("OUT_" & regionPrefix & "*", lockVal)
    cnt = cnt + ApplyLockByPattern("OUT_GROUP_" & regionPrefix & "*", lockVal)

    Dim action As String
    If lockVal Then action = "Locked" Else action = "Unlocked"
    MsgBox action & " " & cnt & " generated shape/group(s) for """ & regionPrefix & """.", _
           vbInformation, "Protection"
End Sub

Private Function ZonePrefixFromControlId(ByVal controlId As String) As String
    If InStr(1, controlId, "Glass", vbTextCompare) > 0 Then
        ZonePrefixFromControlId = "R_glass_"
    ElseIf InStr(1, controlId, "Alum", vbTextCompare) > 0 Then
        ZonePrefixFromControlId = "R_alum_"
    ElseIf InStr(1, controlId, "SPG", vbTextCompare) > 0 Then
        ZonePrefixFromControlId = "R_spg_"
    ElseIf InStr(1, controlId, "Open", vbTextCompare) > 0 Then
        ZonePrefixFromControlId = "R_open_"
    ElseIf InStr(1, controlId, "Louver", vbTextCompare) > 0 Then
        ZonePrefixFromControlId = "R_louver_"
    End If
End Function

Private Function IsZoneFullyLocked(ByVal regionPrefix As String) As Boolean
    Dim total As Long
    Dim unlocked As Long

    CountLockStateByPattern "OUT_" & regionPrefix & "*", total, unlocked
    CountLockStateByPattern "OUT_GROUP_" & regionPrefix & "*", total, unlocked

    IsZoneFullyLocked = (total > 0 And unlocked = 0)
End Function

Private Sub CountLockStateByPattern(ByVal namePattern As String, ByRef total As Long, ByRef unlocked As Long)
    Dim oSlide As Slide
    On Error Resume Next
    Set oSlide = ActiveWindow.View.Slide
    On Error GoTo 0
    If oSlide Is Nothing Then Exit Sub

    Dim si As Long
    Dim tempShp As Shape
    Dim shpName As String

    For si = 1 To oSlide.Shapes.count
        Set tempShp = Nothing
        shpName = ""
        On Error Resume Next
        Set tempShp = oSlide.Shapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0

        If shpName Like namePattern Then
            total = total + 1
            If Not ShapeLockedState(tempShp) Then unlocked = unlocked + 1
        End If
    Next si
End Sub

Private Function ShapeLockedState(ByVal shp As Shape) As Boolean
    On Error GoTo FAIL

    Dim objShp As Object
    Set objShp = shp
    ShapeLockedState = CBool(CallByName(objShp, "Locked", VbGet))
    Exit Function

FAIL:
    ShapeLockedState = False
    Err.Clear
End Function

Private Sub LockAllGenerated(ByVal lockVal As Boolean)
    Dim cnt As Long
    cnt = ApplyLockByPattern("OUT_*", lockVal)

    Dim action As String
    If lockVal Then action = "Locked" Else action = "Unlocked"
    MsgBox action & " " & cnt & " generated shape/group(s).", vbInformation, "Protection"
End Sub

Private Function ApplyLockByPattern(ByVal namePattern As String, ByVal lockVal As Boolean) As Long
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim shpCount As Long
    On Error Resume Next
    shpCount = oSlide.Shapes.count
    On Error GoTo 0

    Dim cnt As Long: cnt = 0
    Dim si As Long
    Dim tempShp As Shape
    Dim shpName As String
    For si = 1 To shpCount
        Set tempShp = Nothing
        shpName = ""
        On Error Resume Next
        Set tempShp = oSlide.Shapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0
        If shpName Like namePattern Then
            Dim objShp As Object
            Set objShp = tempShp
            On Error Resume Next
            CallByName objShp, "Locked", VbLet, lockVal
            On Error GoTo 0
            cnt = cnt + 1
        End If
    Next si
    ApplyLockByPattern = cnt
End Function

Private Sub SetSelectionLock(ByVal lockVal As Boolean)
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Please select one or more shapes first.", vbExclamation, "Lock/Unlock"
        Exit Sub
    End If
    Dim oSel As ShapeRange
    Set oSel = ActiveWindow.Selection.ShapeRange
    Dim i As Integer
    For i = 1 To oSel.count
        Dim objShp As Object
        Set objShp = oSel(i)
        On Error Resume Next
        CallByName objShp, "Locked", VbLet, lockVal
        On Error GoTo 0
    Next i
    Dim action As String
    If lockVal Then action = "Locked" Else action = "Unlocked"
    MsgBox action & " " & oSel.count & " shape(s).", vbInformation, "Protection"
End Sub

Private Function RegroupAllRegions(ByVal oSlide As Slide) As Long
    Dim names() As String
    Dim nameCount As Long
    ReDim names(0 To 50)
    nameCount = 0

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim reg As String

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo 0

        reg = RegionNameFromGeneratedName(nm)
        If Len(reg) > 0 Then AddUniqueRegionName names, nameCount, reg
    Next i

    Dim cnt As Long
    cnt = 0
    For i = 0 To nameCount - 1
        cnt = cnt + RegroupOneRegion(oSlide, names(i))
    Next i

    RegroupAllRegions = cnt
End Function

Private Function RegroupOneRegion(ByVal oSlide As Slide, ByVal regionName As String) As Long
    On Error GoTo FAIL

    Dim outPattern As String
    outPattern = "OUT_" & regionName & "_*"

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim firstSelected As Boolean
    Dim cnt As Long
    firstSelected = False
    cnt = 0

    ActiveWindow.Selection.Unselect

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo FAIL

        If nm Like outPattern Then
            SetShapeLocked shp, False
            If Not firstSelected Then
                shp.Select msoTrue
                firstSelected = True
            Else
                shp.Select msoFalse
            End If
            cnt = cnt + 1
        End If
    Next i

    If cnt = 0 Then Exit Function

    If cnt = 1 Then
        SetShapeLocked ActiveWindow.Selection.ShapeRange(1), True
        RegroupOneRegion = 0
        Exit Function
    End If

    Dim grp As Shape
    Set grp = ActiveWindow.Selection.ShapeRange.Group
    grp.name = "OUT_GROUP_" & regionName
    SetShapeLocked grp, True
    RegroupOneRegion = 1
    Exit Function

FAIL:
    RegroupOneRegion = 0
    Err.Clear
End Function

Private Function SelectedGeneratedRegionName() As String
    On Error GoTo FAIL

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Function

    Dim nm As String
    nm = ActiveWindow.Selection.ShapeRange(1).name
    SelectedGeneratedRegionName = RegionNameFromGeneratedName(nm)
    Exit Function

FAIL:
    SelectedGeneratedRegionName = ""
    Err.Clear
End Function

Private Function RegionNameFromGeneratedName(ByVal nm As String) As String
    If nm Like "OUT_GROUP_R_*" Then
        RegionNameFromGeneratedName = Mid$(nm, Len("OUT_GROUP_") + 1)
    ElseIf nm Like "OUT_R_*_*" Then
        RegionNameFromGeneratedName = Mid$(nm, 5, InStrRev(nm, "_") - 5)
    End If
End Function

Private Sub AddUniqueRegionName(ByRef names() As String, ByRef nameCount As Long, ByVal regionName As String)
    Dim i As Long
    For i = 0 To nameCount - 1
        If names(i) = regionName Then Exit Sub
    Next i

    If nameCount > UBound(names) Then ReDim Preserve names(0 To UBound(names) + 50)
    names(nameCount) = regionName
    nameCount = nameCount + 1
End Sub

Private Function IsSourceShape(ByVal name As String) As Boolean
    If name Like "OUT_*" Or name Like "OUT_GROUP_*" Then Exit Function
    IsSourceShape = (name Like "R_*") Or (name Like "H_*") Or _
                    (name Like "V_*") Or (name Like "X_*")
End Function
