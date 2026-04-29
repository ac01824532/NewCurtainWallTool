Attribute VB_Name = "modTest"
Option Explicit


Public Sub Test_TagAsGlass()
    TagAsGlass Nothing
End Sub

Public Sub Test_TagAsAlum()
    TagAsAlum Nothing
End Sub

Public Sub Test_TagAsSPG()
    TagAsSPG Nothing
End Sub

Public Sub Test_TagAsOpen()
    TagAsOpen Nothing
End Sub

Public Sub Test_TagAsLouver()
    TagAsLouver Nothing
End Sub

Public Sub Test_TagAsExclude()
    TagAsExclude Nothing
End Sub
Public Sub Test_InsertSmartHLine()
    InsertSmartHLine Nothing
End Sub

Public Sub Test_InsertSmartVLine()
    InsertSmartVLine Nothing
End Sub


Public Sub Test_Generate()
    GenerateColoredGroups Nothing
End Sub

Public Sub Test_GenerateSilent()
    g_SuppressMessages = True
    GenerateColoredGroups Nothing
    g_SuppressMessages = False
End Sub

Public Sub Test_GenerateVisibleFill()
    g_FillTransparency = 0.15
    GenerateColoredGroups Nothing
End Sub

Public Sub Test_RepairAllOutStylesHard()
    RepairAllOutStylesHard
End Sub

Public Sub Test_DetectRepairCandidates()
    g_SuppressMessages = True
    Dim ctl As IRibbonControl
    DetectRepairCandidates ctl
    g_SuppressMessages = False
End Sub

Public Sub Test_RepairSelectedCandidates()
    g_SuppressMessages = True
    Dim ctl As IRibbonControl
    RepairSelectedCandidates ctl
    g_SuppressMessages = False
End Sub

Public Sub Test_ClearRepairMarks()
    g_SuppressMessages = True
    Dim ctl As IRibbonControl
    ClearRepairMarks ctl
    g_SuppressMessages = False
End Sub

Public Sub Test_IsExcludedOpeningVariants()
    Dim excludes(0 To 0) As ExcludeInfo
    Dim names As Variant
    Dim i As Long

    names = Array("R_open_001", "OUT_R_open_001", "X_001")
    For i = LBound(names) To UBound(names)
        excludes(0).shapeName = CStr(names(i))
        excludes(0).Left = 10
        excludes(0).Top = 10
        excludes(0).RightEdge = 20
        excludes(0).BottomEdge = 20

        If Not IsExcluded(0, 0, 15, 15, excludes, 1) Then
            Err.Raise vbObjectError + 5201, "Test_IsExcludedOpeningVariants", _
                      "Expected strict opening exclusion for " & CStr(names(i))
        End If
    Next i

    excludes(0).shapeName = "R_glass_exclude_probe"
    If IsExcluded(0, 0, 15, 15, excludes, 1) Then
        Err.Raise vbObjectError + 5202, "Test_IsExcludedOpeningVariants", _
                  "Expected ordinary excludes to keep the existing area-ratio threshold."
    End If

    If Not g_SuppressMessages Then
        MsgBox "Opening exclusion variants passed.", vbInformation, "CWT Test"
    End If
End Sub

Public Sub Test_IsExcludedOpeningVariantsSilent()
    g_SuppressMessages = True
    Test_IsExcludedOpeningVariants
    g_SuppressMessages = False
End Sub

Public Sub Test_PreviewGrid()
    DoPreviewGrid_Ribbon Nothing
End Sub

Public Sub Test_ClearPreview()
    ClearPreview Nothing
End Sub

Public Sub Test_HideSourceShapes()
    HideSourceShapes Nothing
End Sub

Public Sub Test_DeleteSourceShapes()
    DeleteSourceShapes Nothing
End Sub

Public Sub Test_ToggleSourceShapes()
    ToggleSourceShapes Nothing
End Sub


Public Sub Test_LockShapes()
    LockShapes Nothing
End Sub

Public Sub Test_UnlockShapes()
    UnlockShapes Nothing
End Sub

Public Sub Test_ShowConfig()
    ShowConfig Nothing
End Sub

Public Sub Test_MergeCells()
    MergeCells Nothing
End Sub

Public Sub Test_MergeCellsSilent()
    g_SuppressMessages = True
    MergeCells Nothing
    g_SuppressMessages = False
End Sub

Public Sub Test_DumpSelectedStyle()
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Select one shape first.", vbExclamation, "Dump Style"
        Exit Sub
    End If

    Dim shp As Shape
    Set shp = ActiveWindow.Selection.ShapeRange(1)

    On Error Resume Next
    MsgBox "Name: " & shp.name & vbCrLf & _
           "Type: " & CStr(shp.Type) & vbCrLf & _
           "LineRGB: " & CStr(shp.Line.ForeColor.RGB) & vbCrLf & _
           "LineT: " & Format$(shp.Line.Transparency, "0.000") & vbCrLf & _
           "FillRGB: " & CStr(shp.Fill.ForeColor.RGB) & vbCrLf & _
           "FillT: " & Format$(shp.Fill.Transparency, "0.000"), _
           vbInformation, "OUT Style Snapshot"
    On Error GoTo 0
End Sub

Public Sub Test_CheckAllOutStyles()
    Dim sld As Slide
    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim totalOut As Long
    Dim badCount As Long

    Set sld = ActiveWindow.View.Slide
    totalOut = 0
    badCount = 0

    For i = 1 To sld.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = sld.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo 0

        If nm Like "OUT_*" Then
            totalOut = totalOut + 1
            On Error Resume Next
            If shp.Fill.Transparency >= 0.99 Or shp.Fill.Visible <> msoTrue Or shp.Line.Visible <> msoTrue Then
                badCount = badCount + 1
            End If
            On Error GoTo 0
        End If
    Next i

    MsgBox "OUT total: " & totalOut & vbCrLf & _
           "Bad style count: " & badCount, vbInformation, "OUT Style Check"
End Sub

' --------------------------------------------------------------------------
' Test_ApplyStyle
'   Select ONE shape, run this.
'   It directly sets Fill.Solid + Transparency=1 + bright-blue border.
'   If the shape changes → ApplyTagStyle is working fine.
'   If nothing changes → the shape itself is blocking fill edits (picture / group / locked).
' --------------------------------------------------------------------------
Public Sub Test_ApplyStyle()
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Select a shape first.", vbExclamation: Exit Sub
    End If
    Dim shp As Shape
    Set shp = ActiveWindow.Selection.ShapeRange(1)

    On Error Resume Next
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Fill.Transparency = 1
    Dim fillErr As Long: fillErr = Err.Number
    On Error GoTo 0

    On Error Resume Next
    With shp.Line
        .Visible = msoTrue
        .ForeColor.RGB = RGB(0, 140, 255)
        .Weight = 0.5
        .DashStyle = msoLineSolid
    End With
    Dim lineErr As Long: lineErr = Err.Number
    On Error GoTo 0

    MsgBox "Done." & vbCrLf & _
           "Fill error: " & fillErr & vbCrLf & _
           "Line error: " & lineErr, vbInformation, "Test_ApplyStyle"
End Sub
