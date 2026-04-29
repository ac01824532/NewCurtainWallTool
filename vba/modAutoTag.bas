Attribute VB_Name = "modAutoTag"
Option Explicit

Private Const TAG_GLASS  As String = "R_glass_"
Private Const TAG_ALUM   As String = "R_alum_"
Private Const TAG_SPG    As String = "R_spg_"
Private Const TAG_OPEN   As String = "R_open_"
Private Const TAG_LOUVER As String = "R_louver_"
Private Const TAG_EXCL   As String = "X_"
Private Const DEFAULT_SOURCE_LINE_WEIGHT_PT As Single = 0.5

' ===========================================================================
' Tag functions - rename selected shapes with material prefix
' ===========================================================================

Public Sub TagAsGlass(control As IRibbonControl)
    TagSelected TAG_GLASS
End Sub

Public Sub TagAsAlum(control As IRibbonControl)
    TagSelected TAG_ALUM
End Sub

Public Sub TagAsSPG(control As IRibbonControl)
    TagSelected TAG_SPG
End Sub

Public Sub TagAsOpen(control As IRibbonControl)
    TagSelected TAG_OPEN
End Sub

Public Sub TagAsLouver(control As IRibbonControl)
    TagSelected TAG_LOUVER
End Sub

Public Sub TagAsExclude(control As IRibbonControl)
    TagSelected TAG_EXCL
End Sub

Private Sub TagSelected(ByVal prefix As String)
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Please select one or more shapes first.", vbExclamation, "Tag"
        Exit Sub
    End If
    Dim oSel As ShapeRange
    Set oSel = ActiveWindow.Selection.ShapeRange
    Dim i As Integer
    For i = 1 To oSel.count
        Dim shp As Shape
        Set shp = oSel(i)
        shp.name = prefix & StripKnownPrefix(shp.name)
        ApplyTagStyle shp, prefix
    Next i
End Sub

Private Sub ApplyTagStyle(ByVal shp As Shape, ByVal prefix As String)
    Dim borderColor As Long
    Select Case True
        Case prefix Like "R_glass_*":  borderColor = RGB(0, 140, 255)   ' bright blue
        Case prefix Like "R_alum_*":   borderColor = RGB(0, 190, 210)   ' cyan
        Case prefix Like "R_spg_*":    borderColor = RGB(0, 190, 80)    ' bright green
        Case prefix Like "R_open_*":   borderColor = RGB(230, 0, 120)   ' hot pink
        Case prefix Like "R_louver_*": borderColor = RGB(255, 140, 0)   ' bright orange
        Case prefix Like "X_*":        borderColor = RGB(220, 0, 0)     ' red
        Case Else:                     borderColor = RGB(160, 0, 220)   ' purple
    End Select

    ' Make fill fully transparent:
    '   .Solid must come first to switch to a solid fill type,
    '   THEN Transparency=1 works reliably across all shape types.
    On Error Resume Next
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Fill.Transparency = 1
    On Error GoTo 0

    ' Apply colored border. Geometry detection does not depend on this weight.
    On Error Resume Next
    With shp.Line
        .Visible = msoTrue
        .ForeColor.RGB = borderColor
        .Weight = DEFAULT_SOURCE_LINE_WEIGHT_PT
        .DashStyle = msoLineSolid
    End With
    On Error GoTo 0
End Sub

Private Function StripKnownPrefix(ByVal name As String) As String
    Dim prefixes As Variant
    prefixes = Array(TAG_GLASS, TAG_ALUM, TAG_SPG, TAG_OPEN, TAG_LOUVER, TAG_EXCL, "H_", "V_")
    Dim p As Variant
    For Each p In prefixes
        If name Like p & "*" Then
            StripKnownPrefix = Mid(name, Len(p) + 1)
            Exit Function
        End If
    Next p
    StripKnownPrefix = name
End Function

' ===========================================================================
' InsertSmartHLine - insert horizontal cut line, named H_
' ===========================================================================
Public Sub InsertSmartHLine(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide
    Dim slideW As Single: slideW = ActivePresentation.PageSetup.SlideWidth
    Dim slideH As Single: slideH = ActivePresentation.PageSetup.SlideHeight
    Dim yPos As Single: yPos = slideH / 2
    Dim oLine As Shape
    Set oLine = oSlide.Shapes.AddLine(0, yPos, slideW, yPos)
    oLine.name = "H_line_" & Format(Now, "hhmmss")
    With oLine.Line
        .ForeColor.RGB = RGB(255, 0, 0)
        .Weight = DEFAULT_SOURCE_LINE_WEIGHT_PT
        .DashStyle = msoLineDash
    End With
    oLine.Select Replace:=True
End Sub

' ===========================================================================
' InsertSmartVLine - insert vertical cut line, named V_
' ===========================================================================
Public Sub InsertSmartVLine(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide
    Dim slideW As Single: slideW = ActivePresentation.PageSetup.SlideWidth
    Dim slideH As Single: slideH = ActivePresentation.PageSetup.SlideHeight
    Dim xPos As Single: xPos = slideW / 2
    Dim oLine As Shape
    Set oLine = oSlide.Shapes.AddLine(xPos, 0, xPos, slideH)
    oLine.name = "V_line_" & Format(Now, "hhmmss")
    With oLine.Line
        .ForeColor.RGB = RGB(255, 0, 0)
        .Weight = DEFAULT_SOURCE_LINE_WEIGHT_PT
        .DashStyle = msoLineDash
    End With
    oLine.Select Replace:=True
End Sub

' ===========================================================================
' HideSourceShapes - temporarily hide all R_ H_ V_ X_ shapes
' ===========================================================================
Public Sub HideSourceShapes(control As IRibbonControl)
    SetSourceVisibility msoFalse
End Sub

' ===========================================================================
' DeleteSourceShapes - permanently delete all marker shapes on this slide
' ===========================================================================
Public Sub DeleteSourceShapes(control As IRibbonControl)
    Dim reply As VbMsgBoxResult
    reply = MsgBox("Delete ALL source shapes (R_, H_, V_, X_) on this slide?" & vbCrLf & _
                   "This cannot be undone.", vbQuestion + vbYesNo, "Delete Source Shapes")
    If reply <> vbYes Then Exit Sub

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide
    EnsureOpeningsAsCellsOnSlide oSlide

    Dim toDelete() As Shape
    ReDim toDelete(0 To 255)
    Dim cnt As Long: cnt = 0
    Dim flatShapes() As Shape
    Dim flatCount As Long
    Dim si As Long
    Dim tempShp As Shape
    Dim shpName As String

    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    For si = 0 To flatCount - 1
        Set tempShp = Nothing
        shpName = ""
        On Error Resume Next
        Set tempShp = flatShapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0
        If IsSourceShape(shpName) Then
            If cnt > UBound(toDelete) Then ReDim Preserve toDelete(0 To UBound(toDelete) + 256)
            Set toDelete(cnt) = tempShp
            cnt = cnt + 1
        End If
    Next si

    Dim i As Long
    For i = 0 To cnt - 1
        On Error Resume Next
        toDelete(i).Delete
        On Error GoTo 0
    Next i
End Sub

Private Sub SetSourceVisibility(ByVal vis As MsoTriState)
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

    For si = 0 To flatCount - 1
        Set tempShp = Nothing
        shpName = ""
        On Error Resume Next
        Set tempShp = flatShapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0
        If IsSourceShape(shpName) Then
            On Error Resume Next
            tempShp.Visible = vis
            On Error GoTo 0
        End If
    Next si
End Sub

Private Function IsSourceShape(ByVal name As String) As Boolean
    If name Like "OUT_*" Or name Like "OUT_GROUP_*" Then Exit Function
    IsSourceShape = (name Like "R_*") Or (name Like "H_*") Or _
                    (name Like "V_*") Or (name Like "X_*")
End Function
