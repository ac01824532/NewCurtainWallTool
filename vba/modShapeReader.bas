Attribute VB_Name = "modShapeReader"
Option Explicit

Private Const SOURCE_OVERLAP_TOLERANCE_PT As Double = 0.5

' ============================================================
'  modShapeReader - Shape Classification and Extraction
' ============================================================

Public Type RegionInfo
    shapeName   As String
    zoneType    As String
    zoneCode    As String
    Left        As Double
    Top         As Double
    Width       As Double
    Height      As Double
    isPolygon   As Boolean
End Type

Public Type DividerInfo
    shapeName   As String
    direction   As String
    position    As Double
    spanLeft    As Double
    spanRight   As Double
    spanTop     As Double
    spanBottom  As Double
End Type

Public Type ExcludeInfo
    shapeName   As String
    Left        As Double
    Top         As Double
    RightEdge   As Double
    BottomEdge  As Double
End Type

' New function to prevent Error 440 on locked/hidden Ribbon shapes
Private Function SafeReadShape(shp As Shape, ByRef outName As String, ByRef outVisible As Boolean) As Boolean
    On Error Resume Next
    outVisible = shp.Visible
    If Err.Number <> 0 Then
        SafeReadShape = False
        Exit Function
    End If
    outName = UCase(Trim(shp.name))
    SafeReadShape = True
    On Error GoTo 0
End Function
Public Function ClassifyShape(ByVal shp As Shape) As Integer
    Dim sName As String
    Dim lineClr As Long
    Dim isVisible As Boolean

    If Not SafeReadShape(shp, sName, isVisible) Then
        ClassifyShape = 0
        Exit Function
    End If

    If Not isVisible Then ClassifyShape = 0: Exit Function
    If Left(sName, 4) = "OUT_" Or Left(sName, 10) = "OUT_GROUP_" Then ClassifyShape = 0: Exit Function

    ' 1. Check by Name prefix (Added Open and Louver)
    If Left(sName, 7) = "R_GLASS" Then ClassifyShape = 1: Exit Function
    If Left(sName, 6) = "R_ALUM" Then ClassifyShape = 2: Exit Function
    If Left(sName, 5) = "R_SPG" Then ClassifyShape = 3: Exit Function
    If Left(sName, 2) = "H_" Then ClassifyShape = 4: Exit Function
    If Left(sName, 2) = "V_" Then ClassifyShape = 5: Exit Function
    If Left(sName, 2) = "X_" Then ClassifyShape = 6: Exit Function
    If Left(sName, 6) = "R_OPEN" Then ClassifyShape = 7: Exit Function
    If Left(sName, 8) = "R_LOUVER" Then ClassifyShape = 8: Exit Function

    ' 2. Check by Line Color (Fallback)
    lineClr = -1
    On Error Resume Next
    If shp.Line.Visible = msoTrue Then lineClr = shp.Line.ForeColor.RGB
    On Error GoTo 0

    Select Case lineClr
        Case RGB(0, 112, 192): ClassifyShape = 1: Exit Function
        Case RGB(255, 102, 0): ClassifyShape = 2: Exit Function
        Case RGB(0, 170, 68): ClassifyShape = 3: Exit Function
        Case RGB(255, 0, 0): ClassifyShape = 6: Exit Function
    End Select

    ' 3. Check by Aspect Ratio
    If shp.Width > 0 And shp.Height > 0 Then
        If shp.Width >= shp.Height * 3 Then ClassifyShape = 4: Exit Function
        If shp.Height >= shp.Width * 3 Then ClassifyShape = 5: Exit Function
    End If

    ClassifyShape = 0
End Function

Public Function GetRegions(ByVal sld As Slide, _
                            ByRef outRegions() As RegionInfo, _
                            ByRef outCount As Long) As Boolean
    Dim flatShapes() As Shape
    Dim flatCount As Long
    Dim i As Long
    Dim role As Integer
    Dim reg As RegionInfo

    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes sld.Shapes, flatShapes, flatCount
    ReDim outRegions(0 To flatCount)
    outCount = 0

    For i = 0 To flatCount - 1
        role = ClassifyShape(flatShapes(i))
        
        ' Valid regions: 1(Glass), 2(Alum), 3(SPG), 7(Open), 8(Louver)
        If (role >= 1 And role <= 3) Or role = 7 Or role = 8 Then
            reg.shapeName = flatShapes(i).name
            reg.Left = flatShapes(i).Left
            reg.Top = flatShapes(i).Top
            reg.Width = flatShapes(i).Width
            reg.Height = flatShapes(i).Height
            reg.isPolygon = (flatShapes(i).Type = msoFreeform)

            Select Case role
                Case 1: reg.zoneType = "glass": reg.zoneCode = "G"
                Case 2: reg.zoneType = "alum":  reg.zoneCode = "A"
                Case 3: reg.zoneType = "spg":   reg.zoneCode = "S"
                Case 7: reg.zoneType = "open":  reg.zoneCode = "O"
                Case 8: reg.zoneType = "louver": reg.zoneCode = "L"
            End Select

            outRegions(outCount) = reg
            outCount = outCount + 1
        End If
    Next i

    GetRegions = (outCount > 0)
End Function

Public Function GetSectionCode(ByVal sld As Slide) As String
    Dim noteText As String
    Dim firstLine As String
    Dim shp As Shape
    Dim txt As String
    Dim i As Long

    ' Method A: Notes
    noteText = ""
    On Error Resume Next
    noteText = sld.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    On Error GoTo 0

    If Len(Trim(noteText)) > 0 Then
        If InStr(noteText, vbCrLf) > 0 Then
            firstLine = Split(noteText, vbCrLf)(0)
        ElseIf InStr(noteText, vbLf) > 0 Then
            firstLine = Split(noteText, vbLf)(0)
        Else
            firstLine = noteText
        End If
        firstLine = Trim(firstLine)
        If Len(firstLine) > 0 Then GetSectionCode = firstLine: Exit Function
    End If

    ' Method B: TextBoxes (Safe Loop for Locked PDF Backgrounds)
    For i = 1 To sld.Shapes.count
        On Error Resume Next
        Set shp = sld.Shapes(i)
        
        
        If Err.Number = 0 Then
            If shp.Type <> msoGroup Then
                If shp.HasTextFrame Then
                    txt = Trim(shp.TextFrame.TextRange.Text)
                    If ContainsKnownSection(txt) Then
                        On Error GoTo 0
                        GetSectionCode = txt
                        Exit Function
                    End If
                End If
            End If
        End If
        On Error GoTo 0
    Next i

    GetSectionCode = ""
End Function

Private Function ContainsKnownSection(ByVal txt As String) As Boolean
    Dim known As Variant
    Dim s As Variant
    known = Array("YR-U", "T-P", "O-K", "J-F", "AR-E")
    For Each s In known
        If InStr(1, txt, CStr(s), vbTextCompare) > 0 Then
            ContainsKnownSection = True: Exit Function
        End If
    Next s
    ContainsKnownSection = False
End Function

Public Sub CollectAllShapes(ByVal shapesColl As Object, _
                             ByRef allShapes() As Shape, _
                             ByRef count As Long)
    Dim i As Long
    Dim shp As Shape
    Dim isGroup As Boolean
    
    ' Loop through shapes and bypass locked ones
    For i = 1 To shapesColl.count
        Set shp = Nothing
        isGroup = False
        On Error Resume Next
        Set shp = shapesColl(i)
        If Not shp Is Nothing Then isGroup = (shp.Type = msoGroup)
        
        ' Add to list only if successfully read
        If Err.Number = 0 And Not shp Is Nothing Then
            If isGroup Then
                CollectAllShapes shp.GroupItems, allShapes, count
            Else
                If count > UBound(allShapes) Then
                    ReDim Preserve allShapes(0 To UBound(allShapes) + 500)
                End If
                Set allShapes(count) = shp
                count = count + 1
            End If
        Else
            Err.Clear
        End If
        On Error GoTo 0
    Next i
End Sub


Public Function GetDividers(ByVal sld As Slide, _
                             ByRef reg As RegionInfo, _
                             ByRef outDividers() As DividerInfo, _
                             ByRef outCount As Long) As Boolean
    Dim flatShapes() As Shape
    Dim flatCount As Long
    Dim regRight As Double
    Dim regBottom As Double
    Dim i As Long
    Dim role As Integer
    Dim div As DividerInfo
    Dim pos As Double
    Dim tol As Double

    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes sld.Shapes, flatShapes, flatCount
    ReDim outDividers(0 To flatCount)
    outCount = 0
    tol = SOURCE_OVERLAP_TOLERANCE_PT

    regRight = reg.Left + reg.Width
    regBottom = reg.Top + reg.Height

    For i = 0 To flatCount - 1
        role = ClassifyShape(flatShapes(i))

        If role = 4 Then
            pos = flatShapes(i).Top + flatShapes(i).Height / 2
            If (pos >= reg.Top - tol And pos <= regBottom + tol) And _
               (flatShapes(i).Left <= regRight + tol And _
                flatShapes(i).Left + flatShapes(i).Width >= reg.Left - tol) Then

                div.shapeName = flatShapes(i).name
                div.direction = "H"
                div.position = pos
                div.spanLeft = flatShapes(i).Left
                div.spanRight = flatShapes(i).Left + flatShapes(i).Width
                div.spanTop = flatShapes(i).Top
                div.spanBottom = flatShapes(i).Top + flatShapes(i).Height
                outDividers(outCount) = div
                outCount = outCount + 1
            End If

        ElseIf role = 5 Then
            pos = flatShapes(i).Left + flatShapes(i).Width / 2
            If (pos >= reg.Left - tol And pos <= regRight + tol) And _
               (flatShapes(i).Top <= regBottom + tol And _
                flatShapes(i).Top + flatShapes(i).Height >= reg.Top - tol) Then

                div.shapeName = flatShapes(i).name
                div.direction = "V"
                div.position = pos
                div.spanLeft = flatShapes(i).Left
                div.spanRight = flatShapes(i).Left + flatShapes(i).Width
                div.spanTop = flatShapes(i).Top
                div.spanBottom = flatShapes(i).Top + flatShapes(i).Height
                outDividers(outCount) = div
                outCount = outCount + 1
            End If
        End If
    Next i

    GetDividers = (outCount > 0)
End Function

Public Function GetExcludes(ByVal sld As Slide, _
                             ByRef reg As RegionInfo, _
                             ByRef outExcludes() As ExcludeInfo, _
                             ByRef outCount As Long) As Boolean
    Dim flatShapes() As Shape
    Dim flatCount As Long
    Dim regRight As Double
    Dim regBottom As Double
    Dim i As Long
    Dim exc As ExcludeInfo
    Dim excR As Double
    Dim excB As Double

    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes sld.Shapes, flatShapes, flatCount
    ReDim outExcludes(0 To flatCount)
    outCount = 0

    regRight = reg.Left + reg.Width
    regBottom = reg.Top + reg.Height

    For i = 0 To flatCount - 1
        If ClassifyShape(flatShapes(i)) = 6 Then
            excR = flatShapes(i).Left + flatShapes(i).Width
            excB = flatShapes(i).Top + flatShapes(i).Height

            If flatShapes(i).Left < regRight And excR > reg.Left And _
               flatShapes(i).Top < regBottom And excB > reg.Top Then
                exc.shapeName = flatShapes(i).name
                exc.Left = flatShapes(i).Left
                exc.Top = flatShapes(i).Top
                exc.RightEdge = excR
                exc.BottomEdge = excB
                outExcludes(outCount) = exc
                outCount = outCount + 1
            End If
        End If
    Next i

    GetExcludes = (outCount > 0)
End Function

