Attribute VB_Name = "modDraw"
Option Explicit

Private Const POLY_POINT_PREFIX As String = "POLYPT_"
Private Const DEFAULT_DRAW_LINE_WEIGHT_PT As Single = 0.5

Public Sub InsertDrawRectangle(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim x As Single
    Dim y As Single
    DefaultInsertPoint x, y

    Dim shp As Shape
    Set shp = oSlide.Shapes.AddShape(msoShapeRectangle, x, y, 120, 72)
    shp.name = "DRAW_Rectangle_" & Format(Now, "hhmmss")
    ApplyDraftShapeStyle shp, RGB(0, 190, 210)
    shp.Select Replace:=True
End Sub

Public Sub AddPolyPoint(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim x As Single
    Dim y As Single
    DefaultInsertPoint x, y

    Dim seq As Long
    seq = NextPolyPointSequence(oSlide)

    Dim pt As Shape
    Set pt = oSlide.Shapes.AddShape(msoShapeOval, x - 6, y - 6, 12, 12)
    pt.name = POLY_POINT_PREFIX & Format(seq, "0000") & "_" & Format(Now, "hhmmss")
    pt.LockAspectRatio = msoTrue

    With pt.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = RGB(255, 255, 255)
        .Transparency = 1
    End With
    With pt.Line
        .Visible = msoTrue
        .ForeColor.RGB = RGB(255, 128, 0)
        .Weight = DEFAULT_DRAW_LINE_WEIGHT_PT
    End With
    With pt.TextFrame
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .HorizontalAnchor = msoAnchorCenter
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = CStr(seq)
        .TextRange.Font.Size = 6
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Color.RGB = RGB(255, 128, 0)
    End With

    pt.Select Replace:=True
End Sub

Public Sub BuildPolygonFromPoints(control As IRibbonControl)
    Dim pts() As Shape
    Dim ptCount As Long
    CollectSelectedPolyPoints pts, ptCount

    If ptCount < 3 Then
        MsgBox "Select at least 3 Poly Pt markers first.", vbExclamation, "Build Poly"
        Exit Sub
    End If

    NormalizePolyPointMarkers pts, ptCount
    SortPolyPointsBySmartOutline pts, ptCount

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim poly As Shape
    Set poly = BuildPolygonShape(oSlide, pts, ptCount)
    If poly Is Nothing Then
        MsgBox "Polygon build failed.", vbExclamation, "Build Poly"
        Exit Sub
    End If

    poly.name = "DRAW_Polygon_" & Format(Now, "hhmmss")
    ApplyDraftShapeStyle poly, RGB(0, 190, 80)

    DeletePolyPoints pts, ptCount
    poly.Select Replace:=True
End Sub

Public Sub ExtendSelectedPolygon(control As IRibbonControl)
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Select one polygon and one or more Poly Pt markers.", vbExclamation, "Extend Poly"
        Exit Sub
    End If

    Dim oSel As ShapeRange
    Set oSel = ActiveWindow.Selection.ShapeRange

    Dim basePoly As Shape
    Dim pts() As Shape
    Dim ptCount As Long
    ReDim pts(0 To oSel.count)

    Dim i As Long
    Dim shp As Shape
    For i = 1 To oSel.count
        Set shp = oSel(i)
        If IsPolyPoint(shp) Then
            Set pts(ptCount) = shp
            ptCount = ptCount + 1
        ElseIf basePoly Is Nothing Then
            Set basePoly = shp
        End If
    Next i

    If basePoly Is Nothing Or ptCount = 0 Then
        MsgBox "Select exactly one existing polygon plus one or more Poly Pt markers.", vbExclamation, "Extend Poly"
        Exit Sub
    End If

    NormalizePolyPointMarkers pts, ptCount
    Dim oldX() As Double
    Dim oldY() As Double
    Dim oldCount As Long
    If Not GetPolygonNodePoints(basePoly, oldX, oldY, oldCount) Then
        MsgBox "The selected base shape does not expose usable polygon nodes.", vbExclamation, "Extend Poly"
        Exit Sub
    End If

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim newPoly As Shape
    Set newPoly = BuildExtendedPolygonShape(oSlide, basePoly, oldX, oldY, oldCount, pts, ptCount)
    If newPoly Is Nothing Then
        MsgBox "Polygon extension failed.", vbExclamation, "Extend Poly"
        Exit Sub
    End If

    CopyVisibleStyle basePoly, newPoly
    newPoly.name = basePoly.name

    On Error Resume Next
    basePoly.Delete
    DeletePolyPoints pts, ptCount
    On Error GoTo 0

    newPoly.Select Replace:=True
End Sub

Public Sub ClearPolyPoints(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim i As Long
    For i = oSlide.Shapes.count To 1 Step -1
        If IsPolyPoint(oSlide.Shapes(i)) Then oSlide.Shapes(i).Delete
    Next i
End Sub

Private Sub DefaultInsertPoint(ByRef x As Single, ByRef y As Single)
    Dim slideW As Single
    Dim slideH As Single
    slideW = ActivePresentation.PageSetup.SlideWidth
    slideH = ActivePresentation.PageSetup.SlideHeight

    x = slideW / 2
    y = slideH / 2

    On Error Resume Next
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        Dim shp As Shape
        Set shp = ActiveWindow.Selection.ShapeRange(1)
        x = shp.Left + shp.Width + 18
        y = shp.Top + shp.Height / 2
    End If
    On Error GoTo 0
End Sub

Private Sub ApplyDraftShapeStyle(ByVal shp As Shape, ByVal borderColor As Long)
    On Error Resume Next
    With shp.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = RGB(255, 255, 255)
        .Transparency = 1
    End With
    With shp.Line
        .Visible = msoTrue
        .ForeColor.RGB = borderColor
        .Weight = DEFAULT_DRAW_LINE_WEIGHT_PT
        .DashStyle = msoLineSolid
    End With
    On Error GoTo 0
End Sub

Private Function IsPolyPoint(ByVal shp As Shape) As Boolean
    IsPolyPoint = (shp.name Like POLY_POINT_PREFIX & "*")
End Function

Private Sub CollectSelectedPolyPoints(ByRef pts() As Shape, ByRef ptCount As Long)
    ptCount = 0
    ReDim pts(0 To 50)

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then Exit Sub

    Dim oSel As ShapeRange
    Set oSel = ActiveWindow.Selection.ShapeRange

    Dim i As Long
    For i = 1 To oSel.count
        If IsPolyPoint(oSel(i)) Then
            If ptCount > UBound(pts) Then ReDim Preserve pts(0 To UBound(pts) + 50)
            Set pts(ptCount) = oSel(i)
            ptCount = ptCount + 1
        End If
    Next i
End Sub

Private Sub NormalizePolyPointMarkers(ByRef pts() As Shape, ByVal ptCount As Long)
    Dim i As Long
    Dim cx As Single
    Dim cy As Single

    For i = 0 To ptCount - 1
        cx = CenterX(pts(i))
        cy = CenterY(pts(i))
        On Error Resume Next
        pts(i).LockAspectRatio = msoTrue
        pts(i).Width = 12
        pts(i).Height = 12
        pts(i).Left = cx - 6
        pts(i).Top = cy - 6
        On Error GoTo 0
    Next i
End Sub

Private Sub SortPolyPointsBySequence(ByRef pts() As Shape, ByVal ptCount As Long)
    Dim i As Long
    Dim j As Long
    Dim tmp As Shape

    For i = 0 To ptCount - 2
        For j = 0 To ptCount - 2 - i
            If PolyPointSequence(pts(j)) > PolyPointSequence(pts(j + 1)) Then
                Set tmp = pts(j)
                Set pts(j) = pts(j + 1)
                Set pts(j + 1) = tmp
            End If
        Next j
    Next i
End Sub

Private Function NextPolyPointSequence(ByVal oSlide As Slide) As Long
    Dim maxSeq As Long
    Dim i As Long
    Dim shp As Shape
    Dim seq As Long

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        On Error GoTo 0
        If Not shp Is Nothing Then
            If IsPolyPoint(shp) Then
                seq = PolyPointSequence(shp)
                If seq > maxSeq And seq < 999999 Then maxSeq = seq
            End If
        End If
    Next i

    NextPolyPointSequence = maxSeq + 1
End Function

Private Function PolyPointSequence(ByVal shp As Shape) As Long
    On Error GoTo FAIL

    Dim nm As String
    Dim seqText As String
    nm = shp.name

    If Left$(nm, Len(POLY_POINT_PREFIX)) = POLY_POINT_PREFIX Then
        seqText = Mid$(nm, Len(POLY_POINT_PREFIX) + 1, 4)
        If IsNumeric(seqText) Then
            PolyPointSequence = CLng(seqText)
            Exit Function
        End If
    End If

    seqText = ""
    On Error Resume Next
    seqText = shp.TextFrame.TextRange.Text
    On Error GoTo FAIL
    If IsNumeric(seqText) Then
        PolyPointSequence = CLng(seqText)
    Else
        PolyPointSequence = 999999
    End If
    Exit Function

FAIL:
    PolyPointSequence = 999999
    Err.Clear
End Function

Private Sub SortPolyPointsBySmartOutline(ByRef pts() As Shape, ByVal ptCount As Long)
    If ptCount <= 3 Then
        SortPolyPointsBySequence pts, ptCount
        Exit Sub
    End If

    Dim roofL As Shape
    Dim roofR As Shape
    Set roofL = LeftRoofPoint(pts, ptCount)
    Set roofR = RightRoofPoint(pts, ptCount)
    If roofL Is Nothing Or roofR Is Nothing Then
        SortPolyPointsBySequence pts, ptCount
        Exit Sub
    End If

    Dim minY As Double
    Dim maxY As Double
    Dim i As Long
    minY = CenterY(pts(0))
    maxY = CenterY(pts(0))
    For i = 1 To ptCount - 1
        If CenterY(pts(i)) < minY Then minY = CenterY(pts(i))
        If CenterY(pts(i)) > maxY Then maxY = CenterY(pts(i))
    Next i

    Dim roofTol As Double
    roofTol = (maxY - minY) * 0.12
    If roofTol < 10 Then roofTol = 10
    If roofTol > 30 Then roofTol = 30

    Dim topPts() As Shape
    Dim botPts() As Shape
    Dim topCount As Long
    Dim botCount As Long
    ReDim topPts(0 To ptCount)
    ReDim botPts(0 To ptCount)

    For i = 0 To ptCount - 1
        If CenterY(pts(i)) <= RoofYAtX(CenterX(pts(i)), roofL, roofR) + roofTol Then
            Set topPts(topCount) = pts(i)
            topCount = topCount + 1
        Else
            Set botPts(botCount) = pts(i)
            botCount = botCount + 1
        End If
    Next i

    If topCount < 2 Or botCount < 1 Then
        SortPolyPointsBySequence pts, ptCount
        Exit Sub
    End If

    SortPolyPointArray topPts, topCount, True
    SortPolyPointArray botPts, botCount, False

    Dim writeIdx As Long
    For i = 0 To topCount - 1
        Set pts(writeIdx) = topPts(i)
        writeIdx = writeIdx + 1
    Next i
    For i = 0 To botCount - 1
        Set pts(writeIdx) = botPts(i)
        writeIdx = writeIdx + 1
    Next i
End Sub

Private Function LeftRoofPoint(ByRef pts() As Shape, ByVal ptCount As Long) As Shape
    Dim minX As Double
    Dim maxX As Double
    Dim band As Double
    Dim i As Long

    minX = CenterX(pts(0))
    maxX = minX
    For i = 1 To ptCount - 1
        If CenterX(pts(i)) < minX Then minX = CenterX(pts(i))
        If CenterX(pts(i)) > maxX Then maxX = CenterX(pts(i))
    Next i

    band = (maxX - minX) * 0.08
    If band < 12 Then band = 12

    For i = 0 To ptCount - 1
        If CenterX(pts(i)) <= minX + band Then
            If LeftRoofPoint Is Nothing Then
                Set LeftRoofPoint = pts(i)
            ElseIf CenterY(pts(i)) < CenterY(LeftRoofPoint) Then
                Set LeftRoofPoint = pts(i)
            End If
        End If
    Next i
End Function

Private Function RightRoofPoint(ByRef pts() As Shape, ByVal ptCount As Long) As Shape
    Dim minX As Double
    Dim maxX As Double
    Dim band As Double
    Dim i As Long

    minX = CenterX(pts(0))
    maxX = minX
    For i = 1 To ptCount - 1
        If CenterX(pts(i)) < minX Then minX = CenterX(pts(i))
        If CenterX(pts(i)) > maxX Then maxX = CenterX(pts(i))
    Next i

    band = (maxX - minX) * 0.08
    If band < 12 Then band = 12

    For i = 0 To ptCount - 1
        If CenterX(pts(i)) >= maxX - band Then
            If RightRoofPoint Is Nothing Then
                Set RightRoofPoint = pts(i)
            ElseIf CenterY(pts(i)) < CenterY(RightRoofPoint) Then
                Set RightRoofPoint = pts(i)
            End If
        End If
    Next i
End Function

Private Function RoofYAtX(ByVal x As Double, ByVal leftPt As Shape, ByVal rightPt As Shape) As Double
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

    x1 = CenterX(leftPt)
    y1 = CenterY(leftPt)
    x2 = CenterX(rightPt)
    y2 = CenterY(rightPt)

    If Abs(x2 - x1) < 0.1 Then
        RoofYAtX = y1
    Else
        RoofYAtX = y1 + (x - x1) * (y2 - y1) / (x2 - x1)
    End If
End Function

Private Sub SortPolyPointsByAngle(ByRef pts() As Shape, ByVal ptCount As Long)
    If ptCount <= 2 Then Exit Sub

    Dim cx As Double
    Dim cy As Double
    Dim i As Long
    Dim j As Long
    Dim tmp As Shape

    For i = 0 To ptCount - 1
        cx = cx + CenterX(pts(i))
        cy = cy + CenterY(pts(i))
    Next i
    cx = cx / ptCount
    cy = cy / ptCount

    For i = 0 To ptCount - 2
        For j = 0 To ptCount - 2 - i
            If PolyPointSortKey(pts(j), cx, cy) > PolyPointSortKey(pts(j + 1), cx, cy) Then
                Set tmp = pts(j)
                Set pts(j) = pts(j + 1)
                Set pts(j + 1) = tmp
            End If
        Next j
    Next i
End Sub

Private Sub SortPolyPointsByFacadeChain(ByRef pts() As Shape, ByVal ptCount As Long)
    If ptCount <= 2 Then Exit Sub

    Dim splitY As Double
    splitY = MedianPolyPointY(pts, ptCount)

    Dim topPts() As Shape
    Dim botPts() As Shape
    Dim topCount As Long
    Dim botCount As Long
    Dim i As Long
    ReDim topPts(0 To ptCount)
    ReDim botPts(0 To ptCount)

    For i = 0 To ptCount - 1
        If CenterY(pts(i)) <= splitY Then
            Set topPts(topCount) = pts(i)
            topCount = topCount + 1
        Else
            Set botPts(botCount) = pts(i)
            botCount = botCount + 1
        End If
    Next i

    If topCount < 2 Or botCount < 1 Then
        SortPolyPointsByAngle pts, ptCount
        Exit Sub
    End If

    SortPolyPointArray topPts, topCount, True
    SortPolyPointArray botPts, botCount, False

    Dim writeIdx As Long
    For i = 0 To topCount - 1
        Set pts(writeIdx) = topPts(i)
        writeIdx = writeIdx + 1
    Next i
    For i = 0 To botCount - 1
        Set pts(writeIdx) = botPts(i)
        writeIdx = writeIdx + 1
    Next i
End Sub

Private Function MedianPolyPointY(ByRef pts() As Shape, ByVal ptCount As Long) As Double
    Dim ys() As Double
    Dim i As Long
    ReDim ys(0 To ptCount - 1)

    For i = 0 To ptCount - 1
        ys(i) = CenterY(pts(i))
    Next i

    SortDoubleArrayLocal ys, ptCount
    If ptCount Mod 2 = 1 Then
        MedianPolyPointY = ys(ptCount \ 2)
    Else
        MedianPolyPointY = (ys(ptCount \ 2 - 1) + ys(ptCount \ 2)) / 2
    End If
End Function

Private Sub SortPolyPointArray(ByRef pts() As Shape, ByVal ptCount As Long, ByVal leftToRight As Boolean)
    Dim i As Long
    Dim j As Long
    Dim tmp As Shape

    For i = 0 To ptCount - 2
        For j = 0 To ptCount - 2 - i
            If PolyFacadeKey(pts(j), leftToRight) > PolyFacadeKey(pts(j + 1), leftToRight) Then
                Set tmp = pts(j)
                Set pts(j) = pts(j + 1)
                Set pts(j + 1) = tmp
            End If
        Next j
    Next i
End Sub

Private Function PolyFacadeKey(ByVal shp As Shape, ByVal leftToRight As Boolean) As Double
    If leftToRight Then
        PolyFacadeKey = CenterX(shp) * 1000000# + CenterY(shp)
    Else
        PolyFacadeKey = -CenterX(shp) * 1000000# + CenterY(shp)
    End If
End Function

Private Sub SortDoubleArrayLocal(ByRef arr() As Double, ByVal count As Long)
    Dim i As Long
    Dim j As Long
    Dim tmp As Double

    For i = 0 To count - 2
        For j = 0 To count - 2 - i
            If arr(j) > arr(j + 1) Then
                tmp = arr(j)
                arr(j) = arr(j + 1)
                arr(j + 1) = tmp
            End If
        Next j
    Next i
End Sub

Private Function PolyPointSortKey(ByVal shp As Shape, ByVal cx As Double, ByVal cy As Double) As Double
    Dim dx As Double
    Dim dy As Double
    Dim ang As Double
    Dim dist As Double

    dx = CenterX(shp) - cx
    dy = CenterY(shp) - cy
    ang = Atan2Value(dy, dx)
    If ang < 0 Then ang = ang + 6.28318530717959

    dist = Sqr(dx * dx + dy * dy)
    PolyPointSortKey = ang * 1000000# + dist
End Function

Private Function Atan2Value(ByVal y As Double, ByVal x As Double) As Double
    Const PI As Double = 3.14159265358979

    If x > 0 Then
        Atan2Value = Atn(y / x)
    ElseIf x < 0 Then
        If y >= 0 Then
            Atan2Value = Atn(y / x) + PI
        Else
            Atan2Value = Atn(y / x) - PI
        End If
    Else
        If y > 0 Then
            Atan2Value = PI / 2
        ElseIf y < 0 Then
            Atan2Value = -PI / 2
        Else
            Atan2Value = 0
        End If
    End If
End Function

Private Function BuildPolygonShape(ByVal oSlide As Slide, ByRef pts() As Shape, ByVal ptCount As Long) As Shape
    On Error GoTo FAIL

    Dim builder As FreeformBuilder
    Set builder = oSlide.Shapes.BuildFreeform(msoEditingCorner, CenterX(pts(0)), CenterY(pts(0)))

    Dim i As Long
    For i = 1 To ptCount - 1
        builder.AddNodes msoSegmentLine, msoEditingCorner, CenterX(pts(i)), CenterY(pts(i))
    Next i
    builder.AddNodes msoSegmentLine, msoEditingCorner, CenterX(pts(0)), CenterY(pts(0))

    Set BuildPolygonShape = builder.ConvertToShape
    Exit Function

FAIL:
    Set BuildPolygonShape = Nothing
    Err.Clear
End Function

Private Function BuildExtendedPolygonShape(ByVal oSlide As Slide, _
                                           ByVal basePoly As Shape, _
                                           ByRef oldX() As Double, _
                                           ByRef oldY() As Double, _
                                           ByVal oldCount As Long, _
                                           ByRef pts() As Shape, _
                                           ByVal ptCount As Long) As Shape
    On Error GoTo FAIL

    Dim allX() As Double
    Dim allY() As Double
    Dim allCount As Long
    ReDim allX(0 To oldCount + ptCount)
    ReDim allY(0 To oldCount + ptCount)

    Dim i As Long
    For i = 0 To oldCount - 1
        allX(allCount) = oldX(i)
        allY(allCount) = oldY(i)
        allCount = allCount + 1
    Next i

    For i = 0 To ptCount - 1
        allX(allCount) = CenterX(pts(i))
        allY(allCount) = CenterY(pts(i))
        allCount = allCount + 1
    Next i

    SortXYBySmartOutline allX, allY, allCount

    Dim builder As FreeformBuilder
    Set builder = oSlide.Shapes.BuildFreeform(msoEditingCorner, CSng(allX(0)), CSng(allY(0)))

    For i = 1 To allCount - 1
        builder.AddNodes msoSegmentLine, msoEditingCorner, CSng(allX(i)), CSng(allY(i))
    Next i
    builder.AddNodes msoSegmentLine, msoEditingCorner, CSng(allX(0)), CSng(allY(0))

    Set BuildExtendedPolygonShape = builder.ConvertToShape
    Exit Function

FAIL:
    Set BuildExtendedPolygonShape = Nothing
    Err.Clear
End Function

Private Sub SortXYByAngle(ByRef xs() As Double, ByRef ys() As Double, ByVal ptCount As Long)
    If ptCount <= 2 Then Exit Sub

    Dim cx As Double
    Dim cy As Double
    Dim i As Long
    Dim j As Long

    For i = 0 To ptCount - 1
        cx = cx + xs(i)
        cy = cy + ys(i)
    Next i
    cx = cx / ptCount
    cy = cy / ptCount

    For i = 0 To ptCount - 2
        For j = 0 To ptCount - 2 - i
            If XYSortKey(xs(j), ys(j), cx, cy) > XYSortKey(xs(j + 1), ys(j + 1), cx, cy) Then
                Dim tx As Double
                Dim ty As Double
                tx = xs(j)
                ty = ys(j)
                xs(j) = xs(j + 1)
                ys(j) = ys(j + 1)
                xs(j + 1) = tx
                ys(j + 1) = ty
            End If
        Next j
    Next i
End Sub

Private Sub SortXYByFacadeChain(ByRef xs() As Double, ByRef ys() As Double, ByVal ptCount As Long)
    If ptCount <= 2 Then Exit Sub

    Dim sortedY() As Double
    Dim splitY As Double
    Dim i As Long
    ReDim sortedY(0 To ptCount - 1)

    For i = 0 To ptCount - 1
        sortedY(i) = ys(i)
    Next i
    SortDoubleArrayLocal sortedY, ptCount

    If ptCount Mod 2 = 1 Then
        splitY = sortedY(ptCount \ 2)
    Else
        splitY = (sortedY(ptCount \ 2 - 1) + sortedY(ptCount \ 2)) / 2
    End If

    Dim topX() As Double
    Dim topY() As Double
    Dim botX() As Double
    Dim botY() As Double
    Dim topCount As Long
    Dim botCount As Long
    ReDim topX(0 To ptCount)
    ReDim topY(0 To ptCount)
    ReDim botX(0 To ptCount)
    ReDim botY(0 To ptCount)

    For i = 0 To ptCount - 1
        If ys(i) <= splitY Then
            topX(topCount) = xs(i)
            topY(topCount) = ys(i)
            topCount = topCount + 1
        Else
            botX(botCount) = xs(i)
            botY(botCount) = ys(i)
            botCount = botCount + 1
        End If
    Next i

    If topCount < 2 Or botCount < 1 Then
        SortXYByAngle xs, ys, ptCount
        Exit Sub
    End If

    SortXYChain topX, topY, topCount, True
    SortXYChain botX, botY, botCount, False

    Dim writeIdx As Long
    For i = 0 To topCount - 1
        xs(writeIdx) = topX(i)
        ys(writeIdx) = topY(i)
        writeIdx = writeIdx + 1
    Next i
    For i = 0 To botCount - 1
        xs(writeIdx) = botX(i)
        ys(writeIdx) = botY(i)
        writeIdx = writeIdx + 1
    Next i
End Sub

Private Sub SortXYBySmartOutline(ByRef xs() As Double, ByRef ys() As Double, ByVal ptCount As Long)
    If ptCount <= 3 Then Exit Sub

    Dim leftIdx As Long
    Dim rightIdx As Long
    Dim minX As Double
    Dim maxX As Double
    Dim band As Double
    Dim i As Long

    minX = xs(0)
    maxX = xs(0)
    For i = 1 To ptCount - 1
        If xs(i) < minX Then minX = xs(i)
        If xs(i) > maxX Then maxX = xs(i)
    Next i

    band = (maxX - minX) * 0.08
    If band < 12 Then band = 12

    leftIdx = -1
    rightIdx = -1
    For i = 0 To ptCount - 1
        If xs(i) <= minX + band Then
            If leftIdx < 0 Or ys(i) < ys(leftIdx) Then leftIdx = i
        End If
        If xs(i) >= maxX - band Then
            If rightIdx < 0 Or ys(i) < ys(rightIdx) Then rightIdx = i
        End If
    Next i

    If leftIdx < 0 Or rightIdx < 0 Or Abs(xs(rightIdx) - xs(leftIdx)) < 0.1 Then Exit Sub

    Dim minY As Double
    Dim maxY As Double
    minY = ys(0)
    maxY = ys(0)
    For i = 1 To ptCount - 1
        If ys(i) < minY Then minY = ys(i)
        If ys(i) > maxY Then maxY = ys(i)
    Next i

    Dim roofTol As Double
    roofTol = (maxY - minY) * 0.12
    If roofTol < 10 Then roofTol = 10
    If roofTol > 30 Then roofTol = 30

    Dim topX() As Double
    Dim topY() As Double
    Dim botX() As Double
    Dim botY() As Double
    Dim topCount As Long
    Dim botCount As Long
    ReDim topX(0 To ptCount)
    ReDim topY(0 To ptCount)
    ReDim botX(0 To ptCount)
    ReDim botY(0 To ptCount)

    For i = 0 To ptCount - 1
        If ys(i) <= RoofYAtRawX(xs(i), xs(leftIdx), ys(leftIdx), xs(rightIdx), ys(rightIdx)) + roofTol Then
            topX(topCount) = xs(i)
            topY(topCount) = ys(i)
            topCount = topCount + 1
        Else
            botX(botCount) = xs(i)
            botY(botCount) = ys(i)
            botCount = botCount + 1
        End If
    Next i

    If topCount < 2 Or botCount < 1 Then Exit Sub

    SortXYChain topX, topY, topCount, True
    SortXYChain botX, botY, botCount, False

    Dim writeIdx As Long
    For i = 0 To topCount - 1
        xs(writeIdx) = topX(i)
        ys(writeIdx) = topY(i)
        writeIdx = writeIdx + 1
    Next i
    For i = 0 To botCount - 1
        xs(writeIdx) = botX(i)
        ys(writeIdx) = botY(i)
        writeIdx = writeIdx + 1
    Next i
End Sub

Private Function RoofYAtRawX(ByVal x As Double, _
                             ByVal x1 As Double, _
                             ByVal y1 As Double, _
                             ByVal x2 As Double, _
                             ByVal y2 As Double) As Double
    If Abs(x2 - x1) < 0.1 Then
        RoofYAtRawX = y1
    Else
        RoofYAtRawX = y1 + (x - x1) * (y2 - y1) / (x2 - x1)
    End If
End Function

Private Sub SortXYChain(ByRef xs() As Double, ByRef ys() As Double, ByVal ptCount As Long, ByVal leftToRight As Boolean)
    Dim i As Long
    Dim j As Long

    For i = 0 To ptCount - 2
        For j = 0 To ptCount - 2 - i
            If XYFacadeKey(xs(j), ys(j), leftToRight) > XYFacadeKey(xs(j + 1), ys(j + 1), leftToRight) Then
                Dim tx As Double
                Dim ty As Double
                tx = xs(j)
                ty = ys(j)
                xs(j) = xs(j + 1)
                ys(j) = ys(j + 1)
                xs(j + 1) = tx
                ys(j + 1) = ty
            End If
        Next j
    Next i
End Sub

Private Function XYFacadeKey(ByVal x As Double, ByVal y As Double, ByVal leftToRight As Boolean) As Double
    If leftToRight Then
        XYFacadeKey = x * 1000000# + y
    Else
        XYFacadeKey = -x * 1000000# + y
    End If
End Function

Private Function XYSortKey(ByVal x As Double, ByVal y As Double, ByVal cx As Double, ByVal cy As Double) As Double
    Dim dx As Double
    Dim dy As Double
    Dim ang As Double
    Dim dist As Double

    dx = x - cx
    dy = y - cy
    ang = Atan2Value(dy, dx)
    If ang < 0 Then ang = ang + 6.28318530717959
    dist = Sqr(dx * dx + dy * dy)
    XYSortKey = ang * 1000000# + dist
End Function

Private Function GetPolygonNodePoints(ByVal shp As Shape, _
                                      ByRef xs() As Double, _
                                      ByRef ys() As Double, _
                                      ByRef ptCount As Long) As Boolean
    On Error GoTo FAIL

    Dim n As Long
    n = shp.Nodes.count
    If n < 3 Then GoTo FAIL

    ReDim xs(0 To n)
    ReDim ys(0 To n)
    ptCount = 0

    Dim i As Long
    Dim pts As Variant
    Dim ub As Long
    For i = 1 To n
        pts = shp.Nodes(i).Points
        ub = UBound(pts, 1)
        xs(ptCount) = pts(ub, 1)
        ys(ptCount) = pts(ub, 2)
        ptCount = ptCount + 1
    Next i

    If ptCount > 1 Then
        If Abs(xs(ptCount - 1) - xs(0)) < 0.1 And Abs(ys(ptCount - 1) - ys(0)) < 0.1 Then
            ptCount = ptCount - 1
        End If
    End If

    GetPolygonNodePoints = (ptCount >= 3)
    Exit Function

FAIL:
    ptCount = 0
    GetPolygonNodePoints = False
    Err.Clear
End Function

Private Sub CopyVisibleStyle(ByVal src As Shape, ByVal dst As Shape)
    On Error Resume Next
    With dst.Fill
        .Visible = src.Fill.Visible
        .Solid
        .ForeColor.RGB = src.Fill.ForeColor.RGB
        .Transparency = src.Fill.Transparency
    End With
    With dst.Line
        .Visible = src.Line.Visible
        .ForeColor.RGB = src.Line.ForeColor.RGB
        .Transparency = src.Line.Transparency
        .Weight = src.Line.Weight
        .DashStyle = src.Line.DashStyle
    End With
    On Error GoTo 0
End Sub

Private Sub DeletePolyPoints(ByRef pts() As Shape, ByVal ptCount As Long)
    Dim i As Long
    For i = 0 To ptCount - 1
        On Error Resume Next
        pts(i).Delete
        On Error GoTo 0
    Next i
End Sub

Private Function CenterX(ByVal shp As Shape) As Single
    CenterX = shp.Left + shp.Width / 2
End Function

Private Function CenterY(ByVal shp As Shape) As Single
    CenterY = shp.Top + shp.Height / 2
End Function
