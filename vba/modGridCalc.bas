Attribute VB_Name = "modGridCalc"
Option Explicit

' ============================================================
'  modGridCalc - Core Grid Calculation
' ============================================================

Public Type UnitInfo
    uid         As String
    sectionCode As String
    zoneType    As String
    zoneCode    As String
    rowIdx      As Integer
    colIdx      As Integer
    pt_x        As Double
    pt_y        As Double
    pt_w        As Double
    pt_h        As Double
    nx          As Double
    ny          As Double
    nw          As Double
    nh          As Double
    shapeStr    As String
End Type

Public Sub ComputeGrid(ByVal sectionCode As String, _
                       ByRef reg As RegionInfo, _
                       ByVal regIdx As Integer, _
                       ByRef dividers() As DividerInfo, _
                       ByVal divCount As Long, _
                       ByRef excludes() As ExcludeInfo, _
                       ByVal excCount As Long, _
                       ByVal slideW As Double, _
                       ByVal slideH As Double, _
                       ByVal minSizePt As Double, _
                       ByVal tolerance As Double, _
                       ByRef outUnits() As UnitInfo, _
                       ByRef outCount As Long)

    Dim hInner() As Double, vInner() As Double
    Dim hInnerCnt As Long, vInnerCnt As Long
    Dim i As Long

    ReDim hInner(0 To divCount)
    ReDim vInner(0 To divCount)
    hInnerCnt = 0: vInnerCnt = 0

    For i = 0 To divCount - 1
        If dividers(i).direction = "H" Then
            hInner(hInnerCnt) = dividers(i).position: hInnerCnt = hInnerCnt + 1
        ElseIf dividers(i).direction = "V" Then
            vInner(vInnerCnt) = dividers(i).position: vInnerCnt = vInnerCnt + 1
        End If
    Next i

    If hInnerCnt > 0 Then
        SortDoubleArray hInner, hInnerCnt
        MergeNearby hInner, hInnerCnt, tolerance
    End If
    If vInnerCnt > 0 Then
        SortDoubleArray vInner, vInnerCnt
        MergeNearby vInner, vInnerCnt, tolerance
    End If

    Dim hBounds() As Double, vBounds() As Double
    Dim hBndCnt As Long, vBndCnt As Long

    ReDim hBounds(0 To hInnerCnt + 1)
    hBounds(0) = reg.Top
    For i = 0 To hInnerCnt - 1: hBounds(i + 1) = hInner(i): Next i
    hBounds(hInnerCnt + 1) = reg.Top + reg.Height
    hBndCnt = hInnerCnt + 2

    ReDim vBounds(0 To vInnerCnt + 1)
    vBounds(0) = reg.Left
    For i = 0 To vInnerCnt - 1: vBounds(i + 1) = vInner(i): Next i
    vBounds(vInnerCnt + 1) = reg.Left + reg.Width
    vBndCnt = vInnerCnt + 2

    Dim rowCount As Integer, colCount As Integer
    rowCount = hBndCnt - 1
    colCount = vBndCnt - 1

    ReDim outUnits(0 To rowCount * colCount)
    outCount = 0

    Dim r As Integer, c As Integer
    Dim cellL As Double, cellT As Double, cellW As Double, cellH As Double
    Dim unit As UnitInfo

    For r = 0 To rowCount - 1
        For c = 0 To colCount - 1
            cellL = vBounds(c)
            cellT = hBounds(r)
            cellW = vBounds(c + 1) - vBounds(c)
            cellH = hBounds(r + 1) - hBounds(r)

            If cellW < minSizePt Or cellH < minSizePt Then GoTo NextCell
            If IsExcluded(cellL, cellT, cellW, cellH, excludes, excCount) Then GoTo NextCell

            unit.nx = Round(cellL / slideW, 5)
            unit.ny = Round(cellT / slideH, 5)
            unit.nw = Round(cellW / slideW, 5)
            unit.nh = Round(cellH / slideH, 5)

            unit.sectionCode = sectionCode
            unit.zoneType = reg.zoneType
            unit.zoneCode = reg.zoneCode
            unit.rowIdx = r + 1
            unit.colIdx = c + 1
            unit.pt_x = cellL
            unit.pt_y = cellT
            unit.pt_w = cellW
            unit.pt_h = cellH
            unit.shapeStr = IIf(reg.isPolygon, "polygon", "rect")
            
            ' Updated MakeUID call
            unit.uid = MakeUID(sectionCode, reg.zoneCode, regIdx, r + 1, c + 1)

            outUnits(outCount) = unit
            outCount = outCount + 1

NextCell:
        Next c
    Next r
End Sub

Public Sub MergeNearby(ByRef arr() As Double, ByRef count As Long, _
                       ByVal tolerance As Double)
    If count <= 1 Then Exit Sub
    Dim i As Long, writeIdx As Long
    writeIdx = 0
    For i = 1 To count - 1
        If arr(i) - arr(writeIdx) >= tolerance Then
            writeIdx = writeIdx + 1
            arr(writeIdx) = arr(i)
        End If
    Next i
    count = writeIdx + 1
End Sub

Public Sub SortDoubleArray(ByRef arr() As Double, ByVal count As Long)
    Dim i As Long, j As Long, tmp As Double
    For i = 0 To count - 2
        For j = 0 To count - 2 - i
            If arr(j) > arr(j + 1) Then
                tmp = arr(j): arr(j) = arr(j + 1): arr(j + 1) = tmp
            End If
        Next j
    Next i
End Sub

Public Function IsExcluded(ByVal cellL As Double, ByVal cellT As Double, _
                            ByVal cellW As Double, ByVal cellH As Double, _
                            ByRef excludes() As ExcludeInfo, _
                            ByVal excCount As Long) As Boolean
    Dim i As Long
    Dim iL As Double, iT As Double, iR As Double, iB As Double
    Dim cellArea As Double

    cellArea = cellW * cellH
    If cellArea <= 0 Then IsExcluded = True: Exit Function

    For i = 0 To excCount - 1
        iL = IIf(cellL > excludes(i).Left, cellL, excludes(i).Left)
        iT = IIf(cellT > excludes(i).Top, cellT, excludes(i).Top)
        iR = IIf(cellL + cellW < excludes(i).RightEdge, cellL + cellW, excludes(i).RightEdge)
        iB = IIf(cellT + cellH < excludes(i).BottomEdge, cellT + cellH, excludes(i).BottomEdge)

        If iR > iL And iB > iT Then
            If IsOpeningExclude(excludes(i)) Then
                IsExcluded = True: Exit Function
            End If
            If ((iR - iL) * (iB - iT)) / cellArea > 0.5 Then
                IsExcluded = True: Exit Function
            End If
        End If
    Next i
    IsExcluded = False
End Function

Private Function IsOpeningExclude(ByRef exc As ExcludeInfo) As Boolean
    Dim nm As String
    nm = UCase$(Trim$(exc.shapeName))

    IsOpeningExclude = (nm Like "R_OPEN_*" Or _
                        nm Like "OUT_R_OPEN_*" Or _
                        nm Like "X_*")
End Function
