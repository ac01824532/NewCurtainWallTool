Attribute VB_Name = "modJsonWriter"
Option Explicit

' ============================================================
'  modJsonWriter - JSON Assembly and Export (UTF-8 w/o BOM)
' ============================================================

Public Type SlideMeta
    sectionCode As String
    slideW_pt   As Double
    slideH_pt   As Double
    n_units     As Long
End Type

Public Function BuildJson(ByRef allUnits() As UnitInfo, _
                          ByVal unitCount As Long, _
                          ByRef metas() As SlideMeta, _
                          ByVal metaCount As Long) As String
    Dim i As Long
    Dim exportedAt As String
    exportedAt = NowIsoString()

    Dim cGlass As Long, cAlum As Long, cSpg As Long
    cGlass = 0: cAlum = 0: cSpg = 0
    For i = 0 To unitCount - 1
        Select Case allUnits(i).zoneType
            Case "glass": cGlass = cGlass + 1
            Case "alum":  cAlum = cAlum + 1
            Case "spg":   cSpg = cSpg + 1
        End Select
    Next i

    Dim secLines() As String
    ReDim secLines(0 To metaCount - 1)
    For i = 0 To metaCount - 1
        secLines(i) = "      " & jsonStr(metas(i).sectionCode) & ": " & CStr(metas(i).n_units)
    Next i

    Dim metaBlock As String
    metaBlock = "  ""meta"": {" & vbCrLf & _
        "    " & JsonKV_Int("total_units", unitCount) & "," & vbCrLf & _
        "    " & JsonKV_Int("glass_units", cGlass) & "," & vbCrLf & _
        "    " & JsonKV_Int("alum_units", cAlum) & "," & vbCrLf & _
        "    " & JsonKV_Int("spg_units", cSpg) & "," & vbCrLf & _
        "    " & JsonKV_Str("source", "ppt_vba_v1") & "," & vbCrLf & _
        "    " & JsonKV_Str("exported_at", exportedAt) & "," & vbCrLf & _
        "    ""sections"": {" & vbCrLf & _
        Join(secLines, "," & vbCrLf) & vbCrLf & _
        "    }" & vbCrLf & _
        "  }"

    Dim detLines() As String
    ReDim detLines(0 To metaCount - 1)
    For i = 0 To metaCount - 1
        detLines(i) = _
            "    " & jsonStr(metas(i).sectionCode) & ": {" & vbCrLf & _
            "      " & JsonKV_Str("section", metas(i).sectionCode) & "," & vbCrLf & _
            "      " & JsonKV_Num("slide_w_pt", metas(i).slideW_pt) & "," & vbCrLf & _
            "      " & JsonKV_Num("slide_h_pt", metas(i).slideH_pt) & "," & vbCrLf & _
            "      " & JsonKV_Int("n_units", metas(i).n_units) & "," & vbCrLf & _
            "      " & JsonKV_Str("source", "ppt_vba_v1") & "," & vbCrLf & _
            "      " & JsonKV_Str("imported_at", exportedAt) & vbCrLf & _
            "    }"
    Next i

    Dim detBlock As String
    detBlock = "  ""details"": {" & vbCrLf & _
               Join(detLines, "," & vbCrLf) & vbCrLf & _
               "  }"

    Dim unitsBlock As String
    If unitCount > 0 Then
        Dim unitLines() As String
        ReDim unitLines(0 To unitCount - 1)
        For i = 0 To unitCount - 1
            unitLines(i) = BuildUnitJson(allUnits(i))
        Next i
        unitsBlock = "  ""units"": [" & vbCrLf & _
                     Join(unitLines, "," & vbCrLf) & vbCrLf & _
                     "  ]"
    Else
        unitsBlock = "  ""units"": []"
    End If

    BuildJson = "{" & vbCrLf & metaBlock & "," & vbCrLf & detBlock & "," & vbCrLf & unitsBlock & vbCrLf & "}"
End Function

' 這裡已經幫你把 ByVal 改成 ByRef 了！
Private Function BuildUnitJson(ByRef u As UnitInfo) As String
    BuildUnitJson = _
        "    {" & vbCrLf & _
        "      " & JsonKV_Str("uid", u.uid) & "," & vbCrLf & _
        "      " & JsonKV_Str("section", u.sectionCode) & "," & vbCrLf & _
        "      " & JsonKV_Str("zone", u.zoneType) & "," & vbCrLf & _
        "      " & JsonKV_Str("type", u.zoneType) & "," & vbCrLf & _
        "      " & JsonKV_Int("row", u.rowIdx) & "," & vbCrLf & _
        "      " & JsonKV_Int("col", u.colIdx) & "," & vbCrLf & _
        "      " & JsonKV_Int("status", 0) & "," & vbCrLf & _
        "      " & JsonKV_Num("pt_x", u.pt_x) & "," & vbCrLf & _
        "      " & JsonKV_Num("pt_y", u.pt_y) & "," & vbCrLf & _
        "      " & JsonKV_Num("pt_w", u.pt_w) & "," & vbCrLf & _
        "      " & JsonKV_Num("pt_h", u.pt_h) & "," & vbCrLf & _
        "      " & JsonKV_Num("nx", u.nx) & "," & vbCrLf & _
        "      " & JsonKV_Num("ny", u.ny) & "," & vbCrLf & _
        "      " & JsonKV_Num("nw", u.nw) & "," & vbCrLf & _
        "      " & JsonKV_Num("nh", u.nh) & "," & vbCrLf & _
        "      " & JsonKV_Int("px_x", 0) & "," & vbCrLf & _
        "      " & JsonKV_Int("px_y", 0) & "," & vbCrLf & _
        "      " & JsonKV_Int("px_w", 0) & "," & vbCrLf & _
        "      " & JsonKV_Int("px_h", 0) & "," & vbCrLf & _
        "      " & JsonKV_Bool("exclude_area", False) & "," & vbCrLf & _
        "      " & JsonKV_Null("area_m2") & "," & vbCrLf & _
        "      " & JsonKV_Str("shape", u.shapeStr) & vbCrLf & _
        "    }"
End Function

Public Sub WriteToFile(ByVal filePath As String, ByVal jsonStr As String)
    Dim txtStream As Object, binStream As Object, outStream As Object
    Dim data As Variant
    On Error GoTo ErrHandler

    Set txtStream = CreateObject("ADODB.Stream")
    txtStream.Type = 2
    txtStream.Charset = "UTF-8"
    txtStream.Open
    txtStream.WriteText jsonStr
    txtStream.position = 0

    Set binStream = CreateObject("ADODB.Stream")
    binStream.Type = 1
    binStream.Open
    txtStream.CopyTo binStream
    binStream.position = 3
    data = binStream.Read

    Set outStream = CreateObject("ADODB.Stream")
    outStream.Type = 1
    outStream.Open
    outStream.Write data
    outStream.position = 0
    outStream.SaveToFile filePath, 2

    txtStream.Close: Set txtStream = Nothing
    binStream.Close: Set binStream = Nothing
    outStream.Close: Set outStream = Nothing
    Exit Sub

ErrHandler:
    If Not txtStream Is Nothing Then txtStream.Close
    If Not binStream Is Nothing Then binStream.Close
    If Not outStream Is Nothing Then outStream.Close
    MsgBox "Failed to write JSON file:" & vbCrLf & Err.Description, vbCritical, "Error"
End Sub

