Attribute VB_Name = "modUnitExport"
Option Explicit

' ============================================================
'  modUnitExport - Export/validate generated OUT_ units
' ============================================================

Private Const UNIT_SCHEMA_VERSION As String = "1.0"
Private Const MIN_VALID_UNIT_AREA As Double = 20#
Private Const OVERLAP_WARN_RATIO As Double = 0.02
Private Const MAX_OVERLAP_PAIRS_TO_CHECK As Long = 200000

Private Type ExportUnit
    uid As String
    sectionCode As String
    material As String
    shapeKind As String
    pointsJson As String
    bboxJson As String
    areaPx As Double
    slideIndex As Long
    sourceRegion As String
    shapeName As String
    groupName As String
    leftX As Double
    topY As Double
    widthPt As Double
    heightPt As Double
End Type

Public Sub ExportUnitsJson(control As IRibbonControl)
    On Error GoTo FAIL

    Dim units() As ExportUnit
    Dim unitCount As Long
    CollectGeneratedUnits units, unitCount

    If unitCount = 0 Then
        MsgBox "No generated OUT_ units found in this presentation.", vbExclamation, "Export Units JSON"
        Exit Sub
    End If

    Dim filePath As String
    filePath = PromptJsonExportPath()
    If Len(filePath) = 0 Then Exit Sub

    ExportUnitsJsonToFile filePath

    MsgBox "Exported " & unitCount & " unit(s)." & vbCrLf & filePath, vbInformation, "Export Units JSON"
    Exit Sub

FAIL:
    MsgBox "Export JSON failed:" & vbCrLf & Err.Description, vbCritical, "Export Units JSON"
    Err.Clear
End Sub

Public Sub ValidateUnits(control As IRibbonControl)
    On Error GoTo FAIL

    Dim units() As ExportUnit
    Dim unitCount As Long
    CollectGeneratedUnits units, unitCount

    Dim issues As Collection
    Set issues = New Collection

    If unitCount = 0 Then
        issues.Add "No generated OUT_ units found."
    Else
        ValidateUnitFields units, unitCount, issues
        ValidateUnitOverlap units, unitCount, issues
    End If

    Dim report As String
    report = "Units checked: " & unitCount & vbCrLf & _
             "Issues found: " & issues.count & vbCrLf & vbCrLf

    Dim i As Long
    For i = 1 To issues.count
        report = report & i & ". " & CStr(issues(i)) & vbCrLf
        If Len(report) > 3200 Then
            report = report & vbCrLf & "...more issues omitted from this message."
            Exit For
        End If
    Next i

    If issues.count = 0 Then
        MsgBox report & "Validation passed.", vbInformation, "Validate Units"
    Else
        MsgBox report, vbExclamation, "Validate Units"
    End If
    Exit Sub

FAIL:
    MsgBox "Validate Units failed:" & vbCrLf & Err.Description, vbCritical, "Validate Units"
    Err.Clear
End Sub

Public Sub ExportUnitsJsonToFile(ByVal filePath As String)
    Dim units() As ExportUnit
    Dim unitCount As Long
    CollectGeneratedUnits units, unitCount

    If unitCount = 0 Then
        Err.Raise vbObjectError + 7101, "ExportUnitsJsonToFile", "No generated OUT_ units found in this presentation."
    End If

    Dim slidesJson As String
    slidesJson = ExportSlideBackgroundImages(filePath)

    WriteToFile filePath, BuildUnitsExportJson(units, unitCount, slidesJson)
End Sub

Public Sub OpenUnitsJsonViewer(control As IRibbonControl)
    Dim viewerPath As String
    viewerPath = "C:\Users\ac018\OneDrive\Desktop\NewCurtainWallTool\output\unit_json_viewer.html"

    If Len(Dir$(viewerPath)) = 0 Then
        MsgBox "JSON viewer was not found:" & vbCrLf & viewerPath, vbExclamation, "Open Viewer"
        Exit Sub
    End If

    On Error GoTo FAIL
    CreateObject("WScript.Shell").Run """" & viewerPath & """", 1, False
    Exit Sub

FAIL:
    MsgBox "Cannot open JSON viewer:" & vbCrLf & Err.Description, vbExclamation, "Open Viewer"
    Err.Clear
End Sub

Public Function ValidateUnitsReportText() As String
    Dim units() As ExportUnit
    Dim unitCount As Long
    CollectGeneratedUnits units, unitCount

    Dim issues As Collection
    Set issues = New Collection

    If unitCount = 0 Then
        issues.Add "No generated OUT_ units found."
    Else
        ValidateUnitFields units, unitCount, issues
        ValidateUnitOverlap units, unitCount, issues
    End If

    Dim report As String
    report = "Units checked: " & unitCount & vbCrLf & _
             "Issues found: " & issues.count & vbCrLf & vbCrLf

    Dim i As Long
    For i = 1 To issues.count
        report = report & i & ". " & CStr(issues(i)) & vbCrLf
        If Len(report) > 3200 Then
            report = report & vbCrLf & "...more issues omitted from this message."
            Exit For
        End If
    Next i

    If issues.count = 0 Then report = report & "Validation passed."
    ValidateUnitsReportText = report
End Function

Private Sub CollectGeneratedUnits(ByRef units() As ExportUnit, ByRef unitCount As Long)
    Dim prs As Presentation
    Set prs = ActivePresentation

    ReDim units(0 To 100)
    unitCount = 0

    Dim sld As Slide
    On Error Resume Next
    For Each sld In prs.Slides
        CollectSlideGeneratedUnits sld, "", units, unitCount
    Next sld
    On Error GoTo 0
End Sub

Private Sub CollectSlideGeneratedUnits(ByVal sld As Slide, _
                                       ByVal parentGroupName As String, _
                                       ByRef units() As ExportUnit, _
                                       ByRef unitCount As Long)
    Dim i As Long
    Dim shp As Shape
    Dim nm As String

    On Error GoTo FAIL

    For i = 1 To sld.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = sld.Shapes(i)
        If Not shp Is Nothing Then nm = SafeShapeName(shp)
        If Err.Number <> 0 Or shp Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextShape
        End If
        On Error GoTo FAIL

        If shp.Type = msoGroup Then
            CollectGroupGeneratedUnits sld, shp, nm, units, unitCount
        ElseIf IsGeneratedUnitName(nm) Then
            AddExportUnit sld, shp, parentGroupName, units, unitCount
        End If
NextShape:
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub CollectGroupGeneratedUnits(ByVal sld As Slide, _
                                       ByVal grp As Shape, _
                                       ByVal groupName As String, _
                                       ByRef units() As ExportUnit, _
                                       ByRef unitCount As Long)
    Dim i As Long
    Dim child As Shape
    Dim nm As String

    On Error GoTo FAIL

    For i = 1 To grp.GroupItems.count
        Set child = Nothing
        nm = ""
        On Error Resume Next
        Set child = grp.GroupItems(i)
        If Not child Is Nothing Then nm = SafeShapeName(child)
        If Err.Number <> 0 Or child Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextChild
        End If
        On Error GoTo FAIL

        If child.Type = msoGroup Then
            CollectGroupGeneratedUnits sld, child, groupName, units, unitCount
        ElseIf IsGeneratedUnitName(nm) Then
            AddExportUnit sld, child, groupName, units, unitCount
        End If
NextChild:
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub AddExportUnit(ByVal sld As Slide, _
                          ByVal shp As Shape, _
                          ByVal parentGroupName As String, _
                          ByRef units() As ExportUnit, _
                          ByRef unitCount As Long)
    If unitCount > UBound(units) Then ReDim Preserve units(0 To UBound(units) + 100)

    Dim regionName As String
    regionName = SourceRegionFromOutputName(SafeShapeName(shp))

    Dim u As ExportUnit
    u.shapeName = SafeShapeName(shp)
    u.groupName = parentGroupName
    u.sourceRegion = regionName
    u.material = MaterialFromRegionName(regionName)
    u.sectionCode = SectionFromSlide(sld)
    u.slideIndex = sld.SlideIndex
    u.leftX = shp.Left
    u.topY = shp.Top
    u.widthPt = shp.Width
    u.heightPt = shp.Height
    u.bboxJson = BuildBBoxJson(u.leftX, u.topY, u.widthPt, u.heightPt)
    u.pointsJson = BuildShapePointsJson(shp, u.shapeKind, u.areaPx)
    If u.areaPx <= 0 Then u.areaPx = u.widthPt * u.heightPt
    If IsOpenUnit(u) Then u.areaPx = 0
    u.uid = BuildExportUID(u, unitCount + 1)

    units(unitCount) = u
    unitCount = unitCount + 1
End Sub

Private Function BuildUnitsExportJson(ByRef units() As ExportUnit, ByVal unitCount As Long, ByVal slidesJson As String) As String
    Dim lines() As String
    ReDim lines(0 To unitCount - 1)

    Dim i As Long
    For i = 0 To unitCount - 1
        lines(i) = BuildOneUnitJson(units(i))
    Next i

    BuildUnitsExportJson = _
        "{" & vbCrLf & _
        "  " & JsonKV_Str("schema_version", UNIT_SCHEMA_VERSION) & "," & vbCrLf & _
        "  " & JsonKV_Str("project", PresentationBaseName()) & "," & vbCrLf & _
        "  " & JsonKV_Str("elevation", "") & "," & vbCrLf & _
        "  " & JsonKV_Str("section", "") & "," & vbCrLf & _
        "  " & JsonKV_Str("exported_at", NowIsoString()) & "," & vbCrLf & _
        "  " & JsonKV_Str("coordinate_space", "powerpoint_slide_pt") & "," & vbCrLf & _
        "  " & JsonKV_Int("unit_count", unitCount) & "," & vbCrLf & _
        "  ""slides"": " & slidesJson & "," & vbCrLf & _
        "  ""units"": [" & vbCrLf & _
        Join(lines, "," & vbCrLf) & vbCrLf & _
        "  ]" & vbCrLf & _
        "}"
End Function

Private Function BuildOneUnitJson(ByRef u As ExportUnit) As String
    BuildOneUnitJson = _
        "    {" & vbCrLf & _
        "      " & JsonKV_Str("uid", u.uid) & "," & vbCrLf & _
        "      " & JsonKV_Str("section", u.sectionCode) & "," & vbCrLf & _
        "      " & JsonKV_Str("material", u.material) & "," & vbCrLf & _
        "      " & JsonKV_Str("shape", u.shapeKind) & "," & vbCrLf & _
        "      ""points"": " & u.pointsJson & "," & vbCrLf & _
        "      ""bbox"": " & u.bboxJson & "," & vbCrLf & _
        "      " & JsonKV_Num("area_px", u.areaPx) & "," & vbCrLf & _
        "      " & JsonKV_Int("slide", u.slideIndex) & "," & vbCrLf & _
        "      " & JsonKV_Str("source_region", u.sourceRegion) & "," & vbCrLf & _
        "      " & JsonKV_Str("source_shape", u.shapeName) & "," & vbCrLf & _
        "      " & JsonKV_Str("group", u.groupName) & "," & vbCrLf & _
        "      " & JsonKV_Int("status", 0) & vbCrLf & _
        "    }"
End Function

Private Sub ValidateUnitFields(ByRef units() As ExportUnit, ByVal unitCount As Long, ByVal issues As Collection)
    Dim i As Long
    For i = 0 To unitCount - 1
        If Len(units(i).shapeName) = 0 Or Not IsGeneratedUnitName(units(i).shapeName) Then
            issues.Add "Invalid generated unit name on slide " & units(i).slideIndex & ": " & units(i).shapeName
        End If
        If Len(units(i).material) = 0 Or units(i).material = "unknown" Then
            issues.Add "Unknown material: " & units(i).shapeName
        End If
        If Len(units(i).sourceRegion) = 0 Then
            issues.Add "Missing source region: " & units(i).shapeName
        End If
        If Not IsOpenUnit(units(i)) And units(i).areaPx < MIN_VALID_UNIT_AREA Then
            issues.Add "Tiny unit area (" & DblToJson(units(i).areaPx) & "): " & units(i).shapeName
        End If
        If Len(units(i).groupName) = 0 And Not IsOpenUnit(units(i)) Then
            issues.Add "Unit is not inside OUT_GROUP_: " & units(i).shapeName
        End If
    Next i
End Sub

Private Sub ValidateUnitOverlap(ByRef units() As ExportUnit, ByVal unitCount As Long, ByVal issues As Collection)
    Dim i As Long
    Dim j As Long
    Dim ratio As Double
    Dim checkedPairs As Long

    For i = 0 To unitCount - 2
        For j = i + 1 To unitCount - 1
            If units(i).slideIndex = units(j).slideIndex Then
                If IsOpenUnit(units(i)) Or IsOpenUnit(units(j)) Then GoTo NextPair
                checkedPairs = checkedPairs + 1
                If checkedPairs > MAX_OVERLAP_PAIRS_TO_CHECK Then
                    issues.Add "Overlap validation stopped after " & CStr(MAX_OVERLAP_PAIRS_TO_CHECK) & _
                               " pairs. Export still works; use slide-by-slide validation for very large models."
                    Exit Sub
                End If
                ratio = BBoxOverlapRatio(units(i), units(j))
                If ratio > OVERLAP_WARN_RATIO Then
                    issues.Add "Possible overlap " & Format(ratio, "0.0%") & ": " & _
                               units(i).shapeName & " / " & units(j).shapeName
                    If issues.count > 200 Then Exit Sub
                End If
            End If
NextPair:
        Next j
    Next i
End Sub

Private Function BuildShapePointsJson(ByVal shp As Shape, _
                                      ByRef shapeKind As String, _
                                      ByRef areaOut As Double) As String
    Dim xs() As Double
    Dim ys() As Double
    Dim ptCount As Long

    If ReadShapeNodePoints(shp, xs, ys, ptCount) Then
        shapeKind = "polygon"
        areaOut = PolygonArea(xs, ys, ptCount)
        BuildShapePointsJson = PointsJsonFromArrays(xs, ys, ptCount)
    Else
        shapeKind = "rect"
        ReDim xs(0 To 3)
        ReDim ys(0 To 3)
        xs(0) = shp.Left: ys(0) = shp.Top
        xs(1) = shp.Left + shp.Width: ys(1) = shp.Top
        xs(2) = shp.Left + shp.Width: ys(2) = shp.Top + shp.Height
        xs(3) = shp.Left: ys(3) = shp.Top + shp.Height
        areaOut = shp.Width * shp.Height
        BuildShapePointsJson = PointsJsonFromArrays(xs, ys, 4)
    End If
End Function

Private Function ReadShapeNodePoints(ByVal shp As Shape, _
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

    ReadShapeNodePoints = (ptCount >= 3)
    Exit Function

FAIL:
    ptCount = 0
    ReadShapeNodePoints = False
    Err.Clear
End Function

Private Function PointsJsonFromArrays(ByRef xs() As Double, ByRef ys() As Double, ByVal ptCount As Long) As String
    Dim items() As String
    ReDim items(0 To ptCount - 1)

    Dim i As Long
    For i = 0 To ptCount - 1
        items(i) = "[" & DblToJson(xs(i)) & "," & DblToJson(ys(i)) & "]"
    Next i

    PointsJsonFromArrays = "[" & Join(items, ",") & "]"
End Function

Private Function BuildBBoxJson(ByVal leftX As Double, ByVal topY As Double, _
                               ByVal widthPt As Double, ByVal heightPt As Double) As String
    BuildBBoxJson = "{" & _
                    JsonKV_Num("x", leftX) & "," & _
                    JsonKV_Num("y", topY) & "," & _
                    JsonKV_Num("w", widthPt) & "," & _
                    JsonKV_Num("h", heightPt) & _
                    "}"
End Function

Private Function PolygonArea(ByRef xs() As Double, ByRef ys() As Double, ByVal ptCount As Long) As Double
    Dim sum As Double
    Dim i As Long
    Dim j As Long

    For i = 0 To ptCount - 1
        j = (i + 1) Mod ptCount
        sum = sum + xs(i) * ys(j) - xs(j) * ys(i)
    Next i

    PolygonArea = Abs(sum) / 2#
End Function

Private Function BBoxOverlapRatio(ByRef a As ExportUnit, ByRef b As ExportUnit) As Double
    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim bot As Double
    Dim overlapArea As Double
    Dim smallerArea As Double

    l = MaxD(a.leftX, b.leftX)
    t = MaxD(a.topY, b.topY)
    r = MinD(a.leftX + a.widthPt, b.leftX + b.widthPt)
    bot = MinD(a.topY + a.heightPt, b.topY + b.heightPt)

    If r <= l Or bot <= t Then Exit Function

    overlapArea = (r - l) * (bot - t)
    smallerArea = MinD(a.widthPt * a.heightPt, b.widthPt * b.heightPt)
    If smallerArea <= 0 Then Exit Function

    BBoxOverlapRatio = overlapArea / smallerArea
End Function

Private Function ExportSlideBackgroundImages(ByVal jsonPath As String) As String
    On Error GoTo FAIL

    Dim prs As Presentation
    Set prs = ActivePresentation

    Dim parentFolder As String
    Dim assetFolderName As String
    Dim assetFolderPath As String
    parentFolder = ParentFolderPath(jsonPath)
    assetFolderName = CleanFileName(FileStem(jsonPath)) & "_assets"
    assetFolderPath = parentFolder & "\" & assetFolderName
    EnsureFolderExists assetFolderPath

    Dim slideW As Double
    Dim slideH As Double
    Dim imageW As Long
    Dim imageH As Long
    slideW = prs.PageSetup.SlideWidth
    slideH = prs.PageSetup.SlideHeight
    imageW = CLng(slideW * 2#)
    imageH = CLng(slideH * 2#)
    If imageW < 1 Then imageW = 1
    If imageH < 1 Then imageH = 1

    Dim lines() As String
    ReDim lines(0 To prs.Slides.count - 1)

    Dim sld As Slide
    Dim idx As Long
    Dim imageName As String
    Dim imagePath As String
    Dim relPath As String
    Dim hiddenShapes() As Shape
    Dim hiddenVisible() As Long
    Dim hiddenCount As Long

    idx = 0
    For Each sld In prs.Slides
        hiddenCount = 0
        HideCwtOverlayShapesForBackground sld, hiddenShapes, hiddenVisible, hiddenCount

        imageName = "slide_" & Format$(sld.SlideIndex, "000") & ".png"
        imagePath = assetFolderPath & "\" & imageName
        relPath = Replace(assetFolderName & "\" & imageName, "\", "/")

        On Error Resume Next
        sld.Export imagePath, "PNG", imageW, imageH
        If Err.Number <> 0 Then
            Err.Clear
            lines(idx) = BuildSlideBackgroundJson(sld, "", "", slideW, slideH, imageW, imageH)
        Else
            lines(idx) = BuildSlideBackgroundJson(sld, FileUrlFromPath(imagePath), relPath, slideW, slideH, imageW, imageH)
        End If
        On Error GoTo FAIL

        RestoreBackgroundHiddenShapes hiddenShapes, hiddenVisible, hiddenCount
        idx = idx + 1
    Next sld

    ExportSlideBackgroundImages = "[" & vbCrLf & Join(lines, "," & vbCrLf) & vbCrLf & "  ]"
    Exit Function

FAIL:
    Err.Clear
    ExportSlideBackgroundImages = "[]"
End Function

Private Function BuildSlideBackgroundJson(ByVal sld As Slide, _
                                          ByVal imageUrl As String, _
                                          ByVal relPath As String, _
                                          ByVal slideW As Double, _
                                          ByVal slideH As Double, _
                                          ByVal imageW As Long, _
                                          ByVal imageH As Long) As String
    BuildSlideBackgroundJson = _
        "    {" & vbCrLf & _
        "      " & JsonKV_Int("slide", sld.SlideIndex) & "," & vbCrLf & _
        "      " & JsonKV_Str("section", SectionFromSlide(sld)) & "," & vbCrLf & _
        "      " & JsonKV_Str("background_image", imageUrl) & "," & vbCrLf & _
        "      " & JsonKV_Str("background_image_relative", relPath) & "," & vbCrLf & _
        "      " & JsonKV_Num("width", slideW) & "," & vbCrLf & _
        "      " & JsonKV_Num("height", slideH) & "," & vbCrLf & _
        "      " & JsonKV_Int("image_width_px", imageW) & "," & vbCrLf & _
        "      " & JsonKV_Int("image_height_px", imageH) & vbCrLf & _
        "    }"
End Function

Private Sub HideCwtOverlayShapesForBackground(ByVal sld As Slide, _
                                              ByRef hiddenShapes() As Shape, _
                                              ByRef hiddenVisible() As Long, _
                                              ByRef hiddenCount As Long)
    On Error GoTo FAIL

    ReDim hiddenShapes(0 To sld.Shapes.count)
    ReDim hiddenVisible(0 To sld.Shapes.count)
    hiddenCount = 0

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    For i = 1 To sld.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = sld.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo FAIL

        If ShouldHideFromBackground(nm) Then
            Set hiddenShapes(hiddenCount) = shp
            hiddenVisible(hiddenCount) = CLng(shp.Visible)
            shp.Visible = msoFalse
            hiddenCount = hiddenCount + 1
        End If
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub RestoreBackgroundHiddenShapes(ByRef hiddenShapes() As Shape, _
                                          ByRef hiddenVisible() As Long, _
                                          ByVal hiddenCount As Long)
    On Error Resume Next

    Dim i As Long
    For i = 0 To hiddenCount - 1
        If Not (hiddenShapes(i) Is Nothing) Then hiddenShapes(i).Visible = hiddenVisible(i)
    Next i

    On Error GoTo 0
End Sub

Private Function ShouldHideFromBackground(ByVal shapeName As String) As Boolean
    Dim nm As String
    nm = UCase$(shapeName)

    ShouldHideFromBackground = (nm Like "OUT_*" Or _
                                nm Like "OUT_GROUP_*" Or _
                                nm Like "R_*" Or _
                                nm Like "H_*" Or _
                                nm Like "V_*" Or _
                                nm Like "X_*" Or _
                                nm Like "PT_*" Or _
                                nm Like "MASK_*")
End Function

Private Function PromptJsonExportPath() As String
    On Error GoTo FALLBACK

    Dim fd As Object
    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.InitialFileName = DefaultExportFolder()
    fd.Title = "Choose folder for Curtain Wall Units JSON"
    If fd.Show <> -1 Then Exit Function

    PromptJsonExportPath = CStr(fd.SelectedItems(1)) & "\" & DefaultExportFileName()
    Exit Function

FALLBACK:
    Err.Clear
    PromptJsonExportPath = InputBox("JSON output path:", "Export Units JSON", DefaultExportPath())
End Function

Private Function DefaultExportPath() As String
    DefaultExportPath = DefaultExportFolder() & "\" & DefaultExportFileName()
End Function

Private Function DefaultExportFolder() As String
    Dim basePath As String
    On Error Resume Next
    basePath = ActivePresentation.Path
    On Error GoTo 0

    If Len(basePath) = 0 Or InStr(1, basePath, "://", vbTextCompare) > 0 Or Left$(basePath, 2) = "\\" Then
        basePath = Environ$("USERPROFILE") & "\Documents\CurtainWallToolExports"
    End If

    EnsureFolderExists basePath
    DefaultExportFolder = basePath
End Function

Private Function DefaultExportFileName() As String
    DefaultExportFileName = CleanFileName(PresentationBaseName()) & "_units.json"
End Function

Private Sub EnsureFolderExists(ByVal folderPath As String)
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then fso.CreateFolder folderPath
    On Error GoTo 0
End Sub

Private Function ParentFolderPath(ByVal filePath As String) As String
    On Error GoTo FALLBACK
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    ParentFolderPath = fso.GetParentFolderName(filePath)
    If Len(ParentFolderPath) > 0 Then Exit Function

FALLBACK:
    Err.Clear
    ParentFolderPath = DefaultExportFolder()
End Function

Private Function FileStem(ByVal filePath As String) As String
    On Error GoTo FALLBACK
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FileStem = fso.GetBaseName(filePath)
    If Len(FileStem) > 0 Then Exit Function

FALLBACK:
    Err.Clear
    FileStem = CleanFileName(PresentationBaseName())
End Function

Private Function FileUrlFromPath(ByVal filePath As String) As String
    Dim s As String
    s = Replace(filePath, "\", "/")
    s = Replace(s, "%", "%25")
    s = Replace(s, " ", "%20")
    s = Replace(s, "#", "%23")
    FileUrlFromPath = "file:///" & s
End Function

Private Function CleanFileName(ByVal value As String) As String
    Dim i As Long
    Dim ch As String
    Dim bad As String
    bad = "\/:*?""<>|"

    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If InStr(1, bad, ch, vbBinaryCompare) > 0 Or AscW(ch) < 32 Then
            CleanFileName = CleanFileName & "_"
        Else
            CleanFileName = CleanFileName & ch
        End If
    Next i

    If Len(CleanFileName) = 0 Then CleanFileName = "curtainwall"
End Function

Private Function PresentationBaseName() As String
    Dim nm As String
    nm = ActivePresentation.name
    If InStrRev(nm, ".") > 0 Then nm = Left$(nm, InStrRev(nm, ".") - 1)
    PresentationBaseName = nm
End Function

Private Function SectionFromSlide(ByVal sld As Slide) As String
    On Error GoTo FALLBACK
    SectionFromSlide = ActivePresentation.SectionProperties.name(sld.sectionIndex)
    If Len(SectionFromSlide) > 0 Then Exit Function

FALLBACK:
    Err.Clear
    SectionFromSlide = "Slide-" & Format(sld.SlideIndex, "00")
End Function

Private Function BuildExportUID(ByRef u As ExportUnit, ByVal seq As Long) As String
    Dim mat As String
    mat = UCase$(u.material)
    If Len(mat) = 0 Or mat = "UNKNOWN" Then mat = "UNIT"
    BuildExportUID = CleanUidToken(u.sectionCode) & "-" & mat & "-" & Format(seq, "0000")
End Function

Private Function CleanUidToken(ByVal value As String) As String
    Dim s As String
    Dim i As Long
    Dim ch As String

    s = UCase$(value)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Then
            CleanUidToken = CleanUidToken & ch
        ElseIf ch = "-" Or ch = "_" Then
            CleanUidToken = CleanUidToken & "-"
        End If
    Next i
    If Len(CleanUidToken) = 0 Then CleanUidToken = "SEC"
End Function

Private Function SourceRegionFromOutputName(ByVal nm As String) As String
    If Left$(nm, 4) <> "OUT_" Then Exit Function

    Dim body As String
    body = Mid$(nm, 5)

    Dim mergePos As Long
    mergePos = InStr(1, body, "_merged_", vbTextCompare)
    If mergePos > 0 Then
        SourceRegionFromOutputName = Left$(body, mergePos - 1)
        Exit Function
    End If

    Dim lastUnderscore As Long
    lastUnderscore = InStrRev(body, "_")
    If lastUnderscore > 0 Then
        SourceRegionFromOutputName = Left$(body, lastUnderscore - 1)
    End If
End Function

Private Function MaterialFromRegionName(ByVal regionName As String) As String
    Dim s As String
    s = LCase$(regionName)

    If Left$(s, 8) = "r_glass_" Then
        MaterialFromRegionName = "glass"
    ElseIf Left$(s, 7) = "r_alum_" Then
        MaterialFromRegionName = "alum"
    ElseIf Left$(s, 6) = "r_spg_" Then
        MaterialFromRegionName = "spg"
    ElseIf Left$(s, 7) = "r_open_" Then
        MaterialFromRegionName = "open"
    ElseIf Left$(s, 9) = "r_louver_" Then
        MaterialFromRegionName = "louver"
    Else
        MaterialFromRegionName = "unknown"
    End If
End Function

Private Function IsGeneratedUnitName(ByVal nm As String) As Boolean
    IsGeneratedUnitName = (nm Like "OUT_R_*_*")
End Function

Private Function IsOpenUnit(ByRef u As ExportUnit) As Boolean
    IsOpenUnit = (LCase$(u.material) = "open" Or LCase$(Left$(u.sourceRegion, 7)) = "r_open")
End Function

Private Function SafeShapeName(ByVal shp As Shape) As String
    On Error GoTo FAIL
    SafeShapeName = shp.name
    Exit Function

FAIL:
    SafeShapeName = ""
    Err.Clear
End Function

Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

