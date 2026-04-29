Attribute VB_Name = "modMain"
Option Explicit

Public g_Tolerance       As Single
Public g_MinSizePt       As Single
Public g_FillTransparency As Single
Public g_ManualSection   As String
Public g_OutputPath      As String
Public g_SuppressMessages As Boolean
Private g_HybridUsedCellFallback As Boolean

Private Const TAG_GLASS  As String = "R_glass_"
Private Const TAG_ALUM   As String = "R_alum_"
Private Const TAG_SPG    As String = "R_spg_"
Private Const TAG_OPEN   As String = "R_open_"
Private Const TAG_LOUVER As String = "R_louver_"
Private Const DEFAULT_OUTPUT_TRANSPARENCY As Single = 0.85
Private Const MAX_OUTPUT_TRANSPARENCY As Single = 0.9
Private Const DEFAULT_GEOMETRY_TOLERANCE_PT As Single = 0.5
Private Const DEFAULT_OUTPUT_LINE_WEIGHT_PT As Single = 0.5
Private Const HYBRID_MAX_ATOMS As Long = 2500
Private Const HYBRID_MAX_PRUNED_ATOMS As Long = 12000
Private Const HYBRID_MIN_ATOM_PT As Single = 0.5
Private Const HYBRID_ROOF_SAMPLE_PT As Single = 18
Private Const HYBRID_MIN_CLIPPED_AREA As Double = 1#
Private Const GENERATE_TOPOLOGY_FIRST As Boolean = True
Private Const CWT_RUNTIME_VERSION As String = "V8_73"
Private Const CWT_DEBUG_TARGET_REGION As String = "R_alum_Freeform 52"
Private Const CWT_DEBUG_TARGET_LOG_FILE As String = "debug_R_alum_Freeform_52.txt"

Private Type HybridComponent
    minRow As Long
    maxRow As Long
    minCol As Long
    maxCol As Long
    atomCount As Long
End Type

Private Type RepairBBox
    Left As Double
    Top As Double
    RightEdge As Double
    BottomEdge As Double
End Type

Private Const REPAIR_MARK_PREFIX As String = "MARK_REPAIR_"
Private Const REPAIR_MARK_TARGET_TAG As String = "CWT_REPAIR_TARGET"
Private Const REPAIR_MARK_BLEED_PT As Double = 2#
Private Const REPAIR_OPENING_NEAR_PT As Double = 6#
Private Const REPAIR_SNAP_TOLERANCE_PT As Double = 4#
Private Const REPAIR_SHORT_EDGE_PT As Double = 2#
Private Const REPAIR_DIAGONAL_TOLERANCE_PT As Double = 0.75

Public Sub InitGlobals()
    If g_Tolerance = 0 Then g_Tolerance = DEFAULT_GEOMETRY_TOLERANCE_PT
    If g_MinSizePt = 0 Then g_MinSizePt = 10
    If g_FillTransparency = 0 Then g_FillTransparency = DEFAULT_OUTPUT_TRANSPARENCY
End Sub

Private Sub TraceRuntimeIdentity(ByVal entryPoint As String)
    Dim msg As String

    msg = "CurtainWallTool Runtime Version = " & CWT_RUNTIME_VERSION & vbCrLf & _
          "Entry Point = " & entryPoint & vbCrLf & _
          "Add-in Path = " & RuntimeAddInPath()

    Debug.Print Replace(msg, vbCrLf, " | ")
    If Not g_SuppressMessages Then MsgBox msg, vbInformation, "CurtainWallTool Runtime"
End Sub

Private Function RuntimeAddInPath() As String
    On Error Resume Next
    RuntimeAddInPath = ThisPresentation.FullName
    If Err.Number <> 0 Or Len(RuntimeAddInPath) = 0 Then
        Err.Clear
        RuntimeAddInPath = FindRuntimeAddInPath()
    End If
    On Error GoTo 0
End Function

Private Function FindRuntimeAddInPath() As String
    On Error GoTo FAIL

    Dim ai As Object
    Dim aiPath As String
    Dim firstCwtPath As String

    For Each ai In Application.AddIns
        aiPath = ""
        On Error Resume Next
        aiPath = ai.FullName
        If Err.Number <> 0 Then
            Err.Clear
            aiPath = ""
        End If
        On Error GoTo FAIL

        If InStr(1, aiPath, "CurtainWallTool", vbTextCompare) > 0 Then
            If Len(firstCwtPath) = 0 Then firstCwtPath = aiPath
            If InStr(1, aiPath, CWT_RUNTIME_VERSION, vbTextCompare) > 0 Then
                FindRuntimeAddInPath = aiPath
                Exit Function
            End If
        End If
    Next ai

    If Len(firstCwtPath) > 0 Then
        FindRuntimeAddInPath = firstCwtPath
    Else
        FindRuntimeAddInPath = "(not found in Application.AddIns)"
    End If
    Exit Function

FAIL:
    FindRuntimeAddInPath = "(unable to read Application.AddIns: " & Err.Description & ")"
    Err.Clear
End Function

Private Function IsDebugTargetRegion(ByVal shapeName As String) As Boolean
    IsDebugTargetRegion = (StrComp(Trim$(shapeName), CWT_DEBUG_TARGET_REGION, vbTextCompare) = 0)
End Function

Private Function DebugTargetLogPath() As String
    DebugTargetLogPath = "C:\Users\ac018\OneDrive\Desktop\NewCurtainWallTool\output\" & CWT_DEBUG_TARGET_LOG_FILE
End Function

Private Sub ResetDebugTargetLog(ByVal entryPoint As String)
    On Error Resume Next

    Dim fso As Object
    Dim ts As Object
    Dim outDir As String
    outDir = "C:\Users\ac018\OneDrive\Desktop\NewCurtainWallTool\output"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(outDir) Then fso.CreateFolder outDir

    Set ts = fso.OpenTextFile(DebugTargetLogPath(), 2, True)
    ts.WriteLine "CurtainWallTool target debug"
    ts.WriteLine "Runtime Version = " & CWT_RUNTIME_VERSION
    ts.WriteLine "Entry Point = " & entryPoint
    ts.WriteLine "Add-in Path = " & RuntimeAddInPath()
    ts.WriteLine "Target Region = " & CWT_DEBUG_TARGET_REGION
    ts.WriteLine "Started At = " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ts.WriteLine String$(72, "-")
    ts.Close

    Debug.Print "CWT target debug log reset: " & DebugTargetLogPath()
End Sub

Private Sub DebugTargetLog(ByVal message As String)
    On Error Resume Next

    Dim line As String
    line = Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & message
    Debug.Print line

    Dim fso As Object
    Dim ts As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(DebugTargetLogPath(), 8, True)
    ts.WriteLine line
    ts.Close
End Sub

Private Function DebugDoubleArray(ByRef arr() As Double, ByVal count As Long) As String
    Dim i As Long
    Dim txt As String

    txt = "["
    For i = 0 To count - 1
        If i > 0 Then txt = txt & ", "
        txt = txt & Format$(arr(i), "0.###")
    Next i
    txt = txt & "]"

    DebugDoubleArray = txt
End Function

Private Function DebugActiveCellCount(ByRef active() As Boolean, ByVal rowCount As Long, ByVal colCount As Long) As Long
    Dim r As Long
    Dim c As Long
    Dim total As Long

    For r = 0 To rowCount - 1
        For c = 0 To colCount - 1
            If active(r, c) Then total = total + 1
        Next c
    Next r

    DebugActiveCellCount = total
End Function

Private Function DebugPolygonOrientation(ByRef xs() As Double, ByRef ys() As Double, ByVal count As Long) As String
    Dim area As Double
    area = PolygonSignedArea(xs, ys, count)

    If area > 0 Then
        DebugPolygonOrientation = "CCW"
    ElseIf area < 0 Then
        DebugPolygonOrientation = "CW"
    Else
        DebugPolygonOrientation = "flat"
    End If

    If PolygonIsConvex(xs, ys, count) Then
        DebugPolygonOrientation = DebugPolygonOrientation & ", convex"
    Else
        DebugPolygonOrientation = DebugPolygonOrientation & ", concave/nonconvex"
    End If
    DebugPolygonOrientation = DebugPolygonOrientation & ", area=" & Format$(area, "0.###")
End Function

Private Function CountMaterialOutputsForRegion(ByVal shapesColl As Object, ByVal regionName As String) As Long
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim shpName As String
    Dim pattern As String
    pattern = "OUT_" & regionName & "_*"

    For i = 1 To shapesColl.count
        Set shp = Nothing
        shpName = ""
        On Error Resume Next
        Set shp = shapesColl(i)
        If Not shp Is Nothing Then shpName = shp.name
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextShape
        End If
        On Error GoTo FAIL

        If shpName Like pattern Then CountMaterialOutputsForRegion = CountMaterialOutputsForRegion + 1
        If shp.Type = msoGroup Then
            Dim childCount As Long
            childCount = CountMaterialOutputsForRegion(shp.GroupItems, regionName)
            CountMaterialOutputsForRegion = CountMaterialOutputsForRegion + childCount
        End If
NextShape:
    Next i
    Exit Function

FAIL:
    Err.Clear
End Function

Private Function MaterialColor(ByVal shapeName As String) As Long
    Dim sName As String
    sName = UCase$(shapeName)

    Select Case True
        Case sName Like UCase$(TAG_GLASS) & "*": MaterialColor = RGB(135, 206, 235)
        Case sName Like UCase$(TAG_ALUM) & "*": MaterialColor = RGB(160, 160, 160)
        Case sName Like UCase$(TAG_SPG) & "*": MaterialColor = RGB(144, 238, 144)
        Case sName Like UCase$(TAG_OPEN) & "*": MaterialColor = RGB(255, 182, 193)
        Case sName Like UCase$(TAG_LOUVER) & "*": MaterialColor = RGB(222, 184, 135)
        Case Else:                                 MaterialColor = RGB(200, 200, 200)
    End Select
End Function

Public Sub ShowConfig(control As IRibbonControl)
    InitGlobals
    frmConfig.Show
End Sub
' ===========================================================================
' GenerateColoredGroups (Enterprise Edition)
' ===========================================================================
Public Sub GenerateColoredGroups(control As IRibbonControl)
    InitGlobals
    TraceRuntimeIdentity "GenerateColoredGroups"

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim scanLogPath As String
    Dim scanLogDir As String
    Dim scanIdx As Long
    Dim scanShp As Shape
    Dim scanFso As Object
    Dim scanTs As Object

    scanLogDir = "C:\Users\ac018\OneDrive\Desktop\NewCurtainWallTool\output"
    scanLogPath = scanLogDir & "\debug_region_scan.txt"

    On Error Resume Next
    Set scanFso = CreateObject("Scripting.FileSystemObject")
    If Not scanFso Is Nothing And Not scanFso.FolderExists(scanLogDir) Then
        scanFso.CreateFolder scanLogDir
    End If
    Set scanTs = scanFso.OpenTextFile(scanLogPath, 2, True)
    If Not scanTs Is Nothing Then
        scanTs.WriteLine "timestamp=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | slide=" & oSlide.SlideIndex
        scanTs.WriteLine "scan_shapes_start"
        For scanIdx = 1 To oSlide.Shapes.count
            Set scanShp = Nothing
            On Error Resume Next
            Set scanShp = oSlide.Shapes(scanIdx)
            On Error GoTo 0
            If Not scanShp Is Nothing Then
                If scanShp.Name Like "R_*" Then
                    scanTs.WriteLine "name=" & scanShp.Name & " | type=" & CLng(scanShp.Type) & _
                                    " | left=" & Format$(scanShp.Left, "0.###") & _
                                    " | top=" & Format$(scanShp.Top, "0.###") & _
                                    " | width=" & Format$(scanShp.Width, "0.###") & _
                                    " | height=" & Format$(scanShp.Height, "0.###")
                End If
            End If
        Next scanIdx
        scanTs.WriteLine "scan_shapes_end"
        scanTs.WriteLine String$(80, "-")
        scanTs.Close
    End If
    On Error GoTo 0

    ' Make X_/R_open_ openings real generated cells before material regions are cut.
    EnsureOpeningsAsCellsOnSlide oSlide

    ' Fix: Dynamic array to prevent 255 overflow
    Dim regionShapes() As Shape
    ReDim regionShapes(0 To 100)
    Dim rCount As Long: rCount = 0

    Dim flatShapes() As Shape
    Dim flatCount As Long
    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    Dim si As Long
    Dim tempShp As Shape
    Dim shpName As String

    For si = 0 To flatCount - 1
        Set tempShp = Nothing
        shpName = ""
        On Error Resume Next
        Set tempShp = flatShapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0

        If shpName Like "R_*" And Not shpName Like "OUT_*" And Not IsOpeningMaskShapeName(shpName) Then
            If rCount > UBound(regionShapes) Then ReDim Preserve regionShapes(0 To rCount + 50)
            Set regionShapes(rCount) = tempShp
            rCount = rCount + 1
        End If
    Next si

    RemoveDuplicateGeneratedArtifactsForAllOutputs oSlide

    If rCount = 0 Then
        EnsureOpeningsAsCellsOnSlide oSlide
        HideOpeningSourceShapesOnSlide oSlide
        StyleAndBringOpeningOutputsToFront oSlide
        MsgBox "No tagged regions (R_*) found on this slide.", vbExclamation, "Generate"
        Exit Sub
    End If

    Dim i As Long
    For i = 0 To rCount - 1
        Dim regionName As String
        regionName = regionShapes(i).name
        If IsDebugTargetRegion(regionName) Then
            ResetDebugTargetLog "GenerateColoredGroups"
            DebugTargetLog "GENERATE_START regionIndex=" & (i + 1) & " totalRegions=" & rCount
        End If
        g_HybridUsedCellFallback = False
        RemoveDuplicateGeneratedArtifactsForRegion oSlide, regionName
        DeleteOutputByRegion oSlide, regionShapes(i).name
        Dim hybridSucceeded As Boolean
        hybridSucceeded = SliceRegionHybrid(oSlide, regionShapes(i), i + 1)
        If IsDebugTargetRegion(regionName) Then DebugTargetLog "HYBRID_RESULT success=" & CStr(hybridSucceeded)
        If IsDebugTargetRegion(regionName) And hybridSucceeded Then DebugTargetLog "FALLBACK executing=False reason=hybrid succeeded"
        If Not hybridSucceeded Then
            RemoveDuplicateGeneratedArtifactsForRegion oSlide, regionName
            DeleteOutputByRegion oSlide, regionShapes(i).name
            Dim fallbackAllowed As Boolean
            fallbackAllowed = CanUseRectangularFallback(regionShapes(i))
            If IsDebugTargetRegion(regionName) Then DebugTargetLog "FALLBACK allowed=" & CStr(fallbackAllowed)
            If fallbackAllowed Then
                If IsDebugTargetRegion(regionName) Then DebugTargetLog "FALLBACK executing=SliceRegionStable"
                Call SliceRegionStable(oSlide, regionShapes(i), i + 1)
            Else
                If IsDebugTargetRegion(regionName) Then DebugTargetLog "FALLBACK executing=False reason=irregular boundary"
                If Not g_SuppressMessages Then
                    MsgBox "Hybrid slicing failed on [" & regionShapes(i).name & "]." & vbCrLf & _
                           "Rectangular fallback is disabled because this region has an irregular boundary.", _
                           vbExclamation, "Generate Warning"
                End If
            End If
        End If
        ' Legacy mode can still merge regions with no opening cuts. Topology
        ' mode performs its guarded restore inside SliceRegionHybrid.
        If Not GENERATE_TOPOLOGY_FIRST And Not g_HybridUsedCellFallback And Not RegionHasOpeningCuts(oSlide, regionShapes(i)) Then
            AutoUnionRegionOutputsBySourceDividers oSlide, regionShapes(i), regionName
        End If
        ForceApplyStyleToRegionOutputs oSlide, regionName
        GroupAndLockRegionOutputs oSlide, regionName
        RemoveDuplicateGeneratedArtifactsForRegion oSlide, regionName
        If IsDebugTargetRegion(regionName) Then
            DebugTargetLog "FINAL_MATERIAL_COUNT=" & CountMaterialOutputsForRegion(oSlide.Shapes, regionName)
            DebugTargetLog "GENERATE_END region=" & regionName
        End If
    Next i

    EnsureOpeningsAsCellsOnSlide oSlide
    HideOpeningSourceShapesOnSlide oSlide
    StyleAndBringOpeningOutputsToFront oSlide

    If Not g_SuppressMessages Then
        MsgBox "Done. " & rCount & " region(s) processed.", vbInformation, "Generate"
    End If
    RefreshCurtainRibbon
End Sub

Public Sub DebugTopologyReport(control As IRibbonControl)
    On Error GoTo FAIL

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim flatShapes() As Shape
    Dim flatCount As Long
    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    Dim rShp As Shape
    Dim i As Long
    For i = 0 To flatCount - 1
        If SafeShapeName(flatShapes(i)) Like "R_*" And Not IsOpeningMaskShapeName(SafeShapeName(flatShapes(i))) Then
            Set rShp = flatShapes(i)
            Exit For
        End If
    Next i
    If rShp Is Nothing Then Exit Sub

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Sub

    Dim dividers() As DividerInfo
    Dim divCount As Long
    ReDim dividers(0 To 0)
    GetDividers oSlide, reg, dividers, divCount

    Dim excludes() As ExcludeInfo
    Dim excCount As Long
    ReDim excludes(0 To 0)
    GetExcludes oSlide, reg, excludes, excCount

    Dim rawExcludeText As String
    rawExcludeText = ""
    For i = 0 To excCount - 1
        rawExcludeText = rawExcludeText & excludes(i).shapeName & vbCrLf
    Next i

    RemoveOpeningMasksFromExcludes excludes, excCount
    RemoveOpeningOutputsFromExcludes excludes, excCount

    Dim cleanExcludeText As String
    cleanExcludeText = ""
    For i = 0 To excCount - 1
        cleanExcludeText = cleanExcludeText & excludes(i).shapeName & vbCrLf
    Next i

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount

    Dim tol As Double
    tol = EffectiveGeometryTolerance()

    Dim xs() As Double
    Dim ys() As Double
    Dim xCount As Long
    Dim yCount As Long
    BuildHybridCoordinateAxes reg, dividers, divCount, tol, xs, xCount, ys, yCount, False

    Dim axisText As String
    axisText = "X:"
    For i = 0 To xCount - 1
        axisText = axisText & " " & Format$(xs(i), "0.0")
    Next i
    axisText = axisText & vbCrLf & "Y:"
    For i = 0 To yCount - 1
        axisText = axisText & " " & Format$(ys(i), "0.0")
    Next i

    Dim path As String
    path = "C:\Users\ac018\OneDrive\Desktop\NewCurtainWallTool\output\debug_topology_report.txt"

    Dim report As String
    report = "REGION=" & rShp.name & vbCrLf & _
             "DIVIDERS=" & divCount & vbCrLf & _
             "RAW_EXCLUDES=" & vbCrLf & rawExcludeText & _
             "CLEAN_EXCLUDES=" & vbCrLf & cleanExcludeText & _
             "OPENINGS=" & openingCount & vbCrLf & _
             axisText & vbCrLf

    WriteToFile path, report
    If Not g_SuppressMessages Then MsgBox "Debug report written: " & path, vbInformation, "Topology Debug"
    Exit Sub

FAIL:
    Err.Clear
End Sub

' ---------------------------------------------------------------------------
' SliceRegionHybrid: topology-first slicing path for real curtain wall drawings.
' H_/V_ lines are treated as finite barriers, so T-joints do not extend across
' the full region. Only boundary-touching outputs use Intersect with R_.
' ---------------------------------------------------------------------------
Private Function SliceRegionHybrid(ByVal oSlide As Slide, ByVal rShp As Shape, ByVal regionIndex As Long) As Boolean
    On Error GoTo ERR_HANDLER

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Function
    Dim dbgTarget As Boolean
    dbgTarget = IsDebugTargetRegion(rShp.name)
    If dbgTarget Then DebugTargetLog "SLICE_START zoneType=" & reg.zoneType & " zoneCode=" & reg.zoneCode
    If LCase$(reg.zoneType) = "open" Then
        If dbgTarget Then DebugTargetLog "SLICE_EXIT reason=open region duplicate"
        SliceRegionHybrid = DuplicateRegionAsOutput(oSlide, rShp)
        Exit Function
    End If

    Dim dividers() As DividerInfo
    Dim divCount As Long
    ReDim dividers(0 To 0)
    GetDividers oSlide, reg, dividers, divCount
    If dbgTarget Then DebugTargetLog "DIVIDERS count=" & divCount

    Dim excludes() As ExcludeInfo
    Dim excCount As Long
    ReDim excludes(0 To 0)
    GetExcludes oSlide, reg, excludes, excCount
    If dbgTarget Then DebugTargetLog "EXCLUDES rawCount=" & excCount

    Dim localOpenings() As Shape
    Dim localOpeningCount As Long
    ReDim localOpenings(0 To 50)

    RemoveOpeningMasksFromExcludes excludes, excCount
    If GENERATE_TOPOLOGY_FIRST Then
        RemoveOpeningOutputsFromExcludes excludes, excCount
        CollectOpeningCutShapesForRegion oSlide, rShp, reg, localOpenings, localOpeningCount
    Else
        AddOpeningsAsCuts oSlide, rShp, reg, dividers, divCount, excludes, excCount
    End If
    If dbgTarget Then DebugTargetLog "EXCLUDES cleanCount=" & excCount & " openings=" & localOpeningCount

    If divCount = 0 And localOpeningCount = 0 Then
        If dbgTarget Then DebugTargetLog "SLICE_EXIT reason=no dividers/openings; duplicate whole region"
        SliceRegionHybrid = DuplicateRegionAsOutput(oSlide, rShp)
        Exit Function
    End If

    Dim tol As Double
    tol = EffectiveGeometryTolerance()

    Dim xs() As Double
    Dim ys() As Double
    Dim xCount As Long
    Dim yCount As Long
    BuildHybridCoordinateAxes reg, dividers, divCount, tol, xs, xCount, ys, yCount, False
    If dbgTarget Then
        DebugTargetLog "AXIS prune=False xCount=" & xCount & " xs=" & DebugDoubleArray(xs, xCount)
        DebugTargetLog "AXIS prune=False yCount=" & yCount & " ys=" & DebugDoubleArray(ys, yCount)
    End If

    If xCount < 2 Or yCount < 2 Then
        If dbgTarget Then DebugTargetLog "SLICE_EXIT reason=insufficient axes"
        Exit Function
    End If

    Dim rowCount As Long
    Dim colCount As Long
    rowCount = yCount - 1
    colCount = xCount - 1

    Dim atomCount As Double
    atomCount = CDbl(rowCount) * CDbl(colCount)
    If dbgTarget Then DebugTargetLog "ATOM_GRID prune=False rows=" & rowCount & " cols=" & colCount & " atoms=" & Format$(atomCount, "0")
    If atomCount > HYBRID_MAX_ATOMS Then
        If dbgTarget Then DebugTargetLog "ATOM_GRID exceeds HYBRID_MAX_ATOMS=" & HYBRID_MAX_ATOMS & "; rebuilding with pruned endpoints"
        BuildHybridCoordinateAxes reg, dividers, divCount, tol, xs, xCount, ys, yCount, True
        If dbgTarget Then
            DebugTargetLog "AXIS prune=True xCount=" & xCount & " xs=" & DebugDoubleArray(xs, xCount)
            DebugTargetLog "AXIS prune=True yCount=" & yCount & " ys=" & DebugDoubleArray(ys, yCount)
        End If
        If xCount < 2 Or yCount < 2 Then
            If dbgTarget Then DebugTargetLog "SLICE_EXIT reason=insufficient pruned axes"
            Exit Function
        End If

        rowCount = yCount - 1
        colCount = xCount - 1
        atomCount = CDbl(rowCount) * CDbl(colCount)
        If dbgTarget Then DebugTargetLog "ATOM_GRID prune=True rows=" & rowCount & " cols=" & colCount & " atoms=" & Format$(atomCount, "0")
        If atomCount > HYBRID_MAX_PRUNED_ATOMS Then
            ' Avoid locking PowerPoint on dense CAD drawings. Stable mode remains a safe fallback.
            If dbgTarget Then DebugTargetLog "SLICE_EXIT reason=atomCount exceeds HYBRID_MAX_PRUNED_ATOMS=" & HYBRID_MAX_PRUNED_ATOMS
            Exit Function
        End If
    End If

    Dim active() As Boolean
    Dim comp() As Long
    ReDim active(0 To rowCount - 1, 0 To colCount - 1)
    ReDim comp(0 To rowCount - 1, 0 To colCount - 1)

    BuildHybridAtoms xs, xCount, ys, yCount, rShp, excludes, excCount, active
    If dbgTarget Then DebugTargetLog "CANDIDATES_BEFORE_CLIP activeCells=" & DebugActiveCellCount(active, rowCount, colCount)

    If GENERATE_TOPOLOGY_FIRST Then
        Dim baseOutputCount As Long
        baseOutputCount = AppendHybridBaseCellOutputs(oSlide, xs, xCount, ys, yCount, active, rShp, rShp.name, 1, localOpenings, localOpeningCount)
        If dbgTarget Then DebugTargetLog "TOPOLOGY_FIRST baseOutputCount=" & baseOutputCount
        SliceRegionHybrid = (baseOutputCount > 0)
        If SliceRegionHybrid Then g_HybridUsedCellFallback = True
        Exit Function
    End If

    Dim comps() As HybridComponent
    Dim compCount As Long
    FindHybridComponents xs, xCount, ys, yCount, dividers, divCount, tol, active, comp, comps, compCount

    If compCount = 0 Then Exit Function

    Dim i As Long
    Dim outIdx As Long
    Dim panel As Shape
    Dim clipFailCount As Long
    Dim addedCount As Long
    outIdx = 1
    clipFailCount = 0

    For i = 1 To compCount
        If ComponentNeedsRegionClip(xs, ys, comp, comps(i), i, rShp) Then
            addedCount = AppendHybridClippedOutputs(oSlide, xs, ys, comp, comps(i), i, rShp, rShp.name, outIdx)
            If addedCount = 0 Then clipFailCount = clipFailCount + 1
        Else
            If ComponentBBoxOverlapsAnyOpening(oSlide, rShp, xs, ys, comps(i)) Then
                addedCount = AppendHybridClippedOutputs(oSlide, xs, ys, comp, comps(i), i, rShp, rShp.name, outIdx)
                If addedCount = 0 Then clipFailCount = clipFailCount + 1
            Else
                Set panel = BuildHybridComponentShape(oSlide, xs, ys, comp, comps(i), i, rShp)
                If Not panel Is Nothing Then
                    panel.name = "OUT_" & rShp.name & "_" & Format(outIdx, "000")
                    ApplyOutputPanelStyle panel, rShp.name
                    panel.ZOrder msoBringToFront
                    outIdx = outIdx + 1
                End If
            End If
        End If
    Next i

    SliceRegionHybrid = (outIdx > 1)

    If clipFailCount > 0 And Not g_SuppressMessages Then
        MsgBox "Hybrid clipping warning: " & clipFailCount & " boundary component(s) could not be clipped in [" & _
               rShp.name & "]. They were skipped to avoid outside-boundary output.", vbExclamation, "Generate Warning"
    End If

    Exit Function

ERR_HANDLER:
    If IsDebugTargetRegion(rShp.name) Then DebugTargetLog "SLICE_ERROR " & Err.Number & " " & Err.Description
    SliceRegionHybrid = False
    Err.Clear
End Function

Private Function CanUseRectangularFallback(ByVal rShp As Shape) As Boolean
    On Error GoTo FAIL

    ' Fallback is allowed for native rectangles and for freeform rectangles
    ' whose nodes still sit on the four bounding-box edges. It remains disabled
    ' for stepped, sloped, or curved boundaries because rectangles can exceed
    ' those irregular region limits.
    If rShp.Width <= 0 Or rShp.Height <= 0 Then
        CanUseRectangularFallback = False
    ElseIf IsNativeRectangleShape(rShp) Then
        CanUseRectangularFallback = True
    ElseIf HasUsableNodes(rShp) Then
        CanUseRectangularFallback = (IsAxisAlignedRectangularBoundaryByEndpoints(rShp) Or _
                                     IsAxisAlignedRectangularBoundary(rShp))
    Else
        CanUseRectangularFallback = False
    End If
    If IsDebugTargetRegion(rShp.name) Then DebugTargetLog "FALLBACK_CHECK CanUseRectangularFallback=" & CStr(CanUseRectangularFallback)
    Exit Function

FAIL:
    CanUseRectangularFallback = False
    If IsDebugTargetRegion(rShp.name) Then DebugTargetLog "FALLBACK_CHECK_ERROR " & Err.Number & " " & Err.Description
    Err.Clear
End Function

Private Function IsNativeRectangleShape(ByVal shp As Shape) As Boolean
    On Error GoTo FAIL

    If shp.Type = msoAutoShape Then
        IsNativeRectangleShape = (shp.AutoShapeType = msoShapeRectangle)
    End If
    Exit Function

FAIL:
    IsNativeRectangleShape = False
    Err.Clear
End Function

Private Function IsAxisAlignedRectangularBoundaryByEndpoints(ByVal shp As Shape) As Boolean
    On Error GoTo FAIL

    Dim n As Long
    n = shp.Nodes.count
    If n < 3 Then Exit Function

    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    l = shp.Left
    t = shp.Top
    r = shp.Left + shp.Width
    b = shp.Top + shp.Height

    Dim tol As Double
    tol = EffectiveGeometryTolerance()
    If tol < 1# Then tol = 1#

    Dim hitL As Boolean
    Dim hitR As Boolean
    Dim hitT As Boolean
    Dim hitB As Boolean
    Dim i As Long
    Dim prevX As Double
    Dim prevY As Double
    Dim havePrev As Boolean

    For i = 1 To n
        Dim pts As Variant
        Dim ub As Long
        Dim x As Double
        Dim y As Double
        Dim onL As Boolean
        Dim onR As Boolean
        Dim onT As Boolean
        Dim onB As Boolean

        pts = shp.Nodes(i).Points
        ub = UBound(pts, 1)
        x = pts(ub, 1)
        y = pts(ub, 2)

        onL = (Abs(x - l) <= tol)
        onR = (Abs(x - r) <= tol)
        onT = (Abs(y - t) <= tol)
        onB = (Abs(y - b) <= tol)

        If Not (onL Or onR Or onT Or onB) Then Exit Function
        If havePrev Then
            If Abs(x - prevX) > tol And Abs(y - prevY) > tol Then Exit Function
        End If

        If onL Then hitL = True
        If onR Then hitR = True
        If onT Then hitT = True
        If onB Then hitB = True
        prevX = x
        prevY = y
        havePrev = True
    Next i

    If havePrev Then
        Dim firstPts As Variant
        Dim firstUb As Long
        firstPts = shp.Nodes(1).Points
        firstUb = UBound(firstPts, 1)
        If Abs(firstPts(firstUb, 1) - prevX) > tol And Abs(firstPts(firstUb, 2) - prevY) > tol Then Exit Function
    End If

    IsAxisAlignedRectangularBoundaryByEndpoints = (hitL And hitR And hitT And hitB)
    Exit Function

FAIL:
    IsAxisAlignedRectangularBoundaryByEndpoints = False
    Err.Clear
End Function

Private Function IsAxisAlignedRectangularBoundary(ByVal shp As Shape) As Boolean
    On Error GoTo FAIL

    Dim xs() As Double
    Dim ys() As Double
    Dim ptCount As Long
    If Not GetShapePolygonPoints(shp, xs, ys, ptCount) Then Exit Function

    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    l = shp.Left
    t = shp.Top
    r = shp.Left + shp.Width
    b = shp.Top + shp.Height

    Dim tol As Double
    tol = EffectiveGeometryTolerance()
    If tol < 1# Then tol = 1#

    Dim hitL As Boolean
    Dim hitR As Boolean
    Dim hitT As Boolean
    Dim hitB As Boolean
    Dim i As Long

    For i = 0 To ptCount - 1
        Dim onL As Boolean
        Dim onR As Boolean
        Dim onT As Boolean
        Dim onB As Boolean
        onL = (Abs(xs(i) - l) <= tol)
        onR = (Abs(xs(i) - r) <= tol)
        onT = (Abs(ys(i) - t) <= tol)
        onB = (Abs(ys(i) - b) <= tol)

        If Not (onL Or onR Or onT Or onB) Then Exit Function
        If i > 0 Then
            If Abs(xs(i) - xs(i - 1)) > tol And Abs(ys(i) - ys(i - 1)) > tol Then Exit Function
        End If

        If onL Then hitL = True
        If onR Then hitR = True
        If onT Then hitT = True
        If onB Then hitB = True
    Next i

    If Abs(xs(0) - xs(ptCount - 1)) > tol And Abs(ys(0) - ys(ptCount - 1)) > tol Then Exit Function

    IsAxisAlignedRectangularBoundary = (hitL And hitR And hitT And hitB)
    Exit Function

FAIL:
    IsAxisAlignedRectangularBoundary = False
    Err.Clear
End Function

' ---------------------------------------------------------------------------
' SliceRegionStable: production slicing path using plain rectangles.
' This avoids PowerPoint MergeShapes/Fragment output types that can reject Fill.
' ---------------------------------------------------------------------------
Private Sub SliceRegionStable(ByVal oSlide As Slide, ByVal rShp As Shape, ByVal regionIndex As Long)
    On Error GoTo ERR_HANDLER

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Sub
    If LCase$(reg.zoneType) = "open" Then
        DuplicateRegionAsOutput oSlide, rShp
        Exit Sub
    End If

    Dim dividers() As DividerInfo
    Dim divCount As Long
    ReDim dividers(0 To 0)
    GetDividers oSlide, reg, dividers, divCount

    Dim excludes() As ExcludeInfo
    Dim excCount As Long
    ReDim excludes(0 To 0)
    GetExcludes oSlide, reg, excludes, excCount

    RemoveOpeningMasksFromExcludes excludes, excCount

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount

    Dim slideW As Double
    Dim slideH As Double
    GetSlideSize ActivePresentation, slideW, slideH

    Dim sectionCode As String
    sectionCode = GetSectionCode(oSlide)
    If Len(sectionCode) = 0 Then sectionCode = "SEC"

    Dim units() As UnitInfo
    Dim unitCount As Long
    ComputeGrid sectionCode, reg, CInt(regionIndex), dividers, divCount, excludes, excCount, _
                slideW, slideH, g_MinSizePt, g_Tolerance, units, unitCount

    If unitCount = 0 Then Exit Sub

    Dim idx As Long
    Dim i As Long
    Dim panel As Shape
    Dim cx As Single
    Dim cy As Single
    idx = 1

    Dim isRectangularFallback As Boolean
    isRectangularFallback = CanUseRectangularFallback(rShp)

    For i = 0 To unitCount - 1
        cx = CSng(units(i).pt_x + units(i).pt_w / 2)
        cy = CSng(units(i).pt_y + units(i).pt_h / 2)

        ' Stable fallback is used only after the region has been accepted as a
        ' real rectangle. Re-running RayCast on freeform rectangle nodes can
        ' raise Type mismatch on some PowerPoint-generated node collections.
        If Not isRectangularFallback Then
            If Not PointInShape(cx, cy, rShp) Then GoTo NextUnit
        End If

        Set panel = oSlide.Shapes.AddShape(msoShapeRectangle, _
                                           CSng(units(i).pt_x), _
                                           CSng(units(i).pt_y), _
                                           CSng(units(i).pt_w), _
                                           CSng(units(i).pt_h))
        panel.name = "OUT_" & rShp.name & "_" & Format(idx, "000")
        ApplyOutputPanelStyle panel, rShp.name
        panel.ZOrder msoBringToFront
        idx = idx + 1

        If openingCount > 0 Then
            SplitStableOutputAroundOpenings oSlide, panel, openings, openingCount, rShp.name
        End If

NextUnit:
    Next i

    Exit Sub

ERR_HANDLER:
    Err.Clear
End Sub

Private Function DuplicateRegionAsOutput(ByVal oSlide As Slide, ByVal rShp As Shape) As Boolean
    On Error GoTo FAIL

    Dim dupRng As ShapeRange
    Dim outShp As Shape
    Set dupRng = rShp.Duplicate
    Set outShp = dupRng(1)
    outShp.Left = rShp.Left
    outShp.Top = rShp.Top
    outShp.Visible = msoTrue
    outShp.name = "OUT_" & rShp.name & "_001"
    ApplyOutputPanelStyle outShp, rShp.name
    outShp.ZOrder msoBringToFront

    DuplicateRegionAsOutput = True
    Exit Function

FAIL:
    DuplicateRegionAsOutput = False
    Err.Clear
End Function

Private Function DuplicateOpeningAsOutput(ByVal oSlide As Slide, ByVal openShp As Shape) As Boolean
    On Error GoTo FAIL

    Dim regionName As String
    regionName = OpeningOutputRegionName(openShp.name)
    If Len(regionName) = 0 Then Exit Function

    Dim dupRng As ShapeRange
    Dim outShp As Shape
    Set dupRng = openShp.Duplicate
    Set outShp = dupRng(1)
    outShp.Left = openShp.Left
    outShp.Top = openShp.Top
    outShp.Visible = msoTrue
    outShp.name = "OUT_" & regionName & "_" & Format(NextOutputIndexForRegion(oSlide, regionName), "000")
    ApplyOpeningOutputStyle outShp
    outShp.ZOrder msoBringToFront

    DuplicateOpeningAsOutput = True
    Exit Function

FAIL:
    DuplicateOpeningAsOutput = False
    Err.Clear
End Function

Public Sub EnsureOpeningsAsCellsOnSlide(ByVal oSlide As Slide)
    On Error GoTo FAIL

    Dim flatShapes() As Shape
    Dim flatCount As Long
    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    Dim i As Long
    Dim shpName As String
    Dim hasOpeningMasks As Boolean
    For i = 0 To flatCount - 1
        shpName = ""
        On Error Resume Next
        shpName = flatShapes(i).name
        On Error GoTo FAIL

        If IsOpeningMaskShapeName(shpName) Then
            hasOpeningMasks = True
            Exit For
        End If
    Next i

    If hasOpeningMasks Then
        DeleteOpeningOutputsOnSlide oSlide
        ReDim flatShapes(0 To 999)
        flatCount = 0
        CollectAllShapes oSlide.Shapes, flatShapes, flatCount
    End If

    Dim regionNames() As String
    Dim regionCount As Long
    ReDim regionNames(0 To 50)

    For i = 0 To flatCount - 1
        shpName = ""
        On Error Resume Next
        shpName = flatShapes(i).name
        On Error GoTo FAIL

        If IsOpeningMaskShapeName(shpName) Then
            If hasOpeningMasks Or Not OpeningOutputExistsForShape(oSlide, flatShapes(i)) Then
                If DuplicateOpeningAsOutput(oSlide, flatShapes(i)) Then AddUniqueRegionName regionNames, regionCount, OpeningOutputRegionName(shpName)
            End If
        End If
    Next i

    For i = 0 To regionCount - 1
        GroupAndLockRegionOutputs oSlide, regionNames(i)
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub DeleteOpeningOutputsOnSlide(ByVal oSlide As Slide)
    On Error Resume Next

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    For i = oSlide.Shapes.count To 1 Step -1
        Set shp = Nothing
        nm = ""
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        If IsOpeningOutputShapeName(nm) Then
            SetShapeLocked shp, False
            shp.Delete
        End If
    Next i

    ActiveWindow.Selection.Unselect

    On Error GoTo 0
End Sub

Private Sub AddUniqueRegionName(ByRef names() As String, ByRef nameCount As Long, ByVal regionName As String)
    If Len(regionName) = 0 Then Exit Sub

    Dim i As Long
    For i = 0 To nameCount - 1
        If StrComp(names(i), regionName, vbTextCompare) = 0 Then Exit Sub
    Next i

    If nameCount > UBound(names) Then ReDim Preserve names(0 To UBound(names) + 50)
    names(nameCount) = regionName
    nameCount = nameCount + 1
End Sub

Private Sub HideOpeningSourceShapesOnSlide(ByVal oSlide As Slide)
    On Error GoTo FAIL

    Dim flatShapes() As Shape
    Dim flatCount As Long
    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    Dim i As Long
    Dim shpName As String
    For i = 0 To flatCount - 1
        shpName = ""
        On Error Resume Next
        shpName = flatShapes(i).name
        On Error GoTo FAIL

        If IsOpeningMaskShapeName(shpName) And OpeningOutputExistsForShape(oSlide, flatShapes(i)) Then
            flatShapes(i).Visible = msoFalse
        End If
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub StyleAndBringOpeningOutputsToFront(ByVal oSlide As Slide)
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim shpName As String

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        shpName = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then shpName = shp.name
        On Error GoTo FAIL

        If IsOpeningOutputShapeName(shpName) Then
            ApplyOpeningOutputStyle shp
            shp.ZOrder msoBringToFront
        End If
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub EnsureOpeningVoidMasksOnSlide(ByVal oSlide As Slide)
    On Error GoTo FAIL

    DeleteOpeningVoidMasks oSlide

    Dim flatShapes() As Shape
    Dim flatCount As Long
    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    Dim openings() As Shape
    Dim names() As String
    Dim openCount As Long
    ReDim openings(0 To 50)
    ReDim names(0 To 50)

    Dim i As Long
    Dim shpName As String
    Dim regionName As String
    For i = 0 To flatCount - 1
        shpName = ""
        regionName = ""
        On Error Resume Next
        shpName = flatShapes(i).name
        On Error GoTo FAIL

        If IsOpeningMaskShapeName(shpName) Or IsOpeningOutputShapeName(shpName) Then
            regionName = OpeningRegionNameFromAnyOpenShape(flatShapes(i))
            If Len(regionName) > 0 Then
                AddOpeningVoidMaskSource openings, names, openCount, flatShapes(i), regionName
            End If
        End If
    Next i

    For i = 0 To openCount - 1
        AddOpeningVoidMask oSlide, openings(i), names(i)
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub DeleteOpeningVoidMasks(ByVal oSlide As Slide)
    On Error Resume Next

    Dim i As Long
    Dim nm As String
    For i = oSlide.Shapes.count To 1 Step -1
        nm = ""
        nm = oSlide.Shapes(i).name
        If IsOpeningVoidMaskName(nm) Then oSlide.Shapes(i).Delete
    Next i

    On Error GoTo 0
End Sub

Private Function IsOpeningVoidMaskName(ByVal shapeName As String) As Boolean
    Dim nm As String
    nm = UCase$(shapeName)
    IsOpeningVoidMaskName = (nm Like "MASK_" & UCase$(TAG_OPEN) & "*" Or _
                             nm Like "OUT_MASK_" & UCase$(TAG_OPEN) & "*")
End Function

Private Sub AddOpeningVoidMaskSource(ByRef openings() As Shape, _
                                     ByRef names() As String, _
                                     ByRef openCount As Long, _
                                     ByVal shp As Shape, _
                                     ByVal regionName As String)
    Dim i As Long
    For i = 0 To openCount - 1
        If SameOpeningBBox(openings(i), shp) Then Exit Sub
    Next i

    If openCount > UBound(openings) Then
        ReDim Preserve openings(0 To UBound(openings) + 50)
        ReDim Preserve names(0 To UBound(names) + 50)
    End If

    Set openings(openCount) = shp
    names(openCount) = regionName
    openCount = openCount + 1
End Sub

Private Function OpeningRegionNameFromAnyOpenShape(ByVal shp As Shape) As String
    Dim nm As String
    On Error Resume Next
    nm = shp.name
    On Error GoTo 0

    If IsOpeningOutputShapeName(nm) Then
        OpeningRegionNameFromAnyOpenShape = RegionNameFromOutputShape(shp)
    ElseIf IsOpeningMaskShapeName(nm) Then
        OpeningRegionNameFromAnyOpenShape = OpeningOutputRegionName(nm)
    End If
End Function

Private Sub AddOpeningVoidMask(ByVal oSlide As Slide, ByVal opening As Shape, ByVal regionName As String)
    On Error GoTo FAIL

    If opening Is Nothing Then Exit Sub
    If opening.Width <= 0 Or opening.Height <= 0 Then Exit Sub

    Dim bleed As Double
    bleed = OpeningVoidMaskBleedPt()

    Dim mask As Shape
    Set mask = oSlide.Shapes.AddShape(msoShapeRectangle, _
                                      CSng(opening.Left - bleed), _
                                      CSng(opening.Top - bleed), _
                                      CSng(opening.Width + bleed * 2#), _
                                      CSng(opening.Height + bleed * 2#))
    mask.name = "OUT_MASK_" & regionName & "_void"
    ApplyOpeningVoidMaskStyle mask
    mask.ZOrder msoBringToFront
    SetShapeLocked mask, True
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Function OpeningVoidMaskBleedPt() As Double
    OpeningVoidMaskBleedPt = MaxD(6#, EffectiveGeometryTolerance() * 4#)
End Function

Private Sub ApplyOpeningVoidMaskStyle(ByVal shp As Shape)
    If shp Is Nothing Then Exit Sub

    On Error Resume Next
    With shp.Line
        .Visible = msoFalse
    End With
    With shp.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = RGB(255, 240, 245)
        .Transparency = 0
    End With
    On Error GoTo 0
End Sub

Private Sub ApplyOpeningOutputStyle(ByVal shp As Shape)
    If shp Is Nothing Then Exit Sub

    If shp.Type = msoGroup Then
        Dim gi As Long
        For gi = 1 To shp.GroupItems.count
            ApplyOpeningOutputStyle shp.GroupItems(gi)
        Next gi
        Exit Sub
    End If

    On Error Resume Next
    With shp.Line
        .Visible = msoTrue
        .ForeColor.RGB = RGB(255, 0, 80)
        .Transparency = 0
        .Weight = DEFAULT_OUTPUT_LINE_WEIGHT_PT
        .DashStyle = msoLineSolid
    End With
    With shp.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = RGB(255, 240, 245)
        .Transparency = 0
    End With
    On Error GoTo 0
End Sub

Private Function OpeningOutputExists(ByVal oSlide As Slide, ByVal openingName As String) As Boolean
    Dim i As Long
    Dim nm As String
    Dim outPattern As String
    Dim regionName As String

    regionName = OpeningOutputRegionName(openingName)
    If Len(regionName) = 0 Then Exit Function

    outPattern = "OUT_" & regionName & "_*"

    For i = 1 To oSlide.Shapes.count
        nm = ""
        On Error Resume Next
        nm = oSlide.Shapes(i).name
        On Error GoTo 0
        If nm Like outPattern Or nm = "OUT_GROUP_" & regionName Then
            OpeningOutputExists = True
            Exit Function
        End If
    Next i
End Function

Private Function OpeningOutputExistsForShape(ByVal oSlide As Slide, ByVal opening As Shape) As Boolean
    On Error GoTo FAIL

    Dim regionName As String
    regionName = OpeningOutputRegionName(opening.name)
    If Len(regionName) = 0 Then Exit Function

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""

        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo FAIL

        If nm = "OUT_GROUP_" & regionName Or nm Like "OUT_" & regionName & "_*" Then
            If ShapeTreeHasOpeningBBox(shp, opening, 0.75) Then
                OpeningOutputExistsForShape = True
                Exit Function
            End If
        End If
    Next i
    Exit Function

FAIL:
    OpeningOutputExistsForShape = False
    Err.Clear
End Function

Private Function ShapeTreeHasOpeningBBox(ByVal shp As Shape, ByVal opening As Shape, ByVal tol As Double) As Boolean
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Function

    If shp.Type = msoGroup Then
        Dim gi As Long
        For gi = 1 To shp.GroupItems.count
            If ShapeTreeHasOpeningBBox(shp.GroupItems(gi), opening, tol) Then
                ShapeTreeHasOpeningBBox = True
                Exit Function
            End If
        Next gi
    Else
        ShapeTreeHasOpeningBBox = SameBBoxWithinTolerance(shp, opening, tol)
    End If
    Exit Function

FAIL:
    ShapeTreeHasOpeningBBox = False
    Err.Clear
End Function

Private Function SameBBoxWithinTolerance(ByVal a As Shape, ByVal b As Shape, ByVal tol As Double) As Boolean
    On Error GoTo FAIL

    SameBBoxWithinTolerance = (Abs(a.Left - b.Left) <= tol And _
                               Abs(a.Top - b.Top) <= tol And _
                               Abs((a.Left + a.Width) - (b.Left + b.Width)) <= tol And _
                               Abs((a.Top + a.Height) - (b.Top + b.Height)) <= tol)
    Exit Function

FAIL:
    SameBBoxWithinTolerance = False
    Err.Clear
End Function

Private Sub AddOpeningsAsCuts(ByVal oSlide As Slide, _
                              ByVal rShp As Shape, _
                              ByRef reg As RegionInfo, _
                              ByRef dividers() As DividerInfo, _
                              ByRef divCount As Long, _
                              ByRef excludes() As ExcludeInfo, _
                              ByRef excCount As Long)
    On Error GoTo FAIL

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)

    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount
    If openingCount = 0 Then Exit Sub

    Dim i As Long
    For i = 0 To openingCount - 1
        AppendOpeningCut openings(i), dividers, divCount, excludes, excCount
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Function IsOpeningShapeName(ByVal shapeName As String) As Boolean
    IsOpeningShapeName = (UCase$(shapeName) Like UCase$(TAG_OPEN) & "*")
End Function

Private Function IsOpeningMaskShapeName(ByVal shapeName As String) As Boolean
    Dim nm As String
    nm = UCase$(shapeName)
    If nm Like "OUT_*" Or nm Like "OUT_GROUP_*" Then Exit Function
    IsOpeningMaskShapeName = (nm Like UCase$(TAG_OPEN) & "*" Or nm Like "X_*")
End Function

Private Function IsOpeningOutputShapeName(ByVal shapeName As String) As Boolean
    Dim nm As String
    nm = UCase$(shapeName)
    IsOpeningOutputShapeName = (nm Like "OUT_" & UCase$(TAG_OPEN) & "*" Or _
                                nm Like "OUT_GROUP_" & UCase$(TAG_OPEN) & "*")
End Function

Private Function IsOpeningCutShapeName(ByVal shapeName As String) As Boolean
    IsOpeningCutShapeName = IsOpeningMaskShapeName(shapeName) Or _
                            IsOpeningOutputShapeName(shapeName)
End Function

Private Function OpeningOutputRegionName(ByVal shapeName As String) As String
    Dim nm As String
    nm = shapeName

    If UCase$(nm) Like UCase$(TAG_OPEN) & "*" Then
        OpeningOutputRegionName = nm
    ElseIf UCase$(nm) Like "X_*" Then
        OpeningOutputRegionName = TAG_OPEN & CleanOpeningNameToken(Mid$(nm, 3))
    End If
End Function

Private Function CleanOpeningNameToken(ByVal value As String) As String
    Dim i As Long
    Dim ch As String
    Dim out As String

    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            out = out & ch
        Else
            out = out & "_"
        End If
    Next i

    If Len(out) = 0 Then out = "opening"
    CleanOpeningNameToken = out
End Function

Private Function IsOpeningRegionName(ByVal regionName As String) As Boolean
    IsOpeningRegionName = (UCase$(regionName) Like UCase$(TAG_OPEN) & "*")
End Function

Private Sub RemoveOpeningMasksFromExcludes(ByRef excludes() As ExcludeInfo, ByRef excCount As Long)
    Dim i As Long
    Dim writeIdx As Long

    For i = 0 To excCount - 1
        If Not IsOpeningMaskShapeName(excludes(i).shapeName) Then
            excludes(writeIdx) = excludes(i)
            writeIdx = writeIdx + 1
        End If
    Next i

    excCount = writeIdx
End Sub

Private Sub RemoveOpeningOutputsFromExcludes(ByRef excludes() As ExcludeInfo, ByRef excCount As Long)
    Dim i As Long
    Dim writeIdx As Long

    For i = 0 To excCount - 1
        If Not IsOpeningOutputShapeName(excludes(i).shapeName) Then
            excludes(writeIdx) = excludes(i)
            writeIdx = writeIdx + 1
        End If
    Next i

    excCount = writeIdx
End Sub

Private Sub DeleteRegionOutputsUnderOpenings(ByVal oSlide As Slide, _
                                             ByVal rShp As Shape, _
                                             ByVal regionName As String)
    On Error GoTo FAIL

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Sub

    Dim outputPattern As String
    outputPattern = "OUT_" & regionName & "_*"

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)

    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount

    If openingCount = 0 Then Exit Sub

    Dim i As Long
    For i = 0 To openingCount - 1
        ReplaceOutputClusterAroundOpening oSlide, rShp, regionName, outputPattern, openings(i)
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub ReplaceOutputClusterAroundOpening(ByVal oSlide As Slide, _
                                              ByVal rShp As Shape, _
                                              ByVal regionName As String, _
                                              ByVal outputPattern As String, _
                                              ByVal opening As Shape)
    On Error GoTo FAIL

    Dim targetList() As Shape
    Dim targetCount As Long
    ReDim targetList(0 To 100)
    Dim rectangularRegion As Boolean
    rectangularRegion = CanUseRectangularFallback(rShp)

    Dim i As Long
    Dim nm As String
    Dim shp As Shape
    For i = 1 To oSlide.Shapes.count
        nm = ""
        Set shp = Nothing
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        If Err.Number <> 0 Or shp Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextTargetShape
        End If
        On Error GoTo FAIL

        If nm Like outputPattern Then
            If rectangularRegion Or BBoxOverlapsShape(shp, opening) Then
                If targetCount > UBound(targetList) Then ReDim Preserve targetList(0 To UBound(targetList) + 100)
                Set targetList(targetCount) = shp
                targetCount = targetCount + 1
            End If
        End If
NextTargetShape:
    Next i

    If targetCount = 0 Then Exit Sub

    If rectangularRegion Then
        ReplaceOutputClusterWithOpeningQuadrants oSlide, targetList, targetCount, opening, regionName
    Else
        ReplacePolygonRegionWithOpeningQuadrants oSlide, rShp, regionName, outputPattern, opening
    End If
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Function ReplacePolygonRegionWithOpeningQuadrants(ByVal oSlide As Slide, _
                                                         ByVal rShp As Shape, _
                                                         ByVal regionName As String, _
                                                         ByVal outputPattern As String, _
                                                         ByVal opening As Shape) As Boolean
    On Error GoTo FAIL

    Const MIN_AREA_PT As Double = 1#
    Const TOL As Double = 0.05

    Dim clipX() As Double
    Dim clipY() As Double
    Dim clipCount As Long
    If Not GetShapePolygonPoints(rShp, clipX, clipY, clipCount) Then Exit Function

    Dim srcL As Double
    Dim srcT As Double
    Dim srcR As Double
    Dim srcB As Double
    srcL = rShp.Left
    srcT = rShp.Top
    srcR = rShp.Left + rShp.Width
    srcB = rShp.Top + rShp.Height

    Dim cutL As Double
    Dim cutT As Double
    Dim cutR As Double
    Dim cutB As Double
    cutL = MaxD(srcL, opening.Left)
    cutT = MaxD(srcT, opening.Top)
    cutR = MinD(srcR, opening.Left + opening.Width)
    cutB = MinD(srcB, opening.Top + opening.Height)

    If cutR <= cutL + TOL Or cutB <= cutT + TOL Then Exit Function

    Dim wasLocked As Boolean
    Dim i As Long
    Dim shp As Shape
    Dim nm As String

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        If Err.Number <> 0 Or shp Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextLockScan
        End If
        On Error GoTo FAIL

        If nm Like outputPattern Then
            If IsShapeLocked(shp) Then wasLocked = True
        End If
NextLockScan:
    Next i

    For i = oSlide.Shapes.count To 1 Step -1
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        If Err.Number <> 0 Or shp Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextDeleteScan
        End If
        On Error GoTo FAIL

        If nm Like outputPattern Then
            SetShapeLocked shp, False
            shp.Delete
        End If
NextDeleteScan:
    Next i

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    Dim cx As Double
    Dim cy As Double
    cx = (cutL + cutR) / 2#
    cy = (cutT + cutB) / 2#

    Dim made As Long
    made = 0
    made = made + AddPolygonOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, clipX, clipY, clipCount, 1, _
                                                  srcL, srcT, srcR, srcB, cutL, cutT, cutR, cutB, cx, cy, MIN_AREA_PT)
    made = made + AddPolygonOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, clipX, clipY, clipCount, 2, _
                                                  srcL, srcT, srcR, srcB, cutL, cutT, cutR, cutB, cx, cy, MIN_AREA_PT)
    made = made + AddPolygonOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, clipX, clipY, clipCount, 3, _
                                                  srcL, srcT, srcR, srcB, cutL, cutT, cutR, cutB, cx, cy, MIN_AREA_PT)
    made = made + AddPolygonOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, clipX, clipY, clipCount, 4, _
                                                  srcL, srcT, srcR, srcB, cutL, cutT, cutR, cutB, cx, cy, MIN_AREA_PT)

    ReplacePolygonRegionWithOpeningQuadrants = (made > 0)
    Exit Function

FAIL:
    ReplacePolygonRegionWithOpeningQuadrants = False
    Err.Clear
End Function

Private Function AddPolygonOpeningQuadrantShape(ByVal oSlide As Slide, _
                                               ByVal regionName As String, _
                                               ByRef nextIdx As Long, _
                                               ByVal wasLocked As Boolean, _
                                               ByRef clipX() As Double, _
                                               ByRef clipY() As Double, _
                                               ByVal clipCount As Long, _
                                               ByVal quadrant As Long, _
                                               ByVal srcL As Double, _
                                               ByVal srcT As Double, _
                                               ByVal srcR As Double, _
                                               ByVal srcB As Double, _
                                               ByVal cutL As Double, _
                                               ByVal cutT As Double, _
                                               ByVal cutR As Double, _
                                               ByVal cutB As Double, _
                                               ByVal cx As Double, _
                                               ByVal cy As Double, _
                                               ByVal minAreaPt As Double) As Long
    On Error GoTo FAIL

    Const EPSX As Double = 0.05

    Dim leftX As Double
    Dim rightX As Double
    Select Case quadrant
        Case 1, 4
            leftX = srcL
            rightX = cx
        Case 2, 3
            leftX = cx
            rightX = srcR
        Case Else
            Exit Function
    End Select

    If rightX <= leftX + EPSX Then Exit Function

    Dim width As Double
    Dim nSeg As Long
    Dim sampleCount As Long
    Dim maxSamples As Long
    width = rightX - leftX
    nSeg = CLng(Int(width / HYBRID_ROOF_SAMPLE_PT)) + 1
    If nSeg < 1 Then nSeg = 1
    sampleCount = nSeg + 1
    maxSamples = sampleCount + clipCount * 3 + 32

    Dim sx() As Double
    Dim qx() As Double
    Dim topVals() As Double
    Dim botVals() As Double
    ReDim sx(0 To maxSamples - 1)
    ReDim qx(0 To maxSamples - 1)
    ReDim topVals(0 To maxSamples - 1)
    ReDim botVals(0 To maxSamples - 1)

    Dim rawCount As Long
    Dim validCount As Long
    rawCount = 0
    validCount = 0

    AddQuadrantScanKey sx, qx, rawCount, leftX, leftX, leftX, rightX, EPSX

    Dim i As Long
    Dim xOut As Double
    For i = 0 To sampleCount - 1
        xOut = leftX + width * i / nSeg
        AddScanSample sx, qx, rawCount, xOut, xOut
    Next i

    For i = 0 To clipCount - 1
        If clipX(i) > leftX + EPSX And clipX(i) < rightX - EPSX Then
            AddQuadrantScanKey sx, qx, rawCount, clipX(i), leftX, leftX, rightX, EPSX
        End If
    Next i

    AddQuadrantScanKey sx, qx, rawCount, cutL, leftX, leftX, rightX, EPSX
    AddQuadrantScanKey sx, qx, rawCount, cx, leftX, leftX, rightX, EPSX
    AddQuadrantScanKey sx, qx, rawCount, cutR, leftX, leftX, rightX, EPSX
    AddQuadrantScanKey sx, qx, rawCount, rightX, rightX, leftX, rightX, EPSX

    SortScanSamples sx, qx, rawCount

    Dim maskTop As Double
    Dim maskBot As Double
    Dim intervalTop As Double
    Dim intervalBot As Double

    For i = 0 To rawCount - 1
        If qx(i) <= leftX Then qx(i) = leftX + EPSX
        If qx(i) >= rightX Then qx(i) = rightX - EPSX

        If OpeningQuadrantYRange(quadrant, qx(i), srcT, srcB, cutL, cutT, cutR, cutB, cx, cy, maskTop, maskBot) Then
            If GetBestVerticalShapeInterval(qx(i), maskTop, maskBot, clipX, clipY, clipCount, intervalTop, intervalBot) Then
                sx(validCount) = sx(i)
                topVals(validCount) = intervalTop
                botVals(validCount) = intervalBot
                validCount = validCount + 1
            End If
        End If
    Next i

    If validCount < 2 Then Exit Function

    Dim outX() As Double
    Dim outY() As Double
    Dim outCount As Long
    ReDim outX(0 To validCount * 2 + 2)
    ReDim outY(0 To validCount * 2 + 2)
    outCount = 0

    For i = 0 To validCount - 1
        AddPolygonPoint outX, outY, outCount, sx(i), topVals(i)
    Next i

    For i = validCount - 1 To 0 Step -1
        AddPolygonPoint outX, outY, outCount, sx(i), botVals(i)
    Next i

    RemoveDuplicateClosingPoint outX, outY, outCount
    If outCount < 3 Then Exit Function
    If Abs(PolygonSignedArea(outX, outY, outCount)) < minAreaPt Then Exit Function

    Dim panel As Shape
    Set panel = AddFreeformPolygon(oSlide, outX, outY, outCount)
    If panel Is Nothing Then Exit Function

    panel.name = "OUT_" & regionName & "_" & Format(nextIdx, "000")
    ApplyOutputPanelStyle panel, regionName
    panel.ZOrder msoBringToFront
    SetShapeLocked panel, wasLocked
    nextIdx = nextIdx + 1
    AddPolygonOpeningQuadrantShape = 1
    Exit Function

FAIL:
    AddPolygonOpeningQuadrantShape = 0
    Err.Clear
End Function

Private Sub AddQuadrantScanKey(ByRef sx() As Double, _
                               ByRef qx() As Double, _
                               ByRef count As Long, _
                               ByVal xOut As Double, _
                               ByVal xQuery As Double, _
                               ByVal minX As Double, _
                               ByVal maxX As Double, _
                               ByVal eps As Double)
    If xOut < minX - eps Or xOut > maxX + eps Then Exit Sub
    If xOut <= minX + eps Then
        AddScanSample sx, qx, count, minX, minX + eps
    ElseIf xOut >= maxX - eps Then
        AddScanSample sx, qx, count, maxX, maxX - eps
    Else
        AddScanSample sx, qx, count, xOut, xQuery - eps
        AddScanSample sx, qx, count, xOut, xQuery
        AddScanSample sx, qx, count, xOut, xQuery + eps
    End If
End Sub

Private Function OpeningQuadrantYRange(ByVal quadrant As Long, _
                                       ByVal x As Double, _
                                       ByVal srcT As Double, _
                                       ByVal srcB As Double, _
                                       ByVal cutL As Double, _
                                       ByVal cutT As Double, _
                                       ByVal cutR As Double, _
                                       ByVal cutB As Double, _
                                       ByVal cx As Double, _
                                       ByVal cy As Double, _
                                       ByRef outTop As Double, _
                                       ByRef outBot As Double) As Boolean
    Select Case quadrant
        Case 1
            If x > cx Then Exit Function
            outTop = srcT
            If x < cutL Then outBot = cy Else outBot = cutT
        Case 2
            If x < cx Then Exit Function
            outTop = srcT
            If x > cutR Then outBot = cy Else outBot = cutT
        Case 3
            If x < cx Then Exit Function
            If x > cutR Then outTop = cy Else outTop = cutB
            outBot = srcB
        Case 4
            If x > cx Then Exit Function
            If x < cutL Then outTop = cy Else outTop = cutB
            outBot = srcB
        Case Else
            Exit Function
    End Select

    OpeningQuadrantYRange = (outBot > outTop + 0.05)
End Function

Private Function SplitOutputPreservingBoundaryAroundOpening(ByVal oSlide As Slide, _
                                                           ByVal src As Shape, _
                                                           ByVal opening As Shape, _
                                                           ByVal regionName As String) As Boolean
    On Error GoTo FAIL

    Const MIN_AREA_PT As Double = 1#
    Const TOL As Double = 0.05

    If src Is Nothing Then Exit Function

    Dim srcL As Double
    Dim srcT As Double
    Dim srcR As Double
    Dim srcB As Double
    srcL = src.Left
    srcT = src.Top
    srcR = src.Left + src.Width
    srcB = src.Top + src.Height

    Dim cutL As Double
    Dim cutT As Double
    Dim cutR As Double
    Dim cutB As Double
    cutL = MaxD(srcL, opening.Left)
    cutT = MaxD(srcT, opening.Top)
    cutR = MinD(srcR, opening.Left + opening.Width)
    cutB = MinD(srcB, opening.Top + opening.Height)

    If cutR <= cutL + TOL Or cutB <= cutT + TOL Then Exit Function

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(src)
    SetShapeLocked src, False

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    Dim made As Long
    made = 0

    made = made + AddBoundaryPreservedPiece(oSlide, src, regionName, nextIdx, wasLocked, srcL, srcT, cutL, srcB, MIN_AREA_PT)
    made = made + AddBoundaryPreservedPiece(oSlide, src, regionName, nextIdx, wasLocked, cutR, srcT, srcR, srcB, MIN_AREA_PT)
    made = made + AddBoundaryPreservedPiece(oSlide, src, regionName, nextIdx, wasLocked, cutL, srcT, cutR, cutT, MIN_AREA_PT)
    made = made + AddBoundaryPreservedPiece(oSlide, src, regionName, nextIdx, wasLocked, cutL, cutB, cutR, srcB, MIN_AREA_PT)

    If made > 0 Or (cutL <= srcL + TOL And cutT <= srcT + TOL And cutR >= srcR - TOL And cutB >= srcB - TOL) Then
        src.Delete
        SplitOutputPreservingBoundaryAroundOpening = True
    Else
        SetShapeLocked src, wasLocked
    End If
    Exit Function

FAIL:
    SplitOutputPreservingBoundaryAroundOpening = False
    Err.Clear
End Function

Private Function AddBoundaryPreservedPiece(ByVal oSlide As Slide, _
                                           ByVal clipShape As Shape, _
                                           ByVal regionName As String, _
                                           ByRef nextIdx As Long, _
                                           ByVal wasLocked As Boolean, _
                                           ByVal leftX As Double, _
                                           ByVal topY As Double, _
                                           ByVal rightX As Double, _
                                           ByVal bottomY As Double, _
                                           ByVal minAreaPt As Double) As Long
    On Error GoTo FAIL

    If rightX <= leftX + 0.05 Or bottomY <= topY + 0.05 Then Exit Function
    If (rightX - leftX) * (bottomY - topY) < minAreaPt Then Exit Function

    Dim panel As Shape
    If ShapeCanUseRectangularLocalSplit(clipShape) Or RectFullyInsideShape(leftX, topY, rightX, bottomY, clipShape) Then
        Set panel = oSlide.Shapes.AddShape(msoShapeRectangle, CSng(leftX), CSng(topY), CSng(rightX - leftX), CSng(bottomY - topY))
    Else
        Dim clipX() As Double
        Dim clipY() As Double
        Dim clipCount As Long
        Dim pieceX() As Double
        Dim pieceY() As Double
        Dim pieceCount As Long

        If GetShapePolygonPoints(clipShape, clipX, clipY, clipCount) Then
            If ClipCellByShapeScanline(leftX, topY, rightX, bottomY, clipX, clipY, clipCount, pieceX, pieceY, pieceCount) Then
                Set panel = AddFreeformPolygon(oSlide, pieceX, pieceY, pieceCount)
            End If
        End If

        If panel Is Nothing Then Exit Function
    End If

    If panel.Width * panel.Height < minAreaPt Then
        panel.Delete
        Exit Function
    End If

    panel.name = "OUT_" & regionName & "_" & Format(nextIdx, "000")
    ApplyOutputPanelStyle panel, regionName
    panel.ZOrder msoBringToFront
    SetShapeLocked panel, wasLocked
    nextIdx = nextIdx + 1
    AddBoundaryPreservedPiece = 1
    Exit Function

FAIL:
    AddBoundaryPreservedPiece = 0
    Err.Clear
End Function

Private Sub CollectOpeningCutShapesForRegion(ByVal oSlide As Slide, _
                                             ByVal rShp As Shape, _
                                             ByRef reg As RegionInfo, _
                                             ByRef openings() As Shape, _
                                             ByRef openingCount As Long)
    On Error GoTo FAIL

    openingCount = 0

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim shpType As MsoShapeType

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        shpType = 0
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        If Not shp Is Nothing Then shpType = shp.Type
        If Err.Number <> 0 Or shp Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextOpeningShape
        End If
        On Error GoTo FAIL

        If shpType = msoGroup Then
            CollectOpeningCutShapesFromGroup shp, rShp, reg, openings, openingCount
        ElseIf IsOpeningCutShapeName(nm) Then
            If OpeningIsInsideRegion(shp, rShp, reg) Then
                AddOpeningCutShape openings, openingCount, shp
            End If
        End If
NextOpeningShape:
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub CollectOpeningCutShapesFromGroup(ByVal grp As Shape, _
                                             ByVal rShp As Shape, _
                                             ByRef reg As RegionInfo, _
                                             ByRef openings() As Shape, _
                                             ByRef openingCount As Long)
    On Error GoTo FAIL

    Dim nm As String
    nm = grp.name
    Dim beforeCount As Long
    beforeCount = openingCount

    Dim i As Long
    Dim child As Shape
    Dim childName As String
    Dim childType As MsoShapeType
    For i = 1 To grp.GroupItems.count
        Set child = Nothing
        childName = ""
        childType = 0
        On Error Resume Next
        Set child = grp.GroupItems(i)
        If Not child Is Nothing Then childName = child.name
        If Not child Is Nothing Then childType = child.Type
        If Err.Number <> 0 Or child Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextGroupChild
        End If
        On Error GoTo FAIL

        If childType = msoGroup Then
            CollectOpeningCutShapesFromGroup child, rShp, reg, openings, openingCount
        ElseIf IsOpeningCutShapeName(childName) Then
            If OpeningIsInsideRegion(child, rShp, reg) Then
                AddOpeningCutShape openings, openingCount, child
            End If
        End If
NextGroupChild:
    Next i

    ' Fallback only for legacy single-opening groups that expose no readable
    ' child opening. Multi-opening groups must be evaluated child-by-child;
    ' using the group bbox can miss every opening when the bbox spans outside
    ' an irregular facade region.
    If openingCount = beforeCount And IsOpeningCutShapeName(nm) And Not IsOpeningOutputShapeName(nm) Then
        If OpeningIsInsideRegion(grp, rShp, reg) Then
            AddOpeningCutShape openings, openingCount, grp
        End If
    End If
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub AddOpeningCutShape(ByRef openings() As Shape, _
                               ByRef openingCount As Long, _
                               ByVal shp As Shape)
    Dim i As Long
    For i = 0 To openingCount - 1
        If SameOpeningBBox(openings(i), shp) Then Exit Sub
    Next i

    If openingCount > UBound(openings) Then ReDim Preserve openings(0 To UBound(openings) + 50)
    Set openings(openingCount) = shp
    openingCount = openingCount + 1
End Sub

Private Function SameOpeningBBox(ByVal a As Shape, ByVal b As Shape) As Boolean
    Const TOL As Double = 1#
    SameOpeningBBox = (Abs(a.Left - b.Left) <= TOL And _
                       Abs(a.Top - b.Top) <= TOL And _
                       Abs((a.Left + a.Width) - (b.Left + b.Width)) <= TOL And _
                       Abs((a.Top + a.Height) - (b.Top + b.Height)) <= TOL)
End Function

Private Sub RemoveDuplicateGeneratedArtifactsForRegion(ByVal oSlide As Slide, ByVal regionName As String)
    On Error GoTo FAIL

    Dim l() As Double
    Dim t() As Double
    Dim r() As Double
    Dim b() As Double
    Dim boxCount As Long
    ReDim l(0 To 200)
    ReDim t(0 To 200)
    ReDim r(0 To 200)
    ReDim b(0 To 200)
    boxCount = 0

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo FAIL

        If nm = "OUT_GROUP_" & regionName Or nm Like "OUT_" & regionName & "_*" Then
            CollectGeneratedOutputBBoxes shp, l, t, r, b, boxCount
        End If
    Next i

    If boxCount = 0 Then Exit Sub

    For i = oSlide.Shapes.count To 1 Step -1
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo FAIL

        If IsDuplicateGeneratedArtifactCandidate(shp, nm) Then
            If ShapeBBoxMatchesAny(shp, l, t, r, b, boxCount, 0.35) Then
                On Error Resume Next
                SetShapeLocked shp, False
                shp.Delete
                On Error GoTo FAIL
            End If
        End If
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub RemoveDuplicateGeneratedArtifactsForAllOutputs(ByVal oSlide As Slide)
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim regionName As String

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        regionName = ""

        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo FAIL

        If nm Like "OUT_GROUP_R_*" Then
            regionName = Mid$(nm, Len("OUT_GROUP_") + 1)
        ElseIf nm Like "OUT_R_*_*" Then
            regionName = Mid$(nm, 5, InStrRev(nm, "_") - 5)
        End If

        If Len(regionName) > 0 Then
            RemoveDuplicateGeneratedArtifactsForRegion oSlide, regionName
        End If
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub CollectGeneratedOutputBBoxes(ByVal shp As Shape, _
                                         ByRef l() As Double, _
                                         ByRef t() As Double, _
                                         ByRef r() As Double, _
                                         ByRef b() As Double, _
                                         ByRef boxCount As Long)
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Sub

    If shp.Type = msoGroup Then
        Dim gi As Long
        For gi = 1 To shp.GroupItems.count
            CollectGeneratedOutputBBoxes shp.GroupItems(gi), l, t, r, b, boxCount
        Next gi
        Exit Sub
    End If

    If shp.Width <= 0 Or shp.Height <= 0 Then Exit Sub

    If boxCount > UBound(l) Then
        ReDim Preserve l(0 To UBound(l) + 200)
        ReDim Preserve t(0 To UBound(t) + 200)
        ReDim Preserve r(0 To UBound(r) + 200)
        ReDim Preserve b(0 To UBound(b) + 200)
    End If

    l(boxCount) = shp.Left
    t(boxCount) = shp.Top
    r(boxCount) = shp.Left + shp.Width
    b(boxCount) = shp.Top + shp.Height
    boxCount = boxCount + 1
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Function IsDuplicateGeneratedArtifactCandidate(ByVal shp As Shape, ByVal shapeName As String) As Boolean
    If shp Is Nothing Then Exit Function
    If shp.Type = msoGroup Then Exit Function
    If Len(shapeName) = 0 Then Exit Function

    If shapeName Like "OUT_*" Then Exit Function
    If shapeName Like "R_*" Then Exit Function
    If shapeName Like "H_*" Then Exit Function
    If shapeName Like "V_*" Then Exit Function
    If shapeName Like "X_*" Then Exit Function

    IsDuplicateGeneratedArtifactCandidate = (shapeName Like "Freeform *" Or _
                                             shapeName Like "Rectangle *")
End Function

Private Function ShapeBBoxMatchesAny(ByVal shp As Shape, _
                                     ByRef l() As Double, _
                                     ByRef t() As Double, _
                                     ByRef r() As Double, _
                                     ByRef b() As Double, _
                                     ByVal boxCount As Long, _
                                     ByVal tol As Double) As Boolean
    On Error GoTo FAIL

    Dim i As Long
    Dim shpL As Double
    Dim shpT As Double
    Dim shpR As Double
    Dim shpB As Double

    shpL = shp.Left
    shpT = shp.Top
    shpR = shp.Left + shp.Width
    shpB = shp.Top + shp.Height

    For i = 0 To boxCount - 1
        If Abs(shpL - l(i)) <= tol And _
           Abs(shpT - t(i)) <= tol And _
           Abs(shpR - r(i)) <= tol And _
           Abs(shpB - b(i)) <= tol Then
            ShapeBBoxMatchesAny = True
            Exit Function
        End If
    Next i
    Exit Function

FAIL:
    ShapeBBoxMatchesAny = False
    Err.Clear
End Function

Private Sub SplitOutputAroundOpenings(ByVal oSlide As Slide, _
                                      ByVal src As Shape, _
                                      ByRef openings() As Shape, _
                                      ByVal openingCount As Long, _
                                      ByVal regionName As String)
    On Error GoTo FAIL

    If openingCount = 1 Then
        If ReplaceOutputWithOpeningQuadrants(oSlide, src, openings(0), regionName) Then Exit Sub
    End If

    Const MIN_PIECE_PT As Double = 0.5

    Dim l() As Double
    Dim t() As Double
    Dim r() As Double
    Dim b() As Double
    Dim count As Long
    ReDim l(0 To 20)
    ReDim t(0 To 20)
    ReDim r(0 To 20)
    ReDim b(0 To 20)

    count = 1
    l(0) = src.Left
    t(0) = src.Top
    r(0) = src.Left + src.Width
    b(0) = src.Top + src.Height

    Dim i As Long
    For i = 0 To openingCount - 1
        SplitPiecesByOpening l, t, r, b, count, openings(i)
    Next i

    If count = 1 Then Exit Sub

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(src)

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    SetShapeLocked src, False
    src.Delete

    Dim panel As Shape
    For i = 0 To count - 1
        If r(i) - l(i) >= MIN_PIECE_PT And b(i) - t(i) >= MIN_PIECE_PT Then
            Set panel = oSlide.Shapes.AddShape(msoShapeRectangle, CSng(l(i)), CSng(t(i)), CSng(r(i) - l(i)), CSng(b(i) - t(i)))
            panel.name = "OUT_" & regionName & "_" & Format(nextIdx, "000")
            ApplyOutputPanelStyle panel, regionName
            panel.ZOrder msoBringToFront
            SetShapeLocked panel, wasLocked
            nextIdx = nextIdx + 1
        End If
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub SplitStableOutputAroundOpenings(ByVal oSlide As Slide, _
                                            ByVal src As Shape, _
                                            ByRef openings() As Shape, _
                                            ByVal openingCount As Long, _
                                            ByVal regionName As String)
    On Error GoTo FAIL

    Const MIN_PIECE_PT As Double = 0.5

    Dim i As Long
    Dim touchesOpening As Boolean
    For i = 0 To openingCount - 1
        If BBoxOverlapsShape(src, openings(i)) Then
            touchesOpening = True
            Exit For
        End If
    Next i
    If Not touchesOpening Then Exit Sub

    Dim l() As Double
    Dim t() As Double
    Dim r() As Double
    Dim b() As Double
    Dim count As Long
    ReDim l(0 To 20)
    ReDim t(0 To 20)
    ReDim r(0 To 20)
    ReDim b(0 To 20)

    count = 1
    l(0) = src.Left
    t(0) = src.Top
    r(0) = src.Left + src.Width
    b(0) = src.Top + src.Height

    For i = 0 To openingCount - 1
        SplitPiecesByOpening l, t, r, b, count, openings(i)
    Next i

    If count = 1 Then Exit Sub

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(src)

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    SetShapeLocked src, False
    src.Delete

    Dim panel As Shape
    For i = 0 To count - 1
        If r(i) - l(i) >= MIN_PIECE_PT And b(i) - t(i) >= MIN_PIECE_PT Then
            Set panel = oSlide.Shapes.AddShape(msoShapeRectangle, CSng(l(i)), CSng(t(i)), CSng(r(i) - l(i)), CSng(b(i) - t(i)))
            panel.name = "OUT_" & regionName & "_" & Format(nextIdx, "000")
            ApplyOutputPanelStyle panel, regionName
            panel.ZOrder msoBringToFront
            SetShapeLocked panel, wasLocked
            nextIdx = nextIdx + 1
        End If
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Function ReplaceOutputClusterWithOpeningQuadrants(ByVal oSlide As Slide, _
                                                          ByRef targets() As Shape, _
                                                          ByVal targetCount As Long, _
                                                          ByVal opening As Shape, _
                                                          ByVal regionName As String) As Boolean
    On Error GoTo FAIL

    Const MIN_AREA_PT As Double = 1#
    Const TOL As Double = 0.05

    If targetCount <= 0 Then Exit Function

    Dim srcL As Double
    Dim srcT As Double
    Dim srcR As Double
    Dim srcB As Double
    Dim i As Long

    srcL = targets(0).Left
    srcT = targets(0).Top
    srcR = targets(0).Left + targets(0).Width
    srcB = targets(0).Top + targets(0).Height

    For i = 1 To targetCount - 1
        srcL = MinD(srcL, targets(i).Left)
        srcT = MinD(srcT, targets(i).Top)
        srcR = MaxD(srcR, targets(i).Left + targets(i).Width)
        srcB = MaxD(srcB, targets(i).Top + targets(i).Height)
    Next i

    Dim cutL As Double
    Dim cutT As Double
    Dim cutR As Double
    Dim cutB As Double
    cutL = MaxD(srcL, opening.Left)
    cutT = MaxD(srcT, opening.Top)
    cutR = MinD(srcR, opening.Left + opening.Width)
    cutB = MinD(srcB, opening.Top + opening.Height)

    If cutR <= cutL + TOL Or cutB <= cutT + TOL Then Exit Function

    Dim wasLocked As Boolean
    wasLocked = False
    For i = 0 To targetCount - 1
        If IsShapeLocked(targets(i)) Then wasLocked = True
    Next i

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    For i = 0 To targetCount - 1
        SetShapeLocked targets(i), False
        targets(i).Delete
    Next i

    If cutL <= srcL + TOL And cutT <= srcT + TOL And cutR >= srcR - TOL And cutB >= srcB - TOL Then
        ReplaceOutputClusterWithOpeningQuadrants = True
        Exit Function
    End If

    Dim cx As Double
    Dim cy As Double
    cx = (cutL + cutR) / 2#
    cy = (cutT + cutB) / 2#

    AddOpeningQuadrantShape oSlide, regionName, nextIdx, wasLocked, _
                            srcL, srcT, cx, srcT, cx, cutT, cutL, cutT, cutL, cy, srcL, cy, MIN_AREA_PT
    AddOpeningQuadrantShape oSlide, regionName, nextIdx, wasLocked, _
                            cx, srcT, srcR, srcT, srcR, cy, cutR, cy, cutR, cutT, cx, cutT, MIN_AREA_PT
    AddOpeningQuadrantShape oSlide, regionName, nextIdx, wasLocked, _
                            cutR, cy, srcR, cy, srcR, srcB, cx, srcB, cx, cutB, cutR, cutB, MIN_AREA_PT
    AddOpeningQuadrantShape oSlide, regionName, nextIdx, wasLocked, _
                            srcL, cy, cutL, cy, cutL, cutB, cx, cutB, cx, srcB, srcL, srcB, MIN_AREA_PT

    ReplaceOutputClusterWithOpeningQuadrants = True
    Exit Function

FAIL:
    ReplaceOutputClusterWithOpeningQuadrants = False
    Err.Clear
End Function

Private Function ReplaceOutputWithOpeningQuadrants(ByVal oSlide As Slide, _
                                                   ByVal src As Shape, _
                                                   ByVal opening As Shape, _
                                                   ByVal regionName As String) As Boolean
    On Error GoTo FAIL

    If Not ShapeCanUseRectangularLocalSplit(src) Then Exit Function

    Const MIN_AREA_PT As Double = 1#
    Const TOL As Double = 0.05

    Dim srcL As Double
    Dim srcT As Double
    Dim srcR As Double
    Dim srcB As Double
    srcL = src.Left
    srcT = src.Top
    srcR = src.Left + src.Width
    srcB = src.Top + src.Height

    Dim cutL As Double
    Dim cutT As Double
    Dim cutR As Double
    Dim cutB As Double
    cutL = MaxD(srcL, opening.Left)
    cutT = MaxD(srcT, opening.Top)
    cutR = MinD(srcR, opening.Left + opening.Width)
    cutB = MinD(srcB, opening.Top + opening.Height)

    If cutR <= cutL + TOL Or cutB <= cutT + TOL Then Exit Function

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(src)

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    SetShapeLocked src, False
    src.Delete

    If cutL <= srcL + TOL And cutT <= srcT + TOL And cutR >= srcR - TOL And cutB >= srcB - TOL Then
        ReplaceOutputWithOpeningQuadrants = True
        Exit Function
    End If

    Dim cx As Double
    Dim cy As Double
    cx = (cutL + cutR) / 2#
    cy = (cutT + cutB) / 2#

    Dim made As Long
    made = 0

    made = made + AddOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, _
                                          srcL, srcT, cx, srcT, cx, cutT, cutL, cutT, cutL, cy, srcL, cy, MIN_AREA_PT)
    made = made + AddOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, _
                                          cx, srcT, srcR, srcT, srcR, cy, cutR, cy, cutR, cutT, cx, cutT, MIN_AREA_PT)
    made = made + AddOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, _
                                          cutR, cy, srcR, cy, srcR, srcB, cx, srcB, cx, cutB, cutR, cutB, MIN_AREA_PT)
    made = made + AddOpeningQuadrantShape(oSlide, regionName, nextIdx, wasLocked, _
                                          srcL, cy, cutL, cy, cutL, cutB, cx, cutB, cx, srcB, srcL, srcB, MIN_AREA_PT)

    ReplaceOutputWithOpeningQuadrants = True
    Exit Function

FAIL:
    ReplaceOutputWithOpeningQuadrants = False
    Err.Clear
End Function

Private Function AddOpeningQuadrantShape(ByVal oSlide As Slide, _
                                         ByVal regionName As String, _
                                         ByRef nextIdx As Long, _
                                         ByVal wasLocked As Boolean, _
                                         ByVal x1 As Double, ByVal y1 As Double, _
                                         ByVal x2 As Double, ByVal y2 As Double, _
                                         ByVal x3 As Double, ByVal y3 As Double, _
                                         ByVal x4 As Double, ByVal y4 As Double, _
                                         ByVal x5 As Double, ByVal y5 As Double, _
                                         ByVal x6 As Double, ByVal y6 As Double, _
                                         ByVal minAreaPt As Double) As Long
    On Error GoTo FAIL

    Dim xs() As Double
    Dim ys() As Double
    Dim pCount As Long
    ReDim xs(0 To 10)
    ReDim ys(0 To 10)
    pCount = 0

    AddPolygonPoint xs, ys, pCount, x1, y1
    AddPolygonPoint xs, ys, pCount, x2, y2
    AddPolygonPoint xs, ys, pCount, x3, y3
    AddPolygonPoint xs, ys, pCount, x4, y4
    AddPolygonPoint xs, ys, pCount, x5, y5
    AddPolygonPoint xs, ys, pCount, x6, y6

    If pCount < 3 Then Exit Function
    If Abs(PolygonSignedArea(xs, ys, pCount)) < minAreaPt Then Exit Function

    Dim panel As Shape
    Set panel = AddFreeformPolygon(oSlide, xs, ys, pCount)
    If panel Is Nothing Then Exit Function

    panel.name = "OUT_" & regionName & "_" & Format(nextIdx, "000")
    ApplyOutputPanelStyle panel, regionName
    panel.ZOrder msoBringToFront
    SetShapeLocked panel, wasLocked
    nextIdx = nextIdx + 1
    AddOpeningQuadrantShape = 1
    Exit Function

FAIL:
    AddOpeningQuadrantShape = 0
    Err.Clear
End Function

Private Sub SplitPiecesByOpening(ByRef l() As Double, _
                                 ByRef t() As Double, _
                                 ByRef r() As Double, _
                                 ByRef b() As Double, _
                                 ByRef count As Long, _
                                 ByVal opening As Shape)
    Dim oldL() As Double
    Dim oldT() As Double
    Dim oldR() As Double
    Dim oldB() As Double
    Dim oldCount As Long
    Dim i As Long

    oldCount = count
    ReDim oldL(0 To oldCount - 1)
    ReDim oldT(0 To oldCount - 1)
    ReDim oldR(0 To oldCount - 1)
    ReDim oldB(0 To oldCount - 1)

    For i = 0 To oldCount - 1
        oldL(i) = l(i)
        oldT(i) = t(i)
        oldR(i) = r(i)
        oldB(i) = b(i)
    Next i

    count = 0

    Dim openL As Double
    Dim openT As Double
    Dim openR As Double
    Dim openB As Double
    openL = opening.Left
    openT = opening.Top
    openR = opening.Left + opening.Width
    openB = opening.Top + opening.Height

    For i = 0 To oldCount - 1
        Dim iL As Double
        Dim iT As Double
        Dim iR As Double
        Dim iB As Double
        iL = MaxD(oldL(i), openL)
        iT = MaxD(oldT(i), openT)
        iR = MinD(oldR(i), openR)
        iB = MinD(oldB(i), openB)

        If iR <= iL + 0.05 Or iB <= iT + 0.05 Then
            AddRectPiece l, t, r, b, count, oldL(i), oldT(i), oldR(i), oldB(i)
        Else
            AddRectPiece l, t, r, b, count, oldL(i), oldT(i), iL, oldB(i)
            AddRectPiece l, t, r, b, count, iR, oldT(i), oldR(i), oldB(i)
            AddRectPiece l, t, r, b, count, iL, oldT(i), iR, iT
            AddRectPiece l, t, r, b, count, iL, iB, iR, oldB(i)
        End If
    Next i
End Sub

Private Sub AddRectPiece(ByRef l() As Double, _
                         ByRef t() As Double, _
                         ByRef r() As Double, _
                         ByRef b() As Double, _
                         ByRef count As Long, _
                         ByVal leftX As Double, _
                         ByVal topY As Double, _
                         ByVal rightX As Double, _
                         ByVal bottomY As Double)
    If rightX <= leftX + 0.05 Or bottomY <= topY + 0.05 Then Exit Sub

    If count > UBound(l) Then
        ReDim Preserve l(0 To UBound(l) + 20)
        ReDim Preserve t(0 To UBound(t) + 20)
        ReDim Preserve r(0 To UBound(r) + 20)
        ReDim Preserve b(0 To UBound(b) + 20)
    End If

    l(count) = leftX
    t(count) = topY
    r(count) = rightX
    b(count) = bottomY
    count = count + 1
End Sub

Private Function ShapeOverlapsAnyOpening(ByVal shp As Shape, _
                                         ByRef openings() As Shape, _
                                         ByVal openingCount As Long) As Boolean
    Dim i As Long
    For i = 0 To openingCount - 1
        If BBoxOverlapsShape(shp, openings(i)) Then
            ShapeOverlapsAnyOpening = True
            Exit Function
        End If
    Next i
End Function

Private Function BBoxOverlapsShape(ByVal a As Shape, ByVal b As Shape) As Boolean
    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim bot As Double
    l = MaxD(a.Left, b.Left)
    t = MaxD(a.Top, b.Top)
    r = MinD(a.Left + a.Width, b.Left + b.Width)
    bot = MinD(a.Top + a.Height, b.Top + b.Height)

    BBoxOverlapsShape = (r > l + 0.05 And bot > t + 0.05)
End Function

Private Function OpeningIsInsideRegion(ByVal opening As Shape, _
                                       ByVal rShp As Shape, _
                                       ByRef reg As RegionInfo) As Boolean
    On Error GoTo FAIL

    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    Dim cx As Single
    Dim cy As Single
    Dim tol As Double

    tol = EffectiveGeometryTolerance()
    l = opening.Left
    t = opening.Top
    r = opening.Left + opening.Width
    b = opening.Top + opening.Height
    cx = CSng((l + r) / 2#)
    cy = CSng((t + b) / 2#)

    If r < reg.Left - tol Or l > reg.Left + reg.Width + tol Then Exit Function
    If b < reg.Top - tol Or t > reg.Top + reg.Height + tol Then Exit Function

    If CanUseRectangularFallback(rShp) Then
        OpeningIsInsideRegion = True
    Else
        OpeningIsInsideRegion = PointInShape(cx, cy, rShp) Or _
                                PointInShape(CSng(l + tol), CSng(t + tol), rShp) Or _
                                PointInShape(CSng(r - tol), CSng(t + tol), rShp) Or _
                                PointInShape(CSng(r - tol), CSng(b - tol), rShp) Or _
                                PointInShape(CSng(l + tol), CSng(b - tol), rShp) Or _
                                PointInShape(CSng(cx), CSng(t + tol), rShp) Or _
                                PointInShape(CSng(r - tol), CSng(cy), rShp) Or _
                                PointInShape(CSng(cx), CSng(b - tol), rShp) Or _
                                PointInShape(CSng(l + tol), CSng(cy), rShp)
    End If
    Exit Function

FAIL:
    OpeningIsInsideRegion = False
    Err.Clear
End Function

Private Function RegionHasOpeningCuts(ByVal oSlide As Slide, ByVal rShp As Shape) As Boolean
    On Error GoTo FAIL

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Function

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount
    RegionHasOpeningCuts = (openingCount > 0)
    Exit Function

FAIL:
    RegionHasOpeningCuts = False
    Err.Clear
End Function

Private Function VisualMergeGeneratedRegions(ByVal oSlide As Slide, _
                                             ByRef regionNames() As String, _
                                             ByVal regionCount As Long) As Long
    On Error GoTo FAIL

    If regionCount = 0 Then Exit Function

    UngroupGeneratedOutputGroupsOnSlide oSlide

    Dim i As Long
    Dim rShp As Shape
    Dim mergedCount As Long

    For i = 0 To regionCount - 1
        If Not IsOpeningRegionName(regionNames(i)) Then
            Set rShp = FindShapeByNameInTree(oSlide.Shapes, regionNames(i))
            If Not rShp Is Nothing Then
                mergedCount = mergedCount + SafeVisualMergeRegionOutputs(oSlide, rShp, regionNames(i))
            End If
        End If
    Next i

    For i = 0 To regionCount - 1
        GroupAndLockRegionOutputs oSlide, regionNames(i)
    Next i

    VisualMergeGeneratedRegions = mergedCount
    Exit Function

FAIL:
    VisualMergeGeneratedRegions = 0
    Err.Clear
End Function

Private Function SafeVisualMergeRegionOutputs(ByVal oSlide As Slide, _
                                              ByVal rShp As Shape, _
                                              ByVal regionName As String) As Long
    On Error GoTo FAIL

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Function

    Dim sourceDividers() As DividerInfo
    Dim sourceDivCount As Long
    ReDim sourceDividers(0 To 0)
    CollectExplicitSourceDividers oSlide, reg, sourceDividers, sourceDivCount
    AppendOpeningBlockDividersForRegion oSlide, rShp, reg, sourceDividers, sourceDivCount

    Dim guard As Long
    Dim changed As Boolean

    Do
        changed = MergeOneAdjacentOutputPair(oSlide, regionName, sourceDividers, sourceDivCount)
        If changed Then SafeVisualMergeRegionOutputs = SafeVisualMergeRegionOutputs + 1
        guard = guard + 1
        If guard > 2000 Then Exit Do
    Loop While changed
    Exit Function

FAIL:
    SafeVisualMergeRegionOutputs = 0
    Err.Clear
End Function

Private Sub UngroupGeneratedOutputGroupsOnSlide(ByVal oSlide As Slide)
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim nm As String

    For i = oSlide.Shapes.count To 1 Step -1
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo FAIL

        If nm Like "OUT_GROUP_R_*" Then
            SetShapeLocked shp, False
            On Error Resume Next
            shp.Ungroup
            Err.Clear
            On Error GoTo FAIL
        End If
    Next i

    On Error Resume Next
    ActiveWindow.Selection.Unselect
    On Error GoTo 0
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub CollectGeneratedRegionNamesFromShapes(ByVal shapesColl As Object, _
                                                  ByRef regionNames() As String, _
                                                  ByRef regionCount As Long)
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape

    For i = 1 To shapesColl.count
        Set shp = shapesColl.Item(i)
        CollectGeneratedRegionNamesFromShape shp, regionNames, regionCount
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub CollectGeneratedRegionNamesFromShape(ByVal shp As Shape, _
                                                 ByRef regionNames() As String, _
                                                 ByRef regionCount As Long)
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Sub

    Dim regionName As String
    regionName = RegionNameFromOutputShape(shp)
    If Len(regionName) > 0 Then AddUniqueRegionName regionNames, regionCount, regionName

    If shp.Type = msoGroup Then
        Dim gi As Long
        For gi = 1 To shp.GroupItems.count
            CollectGeneratedRegionNamesFromShape shp.GroupItems(gi), regionNames, regionCount
        Next gi
    End If
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub AutoMergeRegionOutputsBySourceDividers(ByVal oSlide As Slide, _
                                                   ByVal rShp As Shape, _
                                                   ByVal regionName As String)
    On Error GoTo FAIL

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Sub

    Dim sourceDividers() As DividerInfo
    Dim sourceDivCount As Long
    ReDim sourceDividers(0 To 0)
    CollectExplicitSourceDividers oSlide, reg, sourceDividers, sourceDivCount
    AppendOpeningBlockDividersForRegion oSlide, rShp, reg, sourceDividers, sourceDivCount

    Dim changed As Boolean
    Dim guard As Long

    Do
        changed = MergeOneAdjacentOutputPair(oSlide, regionName, sourceDividers, sourceDivCount)
        guard = guard + 1
        If guard > 500 Then Exit Do
    Loop While changed
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub AutoUnionRegionOutputsBySourceDividers(ByVal oSlide As Slide, _
                                                   ByVal rShp As Shape, _
                                                   ByVal regionName As String)
    On Error GoTo FAIL

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Sub

    Dim sourceDividers() As DividerInfo
    Dim sourceDivCount As Long
    ReDim sourceDividers(0 To 0)
    CollectExplicitSourceDividers oSlide, reg, sourceDividers, sourceDivCount
    AppendOpeningBlockDividersForRegion oSlide, rShp, reg, sourceDividers, sourceDivCount

    Dim changed As Boolean
    Dim guard As Long

    Do
        changed = UnionOneAdjacentOutputPair(oSlide, regionName, sourceDividers, sourceDivCount)
        guard = guard + 1
        If guard > 500 Then Exit Do
    Loop While changed

    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Function UnionOneAdjacentOutputPair(ByVal oSlide As Slide, _
                                            ByVal regionName As String, _
                                            ByRef sourceDividers() As DividerInfo, _
                                            ByVal sourceDivCount As Long) As Boolean
    On Error GoTo FAIL

    Dim tol As Double
    tol = EffectiveGeometryTolerance()
    If tol < 0.5 Then tol = 0.5

    Dim i As Long
    Dim j As Long
    Dim a As Shape
    Dim b As Shape
    Dim edgeDir As String
    Dim edgePos As Double
    Dim spanStart As Double
    Dim spanEnd As Double

    For i = 1 To oSlide.Shapes.count - 1
        Set a = oSlide.Shapes(i)
        If IsUnionableRegionOutput(a, regionName) Then
            For j = i + 1 To oSlide.Shapes.count
                Set b = oSlide.Shapes(j)
                If IsUnionableRegionOutput(b, regionName) Then
                    If OutputsShareUnblockedEdge(a, b, sourceDividers, sourceDivCount, tol, edgeDir, edgePos, spanStart, spanEnd) Then
                        If UnionTwoRegionOutputs(oSlide, a, b, regionName) Then
                            UnionOneAdjacentOutputPair = True
                            Exit Function
                        End If
                    End If
                End If
            Next j
        End If
    Next i
    Exit Function

FAIL:
    UnionOneAdjacentOutputPair = False
    Err.Clear
End Function

Private Sub AppendOpeningBlockDividersForRegion(ByVal oSlide As Slide, _
                                                ByVal rShp As Shape, _
                                                ByRef reg As RegionInfo, _
                                                ByRef dividers() As DividerInfo, _
                                                ByRef divCount As Long)
    On Error GoTo FAIL

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount

    Dim i As Long
    For i = 0 To openingCount - 1
        AppendOpeningBlockDividers openings(i), dividers, divCount
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub AppendOpeningBlockDividers(ByVal opening As Shape, _
                                       ByRef dividers() As DividerInfo, _
                                       ByRef divCount As Long)
    If opening Is Nothing Then Exit Sub

    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    l = opening.Left
    t = opening.Top
    r = opening.Left + opening.Width
    b = opening.Top + opening.Height
    If r <= l Or b <= t Then Exit Sub

    AppendOpeningDivider dividers, divCount, opening.name, "V", l, l, l, t, b
    AppendOpeningDivider dividers, divCount, opening.name, "V", r, r, r, t, b
    AppendOpeningDivider dividers, divCount, opening.name, "H", t, l, r, t, t
    AppendOpeningDivider dividers, divCount, opening.name, "H", b, l, r, b, b
End Sub

Private Function IsUnionableRegionOutput(ByVal shp As Shape, ByVal regionName As String) As Boolean
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Function
    If shp.Type = msoGroup Then Exit Function
    If Not (shp.name Like "OUT_" & regionName & "_*") Then Exit Function
    If shp.Width <= 0 Or shp.Height <= 0 Then Exit Function

    IsUnionableRegionOutput = True
    Exit Function

FAIL:
    IsUnionableRegionOutput = False
    Err.Clear
End Function

Private Function OutputsShareUnblockedEdge(ByVal a As Shape, _
                                           ByVal b As Shape, _
                                           ByRef sourceDividers() As DividerInfo, _
                                           ByVal sourceDivCount As Long, _
                                           ByVal tol As Double, _
                                           ByRef edgeDir As String, _
                                           ByRef edgePos As Double, _
                                           ByRef spanStart As Double, _
                                           ByRef spanEnd As Double) As Boolean
    Dim aL As Double
    Dim aT As Double
    Dim aR As Double
    Dim aB As Double
    Dim bL As Double
    Dim bT As Double
    Dim bR As Double
    Dim bB As Double

    aL = a.Left
    aT = a.Top
    aR = a.Left + a.Width
    aB = a.Top + a.Height
    bL = b.Left
    bT = b.Top
    bR = b.Left + b.Width
    bB = b.Top + b.Height

    If Abs(aR - bL) <= tol Or Abs(bR - aL) <= tol Then
        edgeDir = "V"
        If Abs(aR - bL) <= tol Then edgePos = (aR + bL) / 2# Else edgePos = (bR + aL) / 2#
        spanStart = MaxD(aT, bT)
        spanEnd = MinD(aB, bB)
        If spanEnd > spanStart + tol Then
            If Not DividerBlocksVerticalEdge(edgePos, spanStart, spanEnd, sourceDividers, sourceDivCount, tol) Then
                OutputsShareUnblockedEdge = True
                Exit Function
            End If
        End If
    End If

    If Abs(aB - bT) <= tol Or Abs(bB - aT) <= tol Then
        edgeDir = "H"
        If Abs(aB - bT) <= tol Then edgePos = (aB + bT) / 2# Else edgePos = (bB + aT) / 2#
        spanStart = MaxD(aL, bL)
        spanEnd = MinD(aR, bR)
        If spanEnd > spanStart + tol Then
            If Not DividerBlocksHorizontalEdge(edgePos, spanStart, spanEnd, sourceDividers, sourceDivCount, tol) Then
                OutputsShareUnblockedEdge = True
                Exit Function
            End If
        End If
    End If
End Function

Private Function UnionTwoRegionOutputs(ByVal oSlide As Slide, _
                                       ByVal a As Shape, _
                                       ByVal b As Shape, _
                                       ByVal regionName As String) As Boolean
    On Error GoTo FAIL

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(a) Or IsShapeLocked(b)

    Dim mergeL As Double
    Dim mergeT As Double
    Dim mergeR As Double
    Dim mergeB As Double
    mergeL = MinD(a.Left, b.Left)
    mergeT = MinD(a.Top, b.Top)
    mergeR = MaxD(a.Left + a.Width, b.Left + b.Width)
    mergeB = MaxD(a.Top + a.Height, b.Top + b.Height)

    SetShapeLocked a, False
    SetShapeLocked b, False

    ActiveWindow.Selection.Unselect
    a.Select msoTrue
    b.Select msoFalse

    On Error Resume Next
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeUnion
    If Err.Number <> 0 Then
        Err.Clear
        Application.CommandBars.ExecuteMso "ShapesUnion"
    End If
    On Error GoTo FAIL

    DoEvents

    Dim merged As Shape
    Set merged = FindUnionResultShape(oSlide, mergeL, mergeT, mergeR, mergeB)
    If merged Is Nothing Then GoTo FAIL

    merged.name = "OUT_" & regionName & "_" & Format(NextOutputIndexForRegion(oSlide, regionName), "000")
    NormalizeMergedPanelStyle merged, MaterialColor(regionName)
    SetShapeLocked merged, wasLocked

    UnionTwoRegionOutputs = True
    Exit Function

FAIL:
    UnionTwoRegionOutputs = False
    Err.Clear
End Function

Private Function FindUnionResultShape(ByVal oSlide As Slide, _
                                      ByVal mergeL As Double, _
                                      ByVal mergeT As Double, _
                                      ByVal mergeR As Double, _
                                      ByVal mergeB As Double) As Shape
    On Error Resume Next

    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        If ActiveWindow.Selection.ShapeRange.count >= 1 Then
            Set FindUnionResultShape = ActiveWindow.Selection.ShapeRange(1)
            If Not FindUnionResultShape Is Nothing Then Exit Function
        End If
    End If

    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim bestArea As Double
    Dim area As Double
    Dim tol As Double
    tol = EffectiveGeometryTolerance()
    If tol < 2# Then tol = 2#

    For i = 1 To oSlide.Shapes.count
        Set shp = oSlide.Shapes(i)
        nm = ""
        On Error Resume Next
        nm = shp.name
        On Error GoTo FAIL

        If IsLikelyUnnamedUnionResult(nm) Then
            If Abs(shp.Left - mergeL) <= tol And _
               Abs(shp.Top - mergeT) <= tol And _
               Abs((shp.Left + shp.Width) - mergeR) <= tol And _
               Abs((shp.Top + shp.Height) - mergeB) <= tol Then
                area = shp.Width * shp.Height
                If area > bestArea Then
                    bestArea = area
                    Set FindUnionResultShape = shp
                End If
            End If
        End If
    Next i
    Exit Function

FAIL:
    Set FindUnionResultShape = Nothing
    Err.Clear
End Function

Private Function IsLikelyUnnamedUnionResult(ByVal shapeName As String) As Boolean
    Dim nm As String
    nm = UCase$(shapeName)

    If nm Like "R_*" Then Exit Function
    If nm Like "H_*" Then Exit Function
    If nm Like "V_*" Then Exit Function
    If nm Like "X_*" Then Exit Function
    If nm Like "OUT_GROUP_*" Then Exit Function
    If nm Like "TMP_*" Then Exit Function

    IsLikelyUnnamedUnionResult = True
End Function

Private Sub CollectExplicitSourceDividers(ByVal oSlide As Slide, _
                                          ByRef reg As RegionInfo, _
                                          ByRef outDividers() As DividerInfo, _
                                          ByRef outCount As Long)
    Dim flatShapes() As Shape
    Dim flatCount As Long
    ReDim flatShapes(0 To 999)
    flatCount = 0
    CollectAllShapes oSlide.Shapes, flatShapes, flatCount

    outCount = 0

    Dim regRight As Double
    Dim regBottom As Double
    regRight = reg.Left + reg.Width
    regBottom = reg.Top + reg.Height

    Dim i As Long
    Dim nm As String
    Dim shp As Shape
    Dim div As DividerInfo

    For i = 0 To flatCount - 1
        Set shp = flatShapes(i)
        nm = ""
        On Error Resume Next
        nm = shp.name
        On Error GoTo 0

        If UCase$(nm) Like "H_*" Then
            If shp.Left <= regRight And shp.Left + shp.Width >= reg.Left Then
                div.shapeName = nm
                div.direction = "H"
                div.position = shp.Top + shp.Height / 2#
                div.spanLeft = shp.Left
                div.spanRight = shp.Left + shp.Width
                div.spanTop = shp.Top
                div.spanBottom = shp.Top + shp.Height
                If div.position >= reg.Top And div.position <= regBottom Then
                    AppendExplicitDivider outDividers, outCount, div
                End If
            End If
        ElseIf UCase$(nm) Like "V_*" Then
            If shp.Top <= regBottom And shp.Top + shp.Height >= reg.Top Then
                div.shapeName = nm
                div.direction = "V"
                div.position = shp.Left + shp.Width / 2#
                div.spanLeft = shp.Left
                div.spanRight = shp.Left + shp.Width
                div.spanTop = shp.Top
                div.spanBottom = shp.Top + shp.Height
                If div.position >= reg.Left And div.position <= regRight Then
                    AppendExplicitDivider outDividers, outCount, div
                End If
            End If
        End If
    Next i
End Sub

Private Sub AppendExplicitDivider(ByRef outDividers() As DividerInfo, _
                                  ByRef outCount As Long, _
                                  ByRef div As DividerInfo)
    If outCount > UBound(outDividers) Then ReDim Preserve outDividers(0 To UBound(outDividers) + 50)
    outDividers(outCount) = div
    outCount = outCount + 1
End Sub

Private Function MergeOneAdjacentOutputPair(ByVal oSlide As Slide, _
                                            ByVal regionName As String, _
                                            ByRef sourceDividers() As DividerInfo, _
                                            ByVal sourceDivCount As Long) As Boolean
    On Error GoTo FAIL

    Dim tol As Double
    tol = EffectiveGeometryTolerance()
    If tol < 0.5 Then tol = 0.5

    Dim i As Long
    Dim j As Long
    Dim a As Shape
    Dim b As Shape
    Dim newL As Double
    Dim newT As Double
    Dim newR As Double
    Dim newB As Double

    For i = 1 To oSlide.Shapes.count - 1
        Set a = oSlide.Shapes(i)
        If IsMergeableRegionOutput(a, regionName) Then
            For j = i + 1 To oSlide.Shapes.count
                Set b = oSlide.Shapes(j)
                If IsMergeableRegionOutput(b, regionName) Then
                    If CanMergeOutputRects(a, b, sourceDividers, sourceDivCount, tol, newL, newT, newR, newB) Then
                        ReplaceTwoOutputsWithRect oSlide, a, b, regionName, newL, newT, newR, newB
                        MergeOneAdjacentOutputPair = True
                        Exit Function
                    End If
                End If
            Next j
        End If
    Next i
    Exit Function

FAIL:
    MergeOneAdjacentOutputPair = False
    Err.Clear
End Function

Private Function IsMergeableRegionOutput(ByVal shp As Shape, ByVal regionName As String) As Boolean
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Function
    If shp.Type = msoGroup Then Exit Function
    If Not (shp.name Like "OUT_" & regionName & "_*") Then Exit Function
    If Not IsNativeRectangleShape(shp) Then Exit Function
    If shp.Width <= 0 Or shp.Height <= 0 Then Exit Function

    IsMergeableRegionOutput = True
    Exit Function

FAIL:
    IsMergeableRegionOutput = False
    Err.Clear
End Function

Private Function CanMergeOutputRects(ByVal a As Shape, _
                                     ByVal b As Shape, _
                                     ByRef sourceDividers() As DividerInfo, _
                                     ByVal sourceDivCount As Long, _
                                     ByVal tol As Double, _
                                     ByRef outL As Double, _
                                     ByRef outT As Double, _
                                     ByRef outR As Double, _
                                     ByRef outB As Double) As Boolean
    Dim aL As Double
    Dim aT As Double
    Dim aR As Double
    Dim aB As Double
    Dim bL As Double
    Dim bT As Double
    Dim bR As Double
    Dim bB As Double

    aL = a.Left
    aT = a.Top
    aR = a.Left + a.Width
    aB = a.Top + a.Height
    bL = b.Left
    bT = b.Top
    bR = b.Left + b.Width
    bB = b.Top + b.Height

    ' Horizontal merge: same row, touching vertical edge.
    If Abs(aT - bT) <= tol And Abs(aB - bB) <= tol Then
        If Abs(aR - bL) <= tol Then
            If Not DividerBlocksVerticalEdge(aR, MaxD(aT, bT), MinD(aB, bB), sourceDividers, sourceDivCount, tol) Then
                outL = aL: outT = MinD(aT, bT): outR = bR: outB = MaxD(aB, bB)
                CanMergeOutputRects = True
                Exit Function
            End If
        ElseIf Abs(bR - aL) <= tol Then
            If Not DividerBlocksVerticalEdge(bR, MaxD(aT, bT), MinD(aB, bB), sourceDividers, sourceDivCount, tol) Then
                outL = bL: outT = MinD(aT, bT): outR = aR: outB = MaxD(aB, bB)
                CanMergeOutputRects = True
                Exit Function
            End If
        End If
    End If

    ' Vertical merge: same column, touching horizontal edge.
    If Abs(aL - bL) <= tol And Abs(aR - bR) <= tol Then
        If Abs(aB - bT) <= tol Then
            If Not DividerBlocksHorizontalEdge(aB, MaxD(aL, bL), MinD(aR, bR), sourceDividers, sourceDivCount, tol) Then
                outL = MinD(aL, bL): outT = aT: outR = MaxD(aR, bR): outB = bB
                CanMergeOutputRects = True
                Exit Function
            End If
        ElseIf Abs(bB - aT) <= tol Then
            If Not DividerBlocksHorizontalEdge(bB, MaxD(aL, bL), MinD(aR, bR), sourceDividers, sourceDivCount, tol) Then
                outL = MinD(aL, bL): outT = bT: outR = MaxD(aR, bR): outB = aB
                CanMergeOutputRects = True
                Exit Function
            End If
        End If
    End If
End Function

Private Sub ReplaceTwoOutputsWithRect(ByVal oSlide As Slide, _
                                      ByVal a As Shape, _
                                      ByVal b As Shape, _
                                      ByVal regionName As String, _
                                      ByVal leftX As Double, _
                                      ByVal topY As Double, _
                                      ByVal rightX As Double, _
                                      ByVal bottomY As Double)
    On Error GoTo FAIL

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(a) Or IsShapeLocked(b)

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    SetShapeLocked a, False
    SetShapeLocked b, False
    a.Delete
    b.Delete

    Dim merged As Shape
    Set merged = oSlide.Shapes.AddShape(msoShapeRectangle, CSng(leftX), CSng(topY), CSng(rightX - leftX), CSng(bottomY - topY))
    merged.name = "OUT_" & regionName & "_" & Format(nextIdx, "000")
    ApplyOutputPanelStyle merged, regionName
    merged.ZOrder msoBringToFront
    SetShapeLocked merged, wasLocked
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub AppendOpeningCut(ByVal opening As Shape, _
                             ByRef dividers() As DividerInfo, _
                             ByRef divCount As Long, _
                             ByRef excludes() As ExcludeInfo, _
                             ByRef excCount As Long)
    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double

    l = opening.Left
    t = opening.Top
    r = opening.Left + opening.Width
    b = opening.Top + opening.Height
    If r <= l Or b <= t Then Exit Sub

    AppendOpeningDivider dividers, divCount, opening.name, "V", l, l, l, t, b
    AppendOpeningDivider dividers, divCount, opening.name, "V", r, r, r, t, b
    AppendOpeningDivider dividers, divCount, opening.name, "H", t, l, r, t, t
    AppendOpeningDivider dividers, divCount, opening.name, "H", b, l, r, b, b
    AppendOpeningExclude excludes, excCount, opening.name, l, t, r, b
End Sub

Private Sub AppendOpeningDivider(ByRef dividers() As DividerInfo, _
                                 ByRef divCount As Long, _
                                 ByVal openingName As String, _
                                 ByVal direction As String, _
                                 ByVal position As Double, _
                                 ByVal spanLeft As Double, _
                                 ByVal spanRight As Double, _
                                 ByVal spanTop As Double, _
                                 ByVal spanBottom As Double)
    If divCount > UBound(dividers) Then ReDim Preserve dividers(0 To UBound(dividers) + 20)

    dividers(divCount).shapeName = openingName & "_cut_" & direction
    dividers(divCount).direction = direction
    dividers(divCount).position = position
    dividers(divCount).spanLeft = spanLeft
    dividers(divCount).spanRight = spanRight
    dividers(divCount).spanTop = spanTop
    dividers(divCount).spanBottom = spanBottom
    divCount = divCount + 1
End Sub

Private Sub AppendOpeningExclude(ByRef excludes() As ExcludeInfo, _
                                 ByRef excCount As Long, _
                                 ByVal openingName As String, _
                                 ByVal l As Double, _
                                 ByVal t As Double, _
                                 ByVal r As Double, _
                                 ByVal b As Double)
    If excCount > UBound(excludes) Then ReDim Preserve excludes(0 To UBound(excludes) + 20)

    excludes(excCount).shapeName = openingName
    excludes(excCount).Left = l
    excludes(excCount).Top = t
    excludes(excCount).RightEdge = r
    excludes(excCount).BottomEdge = b
    excCount = excCount + 1
End Sub

Private Function EffectiveGeometryTolerance() As Double
    If g_Tolerance <= 0 Then
        EffectiveGeometryTolerance = DEFAULT_GEOMETRY_TOLERANCE_PT
    Else
        EffectiveGeometryTolerance = g_Tolerance
    End If
End Function

Private Sub BuildHybridCoordinateAxes(ByRef reg As RegionInfo, _
                                      ByRef dividers() As DividerInfo, _
                                      ByVal divCount As Long, _
                                      ByVal tol As Double, _
                                      ByRef xs() As Double, _
                                      ByRef xCount As Long, _
                                      ByRef ys() As Double, _
                                      ByRef yCount As Long, _
                                      ByVal pruneDividerEndpoints As Boolean)
    Dim cap As Long
    cap = divCount * 3 + 4
    ReDim xs(0 To cap)
    ReDim ys(0 To cap)
    xCount = 0
    yCount = 0

    AddHybridCoord xs, xCount, reg.Left, tol
    AddHybridCoord xs, xCount, reg.Left + reg.Width, tol
    AddHybridCoord ys, yCount, reg.Top, tol
    AddHybridCoord ys, yCount, reg.Top + reg.Height, tol

    Dim i As Long
    For i = 0 To divCount - 1
        If dividers(i).direction = "H" Then
            AddHybridCoord ys, yCount, dividers(i).position, tol
            AddDenseAwareEndpointCoord reg, dividers, divCount, i, True, True, pruneDividerEndpoints, tol, xs, xCount, ys, yCount
            AddDenseAwareEndpointCoord reg, dividers, divCount, i, True, False, pruneDividerEndpoints, tol, xs, xCount, ys, yCount
        ElseIf dividers(i).direction = "V" Then
            AddHybridCoord xs, xCount, dividers(i).position, tol
            AddDenseAwareEndpointCoord reg, dividers, divCount, i, False, True, pruneDividerEndpoints, tol, xs, xCount, ys, yCount
            AddDenseAwareEndpointCoord reg, dividers, divCount, i, False, False, pruneDividerEndpoints, tol, xs, xCount, ys, yCount
        End If
    Next i

    SortDoubleArray xs, xCount
    SortDoubleArray ys, yCount
    MergeNearby xs, xCount, tol
    MergeNearby ys, yCount, tol
End Sub

Private Sub AddDenseAwareEndpointCoord(ByRef reg As RegionInfo, _
                                       ByRef dividers() As DividerInfo, _
                                       ByVal divCount As Long, _
                                       ByVal dividerIndex As Long, _
                                       ByVal isHorizontalDivider As Boolean, _
                                       ByVal isStartEndpoint As Boolean, _
                                       ByVal pruneDividerEndpoints As Boolean, _
                                       ByVal tol As Double, _
                                       ByRef xs() As Double, _
                                       ByRef xCount As Long, _
                                       ByRef ys() As Double, _
                                       ByRef yCount As Long)
    Dim endpointValue As Double

    If isHorizontalDivider Then
        If isStartEndpoint Then
            endpointValue = ClampD(dividers(dividerIndex).spanLeft, reg.Left, reg.Left + reg.Width)
        Else
            endpointValue = ClampD(dividers(dividerIndex).spanRight, reg.Left, reg.Left + reg.Width)
        End If

        If ShouldKeepDividerEndpoint(reg, dividers, divCount, dividerIndex, endpointValue, dividers(dividerIndex).position, pruneDividerEndpoints, tol) Then
            AddHybridCoord xs, xCount, endpointValue, tol
        End If
    Else
        If isStartEndpoint Then
            endpointValue = ClampD(dividers(dividerIndex).spanTop, reg.Top, reg.Top + reg.Height)
        Else
            endpointValue = ClampD(dividers(dividerIndex).spanBottom, reg.Top, reg.Top + reg.Height)
        End If

        If ShouldKeepDividerEndpoint(reg, dividers, divCount, dividerIndex, dividers(dividerIndex).position, endpointValue, pruneDividerEndpoints, tol) Then
            AddHybridCoord ys, yCount, endpointValue, tol
        End If
    End If
End Sub

Private Function ShouldKeepDividerEndpoint(ByRef reg As RegionInfo, _
                                           ByRef dividers() As DividerInfo, _
                                           ByVal divCount As Long, _
                                           ByVal dividerIndex As Long, _
                                           ByVal endpointX As Double, _
                                           ByVal endpointY As Double, _
                                           ByVal pruneDividerEndpoints As Boolean, _
                                           ByVal tol As Double) As Boolean
    If Not pruneDividerEndpoints Then
        ShouldKeepDividerEndpoint = True
        Exit Function
    End If

    If IsOpeningCutDividerName(dividers(dividerIndex).shapeName) Then
        ShouldKeepDividerEndpoint = True
        Exit Function
    End If

    If dividers(dividerIndex).direction = "H" Then
        If endpointX <= reg.Left + tol Or endpointX >= reg.Left + reg.Width - tol Then Exit Function
    ElseIf dividers(dividerIndex).direction = "V" Then
        If endpointY <= reg.Top + tol Or endpointY >= reg.Top + reg.Height - tol Then Exit Function
    End If

    ShouldKeepDividerEndpoint = DividerEndpointTouchesPerpendicular(dividers, divCount, dividerIndex, endpointX, endpointY, tol)
End Function

Private Function DividerEndpointTouchesPerpendicular(ByRef dividers() As DividerInfo, _
                                                     ByVal divCount As Long, _
                                                     ByVal dividerIndex As Long, _
                                                     ByVal endpointX As Double, _
                                                     ByVal endpointY As Double, _
                                                     ByVal tol As Double) As Boolean
    Dim i As Long
    For i = 0 To divCount - 1
        If i <> dividerIndex Then
            If dividers(dividerIndex).direction = "H" Then
                If dividers(i).direction = "V" Then
                    If Abs(dividers(i).position - endpointX) <= tol Then
                        If DividerSpanCoversPoint(dividers(i).spanTop, dividers(i).spanBottom, endpointY, tol) Then
                            DividerEndpointTouchesPerpendicular = True
                            Exit Function
                        End If
                    End If
                End If
            ElseIf dividers(dividerIndex).direction = "V" Then
                If dividers(i).direction = "H" Then
                    If Abs(dividers(i).position - endpointY) <= tol Then
                        If DividerSpanCoversPoint(dividers(i).spanLeft, dividers(i).spanRight, endpointX, tol) Then
                            DividerEndpointTouchesPerpendicular = True
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next i
End Function

Private Sub AddHybridCoord(ByRef arr() As Double, ByRef count As Long, ByVal value As Double, ByVal tol As Double)
    Dim i As Long
    For i = 0 To count - 1
        If Abs(arr(i) - value) <= tol Then Exit Sub
    Next i

    If count > UBound(arr) Then ReDim Preserve arr(0 To UBound(arr) + 50)
    arr(count) = value
    count = count + 1
End Sub

Private Function ClampD(ByVal value As Double, ByVal minValue As Double, ByVal maxValue As Double) As Double
    If value < minValue Then
        ClampD = minValue
    ElseIf value > maxValue Then
        ClampD = maxValue
    Else
        ClampD = value
    End If
End Function

Private Sub BuildHybridAtoms(ByRef xs() As Double, _
                             ByVal xCount As Long, _
                             ByRef ys() As Double, _
                             ByVal yCount As Long, _
                             ByVal rShp As Shape, _
                             ByRef excludes() As ExcludeInfo, _
                             ByVal excCount As Long, _
                             ByRef active() As Boolean)
    Dim r As Long
    Dim c As Long
    Dim cellL As Double
    Dim cellT As Double
    Dim cellW As Double
    Dim cellH As Double

    For r = 0 To yCount - 2
        For c = 0 To xCount - 2
            cellL = xs(c)
            cellT = ys(r)
            cellW = xs(c + 1) - xs(c)
            cellH = ys(r + 1) - ys(r)

            If cellW < HYBRID_MIN_ATOM_PT Or cellH < HYBRID_MIN_ATOM_PT Then GoTo NextAtom
            If IsExcluded(cellL, cellT, cellW, cellH, excludes, excCount) Then GoTo NextAtom

            active(r, c) = RectMayIntersectShape(cellL, cellT, cellL + cellW, cellT + cellH, rShp)

NextAtom:
        Next c
    Next r
End Sub

Private Function RectMayIntersectShape(ByVal leftX As Double, _
                                       ByVal topY As Double, _
                                       ByVal rightX As Double, _
                                       ByVal bottomY As Double, _
                                       ByVal shp As Shape) As Boolean
    Dim cx As Single
    Dim cy As Single
    cx = CSng((leftX + rightX) / 2#)
    cy = CSng((topY + bottomY) / 2#)

    RectMayIntersectShape = PointInShape(cx, cy, shp) Or _
                            PointInShape(CSng(leftX), CSng(topY), shp) Or _
                            PointInShape(CSng(rightX), CSng(topY), shp) Or _
                            PointInShape(CSng(rightX), CSng(bottomY), shp) Or _
                            PointInShape(CSng(leftX), CSng(bottomY), shp)
End Function

Private Function AppendHybridBaseCellOutputs(ByVal oSlide As Slide, _
                                             ByRef xs() As Double, _
                                             ByVal xCount As Long, _
                                             ByRef ys() As Double, _
                                             ByVal yCount As Long, _
                                             ByRef active() As Boolean, _
                                             ByVal rShp As Shape, _
                                             ByVal regionName As String, _
                                             ByVal startIdx As Long, _
                                             ByRef openings() As Shape, _
                                             ByVal openingCount As Long) As Long
    On Error GoTo FAIL

    Dim dbgTarget As Boolean
    dbgTarget = IsDebugTargetRegion(regionName)

    Dim clipX() As Double
    Dim clipY() As Double
    Dim clipCount As Long
    If Not GetShapePolygonPoints(rShp, clipX, clipY, clipCount) Then
        If dbgTarget Then DebugTargetLog "CLIP_SETUP failed: GetShapePolygonPoints returned False"
        Exit Function
    End If
    If dbgTarget Then DebugTargetLog "CLIP_SETUP boundaryPoints=" & clipCount & " orientation=" & DebugPolygonOrientation(clipX, clipY, clipCount)

    Dim r As Long
    Dim c As Long
    Dim outIdx As Long
    Dim panel As Shape
    Dim px() As Double
    Dim py() As Double
    Dim pCount As Long
    Dim dbgCandidateCount As Long
    Dim dbgInsideRectCount As Long
    Dim dbgClipAttemptCount As Long
    Dim dbgClipSuccessCount As Long
    Dim dbgClipFailCount As Long
    Dim dbgClipSmallAreaCount As Long
    Dim dbgPanelBeforeSubtractCount As Long
    Dim dbgSubtractNullCount As Long
    Dim dbgTooSmallAfterSubtractCount As Long
    Dim dbgFinalOutputCount As Long

    outIdx = startIdx

    For r = 0 To yCount - 2
        For c = 0 To xCount - 2
            If active(r, c) Then
                If dbgTarget Then dbgCandidateCount = dbgCandidateCount + 1
                Set panel = Nothing

                If RectFullyInsideShape(xs(c), ys(r), xs(c + 1), ys(r + 1), rShp) Then
                    If dbgTarget Then dbgInsideRectCount = dbgInsideRectCount + 1
                    If dbgTarget Then DebugTargetLog "BASE_PANEL_CREATE_START cell=" & r & "," & c & " type=RECT"
                    Set panel = oSlide.Shapes.AddShape( _
                        msoShapeRectangle, _
                        CSng(xs(c)), _
                        CSng(ys(r)), _
                        CSng(xs(c + 1) - xs(c)), _
                        CSng(ys(r + 1) - ys(r)))
                    If dbgTarget Then
                        If IsShapeStillPresent(panel) Then
                            DebugTargetLog "BASE_PANEL_CREATE_OK cell=" & r & "," & c & " type=RECT"
                        Else
                            DebugTargetLog "BASE_PANEL_CREATE_FAIL cell=" & r & "," & c & " type=RECT"
                        End If
                    End If
                Else
                    If dbgTarget Then dbgClipAttemptCount = dbgClipAttemptCount + 1
                    If ClipCellByShapePreferred(xs(c), ys(r), xs(c + 1), ys(r + 1), clipX, clipY, clipCount, px, py, pCount) Then
                        Dim clipArea As Double
                        clipArea = Abs(PolygonSignedArea(px, py, pCount))
                        If clipArea >= HYBRID_MIN_CLIPPED_AREA Then
                            If dbgTarget Then dbgClipSuccessCount = dbgClipSuccessCount + 1
                            If dbgTarget Then DebugTargetLog "BASE_PANEL_CREATE_START cell=" & r & "," & c & " type=FREEFORM"
                            Set panel = AddFreeformPolygon(oSlide, px, py, pCount)
                            If dbgTarget Then
                                If IsShapeStillPresent(panel) Then
                                    DebugTargetLog "BASE_PANEL_CREATE_OK cell=" & r & "," & c & " type=FREEFORM"
                                Else
                                    DebugTargetLog "BASE_PANEL_CREATE_FAIL cell=" & r & "," & c & " type=FREEFORM"
                                End If
                            End If
                        Else
                            If dbgTarget Then dbgClipSmallAreaCount = dbgClipSmallAreaCount + 1
                        End If
                    Else
                        If dbgTarget Then dbgClipFailCount = dbgClipFailCount + 1
                    End If
                End If

                If IsShapeStillPresent(panel) Then
                    If dbgTarget Then dbgPanelBeforeSubtractCount = dbgPanelBeforeSubtractCount + 1
                    If dbgTarget Then DebugTargetLog "SUBTRACT_START cell=" & r & "," & c
                    Set panel = SubtractLocalOpeningsFromGeneratedShape(oSlide, panel, openings, openingCount)
                    If dbgTarget Then
                        If IsShapeStillPresent(panel) Then
                            DebugTargetLog "SUBTRACT_DONE cell=" & r & "," & c
                        Else
                            DebugTargetLog "SUBTRACT_DONE_NULL_OR_INVALID cell=" & r & "," & c
                        End If
                    End If
                    If IsShapeStillPresent(panel) Then
                        If panel.Width * panel.Height >= HYBRID_MIN_CLIPPED_AREA Then
                            If dbgTarget Then DebugTargetLog "STYLE_START cell=" & r & "," & c
                            panel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
                            ApplyOutputPanelStyle panel, regionName
                            If dbgTarget Then DebugTargetLog "STYLE_DONE cell=" & r & "," & c
                            If dbgTarget Then DebugTargetLog "LOCK_GROUP_SKIPPED cell=" & r & "," & c
                            panel.ZOrder msoBringToFront
                            If dbgTarget Then DebugTargetLog "ZORDER_DONE cell=" & r & "," & c
                            outIdx = outIdx + 1
                            If dbgTarget Then dbgFinalOutputCount = dbgFinalOutputCount + 1
                        Else
                            If dbgTarget Then dbgTooSmallAfterSubtractCount = dbgTooSmallAfterSubtractCount + 1
                        End If
                    Else
                        If dbgTarget Then dbgSubtractNullCount = dbgSubtractNullCount + 1
                        If dbgTarget Then DebugTargetLog "PANEL_MISSING_AFTER_SUBTRACT cell=" & r & "," & c
                    End If
                Else
                    If dbgTarget Then DebugTargetLog "PANEL_MISSING_BEFORE_SUBTRACT cell=" & r & "," & c
                End If
            End If
        Next c
    Next r

    AppendHybridBaseCellOutputs = outIdx - startIdx
    If dbgTarget Then
        DebugTargetLog "CLIPPING_SUMMARY candidatesBeforeClip=" & dbgCandidateCount & _
                       " insideRectNoClip=" & dbgInsideRectCount & _
                       " clipAttempts=" & dbgClipAttemptCount & _
                       " clipSuccess=" & dbgClipSuccessCount & _
                       " clipFail=" & dbgClipFailCount & _
                       " clipSmallArea=" & dbgClipSmallAreaCount & _
                       " postClipPanels=" & dbgPanelBeforeSubtractCount & _
                       " subtractNull=" & dbgSubtractNullCount & _
                       " tooSmallAfterSubtract=" & dbgTooSmallAfterSubtractCount & _
                       " finalOutputs=" & dbgFinalOutputCount
    End If
    Exit Function

FAIL:
    If IsDebugTargetRegion(regionName) Then DebugTargetLog "APPEND_BASE_CELL_ERROR " & Err.Number & " " & Err.Description
    AppendHybridBaseCellOutputs = 0
    Err.Clear
End Function

Private Function IsShapeStillPresent(ByVal shp As Shape) As Boolean
    On Error Resume Next
    If shp Is Nothing Then
        IsShapeStillPresent = False
        Exit Function
    End If

    Dim sentinel As Double
    sentinel = shp.Left
    IsShapeStillPresent = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Function SubtractLocalOpeningsFromGeneratedShape(ByVal oSlide As Slide, _
                                                         ByVal baseShape As Shape, _
                                                         ByRef openings() As Shape, _
                                                         ByVal openingCount As Long) As Shape
    On Error GoTo FAIL

    Set SubtractLocalOpeningsFromGeneratedShape = baseShape
    If baseShape Is Nothing Then Exit Function
    If openingCount = 0 Then Exit Function

    Dim i As Long
    Dim currentShape As Shape
    Set currentShape = baseShape

    For i = 0 To openingCount - 1
        If Not currentShape Is Nothing Then
            If ShapeBBoxOverlapsOpeningInterior(currentShape, openings(i)) Then
                Set currentShape = SubtractOpeningRectFromShape(oSlide, currentShape, openings(i))
            End If
        End If
    Next i

    If Not currentShape Is Nothing Then Set SubtractLocalOpeningsFromGeneratedShape = currentShape
    Exit Function

FAIL:
    Set SubtractLocalOpeningsFromGeneratedShape = baseShape
    Err.Clear
End Function

Private Function ShapeBBoxOverlapsOpeningInterior(ByVal baseShape As Shape, ByVal opening As Shape) As Boolean
    On Error GoTo FAIL

    If baseShape Is Nothing Or opening Is Nothing Then Exit Function
    If baseShape.Width <= 0 Or baseShape.Height <= 0 Then Exit Function
    If opening.Width <= 0 Or opening.Height <= 0 Then Exit Function

    ShapeBBoxOverlapsOpeningInterior = RectsOverlap(baseShape.Left, _
                                                    baseShape.Top, _
                                                    baseShape.Left + baseShape.Width, _
                                                    baseShape.Top + baseShape.Height, _
                                                    opening.Left, _
                                                    opening.Top, _
                                                    opening.Left + opening.Width, _
                                                    opening.Top + opening.Height)
    Exit Function

FAIL:
    ShapeBBoxOverlapsOpeningInterior = False
    Err.Clear
End Function

Private Sub AddOpeningTopologyAxes(ByRef reg As RegionInfo, _
                                   ByRef openings() As Shape, _
                                   ByVal openingCount As Long, _
                                   ByVal tol As Double, _
                                   ByRef xs() As Double, _
                                   ByRef xCount As Long, _
                                   ByRef ys() As Double, _
                                   ByRef yCount As Long)
    Dim i As Long
    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    Dim regR As Double
    Dim regB As Double

    regR = reg.Left + reg.Width
    regB = reg.Top + reg.Height

    For i = 0 To openingCount - 1
        l = openings(i).Left
        t = openings(i).Top
        r = openings(i).Left + openings(i).Width
        b = openings(i).Top + openings(i).Height

        If r < reg.Left - tol Or l > regR + tol Then GoTo NextOpeningAxis
        If b < reg.Top - tol Or t > regB + tol Then GoTo NextOpeningAxis

        l = ClampD(l, reg.Left, regR)
        r = ClampD(r, reg.Left, regR)
        t = ClampD(t, reg.Top, regB)
        b = ClampD(b, reg.Top, regB)

        AddHybridCoord xs, xCount, l, tol
        AddHybridCoord xs, xCount, r, tol
        AddHybridCoord ys, yCount, t, tol
        AddHybridCoord ys, yCount, b, tol
NextOpeningAxis:
    Next i

    SortDoubleArray xs, xCount
    SortDoubleArray ys, yCount
    MergeNearby xs, xCount, tol
    MergeNearby ys, yCount, tol
End Sub

Private Sub ApplyOpeningVoidsToAtoms(ByRef xs() As Double, _
                                     ByVal xCount As Long, _
                                     ByRef ys() As Double, _
                                     ByVal yCount As Long, _
                                     ByRef active() As Boolean, _
                                     ByRef openings() As Shape, _
                                     ByVal openingCount As Long, _
                                     ByVal tol As Double)
    If openingCount = 0 Then Exit Sub

    Dim r As Long
    Dim c As Long
    Dim i As Long
    Dim cx As Double
    Dim cy As Double
    Dim openL As Double
    Dim openT As Double
    Dim openR As Double
    Dim openB As Double

    For r = 0 To yCount - 2
        For c = 0 To xCount - 2
            If active(r, c) Then
                cx = (xs(c) + xs(c + 1)) / 2#
                cy = (ys(r) + ys(r + 1)) / 2#

                For i = 0 To openingCount - 1
                    openL = openings(i).Left
                    openT = openings(i).Top
                    openR = openings(i).Left + openings(i).Width
                    openB = openings(i).Top + openings(i).Height

                    If cx > openL + tol And cx < openR - tol And cy > openT + tol And cy < openB - tol Then
                        active(r, c) = False
                        Exit For
                    End If
                Next i
            End If
        Next c
    Next r
End Sub

Private Function AppendHybridRestoredTopologyOutputs(ByVal oSlide As Slide, _
                                                     ByRef xs() As Double, _
                                                     ByVal xCount As Long, _
                                                     ByRef ys() As Double, _
                                                     ByVal yCount As Long, _
                                                     ByRef active() As Boolean, _
                                                     ByRef dividers() As DividerInfo, _
                                                     ByVal divCount As Long, _
                                                     ByVal tol As Double, _
                                                     ByVal rShp As Shape, _
                                                     ByVal regionName As String, _
                                                     ByVal startIdx As Long) As Long
    On Error GoTo FAIL

    Dim rowCount As Long
    Dim colCount As Long
    rowCount = yCount - 1
    colCount = xCount - 1
    If rowCount <= 0 Or colCount <= 0 Then Exit Function

    Dim comp() As Long
    ReDim comp(0 To rowCount - 1, 0 To colCount - 1)

    Dim comps() As HybridComponent
    Dim compCount As Long
    FindHybridComponents xs, xCount, ys, yCount, dividers, divCount, tol, active, comp, comps, compCount
    If compCount = 0 Then Exit Function

    Dim clipX() As Double
    Dim clipY() As Double
    Dim clipCount As Long
    If Not GetShapePolygonPoints(rShp, clipX, clipY, clipCount) Then Exit Function

    Dim i As Long
    Dim outIdx As Long
    Dim added As Long
    outIdx = startIdx

    For i = 1 To compCount
        added = added + AddRestoredTopologyComponentOutput(oSlide, xs, ys, comp, comps(i), i, clipX, clipY, clipCount, rShp, regionName, outIdx)
    Next i

    AppendHybridRestoredTopologyOutputs = added
    Exit Function

FAIL:
    AppendHybridRestoredTopologyOutputs = 0
    Err.Clear
End Function

Private Function AddRestoredTopologyComponentOutput(ByVal oSlide As Slide, _
                                                    ByRef xs() As Double, _
                                                    ByRef ys() As Double, _
                                                    ByRef comp() As Long, _
                                                    ByRef info As HybridComponent, _
                                                    ByVal compId As Long, _
                                                    ByRef clipX() As Double, _
                                                    ByRef clipY() As Double, _
                                                    ByVal clipCount As Long, _
                                                    ByVal rShp As Shape, _
                                                    ByVal regionName As String, _
                                                    ByRef outIdx As Long) As Long
    On Error GoTo FAIL

    Dim outlineX() As Double
    Dim outlineY() As Double
    Dim outlineCount As Long
    Dim outX() As Double
    Dim outY() As Double
    Dim outCount As Long
    Dim panel As Shape

    If BuildComponentOutlinePolygon(xs, ys, comp, info, compId, True, outlineX, outlineY, outlineCount) Then
        If ComponentNeedsRegionClip(xs, ys, comp, info, compId, rShp) Then
            If PolygonIsConvex(clipX, clipY, clipCount) Then
                If ClipPolygonByConvexPolygon(outlineX, outlineY, outlineCount, clipX, clipY, clipCount, outX, outY, outCount) Then
                    Set panel = AddFreeformPolygon(oSlide, outX, outY, outCount)
                End If
            End If
        Else
            Set panel = AddFreeformPolygon(oSlide, outlineX, outlineY, outlineCount)
        End If
    End If

    If Not panel Is Nothing Then
        panel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
        ApplyOutputPanelStyle panel, regionName
        panel.ZOrder msoBringToFront
        outIdx = outIdx + 1
        AddRestoredTopologyComponentOutput = 1
        Exit Function
    End If

    AddRestoredTopologyComponentOutput = AddRestoredTopologyComponentCells(oSlide, xs, ys, comp, info, compId, clipX, clipY, clipCount, rShp, regionName, outIdx)
    Exit Function

FAIL:
    AddRestoredTopologyComponentOutput = 0
    Err.Clear
End Function

Private Function AddRestoredTopologyComponentCells(ByVal oSlide As Slide, _
                                                   ByRef xs() As Double, _
                                                   ByRef ys() As Double, _
                                                   ByRef comp() As Long, _
                                                   ByRef info As HybridComponent, _
                                                   ByVal compId As Long, _
                                                   ByRef clipX() As Double, _
                                                   ByRef clipY() As Double, _
                                                   ByVal clipCount As Long, _
                                                   ByVal rShp As Shape, _
                                                   ByVal regionName As String, _
                                                   ByRef outIdx As Long) As Long
    On Error GoTo FAIL

    Dim r As Long
    Dim c As Long
    Dim panel As Shape
    Dim px() As Double
    Dim py() As Double
    Dim pCount As Long
    Dim added As Long

    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then
                Set panel = Nothing
                If RectFullyInsideShape(xs(c), ys(r), xs(c + 1), ys(r + 1), rShp) Then
                    Set panel = oSlide.Shapes.AddShape( _
                        msoShapeRectangle, _
                        CSng(xs(c)), _
                        CSng(ys(r)), _
                        CSng(xs(c + 1) - xs(c)), _
                        CSng(ys(r + 1) - ys(r)))
                ElseIf ClipCellByShapePreferred(xs(c), ys(r), xs(c + 1), ys(r + 1), clipX, clipY, clipCount, px, py, pCount) Then
                    If Abs(PolygonSignedArea(px, py, pCount)) >= HYBRID_MIN_CLIPPED_AREA Then
                        Set panel = AddFreeformPolygon(oSlide, px, py, pCount)
                    End If
                End If

                If Not panel Is Nothing Then
                    panel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
                    ApplyOutputPanelStyle panel, regionName
                    panel.ZOrder msoBringToFront
                    outIdx = outIdx + 1
                    added = added + 1
                End If
            End If
        Next c
    Next r

    AddRestoredTopologyComponentCells = added
    Exit Function

FAIL:
    AddRestoredTopologyComponentCells = 0
    Err.Clear
End Function

Private Function AppendHybridTopologyCellOutputs(ByVal oSlide As Slide, _
                                                 ByRef xs() As Double, _
                                                 ByVal xCount As Long, _
                                                 ByRef ys() As Double, _
                                                 ByVal yCount As Long, _
                                                 ByRef active() As Boolean, _
                                                 ByVal rShp As Shape, _
                                                 ByVal regionName As String, _
                                                 ByVal startIdx As Long, _
                                                 ByRef openings() As Shape, _
                                                 ByVal openingCount As Long) As Long
    On Error GoTo FAIL

    Dim clipX() As Double
    Dim clipY() As Double
    Dim clipCount As Long
    If Not GetShapePolygonPoints(rShp, clipX, clipY, clipCount) Then Exit Function

    Dim r As Long
    Dim c As Long
    Dim outIdx As Long
    Dim panel As Shape
    Dim px() As Double
    Dim py() As Double
    Dim pCount As Long
    Dim pieceL() As Double
    Dim pieceT() As Double
    Dim pieceR() As Double
    Dim pieceB() As Double
    Dim pieceCount As Long
    Dim pieceIdx As Long
    Dim openIdx As Long

    outIdx = startIdx

    For r = 0 To yCount - 2
        For c = 0 To xCount - 2
            If active(r, c) Then
                ReDim pieceL(0 To 20)
                ReDim pieceT(0 To 20)
                ReDim pieceR(0 To 20)
                ReDim pieceB(0 To 20)
                pieceCount = 0
                AddRectPiece pieceL, pieceT, pieceR, pieceB, pieceCount, xs(c), ys(r), xs(c + 1), ys(r + 1)

                For openIdx = 0 To openingCount - 1
                    If pieceCount > 0 Then SplitPiecesByOpening pieceL, pieceT, pieceR, pieceB, pieceCount, openings(openIdx)
                Next openIdx

                For pieceIdx = 0 To pieceCount - 1
                    Set panel = Nothing

                    If RectFullyInsideShape(pieceL(pieceIdx), pieceT(pieceIdx), pieceR(pieceIdx), pieceB(pieceIdx), rShp) Then
                        Set panel = oSlide.Shapes.AddShape( _
                            msoShapeRectangle, _
                            CSng(pieceL(pieceIdx)), _
                            CSng(pieceT(pieceIdx)), _
                            CSng(pieceR(pieceIdx) - pieceL(pieceIdx)), _
                            CSng(pieceB(pieceIdx) - pieceT(pieceIdx)))
                    ElseIf ClipCellByShapePreferred(pieceL(pieceIdx), pieceT(pieceIdx), pieceR(pieceIdx), pieceB(pieceIdx), clipX, clipY, clipCount, px, py, pCount) Then
                        If Abs(PolygonSignedArea(px, py, pCount)) >= HYBRID_MIN_CLIPPED_AREA Then
                            Set panel = AddFreeformPolygon(oSlide, px, py, pCount)
                        End If
                    End If

                    If Not panel Is Nothing Then
                        panel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
                        ApplyOutputPanelStyle panel, regionName
                        panel.ZOrder msoBringToFront
                        outIdx = outIdx + 1
                    End If
                Next pieceIdx
            End If
        Next c
    Next r

    AppendHybridTopologyCellOutputs = outIdx - startIdx
    Exit Function

FAIL:
    AppendHybridTopologyCellOutputs = 0
    Err.Clear
End Function

Private Sub FindHybridComponents(ByRef xs() As Double, _
                                 ByVal xCount As Long, _
                                 ByRef ys() As Double, _
                                 ByVal yCount As Long, _
                                 ByRef dividers() As DividerInfo, _
                                 ByVal divCount As Long, _
                                 ByVal tol As Double, _
                                 ByRef active() As Boolean, _
                                 ByRef comp() As Long, _
                                 ByRef comps() As HybridComponent, _
                                 ByRef compCount As Long)
    Dim rowCount As Long
    Dim colCount As Long
    rowCount = yCount - 1
    colCount = xCount - 1

    ReDim comps(1 To 1)
    compCount = 0

    Dim qR() As Long
    Dim qC() As Long
    ReDim qR(0 To rowCount * colCount - 1)
    ReDim qC(0 To rowCount * colCount - 1)

    Dim r As Long
    Dim c As Long
    For r = 0 To rowCount - 1
        For c = 0 To colCount - 1
            If active(r, c) And comp(r, c) = 0 Then
                compCount = compCount + 1
                ReDim Preserve comps(1 To compCount)
                comps(compCount).minRow = r
                comps(compCount).maxRow = r
                comps(compCount).minCol = c
                comps(compCount).maxCol = c
                comps(compCount).atomCount = 0

                FloodHybridComponent r, c, compCount, xs, ys, dividers, divCount, tol, _
                                     active, comp, comps(compCount), qR, qC
            End If
        Next c
    Next r
End Sub

Private Sub FloodHybridComponent(ByVal startR As Long, _
                                 ByVal startC As Long, _
                                 ByVal compId As Long, _
                                 ByRef xs() As Double, _
                                 ByRef ys() As Double, _
                                 ByRef dividers() As DividerInfo, _
                                 ByVal divCount As Long, _
                                 ByVal tol As Double, _
                                 ByRef active() As Boolean, _
                                 ByRef comp() As Long, _
                                 ByRef info As HybridComponent, _
                                 ByRef qR() As Long, _
                                 ByRef qC() As Long)
    Dim rowCount As Long
    Dim colCount As Long
    rowCount = UBound(active, 1) + 1
    colCount = UBound(active, 2) + 1

    Dim head As Long
    Dim tail As Long
    head = 0
    tail = 0
    qR(tail) = startR
    qC(tail) = startC
    tail = tail + 1
    comp(startR, startC) = compId

    Do While head < tail
        Dim r As Long
        Dim c As Long
        r = qR(head)
        c = qC(head)
        head = head + 1

        info.atomCount = info.atomCount + 1
        If r < info.minRow Then info.minRow = r
        If r > info.maxRow Then info.maxRow = r
        If c < info.minCol Then info.minCol = c
        If c > info.maxCol Then info.maxCol = c

        TryPushHybridNeighbor r, c, r - 1, c, compId, xs, ys, dividers, divCount, tol, active, comp, qR, qC, tail
        TryPushHybridNeighbor r, c, r + 1, c, compId, xs, ys, dividers, divCount, tol, active, comp, qR, qC, tail
        TryPushHybridNeighbor r, c, r, c - 1, compId, xs, ys, dividers, divCount, tol, active, comp, qR, qC, tail
        TryPushHybridNeighbor r, c, r, c + 1, compId, xs, ys, dividers, divCount, tol, active, comp, qR, qC, tail
    Loop
End Sub

Private Sub TryPushHybridNeighbor(ByVal r As Long, _
                                  ByVal c As Long, _
                                  ByVal nr As Long, _
                                  ByVal nc As Long, _
                                  ByVal compId As Long, _
                                  ByRef xs() As Double, _
                                  ByRef ys() As Double, _
                                  ByRef dividers() As DividerInfo, _
                                  ByVal divCount As Long, _
                                  ByVal tol As Double, _
                                  ByRef active() As Boolean, _
                                  ByRef comp() As Long, _
                                  ByRef qR() As Long, _
                                  ByRef qC() As Long, _
                                  ByRef tail As Long)
    If nr < 0 Or nc < 0 Then Exit Sub
    If nr > UBound(active, 1) Or nc > UBound(active, 2) Then Exit Sub
    If Not active(nr, nc) Then Exit Sub
    If comp(nr, nc) <> 0 Then Exit Sub
    If HybridDividerBlocksMove(r, c, nr, nc, xs, ys, dividers, divCount, tol) Then Exit Sub

    comp(nr, nc) = compId
    qR(tail) = nr
    qC(tail) = nc
    tail = tail + 1
End Sub

Private Function HybridDividerBlocksMove(ByVal r As Long, _
                                         ByVal c As Long, _
                                         ByVal nr As Long, _
                                         ByVal nc As Long, _
                                         ByRef xs() As Double, _
                                         ByRef ys() As Double, _
                                         ByRef dividers() As DividerInfo, _
                                         ByVal divCount As Long, _
                                         ByVal tol As Double) As Boolean
    If r = nr Then
        If nc > c Then
            HybridDividerBlocksMove = DividerBlocksVerticalEdge(xs(c + 1), ys(r), ys(r + 1), dividers, divCount, tol)
        Else
            HybridDividerBlocksMove = DividerBlocksVerticalEdge(xs(c), ys(r), ys(r + 1), dividers, divCount, tol)
        End If
    ElseIf c = nc Then
        If nr > r Then
            HybridDividerBlocksMove = DividerBlocksHorizontalEdge(ys(r + 1), xs(c), xs(c + 1), dividers, divCount, tol)
        Else
            HybridDividerBlocksMove = DividerBlocksHorizontalEdge(ys(r), xs(c), xs(c + 1), dividers, divCount, tol)
        End If
    End If
End Function

Private Function DividerBlocksVerticalEdge(ByVal xEdge As Double, _
                                           ByVal y1 As Double, _
                                           ByVal y2 As Double, _
                                           ByRef dividers() As DividerInfo, _
                                           ByVal divCount As Long, _
                                           ByVal tol As Double) As Boolean
    Dim i As Long
    For i = 0 To divCount - 1
        If IsOpeningCutDividerName(dividers(i).shapeName) Then GoTo NextVerticalDivider
        If dividers(i).direction = "V" Then
            If Abs(dividers(i).position - xEdge) <= tol Then
                If DividerSpanCoversInterval(dividers(i).spanTop, dividers(i).spanBottom, y1, y2, tol) Then
                    DividerBlocksVerticalEdge = True
                    Exit Function
                End If
            End If
        End If
NextVerticalDivider:
    Next i
End Function

Private Function DividerBlocksHorizontalEdge(ByVal yEdge As Double, _
                                             ByVal x1 As Double, _
                                             ByVal x2 As Double, _
                                             ByRef dividers() As DividerInfo, _
                                             ByVal divCount As Long, _
                                             ByVal tol As Double) As Boolean
    Dim i As Long
    For i = 0 To divCount - 1
        If IsOpeningCutDividerName(dividers(i).shapeName) Then GoTo NextHorizontalDivider
        If dividers(i).direction = "H" Then
            If Abs(dividers(i).position - yEdge) <= tol Then
                If DividerSpanCoversInterval(dividers(i).spanLeft, dividers(i).spanRight, x1, x2, tol) Then
                    DividerBlocksHorizontalEdge = True
                    Exit Function
                End If
            End If
        End If
NextHorizontalDivider:
    Next i
End Function

Private Function IsOpeningCutDividerName(ByVal dividerName As String) As Boolean
    IsOpeningCutDividerName = (InStr(1, dividerName, "_cut_", vbTextCompare) > 0)
End Function

Private Function DividerSpanCoversPoint(ByVal spanStart As Double, _
                                        ByVal spanEnd As Double, _
                                        ByVal pointValue As Double, _
                                        ByVal tol As Double) As Boolean
    Dim s1 As Double
    Dim s2 As Double

    If spanStart <= spanEnd Then
        s1 = spanStart
        s2 = spanEnd
    Else
        s1 = spanEnd
        s2 = spanStart
    End If

    DividerSpanCoversPoint = (pointValue >= s1 - tol And pointValue <= s2 + tol)
End Function

Private Function DividerSpanCoversInterval(ByVal spanStart As Double, _
                                           ByVal spanEnd As Double, _
                                           ByVal edgeStart As Double, _
                                           ByVal edgeEnd As Double, _
                                           ByVal tol As Double) As Boolean
    Dim s1 As Double
    Dim s2 As Double
    Dim e1 As Double
    Dim e2 As Double

    If spanStart <= spanEnd Then
        s1 = spanStart
        s2 = spanEnd
    Else
        s1 = spanEnd
        s2 = spanStart
    End If

    If edgeStart <= edgeEnd Then
        e1 = edgeStart
        e2 = edgeEnd
    Else
        e1 = edgeEnd
        e2 = edgeStart
    End If

    ' A divider is structural only when it reaches both sides of the current
    ' cell edge. Short drafting marks inside a cell are ignored.
    DividerSpanCoversInterval = (s1 <= e1 + tol And s2 >= e2 - tol)
End Function

Private Function BuildHybridComponentShape(ByVal oSlide As Slide, _
                                           ByRef xs() As Double, _
                                           ByRef ys() As Double, _
                                           ByRef comp() As Long, _
                                           ByRef info As HybridComponent, _
                                           ByVal compId As Long, _
                                           Optional ByVal rShp As Shape = Nothing) As Shape
    On Error GoTo FAIL

    If ComponentIsRectangular(comp, info, compId) Then
        Set BuildHybridComponentShape = oSlide.Shapes.AddShape( _
            msoShapeRectangle, _
            CSng(xs(info.minCol)), _
            CSng(ys(info.minRow)), _
            CSng(xs(info.maxCol + 1) - xs(info.minCol)), _
            CSng(ys(info.maxRow + 1) - ys(info.minRow)))
    Else
        If Not rShp Is Nothing Then
            If ComponentBBoxOverlapsAnyOpening(oSlide, rShp, xs, ys, info) Then Exit Function
        End If

        If BuildHybridComponentShape Is Nothing Then
            Set BuildHybridComponentShape = BuildExactComponentOutlineShape(oSlide, xs, ys, comp, info, compId, False)
        End If
        If BuildHybridComponentShape Is Nothing Then
            Set BuildHybridComponentShape = BuildUnionShapeFromComponent(oSlide, xs, ys, comp, info, compId)
        End If
    End If

    Exit Function

FAIL:
    Set BuildHybridComponentShape = Nothing
    Err.Clear
End Function

Private Function ComponentIsRectangular(ByRef comp() As Long, _
                                        ByRef info As HybridComponent, _
                                        ByVal compId As Long) As Boolean
    Dim r As Long
    Dim c As Long
    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) <> compId Then
                ComponentIsRectangular = False
                Exit Function
            End If
        Next c
    Next r

    ComponentIsRectangular = True
End Function

Private Function BuildUnionShapeFromComponent(ByVal oSlide As Slide, _
                                              ByRef xs() As Double, _
                                              ByRef ys() As Double, _
                                              ByRef comp() As Long, _
                                              ByRef info As HybridComponent, _
                                              ByVal compId As Long) As Shape
    On Error GoTo FAIL

    Dim r As Long
    Dim c As Long
    Dim tmp As Shape
    Dim firstSelected As Boolean
    firstSelected = False

    ActiveWindow.Selection.Unselect

    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then
                Set tmp = oSlide.Shapes.AddShape(msoShapeRectangle, _
                                                 CSng(xs(c)), _
                                                 CSng(ys(r)), _
                                                 CSng(xs(c + 1) - xs(c)), _
                                                 CSng(ys(r + 1) - ys(r)))
                tmp.name = "TMP_HYB_UNION_" & CStr(compId)
                If Not firstSelected Then
                    tmp.Select msoTrue
                    firstSelected = True
                Else
                    tmp.Select msoFalse
                End If
            End If
        Next c
    Next r

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo FAIL
    If ActiveWindow.Selection.ShapeRange.count = 1 Then
        Set BuildUnionShapeFromComponent = ActiveWindow.Selection.ShapeRange(1)
        Exit Function
    End If

    On Error Resume Next
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeUnion
    If Err.Number <> 0 Then
        Err.Clear
        Application.CommandBars.ExecuteMso "ShapesUnion"
    End If
    On Error GoTo FAIL

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo FAIL
    If ActiveWindow.Selection.ShapeRange.count <> 1 Then GoTo FAIL
    Set BuildUnionShapeFromComponent = ActiveWindow.Selection.ShapeRange(1)

    Exit Function

FAIL:
    DeleteTempHybridShapes oSlide
    Set BuildUnionShapeFromComponent = Nothing
    Err.Clear
End Function

Private Function BuildComponentOutlinePolygon(ByRef xs() As Double, _
                                              ByRef ys() As Double, _
                                              ByRef comp() As Long, _
                                              ByRef info As HybridComponent, _
                                              ByVal compId As Long, _
                                              ByVal requireSingleLoop As Boolean, _
                                              ByRef outX() As Double, _
                                              ByRef outY() As Double, _
                                              ByRef outCount As Long) As Boolean
    On Error GoTo FAIL

    Dim cellCount As Long
    cellCount = ComponentCellCount(comp, info, compId)
    If cellCount <= 0 Then Exit Function

    Dim edgeSC() As Long
    Dim edgeSR() As Long
    Dim edgeEC() As Long
    Dim edgeER() As Long
    Dim edgeCount As Long
    ReDim edgeSC(0 To cellCount * 4 + 4)
    ReDim edgeSR(0 To cellCount * 4 + 4)
    ReDim edgeEC(0 To cellCount * 4 + 4)
    ReDim edgeER(0 To cellCount * 4 + 4)

    Dim r As Long
    Dim c As Long
    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then
                If Not IsComponentCell(comp, r - 1, c, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c, r, c + 1, r
                If Not IsComponentCell(comp, r, c + 1, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c + 1, r, c + 1, r + 1
                If Not IsComponentCell(comp, r + 1, c, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c + 1, r + 1, c, r + 1
                If Not IsComponentCell(comp, r, c - 1, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c, r + 1, c, r
            End If
        Next c
    Next r

    If edgeCount < 4 Then Exit Function

    Dim used() As Boolean
    ReDim used(0 To edgeCount - 1)

    Dim loopX() As Double
    Dim loopY() As Double
    Dim loopCount As Long
    Dim bestX() As Double
    Dim bestY() As Double
    Dim bestCount As Long
    Dim bestArea As Double
    Dim loopArea As Double
    Dim loopTotal As Long
    Dim e As Long

    For e = 0 To edgeCount - 1
        If Not used(e) Then
            ReDim loopX(0 To edgeCount + 2)
            ReDim loopY(0 To edgeCount + 2)
            loopCount = 0

            If Not TraceComponentBoundaryLoop(edgeSC, edgeSR, edgeEC, edgeER, used, edgeCount, e, xs, ys, loopX, loopY, loopCount) Then Exit Function
            RemoveDuplicateClosingPoint loopX, loopY, loopCount
            RemoveCollinearPolygonPoints loopX, loopY, loopCount

            If loopCount >= 3 Then
                loopTotal = loopTotal + 1
                loopArea = Abs(PolygonSignedArea(loopX, loopY, loopCount))
                If loopArea > bestArea Then
                    bestArea = loopArea
                    bestCount = loopCount
                    CopyPolygonPoints loopX, loopY, loopCount, bestX, bestY
                End If
            End If
        End If
    Next e

    If requireSingleLoop And loopTotal <> 1 Then Exit Function
    If bestCount < 3 Or bestArea < HYBRID_MIN_CLIPPED_AREA Then Exit Function

    CopyPolygonPoints bestX, bestY, bestCount, outX, outY
    outCount = bestCount
    BuildComponentOutlinePolygon = True
    Exit Function

FAIL:
    outCount = 0
    BuildComponentOutlinePolygon = False
    Err.Clear
End Function

Private Function ClipPolygonByConvexPolygon(ByRef subjectX() As Double, _
                                            ByRef subjectY() As Double, _
                                            ByVal subjectCount As Long, _
                                            ByRef clipX() As Double, _
                                            ByRef clipY() As Double, _
                                            ByVal clipCount As Long, _
                                            ByRef outX() As Double, _
                                            ByRef outY() As Double, _
                                            ByRef outCount As Long) As Boolean
    On Error GoTo FAIL

    If subjectCount < 3 Or clipCount < 3 Then Exit Function

    CopyPolygonPoints subjectX, subjectY, subjectCount, outX, outY
    outCount = subjectCount

    Dim orient As Double
    orient = PolygonSignedArea(clipX, clipY, clipCount)

    Dim i As Long
    Dim j As Long
    For i = 0 To clipCount - 1
        j = (i + 1) Mod clipCount
        ClipSubjectByEdge outX, outY, outCount, clipX(i), clipY(i), clipX(j), clipY(j), orient
        If outCount < 3 Then Exit Function
    Next i

    RemoveDuplicateClosingPoint outX, outY, outCount
    RemoveCollinearPolygonPoints outX, outY, outCount
    ClipPolygonByConvexPolygon = (outCount >= 3 And Abs(PolygonSignedArea(outX, outY, outCount)) >= HYBRID_MIN_CLIPPED_AREA)
    Exit Function

FAIL:
    outCount = 0
    ClipPolygonByConvexPolygon = False
    Err.Clear
End Function

Private Function BuildExactComponentOutlineShape(ByVal oSlide As Slide, _
                                                 ByRef xs() As Double, _
                                                 ByRef ys() As Double, _
                                                 ByRef comp() As Long, _
                                                 ByRef info As HybridComponent, _
                                                 ByVal compId As Long, _
                                                 Optional ByVal requireSingleLoop As Boolean = True) As Shape
    On Error GoTo FAIL

    Dim cellCount As Long
    cellCount = ComponentCellCount(comp, info, compId)
    If cellCount <= 0 Then Exit Function

    Dim edgeSC() As Long
    Dim edgeSR() As Long
    Dim edgeEC() As Long
    Dim edgeER() As Long
    Dim edgeCount As Long
    ReDim edgeSC(0 To cellCount * 4 + 4)
    ReDim edgeSR(0 To cellCount * 4 + 4)
    ReDim edgeEC(0 To cellCount * 4 + 4)
    ReDim edgeER(0 To cellCount * 4 + 4)

    Dim r As Long
    Dim c As Long
    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then
                If Not IsComponentCell(comp, r - 1, c, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c, r, c + 1, r
                If Not IsComponentCell(comp, r, c + 1, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c + 1, r, c + 1, r + 1
                If Not IsComponentCell(comp, r + 1, c, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c + 1, r + 1, c, r + 1
                If Not IsComponentCell(comp, r, c - 1, compId) Then AddComponentEdge edgeSC, edgeSR, edgeEC, edgeER, edgeCount, c, r + 1, c, r
            End If
        Next c
    Next r

    If edgeCount < 4 Then Exit Function

    Dim used() As Boolean
    ReDim used(0 To edgeCount - 1)

    Dim loopX() As Double
    Dim loopY() As Double
    Dim loopCount As Long
    Dim bestX() As Double
    Dim bestY() As Double
    Dim bestCount As Long
    Dim bestArea As Double
    Dim loopArea As Double
    Dim loopTotal As Long
    Dim e As Long

    For e = 0 To edgeCount - 1
        If Not used(e) Then
            ReDim loopX(0 To edgeCount + 2)
            ReDim loopY(0 To edgeCount + 2)
            loopCount = 0

            If Not TraceComponentBoundaryLoop(edgeSC, edgeSR, edgeEC, edgeER, used, edgeCount, e, xs, ys, loopX, loopY, loopCount) Then Exit Function
            RemoveDuplicateClosingPoint loopX, loopY, loopCount
            RemoveCollinearPolygonPoints loopX, loopY, loopCount

            If loopCount >= 3 Then
                loopTotal = loopTotal + 1
                loopArea = Abs(PolygonSignedArea(loopX, loopY, loopCount))
                If loopArea > bestArea Then
                    bestArea = loopArea
                    bestCount = loopCount
                    CopyPolygonPoints loopX, loopY, loopCount, bestX, bestY
                End If
            End If
        End If
    Next e

    If requireSingleLoop And loopTotal <> 1 Then Exit Function
    If bestCount < 3 Or bestArea < HYBRID_MIN_CLIPPED_AREA Then Exit Function

    Set BuildExactComponentOutlineShape = AddFreeformPolygon(oSlide, bestX, bestY, bestCount)
    Exit Function

FAIL:
    Set BuildExactComponentOutlineShape = Nothing
    Err.Clear
End Function

Private Function IsComponentCell(ByRef comp() As Long, _
                                 ByVal r As Long, _
                                 ByVal c As Long, _
                                 ByVal compId As Long) As Boolean
    If r < LBound(comp, 1) Or r > UBound(comp, 1) Then Exit Function
    If c < LBound(comp, 2) Or c > UBound(comp, 2) Then Exit Function
    IsComponentCell = (comp(r, c) = compId)
End Function

Private Sub AddComponentEdge(ByRef edgeSC() As Long, _
                             ByRef edgeSR() As Long, _
                             ByRef edgeEC() As Long, _
                             ByRef edgeER() As Long, _
                             ByRef edgeCount As Long, _
                             ByVal sc As Long, _
                             ByVal sr As Long, _
                             ByVal ec As Long, _
                             ByVal er As Long)
    If edgeCount > UBound(edgeSC) Then
        ReDim Preserve edgeSC(0 To UBound(edgeSC) + 100)
        ReDim Preserve edgeSR(0 To UBound(edgeSR) + 100)
        ReDim Preserve edgeEC(0 To UBound(edgeEC) + 100)
        ReDim Preserve edgeER(0 To UBound(edgeER) + 100)
    End If

    edgeSC(edgeCount) = sc
    edgeSR(edgeCount) = sr
    edgeEC(edgeCount) = ec
    edgeER(edgeCount) = er
    edgeCount = edgeCount + 1
End Sub

Private Function TraceComponentBoundaryLoop(ByRef edgeSC() As Long, _
                                            ByRef edgeSR() As Long, _
                                            ByRef edgeEC() As Long, _
                                            ByRef edgeER() As Long, _
                                            ByRef used() As Boolean, _
                                            ByVal edgeCount As Long, _
                                            ByVal startEdge As Long, _
                                            ByRef xs() As Double, _
                                            ByRef ys() As Double, _
                                            ByRef loopX() As Double, _
                                            ByRef loopY() As Double, _
                                            ByRef loopCount As Long) As Boolean
    On Error GoTo FAIL

    Dim startC As Long
    Dim startR As Long
    Dim curC As Long
    Dim curR As Long
    Dim edgeIdx As Long
    Dim safety As Long

    startC = edgeSC(startEdge)
    startR = edgeSR(startEdge)
    curC = startC
    curR = startR
    edgeIdx = startEdge

    AddPolygonPoint loopX, loopY, loopCount, xs(curC), ys(curR)

    Do
        If edgeIdx < 0 Then Exit Function
        If used(edgeIdx) Then Exit Function

        used(edgeIdx) = True
        curC = edgeEC(edgeIdx)
        curR = edgeER(edgeIdx)
        AddPolygonPoint loopX, loopY, loopCount, xs(curC), ys(curR)

        If curC = startC And curR = startR Then
            TraceComponentBoundaryLoop = True
            Exit Function
        End If

        edgeIdx = FindNextComponentEdge(edgeSC, edgeSR, used, edgeCount, curC, curR)
        safety = safety + 1
        If safety > edgeCount + 2 Then Exit Function
    Loop

FAIL:
    TraceComponentBoundaryLoop = False
    Err.Clear
End Function

Private Function FindNextComponentEdge(ByRef edgeSC() As Long, _
                                       ByRef edgeSR() As Long, _
                                       ByRef used() As Boolean, _
                                       ByVal edgeCount As Long, _
                                       ByVal curC As Long, _
                                       ByVal curR As Long) As Long
    Dim i As Long
    For i = 0 To edgeCount - 1
        If Not used(i) Then
            If edgeSC(i) = curC And edgeSR(i) = curR Then
                FindNextComponentEdge = i
                Exit Function
            End If
        End If
    Next i

    FindNextComponentEdge = -1
End Function

Private Sub RemoveCollinearPolygonPoints(ByRef xs() As Double, _
                                         ByRef ys() As Double, _
                                         ByRef count As Long)
    If count < 3 Then Exit Sub

    Dim changed As Boolean
    Dim i As Long
    Dim prevIdx As Long
    Dim nextIdx As Long
    Dim cross As Double
    Dim j As Long

    Do
        changed = False
        For i = 0 To count - 1
            prevIdx = (i + count - 1) Mod count
            nextIdx = (i + 1) Mod count

            If (Abs(xs(i) - xs(prevIdx)) < 0.01 And Abs(ys(i) - ys(prevIdx)) < 0.01) Or _
               (Abs(xs(i) - xs(nextIdx)) < 0.01 And Abs(ys(i) - ys(nextIdx)) < 0.01) Then
                For j = i To count - 2
                    xs(j) = xs(j + 1)
                    ys(j) = ys(j + 1)
                Next j
                count = count - 1
                changed = True
                Exit For
            End If

            cross = (xs(i) - xs(prevIdx)) * (ys(nextIdx) - ys(i)) - _
                    (ys(i) - ys(prevIdx)) * (xs(nextIdx) - xs(i))
            If Abs(cross) < 0.01 Then
                For j = i To count - 2
                    xs(j) = xs(j + 1)
                    ys(j) = ys(j + 1)
                Next j
                count = count - 1
                changed = True
                Exit For
            End If
        Next i
    Loop While changed And count >= 3
End Sub

Private Sub CopyPolygonPoints(ByRef srcX() As Double, _
                              ByRef srcY() As Double, _
                              ByVal srcCount As Long, _
                              ByRef dstX() As Double, _
                              ByRef dstY() As Double)
    Dim i As Long
    ReDim dstX(0 To srcCount - 1)
    ReDim dstY(0 To srcCount - 1)
    For i = 0 To srcCount - 1
        dstX(i) = srcX(i)
        dstY(i) = srcY(i)
    Next i
End Sub

Private Function AppendHybridClippedOutputs(ByVal oSlide As Slide, _
                                            ByRef xs() As Double, _
                                            ByRef ys() As Double, _
                                            ByRef comp() As Long, _
                                            ByRef info As HybridComponent, _
                                            ByVal compId As Long, _
                                            ByVal rShp As Shape, _
                                            ByVal regionName As String, _
                                            ByRef outIdx As Long) As Long
    On Error GoTo FAIL

    Dim mergedPanel As Shape
    Dim overlapsOpening As Boolean
    overlapsOpening = ComponentBBoxOverlapsAnyOpening(oSlide, rShp, xs, ys, info)

    If Not overlapsOpening Then
        Set mergedPanel = BuildOfficeClippedHybridComponentShape(oSlide, xs, ys, comp, info, compId, rShp)
        If Not mergedPanel Is Nothing Then
            mergedPanel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
            ApplyOutputPanelStyle mergedPanel, regionName
            mergedPanel.ZOrder msoBringToFront
            outIdx = outIdx + 1
            AppendHybridClippedOutputs = 1
            Exit Function
        End If

        Set mergedPanel = BuildClippedHybridComponentShape(oSlide, xs, ys, comp, info, compId, rShp)
        If Not mergedPanel Is Nothing Then
            mergedPanel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
            ApplyOutputPanelStyle mergedPanel, regionName
            mergedPanel.ZOrder msoBringToFront
            outIdx = outIdx + 1
            AppendHybridClippedOutputs = 1
            Exit Function
        End If
    End If

    Dim clipX() As Double
    Dim clipY() As Double
    Dim clipCount As Long
    If Not GetShapePolygonPoints(rShp, clipX, clipY, clipCount) Then Exit Function

    Dim r As Long
    Dim c As Long
    Dim px() As Double
    Dim py() As Double
    Dim pCount As Long
    Dim panel As Shape
    Dim added As Long
    added = 0

    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then
                Set panel = Nothing
                If RectFullyInsideShape(xs(c), ys(r), xs(c + 1), ys(r + 1), rShp) Then
                    Set panel = oSlide.Shapes.AddShape( _
                        msoShapeRectangle, _
                        CSng(xs(c)), _
                        CSng(ys(r)), _
                        CSng(xs(c + 1) - xs(c)), _
                        CSng(ys(r + 1) - ys(r)))
                ElseIf ClipCellByShapePreferred(xs(c), ys(r), xs(c + 1), ys(r + 1), clipX, clipY, clipCount, px, py, pCount) Then
                    If Abs(PolygonSignedArea(px, py, pCount)) >= HYBRID_MIN_CLIPPED_AREA Then
                        Set panel = AddFreeformPolygon(oSlide, px, py, pCount)
                    End If
                End If

                If Not panel Is Nothing Then
                    panel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
                    ApplyOutputPanelStyle panel, regionName
                    panel.ZOrder msoBringToFront
                    outIdx = outIdx + 1
                    added = added + 1
                End If
            End If
        Next c
    Next r

    If added = 0 Then
        If Not ComponentBBoxOverlapsAnyOpening(oSlide, rShp, xs, ys, info) Then
            Set mergedPanel = BuildUnionOfClippedComponentCells(oSlide, xs, ys, comp, info, compId, rShp)
            If Not mergedPanel Is Nothing Then
                mergedPanel.name = "OUT_" & regionName & "_" & Format(outIdx, "000")
                ApplyOutputPanelStyle mergedPanel, regionName
                mergedPanel.ZOrder msoBringToFront
                outIdx = outIdx + 1
                AppendHybridClippedOutputs = 1
                Exit Function
            End If
        End If
    End If

    If added > 0 Then g_HybridUsedCellFallback = True
    AppendHybridClippedOutputs = added
    Exit Function

FAIL:
    AppendHybridClippedOutputs = 0
    Err.Clear
End Function

Private Function ComponentBBoxOverlapsAnyOpening(ByVal oSlide As Slide, _
                                                 ByVal rShp As Shape, _
                                                 ByRef xs() As Double, _
                                                 ByRef ys() As Double, _
                                                 ByRef info As HybridComponent) As Boolean
    On Error GoTo FAIL

    If rShp Is Nothing Then Exit Function

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Function

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount
    If openingCount = 0 Then Exit Function

    Dim compL As Double
    Dim compT As Double
    Dim compR As Double
    Dim compB As Double
    compL = xs(info.minCol)
    compT = ys(info.minRow)
    compR = xs(info.maxCol + 1)
    compB = ys(info.maxRow + 1)

    Dim i As Long
    For i = 0 To openingCount - 1
        If RectsOverlap(compL, compT, compR, compB, _
                        openings(i).Left, openings(i).Top, _
                        openings(i).Left + openings(i).Width, _
                        openings(i).Top + openings(i).Height) Then
            ComponentBBoxOverlapsAnyOpening = True
            Exit Function
        End If
    Next i
    Exit Function

FAIL:
    ComponentBBoxOverlapsAnyOpening = False
    Err.Clear
End Function

Private Function RectsOverlap(ByVal aL As Double, _
                              ByVal aT As Double, _
                              ByVal aR As Double, _
                              ByVal aB As Double, _
                              ByVal bL As Double, _
                              ByVal bT As Double, _
                              ByVal bR As Double, _
                              ByVal bB As Double) As Boolean
    RectsOverlap = (MinD(aR, bR) > MaxD(aL, bL) + 0.05 And _
                    MinD(aB, bB) > MaxD(aT, bT) + 0.05)
End Function

Private Function BuildUnionOfClippedComponentCells(ByVal oSlide As Slide, _
                                                   ByRef xs() As Double, _
                                                   ByRef ys() As Double, _
                                                   ByRef comp() As Long, _
                                                   ByRef info As HybridComponent, _
                                                   ByVal compId As Long, _
                                                   ByVal rShp As Shape) As Shape
    On Error GoTo FAIL

    Dim clipX() As Double
    Dim clipY() As Double
    Dim clipCount As Long
    If Not GetShapePolygonPoints(rShp, clipX, clipY, clipCount) Then Exit Function

    ActiveWindow.Selection.Unselect

    Dim r As Long
    Dim c As Long
    Dim tmp As Shape
    Dim px() As Double
    Dim py() As Double
    Dim pCount As Long
    Dim pieceCount As Long

    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then
                Set tmp = Nothing

                If RectFullyInsideShape(xs(c), ys(r), xs(c + 1), ys(r + 1), rShp) Then
                    Set tmp = oSlide.Shapes.AddShape(msoShapeRectangle, _
                                                     CSng(xs(c)), _
                                                     CSng(ys(r)), _
                                                     CSng(xs(c + 1) - xs(c)), _
                                                     CSng(ys(r + 1) - ys(r)))
                ElseIf ClipCellByShapePreferred(xs(c), ys(r), xs(c + 1), ys(r + 1), clipX, clipY, clipCount, px, py, pCount) Then
                    If Abs(PolygonSignedArea(px, py, pCount)) >= HYBRID_MIN_CLIPPED_AREA Then
                        Set tmp = AddFreeformPolygon(oSlide, px, py, pCount)
                    End If
                End If

                If Not tmp Is Nothing Then
                    tmp.name = "TMP_HYB_CELL_UNION_" & CStr(compId)
                    If pieceCount = 0 Then
                        tmp.Select msoTrue
                    Else
                        tmp.Select msoFalse
                    End If
                    pieceCount = pieceCount + 1
                End If
            End If
        Next c
    Next r

    If pieceCount = 0 Then Exit Function
    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo FAIL

    If pieceCount = 1 Then
        Set BuildUnionOfClippedComponentCells = ActiveWindow.Selection.ShapeRange(1)
        Exit Function
    End If

    On Error Resume Next
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeUnion
    If Err.Number <> 0 Then
        Err.Clear
        Application.CommandBars.ExecuteMso "ShapesUnion"
    End If
    On Error GoTo FAIL

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo FAIL
    If ActiveWindow.Selection.ShapeRange.count <> 1 Then GoTo FAIL
    Set BuildUnionOfClippedComponentCells = ActiveWindow.Selection.ShapeRange(1)
    Exit Function

FAIL:
    DeleteTempHybridShapes oSlide
    Set BuildUnionOfClippedComponentCells = Nothing
    Err.Clear
End Function

Private Function BuildOfficeClippedHybridComponentShape(ByVal oSlide As Slide, _
                                                       ByRef xs() As Double, _
                                                       ByRef ys() As Double, _
                                                       ByRef comp() As Long, _
                                                       ByRef info As HybridComponent, _
                                                       ByVal compId As Long, _
                                                       ByVal rShp As Shape) As Shape
    On Error GoTo FAIL

    Dim candidate As Shape
    Set candidate = BuildExactComponentOutlineShape(oSlide, xs, ys, comp, info, compId, False)
    If candidate Is Nothing Then Exit Function

    Set BuildOfficeClippedHybridComponentShape = IntersectCandidateWithRegionStrict(oSlide, candidate, rShp)
    If BuildOfficeClippedHybridComponentShape Is Nothing Then
        On Error Resume Next
        candidate.Delete
        On Error GoTo FAIL
    End If
    Exit Function

FAIL:
    Set BuildOfficeClippedHybridComponentShape = Nothing
    Err.Clear
End Function

Private Function SubtractOpeningsFromGeneratedShape(ByVal oSlide As Slide, _
                                                    ByVal baseShape As Shape, _
                                                    ByVal rShp As Shape) As Shape
    On Error GoTo FAIL

    Set SubtractOpeningsFromGeneratedShape = baseShape
    If baseShape Is Nothing Or rShp Is Nothing Then Exit Function

    Dim reg As RegionInfo
    If Not BuildRegionInfoFromShape(rShp, reg) Then Exit Function

    Dim openings() As Shape
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningCutShapesForRegion oSlide, rShp, reg, openings, openingCount
    If openingCount = 0 Then Exit Function

    Dim i As Long
    Dim currentShape As Shape
    Set currentShape = baseShape

    For i = 0 To openingCount - 1
        If Not currentShape Is Nothing Then
            If ShapeCoversOpeningInterior(currentShape, openings(i)) Then
                Set currentShape = SubtractOpeningRectFromShape(oSlide, currentShape, openings(i))
            End If
        End If
    Next i

    If Not currentShape Is Nothing Then Set SubtractOpeningsFromGeneratedShape = currentShape
    Exit Function

FAIL:
    Set SubtractOpeningsFromGeneratedShape = baseShape
    Err.Clear
End Function

Private Function ShapeCoversOpeningInterior(ByVal baseShape As Shape, ByVal opening As Shape) As Boolean
    On Error GoTo FAIL

    If baseShape Is Nothing Or opening Is Nothing Then Exit Function
    If Not BBoxOverlapsShape(baseShape, opening) Then Exit Function
    If opening.Width <= 0 Or opening.Height <= 0 Then Exit Function

    Dim ix As Long
    Dim iy As Long
    Dim px As Single
    Dim py As Single

    ' Sample inside the opening instead of relying on bounding boxes. L-shaped
    ' components often touch the opening bbox but already have a clean void.
    For ix = 1 To 5
        px = CSng(opening.Left + opening.Width * ix / 6#)
        For iy = 1 To 5
            py = CSng(opening.Top + opening.Height * iy / 6#)
            If PointInShape(px, py, baseShape) Then
                ShapeCoversOpeningInterior = True
                Exit Function
            End If
        Next iy
    Next ix
    Exit Function

FAIL:
    ShapeCoversOpeningInterior = False
    Err.Clear
End Function

Private Function SubtractOpeningRectFromShape(ByVal oSlide As Slide, _
                                              ByVal baseShape As Shape, _
                                              ByVal opening As Shape) As Shape
    On Error GoTo FAIL

    Set SubtractOpeningRectFromShape = baseShape
    If baseShape Is Nothing Or opening Is Nothing Then Exit Function
    If opening.Width <= 0 Or opening.Height <= 0 Then Exit Function

    Dim baseL As Double
    Dim baseT As Double
    Dim baseR As Double
    Dim baseB As Double
    baseL = baseShape.Left
    baseT = baseShape.Top
    baseR = baseShape.Left + baseShape.Width
    baseB = baseShape.Top + baseShape.Height

    Dim cutter As Shape
    Set cutter = oSlide.Shapes.AddShape(msoShapeRectangle, _
                                        CSng(opening.Left), _
                                        CSng(opening.Top), _
                                        CSng(opening.Width), _
                                        CSng(opening.Height))
    cutter.name = "TMP_OPEN_SUBTRACT"
    cutter.Fill.Visible = msoTrue
    cutter.Fill.Transparency = 0
    cutter.Line.Visible = msoFalse

    SetShapeLocked baseShape, False
    ActiveWindow.Selection.Unselect
    baseShape.Select msoTrue
    cutter.Select msoFalse

    Dim mergeAttempted As Boolean
    mergeAttempted = True
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeSubtract
    DoEvents

    Dim resultShape As Shape
    Set resultShape = Nothing
    On Error Resume Next
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        If ActiveWindow.Selection.ShapeRange.count >= 1 Then Set resultShape = ActiveWindow.Selection.ShapeRange(1)
    End If
    On Error GoTo FAIL

    If resultShape Is Nothing Then Set resultShape = FindSubtractResultShape(oSlide, baseL, baseT, baseR, baseB)
    If resultShape Is Nothing Then GoTo FAIL

    Set SubtractOpeningRectFromShape = resultShape
    Exit Function

FAIL:
    On Error Resume Next
    If Not cutter Is Nothing Then cutter.Delete
    On Error GoTo 0
    If mergeAttempted Then
        Set SubtractOpeningRectFromShape = FindSubtractResultShape(oSlide, baseL, baseT, baseR, baseB)
    Else
        Set SubtractOpeningRectFromShape = baseShape
    End If
    Err.Clear
End Function

Private Function FindSubtractResultShape(ByVal oSlide As Slide, _
                                         ByVal baseL As Double, _
                                         ByVal baseT As Double, _
                                         ByVal baseR As Double, _
                                         ByVal baseB As Double) As Shape
    On Error GoTo FAIL

    Dim tol As Double
    tol = EffectiveGeometryTolerance()
    If tol < 2# Then tol = 2#

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim shpR As Double
    Dim shpB As Double
    Dim area As Double
    Dim bestArea As Double

    For i = 1 To oSlide.Shapes.count
        Set shp = oSlide.Shapes(i)
        nm = ""
        On Error Resume Next
        nm = shp.name
        On Error GoTo FAIL

        If IsLikelyUnnamedUnionResult(nm) Then
            shpR = shp.Left + shp.Width
            shpB = shp.Top + shp.Height
            If shp.Left >= baseL - tol And shp.Top >= baseT - tol And _
               shpR <= baseR + tol And shpB <= baseB + tol Then
                area = shp.Width * shp.Height
                If area > bestArea Then
                    bestArea = area
                    Set FindSubtractResultShape = shp
                End If
            End If
        End If
    Next i
    Exit Function

FAIL:
    Set FindSubtractResultShape = Nothing
    Err.Clear
End Function

Private Function ComponentCellCount(ByRef comp() As Long, _
                                    ByRef info As HybridComponent, _
                                    ByVal compId As Long) As Long
    Dim r As Long
    Dim c As Long
    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then ComponentCellCount = ComponentCellCount + 1
        Next c
    Next r
End Function

Private Function IntersectCandidateWithRegionStrict(ByVal oSlide As Slide, _
                                                    ByVal candidate As Shape, _
                                                    ByVal rShp As Shape) As Shape
    On Error GoTo FAIL

    Dim dupRng As ShapeRange
    Dim regionDup As Shape
    Set dupRng = rShp.Duplicate
    Set regionDup = dupRng(1)
    regionDup.Left = rShp.Left
    regionDup.Top = rShp.Top
    regionDup.name = "TMP_HYB_REGION_INTERSECT"

    ActiveWindow.Selection.Unselect
    candidate.Select msoTrue
    regionDup.Select msoFalse

    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeIntersect

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo FAIL
    If ActiveWindow.Selection.ShapeRange.count <> 1 Then GoTo FAIL
    Set IntersectCandidateWithRegionStrict = ActiveWindow.Selection.ShapeRange(1)
    Exit Function

FAIL:
    On Error Resume Next
    If Not regionDup Is Nothing Then regionDup.Delete
    On Error GoTo 0
    Set IntersectCandidateWithRegionStrict = Nothing
    Err.Clear
End Function

Private Function BuildClippedHybridComponentShape(ByVal oSlide As Slide, _
                                                 ByRef xs() As Double, _
                                                 ByRef ys() As Double, _
                                                 ByRef comp() As Long, _
                                                 ByRef info As HybridComponent, _
                                                 ByVal compId As Long, _
                                                 ByVal rShp As Shape) As Shape
    On Error GoTo FAIL

    Dim clipX() As Double
    Dim clipY() As Double
    Dim clipCount As Long
    If Not GetShapePolygonPoints(rShp, clipX, clipY, clipCount) Then Exit Function

    Dim leftX As Double
    Dim rightX As Double
    leftX = xs(info.minCol)
    rightX = xs(info.maxCol + 1)
    If rightX <= leftX + 0.05 Then Exit Function

    Const EPSX As Double = 0.05

    Dim width As Double
    Dim nSeg As Long
    Dim sampleCount As Long
    Dim maxSamples As Long
    width = rightX - leftX
    nSeg = CLng(Int(width / HYBRID_ROOF_SAMPLE_PT)) + 1
    If nSeg < 1 Then nSeg = 1
    sampleCount = nSeg + 1
    maxSamples = sampleCount + (info.maxCol - info.minCol + 2) * 3 + clipCount * 3 + 16

    Dim sx() As Double
    Dim qx() As Double
    Dim topVals() As Double
    Dim botVals() As Double
    ReDim sx(0 To maxSamples - 1)
    ReDim qx(0 To maxSamples - 1)
    ReDim topVals(0 To maxSamples - 1)
    ReDim botVals(0 To maxSamples - 1)

    Dim rawCount As Long
    Dim validCount As Long
    rawCount = 0
    validCount = 0

    Dim i As Long
    Dim xOut As Double

    AddQuadrantScanKey sx, qx, rawCount, leftX, leftX, leftX, rightX, EPSX
    For i = 0 To sampleCount - 1
        xOut = leftX + width * i / nSeg
        AddScanSample sx, qx, rawCount, xOut, xOut
    Next i

    For i = info.minCol To info.maxCol + 1
        AddQuadrantScanKey sx, qx, rawCount, xs(i), xs(i), leftX, rightX, EPSX
    Next i

    For i = 0 To clipCount - 1
        If clipX(i) > leftX + EPSX And clipX(i) < rightX - EPSX Then
            AddQuadrantScanKey sx, qx, rawCount, clipX(i), clipX(i), leftX, rightX, EPSX
        End If
    Next i
    AddQuadrantScanKey sx, qx, rawCount, rightX, rightX, leftX, rightX, EPSX

    SortScanSamples sx, qx, rawCount

    Dim compTop As Double
    Dim compBot As Double
    Dim intervalTop As Double
    Dim intervalBot As Double

    For i = 0 To rawCount - 1
        If qx(i) <= leftX Then qx(i) = leftX + EPSX
        If qx(i) >= rightX Then qx(i) = rightX - EPSX

        If ComponentYRangeAtX(qx(i), xs, ys, comp, info, compId, compTop, compBot) Then
            If GetBestVerticalShapeInterval(qx(i), compTop, compBot, clipX, clipY, clipCount, intervalTop, intervalBot) Then
                sx(validCount) = sx(i)
                topVals(validCount) = intervalTop
                botVals(validCount) = intervalBot
                validCount = validCount + 1
            End If
        End If
    Next i

    If validCount < 2 Then Exit Function

    Dim outX() As Double
    Dim outY() As Double
    Dim outCount As Long
    ReDim outX(0 To validCount * 2 + 2)
    ReDim outY(0 To validCount * 2 + 2)
    outCount = 0

    For i = 0 To validCount - 1
        AddPolygonPoint outX, outY, outCount, sx(i), topVals(i)
    Next i

    For i = validCount - 1 To 0 Step -1
        AddPolygonPoint outX, outY, outCount, sx(i), botVals(i)
    Next i

    RemoveDuplicateClosingPoint outX, outY, outCount
    RemoveCollinearPolygonPoints outX, outY, outCount
    If outCount < 3 Then Exit Function
    If Abs(PolygonSignedArea(outX, outY, outCount)) < HYBRID_MIN_CLIPPED_AREA Then Exit Function

    Set BuildClippedHybridComponentShape = AddFreeformPolygon(oSlide, outX, outY, outCount)
    Exit Function

FAIL:
    Set BuildClippedHybridComponentShape = Nothing
    Err.Clear
End Function

Private Function ComponentYRangeAtX(ByVal x As Double, _
                                    ByRef xs() As Double, _
                                    ByRef ys() As Double, _
                                    ByRef comp() As Long, _
                                    ByRef info As HybridComponent, _
                                    ByVal compId As Long, _
                                    ByRef outTop As Double, _
                                    ByRef outBot As Double) As Boolean
    Dim c As Long
    Dim r As Long
    Dim runTop As Double
    Dim runBot As Double
    Dim bestTop As Double
    Dim bestBot As Double
    Dim bestHeight As Double
    Dim inRun As Boolean

    c = -1
    For r = info.minCol To info.maxCol
        If x >= xs(r) - 0.05 And x <= xs(r + 1) + 0.05 Then
            c = r
            Exit For
        End If
    Next r
    If c < 0 Then Exit Function

    inRun = False
    bestHeight = 0

    For r = info.minRow To info.maxRow
        If comp(r, c) = compId Then
            If Not inRun Then
                runTop = ys(r)
                inRun = True
            End If
            runBot = ys(r + 1)
        ElseIf inRun Then
            If runBot - runTop > bestHeight Then
                bestTop = runTop
                bestBot = runBot
                bestHeight = runBot - runTop
            End If
            inRun = False
        End If
    Next r

    If inRun Then
        If runBot - runTop > bestHeight Then
            bestTop = runTop
            bestBot = runBot
            bestHeight = runBot - runTop
        End If
    End If

    If bestHeight <= 0.05 Then Exit Function
    outTop = bestTop
    outBot = bestBot
    ComponentYRangeAtX = True
End Function

Private Function GetShapePolygonPoints(ByVal shp As Shape, _
                                       ByRef outX() As Double, _
                                       ByRef outY() As Double, _
                                       ByRef outCount As Long) As Boolean
    On Error GoTo FAIL

    Const BEZIER_STEPS As Long = 12

    Dim n As Long
    n = shp.Nodes.count
    If n < 3 Then GoTo FAIL

    ReDim outX(0 To n * (BEZIER_STEPS + 2))
    ReDim outY(0 To n * (BEZIER_STEPS + 2))
    outCount = 0

    Dim prevX As Double
    Dim prevY As Double
    Dim initPts As Variant
    initPts = shp.Nodes(n).Points
    prevX = initPts(UBound(initPts, 1), 1)
    prevY = initPts(UBound(initPts, 1), 2)

    Dim i As Long
    For i = 1 To n
        Dim pts As Variant
        Dim segType As Long
        Dim lb As Long
        Dim ub As Long
        Dim epX As Double
        Dim epY As Double

        pts = shp.Nodes(i).Points
        segType = shp.Nodes(i).SegmentType
        lb = LBound(pts, 1)
        ub = UBound(pts, 1)
        epX = pts(ub, 1)
        epY = pts(ub, 2)

        If segType = msoSegmentLine Or (ub - lb + 1) < 3 Then
            AddPolygonPoint outX, outY, outCount, epX, epY
        Else
            Dim cp1X As Double
            Dim cp1Y As Double
            Dim cp2X As Double
            Dim cp2Y As Double
            cp1X = pts(lb, 1)
            cp1Y = pts(lb, 2)
            cp2X = pts(lb + 1, 1)
            cp2Y = pts(lb + 1, 2)

            Dim s As Long
            For s = 1 To BEZIER_STEPS
                Dim tv As Double
                Dim t1 As Double
                tv = s / BEZIER_STEPS
                t1 = 1# - tv
                AddPolygonPoint outX, outY, outCount, _
                                t1 * t1 * t1 * prevX + 3# * t1 * t1 * tv * cp1X + 3# * t1 * tv * tv * cp2X + tv * tv * tv * epX, _
                                t1 * t1 * t1 * prevY + 3# * t1 * t1 * tv * cp1Y + 3# * t1 * tv * tv * cp2Y + tv * tv * tv * epY
            Next s
        End If

        prevX = epX
        prevY = epY
    Next i

    RemoveDuplicateClosingPoint outX, outY, outCount
    GetShapePolygonPoints = (outCount >= 3)
    Exit Function

FAIL:
    outCount = 0
    GetShapePolygonPoints = False
    Err.Clear
End Function

Private Sub AddPolygonPoint(ByRef xs() As Double, _
                            ByRef ys() As Double, _
                            ByRef count As Long, _
                            ByVal x As Double, _
                            ByVal y As Double)
    If count > 0 Then
        If Abs(xs(count - 1) - x) < 0.01 And Abs(ys(count - 1) - y) < 0.01 Then Exit Sub
    End If

    If count > UBound(xs) Then
        ReDim Preserve xs(0 To UBound(xs) + 50)
        ReDim Preserve ys(0 To UBound(ys) + 50)
    End If

    xs(count) = x
    ys(count) = y
    count = count + 1
End Sub

Private Sub RemoveDuplicateClosingPoint(ByRef xs() As Double, ByRef ys() As Double, ByRef count As Long)
    If count < 2 Then Exit Sub
    If Abs(xs(0) - xs(count - 1)) < 0.01 And Abs(ys(0) - ys(count - 1)) < 0.01 Then
        count = count - 1
    End If
End Sub

Private Function ClipCellByShapeScanline(ByVal leftX As Double, _
                                         ByVal topY As Double, _
                                         ByVal rightX As Double, _
                                         ByVal bottomY As Double, _
                                         ByRef clipX() As Double, _
                                         ByRef clipY() As Double, _
                                         ByVal clipCount As Long, _
                                         ByRef outX() As Double, _
                                         ByRef outY() As Double, _
                                         ByRef outCount As Long) As Boolean
    On Error GoTo FAIL

    Dim width As Double
    Dim nSeg As Long
    Dim sampleCount As Long
    Dim maxSamples As Long
    width = rightX - leftX
    If width <= 0 Or bottomY <= topY Then Exit Function

    nSeg = CLng(Int(width / HYBRID_ROOF_SAMPLE_PT)) + 1
    If nSeg < 1 Then nSeg = 1
    sampleCount = nSeg + 1

    maxSamples = (nSeg + 1) + clipCount * 2 + 8

    Dim sx() As Double
    Dim qx() As Double
    Dim topVals() As Double
    Dim botVals() As Double
    ReDim sx(0 To maxSamples - 1)
    ReDim qx(0 To maxSamples - 1)
    ReDim topVals(0 To maxSamples - 1)
    ReDim botVals(0 To maxSamples - 1)

    Dim i As Long
    Dim xOut As Double
    Dim intervalTop As Double
    Dim intervalBot As Double
    Dim rawCount As Long
    Dim validCount As Long
    Const EPSX As Double = 0.05

    rawCount = 0
    validCount = 0

    AddScanSample sx, qx, rawCount, leftX, leftX + EPSX
    For i = 0 To sampleCount - 1
        xOut = leftX + width * i / nSeg
        AddScanSample sx, qx, rawCount, xOut, xOut
    Next i

    ' Preserve hard vertical corners by sampling both sides of every region vertex
    ' that falls inside the cell. Without this, stair-step corners become diagonals.
    For i = 0 To clipCount - 1
        If clipX(i) > leftX + EPSX And clipX(i) < rightX - EPSX Then
            AddScanSample sx, qx, rawCount, clipX(i), clipX(i) - EPSX
            AddScanSample sx, qx, rawCount, clipX(i), clipX(i) + EPSX
        End If
    Next i
    AddScanSample sx, qx, rawCount, rightX, rightX - EPSX

    SortScanSamples sx, qx, rawCount

    For i = 0 To rawCount - 1
        If qx(i) <= leftX Then qx(i) = leftX + EPSX
        If qx(i) >= rightX Then qx(i) = rightX - EPSX

        If GetBestVerticalShapeInterval(qx(i), topY, bottomY, clipX, clipY, clipCount, intervalTop, intervalBot) Then
            sx(validCount) = sx(i)
            topVals(validCount) = intervalTop
            botVals(validCount) = intervalBot
            validCount = validCount + 1
        End If
    Next i

    If validCount < 2 Then Exit Function

    ReDim outX(0 To validCount * 2 + 2)
    ReDim outY(0 To validCount * 2 + 2)
    outCount = 0

    For i = 0 To validCount - 1
        AddPolygonPoint outX, outY, outCount, sx(i), topVals(i)
    Next i

    For i = validCount - 1 To 0 Step -1
        AddPolygonPoint outX, outY, outCount, sx(i), botVals(i)
    Next i

    RemoveDuplicateClosingPoint outX, outY, outCount
    ClipCellByShapeScanline = (outCount >= 3 And Abs(PolygonSignedArea(outX, outY, outCount)) >= HYBRID_MIN_CLIPPED_AREA)
    Exit Function

FAIL:
    outCount = 0
    ClipCellByShapeScanline = False
    Err.Clear
End Function

Private Sub AddScanSample(ByRef sx() As Double, _
                          ByRef qx() As Double, _
                          ByRef count As Long, _
                          ByVal xOut As Double, _
                          ByVal xQuery As Double)
    If count > UBound(sx) Then
        ReDim Preserve sx(0 To UBound(sx) + 20)
        ReDim Preserve qx(0 To UBound(qx) + 20)
    End If

    sx(count) = xOut
    qx(count) = xQuery
    count = count + 1
End Sub

Private Sub SortScanSamples(ByRef sx() As Double, ByRef qx() As Double, ByVal count As Long)
    Dim i As Long
    Dim j As Long
    Dim tx As Double
    Dim tq As Double

    For i = 0 To count - 2
        For j = 0 To count - 2 - i
            If sx(j) > sx(j + 1) Or (Abs(sx(j) - sx(j + 1)) < 0.0001 And qx(j) > qx(j + 1)) Then
                tx = sx(j): tq = qx(j)
                sx(j) = sx(j + 1): qx(j) = qx(j + 1)
                sx(j + 1) = tx: qx(j + 1) = tq
            End If
        Next j
    Next i
End Sub

Private Function GetBestVerticalShapeInterval(ByVal x As Double, _
                                              ByVal cellTop As Double, _
                                              ByVal cellBottom As Double, _
                                              ByRef clipX() As Double, _
                                              ByRef clipY() As Double, _
                                              ByVal clipCount As Long, _
                                              ByRef outTop As Double, _
                                              ByRef outBottom As Double) As Boolean
    On Error GoTo FAIL

    Dim hits() As Double
    Dim hitCount As Long
    ReDim hits(0 To clipCount * 2 + 2)
    hitCount = 0

    Dim i As Long
    Dim j As Long
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double
    Dim minX As Double
    Dim maxX As Double
    Dim yHit As Double

    For i = 0 To clipCount - 1
        j = (i + 1) Mod clipCount
        x1 = clipX(i): y1 = clipY(i)
        x2 = clipX(j): y2 = clipY(j)

        If Abs(x2 - x1) < 0.0001 Then
            If Abs(x - x1) <= 0.05 Then
                AddHitY hits, hitCount, y1
                AddHitY hits, hitCount, y2
            End If
        Else
            If x1 < x2 Then
                minX = x1: maxX = x2
            Else
                minX = x2: maxX = x1
            End If

            If x >= minX - 0.01 And x <= maxX + 0.01 Then
                yHit = y1 + (x - x1) * (y2 - y1) / (x2 - x1)
                AddHitY hits, hitCount, yHit
            End If
        End If
    Next i

    If hitCount < 2 Then Exit Function
    SortDoubleArray hits, hitCount
    MergeNearby hits, hitCount, 0.05
    If hitCount < 2 Then Exit Function

    Dim bestTop As Double
    Dim bestBottom As Double
    Dim bestOverlap As Double
    Dim intTop As Double
    Dim intBottom As Double
    Dim overlap As Double
    bestOverlap = 0

    For i = 0 To hitCount - 2 Step 2
        intTop = hits(i)
        intBottom = hits(i + 1)
        If intBottom < intTop Then
            Dim tmp As Double
            tmp = intTop
            intTop = intBottom
            intBottom = tmp
        End If

        outTop = MaxD(cellTop, intTop)
        outBottom = MinD(cellBottom, intBottom)
        overlap = outBottom - outTop

        If overlap > bestOverlap Then
            bestOverlap = overlap
            bestTop = outTop
            bestBottom = outBottom
        End If
    Next i

    If bestOverlap <= 0.2 Then Exit Function

    outTop = bestTop
    outBottom = bestBottom
    GetBestVerticalShapeInterval = True
    Exit Function

FAIL:
    GetBestVerticalShapeInterval = False
    Err.Clear
End Function

Private Sub AddHitY(ByRef hits() As Double, ByRef hitCount As Long, ByVal y As Double)
    If hitCount > UBound(hits) Then ReDim Preserve hits(0 To UBound(hits) + 20)
    hits(hitCount) = y
    hitCount = hitCount + 1
End Sub

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Private Function ClipCellByShapePreferred(ByVal leftX As Double, _
                                          ByVal topY As Double, _
                                          ByVal rightX As Double, _
                                          ByVal bottomY As Double, _
                                          ByRef clipX() As Double, _
                                          ByRef clipY() As Double, _
                                          ByVal clipCount As Long, _
                                          ByRef outX() As Double, _
                                          ByRef outY() As Double, _
                                          ByRef outCount As Long) As Boolean
    If PolygonIsConvex(clipX, clipY, clipCount) Then
        If ClipRectByPolygon(leftX, topY, rightX, bottomY, clipX, clipY, clipCount, outX, outY, outCount) Then
            ClipCellByShapePreferred = True
            Exit Function
        End If
    End If

    ClipCellByShapePreferred = ClipCellByShapeScanline(leftX, topY, rightX, bottomY, clipX, clipY, clipCount, outX, outY, outCount)
End Function

Private Function PolygonIsConvex(ByRef xs() As Double, ByRef ys() As Double, ByVal count As Long) As Boolean
    If count < 3 Then Exit Function

    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim cross As Double
    Dim sign As Long
    Dim currentSign As Long

    For i = 0 To count - 1
        j = (i + 1) Mod count
        k = (i + 2) Mod count
        cross = (xs(j) - xs(i)) * (ys(k) - ys(j)) - (ys(j) - ys(i)) * (xs(k) - xs(j))
        If Abs(cross) > 0.01 Then
            If cross > 0 Then currentSign = 1 Else currentSign = -1
            If sign = 0 Then
                sign = currentSign
            ElseIf sign <> currentSign Then
                PolygonIsConvex = False
                Exit Function
            End If
        End If
    Next i

    PolygonIsConvex = (sign <> 0)
End Function

Private Function ClipRectByPolygon(ByVal leftX As Double, _
                                   ByVal topY As Double, _
                                   ByVal rightX As Double, _
                                   ByVal bottomY As Double, _
                                   ByRef clipX() As Double, _
                                   ByRef clipY() As Double, _
                                   ByVal clipCount As Long, _
                                   ByRef outX() As Double, _
                                   ByRef outY() As Double, _
                                   ByRef outCount As Long) As Boolean
    On Error GoTo FAIL

    ReDim outX(0 To 16)
    ReDim outY(0 To 16)
    outCount = 4
    outX(0) = leftX:  outY(0) = topY
    outX(1) = rightX: outY(1) = topY
    outX(2) = rightX: outY(2) = bottomY
    outX(3) = leftX:  outY(3) = bottomY

    Dim orient As Double
    orient = PolygonSignedArea(clipX, clipY, clipCount)

    Dim i As Long
    Dim j As Long
    For i = 0 To clipCount - 1
        j = (i + 1) Mod clipCount
        ClipSubjectByEdge outX, outY, outCount, clipX(i), clipY(i), clipX(j), clipY(j), orient
        If outCount < 3 Then Exit Function
    Next i

    RemoveDuplicateClosingPoint outX, outY, outCount
    RemoveCollinearPolygonPoints outX, outY, outCount
    ClipRectByPolygon = (outCount >= 3 And Abs(PolygonSignedArea(outX, outY, outCount)) > 0.5)
    Exit Function

FAIL:
    outCount = 0
    ClipRectByPolygon = False
    Err.Clear
End Function

Private Sub ClipSubjectByEdge(ByRef sx() As Double, _
                              ByRef sy() As Double, _
                              ByRef sCount As Long, _
                              ByVal ax As Double, _
                              ByVal ay As Double, _
                              ByVal bx As Double, _
                              ByVal by As Double, _
                              ByVal clipOrient As Double)
    If sCount = 0 Then Exit Sub

    Dim inX() As Double
    Dim inY() As Double
    Dim inCount As Long
    Dim i As Long
    ReDim inX(0 To sCount - 1)
    ReDim inY(0 To sCount - 1)
    inCount = sCount
    For i = 0 To sCount - 1
        inX(i) = sx(i)
        inY(i) = sy(i)
    Next i

    ReDim sx(0 To inCount * 2 + 4)
    ReDim sy(0 To inCount * 2 + 4)
    sCount = 0

    Dim px As Double
    Dim py As Double
    Dim qx As Double
    Dim qy As Double
    Dim pInside As Boolean
    Dim qInside As Boolean

    px = inX(inCount - 1)
    py = inY(inCount - 1)
    pInside = IsInsideClipEdge(px, py, ax, ay, bx, by, clipOrient)

    For i = 0 To inCount - 1
        qx = inX(i)
        qy = inY(i)
        qInside = IsInsideClipEdge(qx, qy, ax, ay, bx, by, clipOrient)

        If qInside Then
            If Not pInside Then AddLineIntersectionPoint sx, sy, sCount, px, py, qx, qy, ax, ay, bx, by
            AddPolygonPoint sx, sy, sCount, qx, qy
        ElseIf pInside Then
            AddLineIntersectionPoint sx, sy, sCount, px, py, qx, qy, ax, ay, bx, by
        End If

        px = qx
        py = qy
        pInside = qInside
    Next i
End Sub

Private Function IsInsideClipEdge(ByVal px As Double, _
                                  ByVal py As Double, _
                                  ByVal ax As Double, _
                                  ByVal ay As Double, _
                                  ByVal bx As Double, _
                                  ByVal by As Double, _
                                  ByVal clipOrient As Double) As Boolean
    Dim cross As Double
    cross = (bx - ax) * (py - ay) - (by - ay) * (px - ax)

    If clipOrient >= 0 Then
        IsInsideClipEdge = (cross >= -0.01)
    Else
        IsInsideClipEdge = (cross <= 0.01)
    End If
End Function

Private Sub AddLineIntersectionPoint(ByRef xs() As Double, _
                                     ByRef ys() As Double, _
                                     ByRef count As Long, _
                                     ByVal p1x As Double, _
                                     ByVal p1y As Double, _
                                     ByVal p2x As Double, _
                                     ByVal p2y As Double, _
                                     ByVal a1x As Double, _
                                     ByVal a1y As Double, _
                                     ByVal a2x As Double, _
                                     ByVal a2y As Double)
    Dim den As Double
    den = (p1x - p2x) * (a1y - a2y) - (p1y - p2y) * (a1x - a2x)

    If Abs(den) < 0.0001 Then
        AddPolygonPoint xs, ys, count, p2x, p2y
        Exit Sub
    End If

    Dim ix As Double
    Dim iy As Double
    ix = ((p1x * p2y - p1y * p2x) * (a1x - a2x) - (p1x - p2x) * (a1x * a2y - a1y * a2x)) / den
    iy = ((p1x * p2y - p1y * p2x) * (a1y - a2y) - (p1y - p2y) * (a1x * a2y - a1y * a2x)) / den

    AddPolygonPoint xs, ys, count, ix, iy
End Sub

Private Function PolygonSignedArea(ByRef xs() As Double, ByRef ys() As Double, ByVal count As Long) As Double
    Dim i As Long
    Dim j As Long
    Dim area As Double
    area = 0
    For i = 0 To count - 1
        j = (i + 1) Mod count
        area = area + xs(i) * ys(j) - xs(j) * ys(i)
    Next i
    PolygonSignedArea = area / 2#
End Function

Private Function AddFreeformPolygon(ByVal oSlide As Slide, _
                                    ByRef xs() As Double, _
                                    ByRef ys() As Double, _
                                    ByVal count As Long) As Shape
    On Error GoTo FAIL

    If count < 3 Then Exit Function

    Dim builder As FreeformBuilder
    Set builder = oSlide.Shapes.BuildFreeform(msoEditingCorner, CSng(xs(0)), CSng(ys(0)))

    Dim i As Long
    For i = 1 To count - 1
        builder.AddNodes msoSegmentLine, msoEditingCorner, CSng(xs(i)), CSng(ys(i))
    Next i
    builder.AddNodes msoSegmentLine, msoEditingCorner, CSng(xs(0)), CSng(ys(0))

    Set AddFreeformPolygon = builder.ConvertToShape
    Exit Function

FAIL:
    Set AddFreeformPolygon = Nothing
    Err.Clear
End Function

Private Function ComponentNeedsRegionClip(ByRef xs() As Double, _
                                          ByRef ys() As Double, _
                                          ByRef comp() As Long, _
                                          ByRef info As HybridComponent, _
                                          ByVal compId As Long, _
                                          ByVal rShp As Shape) As Boolean
    Dim r As Long
    Dim c As Long
    For r = info.minRow To info.maxRow
        For c = info.minCol To info.maxCol
            If comp(r, c) = compId Then
                If Not RectFullyInsideShape(xs(c), ys(r), xs(c + 1), ys(r + 1), rShp) Then
                    ComponentNeedsRegionClip = True
                    Exit Function
                End If
            End If
        Next c
    Next r
End Function

Private Function RectFullyInsideShape(ByVal leftX As Double, _
                                      ByVal topY As Double, _
                                      ByVal rightX As Double, _
                                      ByVal bottomY As Double, _
                                      ByVal shp As Shape) As Boolean
    Const EPS As Double = 0.05

    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    l = leftX + EPS
    t = topY + EPS
    r = rightX - EPS
    b = bottomY - EPS

    If r <= l Or b <= t Then Exit Function

    RectFullyInsideShape = PointInShape(CSng(l), CSng(t), shp) And _
                           PointInShape(CSng(r), CSng(t), shp) And _
                           PointInShape(CSng(r), CSng(b), shp) And _
                           PointInShape(CSng(l), CSng(b), shp)
End Function

Private Function IntersectCandidateWithRegion(ByVal oSlide As Slide, _
                                              ByVal candidate As Shape, _
                                              ByVal rShp As Shape) As Shape
    On Error GoTo FAIL

    Dim dupRng As ShapeRange
    Dim regionDup As Shape
    Set dupRng = rShp.Duplicate
    Set regionDup = dupRng(1)
    regionDup.Left = rShp.Left
    regionDup.Top = rShp.Top
    regionDup.name = "TMP_HYB_REGION_CLIP"

    ActiveWindow.Selection.Unselect
    candidate.Select msoTrue
    regionDup.Select msoFalse

    On Error Resume Next
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeIntersect
    If Err.Number <> 0 Then
        Err.Clear
        Application.CommandBars.ExecuteMso "ShapesIntersect"
    End If
    On Error GoTo FAIL

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then GoTo FAIL
    If ActiveWindow.Selection.ShapeRange.count <> 1 Then GoTo FAIL
    Set IntersectCandidateWithRegion = ActiveWindow.Selection.ShapeRange(1)

    Exit Function

FAIL:
    On Error Resume Next
    If Not regionDup Is Nothing Then regionDup.Delete
    On Error GoTo 0
    Set IntersectCandidateWithRegion = Nothing
    Err.Clear
End Function

Private Sub DeleteTempHybridShapes(ByVal oSlide As Slide)
    On Error Resume Next

    Dim i As Long
    For i = oSlide.Shapes.count To 1 Step -1
        If oSlide.Shapes(i).name Like "TMP_HYB_*" Then
            oSlide.Shapes(i).Delete
        End If
    Next i

    On Error GoTo 0
End Sub

Private Function BuildRegionInfoFromShape(ByVal rShp As Shape, ByRef reg As RegionInfo) As Boolean
    On Error GoTo FAIL

    reg.shapeName = rShp.name
    reg.Left = rShp.Left
    reg.Top = rShp.Top
    reg.Width = rShp.Width
    reg.Height = rShp.Height
    reg.isPolygon = HasUsableNodes(rShp)
    reg.zoneType = RegionZoneType(rShp.name)
    reg.zoneCode = RegionZoneCode(reg.zoneType)

    If IsDebugTargetRegion(rShp.name) Then
        Dim dbgX() As Double
        Dim dbgY() As Double
        Dim dbgCount As Long
        Dim rawNodeCount As Long

        On Error Resume Next
        rawNodeCount = rShp.Nodes.count
        If Err.Number <> 0 Then
            Err.Clear
            rawNodeCount = 0
        End If
        On Error GoTo FAIL

        If GetShapePolygonPoints(rShp, dbgX, dbgY, dbgCount) Then
            DebugTargetLog "REGION_INFO shapeName=" & reg.shapeName & _
                           " shapeType=" & rShp.Type & _
                           " left=" & Format$(reg.Left, "0.###") & _
                           " top=" & Format$(reg.Top, "0.###") & _
                           " width=" & Format$(reg.Width, "0.###") & _
                           " height=" & Format$(reg.Height, "0.###") & _
                           " rawNodes=" & rawNodeCount & _
                           " boundaryPoints=" & dbgCount & _
                           " orientation=" & DebugPolygonOrientation(dbgX, dbgY, dbgCount)
        Else
            DebugTargetLog "REGION_INFO shapeName=" & reg.shapeName & _
                           " shapeType=" & rShp.Type & _
                           " left=" & Format$(reg.Left, "0.###") & _
                           " top=" & Format$(reg.Top, "0.###") & _
                           " width=" & Format$(reg.Width, "0.###") & _
                           " height=" & Format$(reg.Height, "0.###") & _
                           " rawNodes=" & rawNodeCount & _
                           " boundaryPoints=0 orientation=unavailable"
        End If
    End If

    BuildRegionInfoFromShape = (reg.Width > 0 And reg.Height > 0)
    Exit Function

FAIL:
    If IsDebugTargetRegion(rShp.name) Then DebugTargetLog "REGION_INFO_ERROR " & Err.Number & " " & Err.Description
    BuildRegionInfoFromShape = False
    Err.Clear
End Function

Private Function HasUsableNodes(ByVal shp As Shape) As Boolean
    On Error GoTo FAIL
    HasUsableNodes = (shp.Nodes.count >= 3)
    Exit Function

FAIL:
    HasUsableNodes = False
    Err.Clear
End Function

Private Function RegionZoneType(ByVal shapeName As String) As String
    Dim sName As String
    sName = UCase$(shapeName)

    Select Case True
        Case sName Like UCase$(TAG_GLASS) & "*": RegionZoneType = "glass"
        Case sName Like UCase$(TAG_ALUM) & "*": RegionZoneType = "alum"
        Case sName Like UCase$(TAG_SPG) & "*": RegionZoneType = "spg"
        Case sName Like UCase$(TAG_OPEN) & "*": RegionZoneType = "open"
        Case sName Like UCase$(TAG_LOUVER) & "*": RegionZoneType = "louver"
        Case Else:                              RegionZoneType = "unknown"
    End Select
End Function

Private Function RegionZoneCode(ByVal zoneType As String) As String
    Select Case LCase$(zoneType)
        Case "glass":  RegionZoneCode = "G"
        Case "alum":   RegionZoneCode = "A"
        Case "spg":    RegionZoneCode = "S"
        Case "open":   RegionZoneCode = "O"
        Case "louver": RegionZoneCode = "L"
        Case Else:     RegionZoneCode = "U"
    End Select
End Function
' ---------------------------------------------------------------------------
' SliceByFragment: Robust mode for CAD-style touch joints
' Strategy:
'   1) Duplicate region + cutting lines in one batch (to avoid PPT random drift).
'   2) Convert each duplicated line into a thin 2D "knife rectangle" that
'      fully crosses the region bounding box.
'   3) Fragment by region + knife rectangles only (no 1D lines).
' ---------------------------------------------------------------------------
Private Sub SliceByFragment(ByVal oSlide As Slide, ByVal rShp As Shape)
    On Error GoTo ERR_HANDLER

    Const KNIFE_THICKNESS_PT As Single = 1.2
    Const KNIFE_OVERSHOOT_PT As Single = 8

    ' Clean any stale temp knives from previous interrupted runs
    DeleteTempKnives oSlide

    Dim i As Long
    Dim tempShp As Shape
    Dim linesToCut As New Collection
    Dim shpName As String

    ' 1. Collect candidate lines
    For i = 1 To oSlide.Shapes.count
        Set tempShp = Nothing
        shpName = ""

        On Error Resume Next
        Set tempShp = oSlide.Shapes(i)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo ERR_HANDLER

        If (shpName Like "H_*" Or shpName Like "V_*") Then
            If tempShp.Type = msoLine Then
                If tempShp.Left <= rShp.Left + rShp.Width And tempShp.Left + tempShp.Width >= rShp.Left Then
                    If tempShp.Top <= rShp.Top + rShp.Height And tempShp.Top + tempShp.Height >= rShp.Top Then
                        linesToCut.Add tempShp
                    End If
                End If
            End If
        End If
    Next i

    If linesToCut.count = 0 Then Exit Sub

    ' 2. Batch duplicate region + lines
    ActiveWindow.Selection.Unselect
    rShp.Select msoTrue
    Dim vLine As Variant
    For Each vLine In linesToCut
        vLine.Select msoFalse
    Next vLine

    Dim dupRng As ShapeRange
    Set dupRng = ActiveWindow.Selection.ShapeRange.Duplicate
    If dupRng Is Nothing Then Exit Sub

    ' 3. Find duplicated region anchor and fix duplicate drift
    Dim dx As Single: dx = 0
    Dim dy As Single: dy = 0
    Dim k As Long
    Dim anchorIdx As Long: anchorIdx = 0

    For k = 1 To dupRng.count
        If dupRng(k).Type = rShp.Type Then
            If Abs(dupRng(k).Width - rShp.Width) < 0.5 And Abs(dupRng(k).Height - rShp.Height) < 0.5 Then
                dx = dupRng(k).Left - rShp.Left
                dy = dupRng(k).Top - rShp.Top
                anchorIdx = k
                Exit For
            End If
        End If
    Next k
    If anchorIdx = 0 Then Exit Sub

    For k = 1 To dupRng.count
        If dx <> 0 Or dy <> 0 Then
            dupRng(k).Left = dupRng(k).Left - dx
            dupRng(k).Top = dupRng(k).Top - dy
        End If
    Next k

    Dim dupRegion As Shape
    Set dupRegion = dupRng(anchorIdx)

    ' 4. Convert duplicated lines to 2D knife rectangles
    Dim knives As New Collection
    Dim knife As Shape
    For k = 1 To dupRng.count
        If k <> anchorIdx Then
            If dupRng(k).Type = msoLine Then
                Set knife = BuildKnifeFromLine(oSlide, dupRng(k), dupRegion, KNIFE_THICKNESS_PT, KNIFE_OVERSHOOT_PT)
                If Not knife Is Nothing Then knives.Add knife
                dupRng(k).Delete
            End If
        End If
    Next k
    If knives.count = 0 Then
        dupRegion.Delete
        Exit Sub
    End If

    ' 5. Fragment region + knives
    ActiveWindow.Selection.Unselect
    dupRegion.Select msoTrue
    Dim blade As Variant
    For Each blade In knives
        blade.Select msoFalse
    Next blade

    Dim shpCountBefore As Long
    shpCountBefore = oSlide.Shapes.count

    On Error Resume Next
    ActiveWindow.Selection.ShapeRange.MergeShapes msoMergeFragment
    On Error GoTo ERR_HANDLER

    If oSlide.Shapes.count = shpCountBefore Then
        On Error Resume Next
        Application.CommandBars.ExecuteMso "ShapesFragment"
        On Error GoTo ERR_HANDLER

        Dim t As Single: t = Timer
        Do While (oSlide.Shapes.count = shpCountBefore) And (Timer - t < 2.5)
            DoEvents
        Loop
    End If

    ' If still no split happened, remove temp geometry and return
    If oSlide.Shapes.count = shpCountBefore Then
        On Error Resume Next
        dupRegion.Delete
        On Error GoTo ERR_HANDLER
        DeleteTempKnives oSlide
        Exit Sub
    End If

    ' 6. Cleanup and keep only valid in-region panels
    Dim outShapes As New Collection
    Dim fragShp As Shape
    Dim cx As Single, cy As Single

    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        For i = ActiveWindow.Selection.ShapeRange.count To 1 Step -1
            Set fragShp = ActiveWindow.Selection.ShapeRange(i)

            cx = fragShp.Left + fragShp.Width / 2
            cy = fragShp.Top + fragShp.Height / 2

            If fragShp.name Like "TMP_KNIFE_*" Or _
               fragShp.Type = msoLine Or _
               (fragShp.Width <= g_Tolerance And fragShp.Height <= g_Tolerance) Or _
               (Not PointInShape(cx, cy, rShp)) Then
                fragShp.Delete
            Else
                outShapes.Add fragShp
            End If
        Next i
    End If

    ' 7. Styling output panels
    Dim idx As Long: idx = 1
    Dim panel As Variant
    For Each panel In outShapes
        panel.name = "OUT_" & rShp.name & "_" & Format(idx, "000")
        ApplyOutputPanelStyle panel, rShp.name
        panel.ZOrder msoBringToFront
        idx = idx + 1
    Next panel

    DeleteTempKnives oSlide

    Exit Sub

ERR_HANDLER:
    On Error Resume Next
    DeleteTempKnives oSlide
    On Error GoTo 0
    MsgBox "Slicing failed on " & rShp.name & vbCrLf & "Error: " & Err.Description, vbCritical, "Fragment Error"
End Sub

Private Sub DeleteOutputByRegion(ByVal oSlide As Slide, ByVal regionName As String)
    Dim i As Long
    Dim shp As Shape
    Dim outPattern As String
    Dim groupName As String
    Dim shpName As String
    outPattern = "OUT_" & regionName & "_*"
    groupName = "OUT_GROUP_" & regionName

    For i = oSlide.Shapes.count To 1 Step -1
        Set shp = Nothing
        shpName = ""

        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then shpName = shp.name
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo 0
            GoTo NextShapeDelete
        End If
        On Error GoTo 0

        If shpName = groupName Or shpName Like outPattern Then
            On Error Resume Next
            SetShapeLocked shp, False
            shp.Delete
            On Error GoTo 0
        End If
NextShapeDelete:
    Next i

    On Error Resume Next
    ActiveWindow.Selection.Unselect
    On Error GoTo 0
End Sub

Private Sub GroupAndLockRegionOutputs(ByVal oSlide As Slide, ByVal regionName As String)
    On Error GoTo FAIL

    Dim outPattern As String
    outPattern = "OUT_" & regionName & "_*"

    Dim i As Long
    Dim shp As Shape
    Dim shpName As String
    Dim firstSelected As Boolean
    Dim cnt As Long
    firstSelected = False
    cnt = 0

    ActiveWindow.Selection.Unselect

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        shpName = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then shpName = shp.name
        On Error GoTo FAIL

        If shpName Like outPattern Then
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

    If cnt = 0 Then Exit Sub

    If cnt = 1 Then
        SetShapeLocked ActiveWindow.Selection.ShapeRange(1), True
        Exit Sub
    End If

    Dim grp As Shape
    Set grp = ActiveWindow.Selection.ShapeRange.Group
    grp.name = "OUT_GROUP_" & regionName
    SetShapeLocked grp, True
    Exit Sub

FAIL:
    Err.Clear
End Sub

Public Sub SetShapeLocked(ByVal shp As Shape, ByVal lockVal As Boolean)
    If shp Is Nothing Then Exit Sub

    Dim objShp As Object
    Set objShp = shp
    On Error Resume Next
    CallByName objShp, "Locked", VbLet, lockVal
    On Error GoTo 0
End Sub

Private Sub ApplyOutputPanelStyle(ByVal shp As Shape, ByVal regionName As String)
    ApplyMaterialStyle shp, MaterialColor(regionName)
End Sub

Private Function BuildKnifeFromLine(ByVal oSlide As Slide, _
                                    ByVal srcLine As Shape, _
                                    ByVal regionRef As Shape, _
                                    ByVal knifeThickness As Single, _
                                    ByVal overshoot As Single) As Shape
    On Error GoTo FAIL

    Dim cx As Single, cy As Single
    cx = srcLine.Left + srcLine.Width / 2
    cy = srcLine.Top + srcLine.Height / 2

    Dim isHorizontal As Boolean
    isHorizontal = (srcLine.Width >= srcLine.Height)

    Dim knife As Shape
    If isHorizontal Then
        Set knife = oSlide.Shapes.AddShape( _
            msoShapeRectangle, _
            regionRef.Left - overshoot, _
            cy - knifeThickness / 2, _
            regionRef.Width + overshoot * 2, _
            knifeThickness)
    Else
        Set knife = oSlide.Shapes.AddShape( _
            msoShapeRectangle, _
            cx - knifeThickness / 2, _
            regionRef.Top - overshoot, _
            knifeThickness, _
            regionRef.Height + overshoot * 2)
    End If

    knife.name = "TMP_KNIFE_" & Format(Timer * 1000, "0")
    knife.Line.Visible = msoFalse
    knife.Fill.Visible = msoTrue
    knife.Fill.Solid
    knife.Fill.ForeColor.RGB = RGB(255, 255, 255)
    knife.Fill.Transparency = 1
    knife.ZOrder msoBringToFront

    Set BuildKnifeFromLine = knife
    Exit Function

FAIL:
    Set BuildKnifeFromLine = Nothing
End Function

Private Sub DeleteTempKnives(ByVal oSlide As Slide)
    On Error Resume Next

    Dim i As Long
    For i = oSlide.Shapes.count To 1 Step -1
        If oSlide.Shapes(i).name Like "TMP_KNIFE_*" Then
            oSlide.Shapes(i).Delete
        End If
    Next i

    On Error GoTo 0
End Sub
' ---------------------------------------------------------------------------
' PointInShape: returns True if point (px,py) is inside shp
' ---------------------------------------------------------------------------
Private Function PointInShape(ByVal px As Single, ByVal py As Single, _
                               ByVal shp As Shape) As Boolean
    Dim nodeCount As Integer
    On Error Resume Next
    nodeCount = shp.Nodes.count
    On Error GoTo 0

    If nodeCount >= 3 Then
        PointInShape = RayCast(px, py, shp)
    Else
        PointInShape = (px >= shp.Left And px <= shp.Left + shp.Width And _
                        py >= shp.Top And py <= shp.Top + shp.Height)
    End If
End Function

' ---------------------------------------------------------------------------
' RayCast (Dynamic Array Edition)
' ---------------------------------------------------------------------------
Private Function RayCast(ByVal px As Single, ByVal py As Single, ByVal shp As Shape) As Boolean
    Const BEZIER_STEPS As Integer = 12

    Dim n As Long: n = shp.Nodes.count
    If n < 2 Then: RayCast = False: Exit Function

    ' Fix: Dynamic arrays sized to maximum possible nodes to prevent 2048 overflow
    Dim ax() As Single, ay() As Single
    ReDim ax(0 To n * (BEZIER_STEPS + 2))
    ReDim ay(0 To n * (BEZIER_STEPS + 2))
    Dim pCnt As Long: pCnt = 0

    Dim prevX As Single, prevY As Single
    Dim initPts As Variant
    On Error Resume Next
    initPts = shp.Nodes(n).Points
    prevX = initPts(UBound(initPts, 1), 1)
    prevY = initPts(UBound(initPts, 1), 2)
    On Error GoTo 0

    Dim i As Long
    For i = 1 To n
        Dim pts As Variant
        Dim segType As Long
        On Error Resume Next
        pts = shp.Nodes(i).Points
        segType = shp.Nodes(i).SegmentType
        On Error GoTo 0

        Dim lb As Long: lb = LBound(pts, 1)
        Dim ub As Long: ub = UBound(pts, 1)
        Dim epX As Single: epX = pts(ub, 1)
        Dim epY As Single: epY = pts(ub, 2)

        If segType = msoSegmentLine Or (ub - lb + 1) < 3 Then
            ax(pCnt) = epX: ay(pCnt) = epY: pCnt = pCnt + 1
        Else
            Dim cp1X As Single: cp1X = pts(lb, 1)
            Dim cp1Y As Single: cp1Y = pts(lb, 2)
            Dim cp2X As Single: cp2X = pts(lb + 1, 1)
            Dim cp2Y As Single: cp2Y = pts(lb + 1, 2)

            Dim s As Long
            For s = 1 To BEZIER_STEPS
                Dim t  As Single: t = s / BEZIER_STEPS
                Dim t1 As Single: t1 = 1 - t
                Dim t12 As Single: t12 = t1 * t1
                Dim t13 As Single: t13 = t12 * t1
                Dim t2  As Single: t2 = t * t
                Dim t3  As Single: t3 = t2 * t
                ax(pCnt) = t13 * prevX + 3 * t12 * t * cp1X + 3 * t1 * t2 * cp2X + t3 * epX
                ay(pCnt) = t13 * prevY + 3 * t12 * t * cp1Y + 3 * t1 * t2 * cp2Y + t3 * epY
                pCnt = pCnt + 1
            Next s
        End If

        prevX = epX: prevY = epY
    Next i

    If pCnt < 3 Then: RayCast = False: Exit Function

    Dim crossings As Long: crossings = 0
    Dim j As Long
    For j = 0 To pCnt - 1
        Dim x1 As Single: x1 = ax(j)
        Dim y1 As Single: y1 = ay(j)
        Dim nj As Long: nj = (j + 1) Mod pCnt
        Dim x2 As Single: x2 = ax(nj)
        Dim y2 As Single: y2 = ay(nj)

        If (y1 <= py And py < y2) Or (y2 <= py And py < y1) Then
            If x1 + (py - y1) * (x2 - x1) / (y2 - y1) > px Then
                crossings = crossings + 1
            End If
        End If
    Next j

    RayCast = (crossings Mod 2 = 1)
End Function

' ===========================================================================
' SplitSelectedUnits - split selected generated cells with full-crossing H_/V_
' lines. This is intentionally conservative so annotation stubs do not cut
' finished units.
' ===========================================================================
Public Sub SplitSelectedUnits(control As IRibbonControl)
    InitGlobals

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        MsgBox "Select one or more generated OUT_ cells first.", vbExclamation, "Split Unit"
        Exit Sub
    End If

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim oSel As ShapeRange
    Set oSel = ActiveWindow.Selection.ShapeRange

    Dim targets As New Collection
    Dim i As Long
    For i = 1 To oSel.count
        targets.Add oSel(i)
    Next i

    Dim splitCount As Long
    Dim skippedCount As Long
    Dim made As Long
    Dim shp As Shape

    For i = targets.count To 1 Step -1
        Set shp = targets(i)
        made = SplitOneGeneratedUnit(oSlide, shp)
        If made > 0 Then
            splitCount = splitCount + made
        Else
            skippedCount = skippedCount + 1
        End If
    Next i

    RefreshCurtainRibbon
    MsgBox "Split created " & splitCount & " replacement unit(s)." & vbCrLf & _
           "Skipped " & skippedCount & " selected shape(s).", vbInformation, "Split Unit"
End Sub

Private Function SplitOneGeneratedUnit(ByVal oSlide As Slide, ByVal src As Shape) As Long
    On Error GoTo FAIL

    Dim regionName As String
    regionName = RegionNameFromOutputShape(src)
    If Len(regionName) = 0 Then Exit Function
    If src.Type = msoGroup Then Exit Function
    If Not ShapeCanUseRectangularLocalSplit(src) Then Exit Function

    Dim tol As Double
    tol = EffectiveGeometryTolerance()

    Dim xs() As Double
    Dim ys() As Double
    Dim xCount As Long
    Dim yCount As Long
    ReDim xs(0 To 20)
    ReDim ys(0 To 20)
    xCount = 0
    yCount = 0

    AddSplitCoordinate xs, xCount, src.Left
    AddSplitCoordinate xs, xCount, src.Left + src.Width
    AddSplitCoordinate ys, yCount, src.Top
    AddSplitCoordinate ys, yCount, src.Top + src.Height
    CollectFullCrossingCutsForUnit oSlide, src, xs, xCount, ys, yCount, tol

    If xCount <= 2 And yCount <= 2 Then Exit Function

    SortDoubleArray xs, xCount
    SortDoubleArray ys, yCount
    MergeNearby xs, xCount, tol
    MergeNearby ys, yCount, tol

    If xCount <= 2 And yCount <= 2 Then Exit Function

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(src)

    SetShapeLocked src, False

    Dim nextIdx As Long
    nextIdx = NextOutputIndexForRegion(oSlide, regionName)

    Dim r As Long
    Dim c As Long
    Dim panel As Shape
    Dim made As Long
    Dim cellW As Double
    Dim cellH As Double

    For r = 0 To yCount - 2
        For c = 0 To xCount - 2
            cellW = xs(c + 1) - xs(c)
            cellH = ys(r + 1) - ys(r)
            If cellW >= g_MinSizePt And cellH >= g_MinSizePt Then
                Set panel = oSlide.Shapes.AddShape(msoShapeRectangle, CSng(xs(c)), CSng(ys(r)), CSng(cellW), CSng(cellH))
                panel.name = "OUT_" & regionName & "_" & Format(nextIdx, "000")
                ApplyOutputPanelStyle panel, regionName
                panel.ZOrder msoBringToFront
                SetShapeLocked panel, wasLocked
                nextIdx = nextIdx + 1
                made = made + 1
            End If
        Next c
    Next r

    If made > 0 Then
        src.Delete
        SplitOneGeneratedUnit = made
    End If
    Exit Function

FAIL:
    SplitOneGeneratedUnit = 0
    Err.Clear
End Function

Private Function ShapeCanUseRectangularLocalSplit(ByVal shp As Shape) As Boolean
    ShapeCanUseRectangularLocalSplit = (Not HasUsableNodes(shp)) Or _
                                       IsNativeRectangleShape(shp) Or _
                                       IsAxisAlignedRectangularBoundaryByEndpoints(shp) Or _
                                       IsAxisAlignedRectangularBoundary(shp)
End Function

' ===========================================================================
' Candidate repair workflow
' ===========================================================================
Public Sub DetectRepairCandidates(control As IRibbonControl)
    InitGlobals

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    ClearRepairMarksOnSlide oSlide

    Dim openings() As RepairBBox
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningBBoxes oSlide.Shapes, openings, openingCount

    If openingCount = 0 Then
        If Not g_SuppressMessages Then MsgBox "No openings found on this slide.", vbInformation, "Detect Issues"
        Exit Sub
    End If

    Dim targets() As Shape
    Dim targetCount As Long
    ReDim targets(0 To 100)
    CollectRepairCandidateTargets oSlide.Shapes, openings, openingCount, targets, targetCount

    If targetCount = 0 Then
        If Not g_SuppressMessages Then MsgBox "No likely repair candidates found.", vbInformation, "Detect Issues"
        Exit Sub
    End If

    ActiveWindow.Selection.Unselect

    Dim i As Long
    Dim marker As Shape
    For i = 0 To targetCount - 1
        Set marker = AddRepairCandidateMarker(oSlide, targets(i), i + 1)
        If Not marker Is Nothing Then
            If i = 0 Then
                marker.Select msoTrue
            Else
                marker.Select msoFalse
            End If
        End If
    Next i

    If Not g_SuppressMessages Then
        MsgBox "Detected " & targetCount & " candidate unit(s)." & vbCrLf & _
               "Review the orange candidate boxes, delete or deselect false positives, then run Repair Selected.", _
               vbInformation, "Detect Issues"
    End If
End Sub

Public Sub RepairSelectedCandidates(control As IRibbonControl)
    InitGlobals

    If ActiveWindow.Selection.Type <> ppSelectionShapes Then
        If Not g_SuppressMessages Then MsgBox "Select repair candidate boxes or generated OUT_ units first.", vbExclamation, "Repair Selected"
        Exit Sub
    End If

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim openings() As RepairBBox
    Dim openingCount As Long
    ReDim openings(0 To 50)
    CollectOpeningBBoxes oSlide.Shapes, openings, openingCount

    Dim selectedItems As New Collection
    Dim i As Long
    For i = 1 To ActiveWindow.Selection.ShapeRange.count
        selectedItems.Add ActiveWindow.Selection.ShapeRange(i)
    Next i

    Dim repaired As Long
    Dim skipped As Long
    Dim shp As Shape
    For i = selectedItems.count To 1 Step -1
        Set shp = selectedItems(i)
        If IsRepairMarkerName(SafeShapeName(shp)) Then
            repaired = repaired + RepairMarkerTarget(oSlide, shp, openings, openingCount)
        Else
            repaired = repaired + RepairShapeTree(oSlide, shp, openings, openingCount)
        End If
    Next i

    skipped = selectedItems.count - repaired
    RefreshCurtainRibbon

    If Not g_SuppressMessages Then
        MsgBox "Repaired " & repaired & " selected candidate(s)." & vbCrLf & _
               "Skipped " & skipped & " selected item(s).", vbInformation, "Repair Selected"
    End If
End Sub

Public Sub ClearRepairMarks(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide
    ClearRepairMarksOnSlide oSlide
    If Not g_SuppressMessages Then MsgBox "Repair candidate marks cleared.", vbInformation, "Clear Marks"
End Sub

Private Function RepairMarkerTarget(ByVal oSlide As Slide, _
                                    ByVal marker As Shape, _
                                    ByRef openings() As RepairBBox, _
                                    ByVal openingCount As Long) As Long
    On Error GoTo FAIL

    Dim targetName As String
    targetName = RepairMarkerTargetName(marker)
    If Len(targetName) = 0 Then Exit Function

    Dim target As Shape
    Set target = FindShapeByNameInTree(oSlide.Shapes, targetName)
    If target Is Nothing Then Exit Function

    If RepairShapeTree(oSlide, target, openings, openingCount) > 0 Then
        SetShapeLocked marker, False
        marker.Delete
        RepairMarkerTarget = 1
    End If
    Exit Function

FAIL:
    RepairMarkerTarget = 0
    Err.Clear
End Function

Private Function RepairShapeTree(ByVal oSlide As Slide, _
                                 ByVal shp As Shape, _
                                 ByRef openings() As RepairBBox, _
                                 ByVal openingCount As Long) As Long
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Function

    If shp.Type = msoGroup Then
        Dim gi As Long
        Dim fixedCount As Long
        SetShapeLocked shp, False
        For gi = 1 To shp.GroupItems.count
            fixedCount = fixedCount + RepairShapeTree(oSlide, shp.GroupItems(gi), openings, openingCount)
        Next gi
        If fixedCount > 0 Then SetShapeLocked shp, True
        RepairShapeTree = fixedCount
    ElseIf IsGeneratedMaterialUnitName(SafeShapeName(shp)) Then
        If RepairOneGeneratedUnit(oSlide, shp, openings, openingCount) Then RepairShapeTree = 1
    End If
    Exit Function

FAIL:
    RepairShapeTree = 0
    Err.Clear
End Function

Private Function RepairOneGeneratedUnit(ByVal oSlide As Slide, _
                                        ByVal shp As Shape, _
                                        ByRef openings() As RepairBBox, _
                                        ByVal openingCount As Long) As Boolean
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Function
    If Not HasUsableNodes(shp) Then Exit Function

    Dim xs() As Double
    Dim ys() As Double
    Dim pointCount As Long
    If Not ReadShapeNodePoints(shp, xs, ys, pointCount) Then Exit Function
    If pointCount < 3 Then Exit Function

    Dim xAxes() As Double
    Dim yAxes() As Double
    Dim xCount As Long
    Dim yCount As Long
    ReDim xAxes(0 To 50)
    ReDim yAxes(0 To 50)

    BuildRepairSnapAxes oSlide, shp, openings, openingCount, xAxes, xCount, yAxes, yCount

    Dim changed As Boolean
    Dim i As Long
    Dim oldX As Double
    Dim oldY As Double
    For i = 0 To pointCount - 1
        oldX = xs(i)
        oldY = ys(i)
        xs(i) = SnapToNearestAxis(oldX, xAxes, xCount, REPAIR_SNAP_TOLERANCE_PT)
        ys(i) = SnapToNearestAxis(oldY, yAxes, yCount, REPAIR_SNAP_TOLERANCE_PT)
        If Abs(xs(i) - oldX) > 0.05 Or Abs(ys(i) - oldY) > 0.05 Then changed = True
    Next i

    If NormalizeNearOrthogonalEdges(xs, ys, pointCount, xAxes, xCount, yAxes, yCount) Then changed = True
    If Not changed Then Exit Function

    If PointsNearlyEqual(xs(0), ys(0), xs(pointCount - 1), ys(pointCount - 1), REPAIR_SNAP_TOLERANCE_PT) Then
        xs(pointCount - 1) = xs(0)
        ys(pointCount - 1) = ys(0)
    End If

    Dim wasLocked As Boolean
    wasLocked = IsShapeLocked(shp)
    SetShapeLocked shp, False

    For i = 0 To pointCount - 1
        shp.Nodes.SetPosition i + 1, CSng(xs(i)), CSng(ys(i))
    Next i

    Dim regionName As String
    regionName = RegionNameFromOutputShape(shp)
    If Len(regionName) > 0 Then ApplyOutputPanelStyle shp, regionName
    SetShapeLocked shp, wasLocked

    RepairOneGeneratedUnit = True
    Exit Function

FAIL:
    RepairOneGeneratedUnit = False
    Err.Clear
End Function

Private Sub CollectRepairCandidateTargets(ByVal shapesColl As Object, _
                                          ByRef openings() As RepairBBox, _
                                          ByVal openingCount As Long, _
                                          ByRef targets() As Shape, _
                                          ByRef targetCount As Long)
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    For i = 1 To shapesColl.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = shapesColl.Item(i)
        If Not shp Is Nothing Then nm = shp.name
        If Err.Number <> 0 Or shp Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextCandidateShape
        End If
        On Error GoTo FAIL

        If shp.Type = msoGroup Then
            CollectRepairCandidateTargets shp.GroupItems, openings, openingCount, targets, targetCount
        ElseIf IsGeneratedMaterialUnitName(nm) Then
            If IsLikelyRepairCandidate(shp, openings, openingCount) Then AddRepairTarget targets, targetCount, shp
        End If
NextCandidateShape:
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Function IsLikelyRepairCandidate(ByVal shp As Shape, _
                                         ByRef openings() As RepairBBox, _
                                         ByVal openingCount As Long) As Boolean
    If shp Is Nothing Then Exit Function
    If openingCount = 0 Then Exit Function
    If Not ShapeNearAnyOpening(shp, openings, openingCount, REPAIR_OPENING_NEAR_PT) Then Exit Function
    If Not HasUsableNodes(shp) Then Exit Function
    If IsNativeRectangleShape(shp) Then Exit Function
    If IsAxisAlignedRectangularBoundaryByEndpoints(shp) Or IsAxisAlignedRectangularBoundary(shp) Then Exit Function

    ' Candidate repair is a node-smoothing workflow. A clean rectangle that
    ' overlaps an opening is a generate/validation issue, not a repair target.
    IsLikelyRepairCandidate = ShapeHasSuspiciousOpeningEdges(shp, openings, openingCount)
End Function

Private Function ShapeHasSuspiciousOpeningEdges(ByVal shp As Shape, _
                                                ByRef openings() As RepairBBox, _
                                                ByVal openingCount As Long) As Boolean
    On Error GoTo FAIL

    Dim xs() As Double
    Dim ys() As Double
    Dim pointCount As Long
    If Not ReadShapeNodePoints(shp, xs, ys, pointCount) Then Exit Function
    If pointCount < 3 Then Exit Function

    Dim i As Long
    Dim j As Long
    Dim edgeCount As Long
    edgeCount = pointCount
    If PointsNearlyEqual(xs(0), ys(0), xs(pointCount - 1), ys(pointCount - 1), REPAIR_SNAP_TOLERANCE_PT) Then edgeCount = pointCount - 1

    Dim dx As Double
    Dim dy As Double
    Dim edgeLen As Double
    For i = 0 To edgeCount - 1
        j = (i + 1) Mod edgeCount
        If EdgeNearAnyOpening(xs(i), ys(i), xs(j), ys(j), openings, openingCount, REPAIR_OPENING_NEAR_PT) Then
            dx = Abs(xs(j) - xs(i))
            dy = Abs(ys(j) - ys(i))
            edgeLen = Sqr(dx * dx + dy * dy)
            If edgeLen > 0.05 And edgeLen <= REPAIR_SHORT_EDGE_PT Then
                ShapeHasSuspiciousOpeningEdges = True
                Exit Function
            End If
            If dx > REPAIR_DIAGONAL_TOLERANCE_PT And dy > REPAIR_DIAGONAL_TOLERANCE_PT Then
                ShapeHasSuspiciousOpeningEdges = True
                Exit Function
            End If
        End If
    Next i

    For i = 0 To pointCount - 1
        If PointNearOpeningButNotSnapped(xs(i), ys(i), openings, openingCount) Then
            ShapeHasSuspiciousOpeningEdges = True
            Exit Function
        End If
    Next i
    Exit Function

FAIL:
    ShapeHasSuspiciousOpeningEdges = False
    Err.Clear
End Function

Private Function MaterialUnitCoversAnyOpeningCenter(ByVal shp As Shape, _
                                                   ByRef openings() As RepairBBox, _
                                                   ByVal openingCount As Long) As Boolean
    On Error GoTo FAIL

    Dim i As Long
    Dim cx As Single
    Dim cy As Single
    For i = 0 To openingCount - 1
        If BBoxesIntersect(shp.Left, shp.Top, shp.Left + shp.Width, shp.Top + shp.Height, _
                           openings(i).Left, openings(i).Top, openings(i).RightEdge, openings(i).BottomEdge, 0) Then
            cx = CSng((openings(i).Left + openings(i).RightEdge) / 2#)
            cy = CSng((openings(i).Top + openings(i).BottomEdge) / 2#)
            If PointInShape(cx, cy, shp) Then
                MaterialUnitCoversAnyOpeningCenter = True
                Exit Function
            End If
        End If
    Next i
    Exit Function

FAIL:
    MaterialUnitCoversAnyOpeningCenter = False
    Err.Clear
End Function

Private Sub BuildRepairSnapAxes(ByVal oSlide As Slide, _
                                ByVal target As Shape, _
                                ByRef openings() As RepairBBox, _
                                ByVal openingCount As Long, _
                                ByRef xAxes() As Double, _
                                ByRef xCount As Long, _
                                ByRef yAxes() As Double, _
                                ByRef yCount As Long)
    Dim tol As Double
    tol = EffectiveGeometryTolerance()

    AddRepairAxis xAxes, xCount, target.Left, tol
    AddRepairAxis xAxes, xCount, target.Left + target.Width, tol
    AddRepairAxis yAxes, yCount, target.Top, tol
    AddRepairAxis yAxes, yCount, target.Top + target.Height, tol

    Dim i As Long
    For i = 0 To openingCount - 1
        If BBoxesIntersect(target.Left, target.Top, target.Left + target.Width, target.Top + target.Height, _
                           openings(i).Left, openings(i).Top, openings(i).RightEdge, openings(i).BottomEdge, REPAIR_OPENING_NEAR_PT) Then
            AddRepairAxis xAxes, xCount, openings(i).Left, tol
            AddRepairAxis xAxes, xCount, openings(i).RightEdge, tol
            AddRepairAxis yAxes, yCount, openings(i).Top, tol
            AddRepairAxis yAxes, yCount, openings(i).BottomEdge, tol
        End If
    Next i

    Dim shp As Shape
    Dim nm As String
    Dim pos As Double
    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo 0

        If nm Like "V_*" Then
            pos = shp.Left + shp.Width / 2#
            If pos >= target.Left - REPAIR_OPENING_NEAR_PT And pos <= target.Left + target.Width + REPAIR_OPENING_NEAR_PT Then AddRepairAxis xAxes, xCount, pos, tol
        ElseIf nm Like "H_*" Then
            pos = shp.Top + shp.Height / 2#
            If pos >= target.Top - REPAIR_OPENING_NEAR_PT And pos <= target.Top + target.Height + REPAIR_OPENING_NEAR_PT Then AddRepairAxis yAxes, yCount, pos, tol
        End If
    Next i
End Sub

Private Function NormalizeNearOrthogonalEdges(ByRef xs() As Double, _
                                              ByRef ys() As Double, _
                                              ByVal pointCount As Long, _
                                              ByRef xAxes() As Double, _
                                              ByVal xCount As Long, _
                                              ByRef yAxes() As Double, _
                                              ByVal yCount As Long) As Boolean
    If pointCount < 2 Then Exit Function

    Dim edgeCount As Long
    edgeCount = pointCount
    If PointsNearlyEqual(xs(0), ys(0), xs(pointCount - 1), ys(pointCount - 1), REPAIR_SNAP_TOLERANCE_PT) Then edgeCount = pointCount - 1

    Dim i As Long
    Dim j As Long
    Dim dx As Double
    Dim dy As Double
    Dim axisValue As Double
    For i = 0 To edgeCount - 1
        j = (i + 1) Mod edgeCount
        dx = Abs(xs(j) - xs(i))
        dy = Abs(ys(j) - ys(i))
        If dy <= REPAIR_SNAP_TOLERANCE_PT And dx > REPAIR_SNAP_TOLERANCE_PT Then
            axisValue = SnapToNearestAxis((ys(i) + ys(j)) / 2#, yAxes, yCount, REPAIR_SNAP_TOLERANCE_PT)
            If Abs(ys(i) - axisValue) > 0.05 Or Abs(ys(j) - axisValue) > 0.05 Then NormalizeNearOrthogonalEdges = True
            ys(i) = axisValue
            ys(j) = axisValue
        ElseIf dx <= REPAIR_SNAP_TOLERANCE_PT And dy > REPAIR_SNAP_TOLERANCE_PT Then
            axisValue = SnapToNearestAxis((xs(i) + xs(j)) / 2#, xAxes, xCount, REPAIR_SNAP_TOLERANCE_PT)
            If Abs(xs(i) - axisValue) > 0.05 Or Abs(xs(j) - axisValue) > 0.05 Then NormalizeNearOrthogonalEdges = True
            xs(i) = axisValue
            xs(j) = axisValue
        End If
    Next i
End Function

Private Function ReadShapeNodePoints(ByVal shp As Shape, _
                                     ByRef xs() As Double, _
                                     ByRef ys() As Double, _
                                     ByRef pointCount As Long) As Boolean
    On Error GoTo FAIL

    Dim n As Long
    n = shp.Nodes.count
    If n < 3 Then Exit Function

    ReDim xs(0 To n - 1)
    ReDim ys(0 To n - 1)

    Dim i As Long
    Dim pts As Variant
    Dim ub As Long
    For i = 1 To n
        pts = shp.Nodes(i).Points
        ub = UBound(pts, 1)
        xs(i - 1) = CDbl(pts(ub, 1))
        ys(i - 1) = CDbl(pts(ub, 2))
    Next i

    pointCount = n
    ReadShapeNodePoints = True
    Exit Function

FAIL:
    ReadShapeNodePoints = False
    pointCount = 0
    Err.Clear
End Function

Private Function AddRepairCandidateMarker(ByVal oSlide As Slide, ByVal target As Shape, ByVal idx As Long) As Shape
    On Error GoTo FAIL

    Dim marker As Shape
    Set marker = oSlide.Shapes.AddShape(msoShapeRectangle, _
                                        CSng(target.Left - REPAIR_MARK_BLEED_PT), _
                                        CSng(target.Top - REPAIR_MARK_BLEED_PT), _
                                        CSng(target.Width + REPAIR_MARK_BLEED_PT * 2#), _
                                        CSng(target.Height + REPAIR_MARK_BLEED_PT * 2#))
    marker.name = REPAIR_MARK_PREFIX & Format(idx, "000")
    marker.Fill.Visible = msoTrue
    marker.Fill.Transparency = 1
    marker.Line.Visible = msoTrue
    marker.Line.ForeColor.RGB = RGB(255, 128, 0)
    marker.Line.Transparency = 0
    marker.Line.Weight = 1.25
    marker.Line.DashStyle = msoLineDash
    marker.AlternativeText = REPAIR_MARK_TARGET_TAG & "=" & target.name
    On Error Resume Next
    marker.Tags.Add REPAIR_MARK_TARGET_TAG, target.name
    On Error GoTo FAIL
    marker.ZOrder msoBringToFront
    Set AddRepairCandidateMarker = marker
    Exit Function

FAIL:
    Set AddRepairCandidateMarker = Nothing
    Err.Clear
End Function

Private Sub ClearRepairMarksOnSlide(ByVal oSlide As Slide)
    On Error Resume Next

    Dim i As Long
    Dim shp As Shape
    For i = oSlide.Shapes.count To 1 Step -1
        Set shp = oSlide.Shapes(i)
        If IsRepairMarkerName(shp.name) Then shp.Delete
    Next i
    ActiveWindow.Selection.Unselect
    On Error GoTo 0
End Sub

Private Function RepairMarkerTargetName(ByVal marker As Shape) As String
    On Error Resume Next

    RepairMarkerTargetName = marker.Tags(REPAIR_MARK_TARGET_TAG)
    If Len(RepairMarkerTargetName) = 0 Then
        Dim alt As String
        alt = marker.AlternativeText
        If InStr(1, alt, REPAIR_MARK_TARGET_TAG & "=", vbTextCompare) = 1 Then
            RepairMarkerTargetName = Mid$(alt, Len(REPAIR_MARK_TARGET_TAG) + 2)
        End If
    End If
    On Error GoTo 0
End Function

Private Function FindShapeByNameInTree(ByVal shapesColl As Object, ByVal targetName As String) As Shape
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim found As Shape
    For i = 1 To shapesColl.count
        Set shp = shapesColl.Item(i)
        If StrComp(SafeShapeName(shp), targetName, vbTextCompare) = 0 Then
            Set FindShapeByNameInTree = shp
            Exit Function
        End If
        If shp.Type = msoGroup Then
            Set found = FindShapeByNameInTree(shp.GroupItems, targetName)
            If Not found Is Nothing Then
                Set FindShapeByNameInTree = found
                Exit Function
            End If
        End If
    Next i
    Exit Function

FAIL:
    Set FindShapeByNameInTree = Nothing
    Err.Clear
End Function

Private Sub CollectOpeningBBoxes(ByVal shapesColl As Object, ByRef openings() As RepairBBox, ByRef openingCount As Long)
    On Error GoTo FAIL

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    For i = 1 To shapesColl.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = shapesColl.Item(i)
        If Not shp Is Nothing Then nm = shp.name
        If Err.Number <> 0 Or shp Is Nothing Then
            Err.Clear
            On Error GoTo FAIL
            GoTo NextOpeningBBox
        End If
        On Error GoTo FAIL

        If shp.Type = msoGroup Then
            CollectOpeningBBoxes shp.GroupItems, openings, openingCount
        ElseIf IsOpeningMaskShapeName(nm) Or IsOpeningOutputShapeName(nm) Then
            AddRepairBBox openings, openingCount, shp.Left, shp.Top, shp.Left + shp.Width, shp.Top + shp.Height
        End If
NextOpeningBBox:
    Next i
    Exit Sub

FAIL:
    Err.Clear
End Sub

Private Sub AddRepairBBox(ByRef boxes() As RepairBBox, _
                          ByRef boxCount As Long, _
                          ByVal l As Double, _
                          ByVal t As Double, _
                          ByVal r As Double, _
                          ByVal b As Double)
    If r <= l Or b <= t Then Exit Sub

    Dim i As Long
    For i = 0 To boxCount - 1
        If SameRepairBBoxValues(boxes(i), l, t, r, b, 0.75) Then Exit Sub
    Next i

    If boxCount > UBound(boxes) Then ReDim Preserve boxes(0 To UBound(boxes) + 50)
    boxes(boxCount).Left = l
    boxes(boxCount).Top = t
    boxes(boxCount).RightEdge = r
    boxes(boxCount).BottomEdge = b
    boxCount = boxCount + 1
End Sub

Private Function SameRepairBBoxValues(ByRef box As RepairBBox, _
                                      ByVal l As Double, _
                                      ByVal t As Double, _
                                      ByVal r As Double, _
                                      ByVal b As Double, _
                                      ByVal tol As Double) As Boolean
    SameRepairBBoxValues = (Abs(box.Left - l) <= tol And _
                            Abs(box.Top - t) <= tol And _
                            Abs(box.RightEdge - r) <= tol And _
                            Abs(box.BottomEdge - b) <= tol)
End Function

Private Sub AddRepairTarget(ByRef targets() As Shape, ByRef targetCount As Long, ByVal target As Shape)
    Dim i As Long
    Dim nm As String
    nm = SafeShapeName(target)
    For i = 0 To targetCount - 1
        If StrComp(SafeShapeName(targets(i)), nm, vbTextCompare) = 0 Then Exit Sub
    Next i

    If targetCount > UBound(targets) Then ReDim Preserve targets(0 To UBound(targets) + 100)
    Set targets(targetCount) = target
    targetCount = targetCount + 1
End Sub

Private Function ShapeNearAnyOpening(ByVal shp As Shape, _
                                     ByRef openings() As RepairBBox, _
                                     ByVal openingCount As Long, _
                                     ByVal bleed As Double) As Boolean
    Dim i As Long
    For i = 0 To openingCount - 1
        If BBoxesIntersect(shp.Left, shp.Top, shp.Left + shp.Width, shp.Top + shp.Height, _
                           openings(i).Left, openings(i).Top, openings(i).RightEdge, openings(i).BottomEdge, bleed) Then
            ShapeNearAnyOpening = True
            Exit Function
        End If
    Next i
End Function

Private Function EdgeNearAnyOpening(ByVal x1 As Double, _
                                    ByVal y1 As Double, _
                                    ByVal x2 As Double, _
                                    ByVal y2 As Double, _
                                    ByRef openings() As RepairBBox, _
                                    ByVal openingCount As Long, _
                                    ByVal bleed As Double) As Boolean
    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    l = MinD(x1, x2)
    r = MaxD(x1, x2)
    t = MinD(y1, y2)
    b = MaxD(y1, y2)

    Dim i As Long
    For i = 0 To openingCount - 1
        If BBoxesIntersect(l, t, r, b, openings(i).Left, openings(i).Top, openings(i).RightEdge, openings(i).BottomEdge, bleed) Then
            EdgeNearAnyOpening = True
            Exit Function
        End If
    Next i
End Function

Private Function PointNearOpeningButNotSnapped(ByVal x As Double, _
                                               ByVal y As Double, _
                                               ByRef openings() As RepairBBox, _
                                               ByVal openingCount As Long) As Boolean
    Dim i As Long
    Dim dx As Double
    Dim dy As Double
    For i = 0 To openingCount - 1
        If x >= openings(i).Left - REPAIR_OPENING_NEAR_PT And x <= openings(i).RightEdge + REPAIR_OPENING_NEAR_PT And _
           y >= openings(i).Top - REPAIR_OPENING_NEAR_PT And y <= openings(i).BottomEdge + REPAIR_OPENING_NEAR_PT Then
            dx = MinD(Abs(x - openings(i).Left), Abs(x - openings(i).RightEdge))
            dy = MinD(Abs(y - openings(i).Top), Abs(y - openings(i).BottomEdge))
            If (dx > 0.2 And dx <= REPAIR_SNAP_TOLERANCE_PT) Or _
               (dy > 0.2 And dy <= REPAIR_SNAP_TOLERANCE_PT) Then
                PointNearOpeningButNotSnapped = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Function BBoxesIntersect(ByVal aL As Double, _
                                 ByVal aT As Double, _
                                 ByVal aR As Double, _
                                 ByVal aB As Double, _
                                 ByVal bL As Double, _
                                 ByVal bT As Double, _
                                 ByVal bR As Double, _
                                 ByVal bB As Double, _
                                 ByVal bleed As Double) As Boolean
    BBoxesIntersect = (aR >= bL - bleed And aL <= bR + bleed And _
                       aB >= bT - bleed And aT <= bB + bleed)
End Function

Private Function PointsNearlyEqual(ByVal x1 As Double, _
                                   ByVal y1 As Double, _
                                   ByVal x2 As Double, _
                                   ByVal y2 As Double, _
                                   ByVal tol As Double) As Boolean
    PointsNearlyEqual = (Abs(x1 - x2) <= tol And Abs(y1 - y2) <= tol)
End Function

Private Sub AddRepairAxis(ByRef axes() As Double, ByRef axisCount As Long, ByVal value As Double, ByVal tol As Double)
    Dim i As Long
    For i = 0 To axisCount - 1
        If Abs(axes(i) - value) <= tol Then Exit Sub
    Next i

    If axisCount > UBound(axes) Then ReDim Preserve axes(0 To UBound(axes) + 50)
    axes(axisCount) = value
    axisCount = axisCount + 1
End Sub

Private Function SnapToNearestAxis(ByVal value As Double, _
                                   ByRef axes() As Double, _
                                   ByVal axisCount As Long, _
                                   ByVal tol As Double) As Double
    Dim bestValue As Double
    Dim bestDiff As Double
    Dim diff As Double
    Dim i As Long

    bestValue = value
    bestDiff = tol + 1#
    For i = 0 To axisCount - 1
        diff = Abs(value - axes(i))
        If diff < bestDiff Then
            bestDiff = diff
            bestValue = axes(i)
        End If
    Next i

    If bestDiff <= tol Then
        SnapToNearestAxis = bestValue
    Else
        SnapToNearestAxis = value
    End If
End Function

Private Function IsRepairMarkerName(ByVal shapeName As String) As Boolean
    IsRepairMarkerName = (UCase$(shapeName) Like UCase$(REPAIR_MARK_PREFIX) & "*")
End Function

Private Function IsGeneratedMaterialUnitName(ByVal shapeName As String) As Boolean
    Dim nm As String
    nm = UCase$(shapeName)
    IsGeneratedMaterialUnitName = (nm Like "OUT_R_*_*" And Not IsOpeningOutputShapeName(nm))
End Function

Private Function SafeShapeName(ByVal shp As Shape) As String
    On Error Resume Next
    SafeShapeName = shp.name
    On Error GoTo 0
End Function

Private Sub CollectFullCrossingCutsForUnit(ByVal oSlide As Slide, _
                                           ByVal unitShp As Shape, _
                                           ByRef xs() As Double, _
                                           ByRef xCount As Long, _
                                           ByRef ys() As Double, _
                                           ByRef yCount As Long, _
                                           ByVal tol As Double)
    Dim l As Double
    Dim t As Double
    Dim r As Double
    Dim b As Double
    l = unitShp.Left
    t = unitShp.Top
    r = unitShp.Left + unitShp.Width
    b = unitShp.Top + unitShp.Height

    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim pos As Double

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        nm = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo 0

        If nm Like "V_*" Then
            pos = shp.Left + shp.Width / 2
            If pos > l + tol And pos < r - tol Then
                If shp.Top <= t + tol And shp.Top + shp.Height >= b - tol Then
                    AddSplitCoordinate xs, xCount, pos
                End If
            End If
        ElseIf nm Like "H_*" Then
            pos = shp.Top + shp.Height / 2
            If pos > t + tol And pos < b - tol Then
                If shp.Left <= l + tol And shp.Left + shp.Width >= r - tol Then
                    AddSplitCoordinate ys, yCount, pos
                End If
            End If
        End If
    Next i
End Sub

Private Sub AddSplitCoordinate(ByRef arr() As Double, ByRef count As Long, ByVal value As Double)
    If count > UBound(arr) Then ReDim Preserve arr(0 To UBound(arr) + 20)
    arr(count) = value
    count = count + 1
End Sub

Private Function NextOutputIndexForRegion(ByVal oSlide As Slide, ByVal regionName As String) As Long
    Dim maxIdx As Long
    Dim i As Long
    Dim shp As Shape
    Dim prefix As String

    prefix = "OUT_" & regionName & "_"
    maxIdx = 0

    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        On Error GoTo 0

        If Not shp Is Nothing Then
            maxIdx = MaxLong(maxIdx, MaxOutputIndexInTree(shp, prefix))
        End If
    Next i

    NextOutputIndexForRegion = maxIdx + 1
End Function

Private Function MaxOutputIndexInTree(ByVal shp As Shape, ByVal prefix As String) As Long
    On Error GoTo FAIL

    If shp Is Nothing Then Exit Function

    If shp.Type = msoGroup Then
        Dim gi As Long
        Dim childMax As Long
        For gi = 1 To shp.GroupItems.count
            childMax = MaxOutputIndexInTree(shp.GroupItems(gi), prefix)
            If childMax > MaxOutputIndexInTree Then MaxOutputIndexInTree = childMax
        Next gi
        Exit Function
    End If

    Dim nm As String
    Dim suffix As String
    nm = shp.name
    If Left$(nm, Len(prefix)) = prefix Then
        suffix = Mid$(nm, Len(prefix) + 1)
        If IsNumeric(suffix) Then MaxOutputIndexInTree = CLng(suffix)
    End If
    Exit Function

FAIL:
    MaxOutputIndexInTree = 0
    Err.Clear
End Function

Private Function MaxLong(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxLong = a Else MaxLong = b
End Function

Private Function IsShapeLocked(ByVal shp As Shape) As Boolean
    On Error GoTo FAIL

    Dim objShp As Object
    Set objShp = shp
    IsShapeLocked = CBool(CallByName(objShp, "Locked", VbGet))
    Exit Function

FAIL:
    IsShapeLocked = False
    Err.Clear
End Function

Public Sub MergeCells(control As IRibbonControl)
    On Error GoTo FAIL

    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide

    Dim regionNames() As String
    Dim regionCount As Long
    ReDim regionNames(0 To 50)
    regionCount = 0

    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        Dim oSel As ShapeRange
        Dim i As Long
        Set oSel = ActiveWindow.Selection.ShapeRange
        For i = 1 To oSel.count
            CollectGeneratedRegionNamesFromShape oSel(i), regionNames, regionCount
        Next i
    End If

    If regionCount = 0 Or Not RegionListHasMaterialRegion(regionNames, regionCount) Then
        ReDim regionNames(0 To 50)
        regionCount = 0
        CollectGeneratedRegionNamesFromShapes oSlide.Shapes, regionNames, regionCount
    End If

    If regionCount = 0 Then
        If Not g_SuppressMessages Then MsgBox "No generated OUT_ units found to merge.", vbInformation, "Merge"
        Exit Sub
    End If

    Dim mergedCount As Long
    mergedCount = VisualMergeGeneratedRegions(oSlide, regionNames, regionCount)

    If Not g_SuppressMessages Then
        MsgBox "Visual merge complete." & vbCrLf & _
               "Merged pair count: " & mergedCount, vbInformation, "Merge"
    End If
    Exit Sub

FAIL:
    If Not g_SuppressMessages Then MsgBox "Visual merge failed: " & Err.Description, vbExclamation, "Merge"
    Err.Clear
End Sub

Private Function RegionListHasMaterialRegion(ByRef regionNames() As String, ByVal regionCount As Long) As Boolean
    Dim i As Long
    For i = 0 To regionCount - 1
        If Len(regionNames(i)) > 0 And Not IsOpeningRegionName(regionNames(i)) Then
            RegionListHasMaterialRegion = True
            Exit Function
        End If
    Next i
End Function

Private Sub NormalizeMergedPanelStyle(ByVal shp As Shape, ByVal fillColor As Long)
    On Error Resume Next

    ' PowerPoint Union can preserve interior fragment rendering. Resetting fill
    ' before applying the final style prevents merged cells from looking darker.
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoFalse
    DoEvents

    With shp.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = fillColor
        .Transparency = EffectiveOutputTransparency()
    End With

    With shp.Line
        .Visible = msoTrue
        .ForeColor.RGB = fillColor
        .Transparency = 0
        .Weight = DEFAULT_OUTPUT_LINE_WEIGHT_PT
        .DashStyle = msoLineSolid
    End With

    On Error GoTo 0
End Sub

Private Function RegionNameFromOutputShape(ByVal shp As Shape) As String
    On Error GoTo FAIL

    Dim nm As String
    nm = shp.name

    If nm Like "OUT_R_*_*" Then
        RegionNameFromOutputShape = Mid$(nm, 5, InStrRev(nm, "_") - 5)
    ElseIf nm Like "OUT_GROUP_R_*" Then
        RegionNameFromOutputShape = Mid$(nm, Len("OUT_GROUP_") + 1)
    End If

    Exit Function

FAIL:
    RegionNameFromOutputShape = ""
    Err.Clear
End Function

' ---------------------------------------------------------------------------
' ApplyMaterialStyle (Public so modAutoTag can call it)
' ---------------------------------------------------------------------------
Public Sub ApplyMaterialStyle(ByVal shp As Shape, ByVal fillColor As Long)
    If shp Is Nothing Then Exit Sub

    If shp.Type = msoGroup Then
        Dim gi As Long
        For gi = 1 To shp.GroupItems.count
            ApplyMaterialStyle shp.GroupItems(gi), fillColor
        Next gi
        Exit Sub
    End If

    ' 1) Apply border style safely (no hard-fail).
    On Error Resume Next
    With shp.Line
        .Visible = msoTrue
        .ForeColor.RGB = fillColor
        .Transparency = 0
        .Weight = DEFAULT_OUTPUT_LINE_WEIGHT_PT
        .DashStyle = msoLineSolid
    End With
    On Error GoTo 0

    ' 2) Apply fill style safely. Reset visibility first to clear any
    '    complex fill state left by boolean operations (Union/Intersect).
    On Error Resume Next
    shp.Fill.Visible = msoFalse
    DoEvents
    With shp.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = fillColor
        .Transparency = EffectiveOutputTransparency()
    End With
    On Error GoTo 0
End Sub

Private Function EffectiveOutputTransparency() As Single
    If g_FillTransparency < 0.01 Or g_FillTransparency > MAX_OUTPUT_TRANSPARENCY Then
        EffectiveOutputTransparency = DEFAULT_OUTPUT_TRANSPARENCY
    Else
        EffectiveOutputTransparency = g_FillTransparency
    End If
End Function

Private Sub ForceApplyStyleToRegionOutputs(ByVal oSlide As Slide, ByVal regionName As String)
    Dim outPattern As String
    Dim targetColor As Long
    Dim i As Long
    Dim shp As Shape
    Dim shpName As String
    Dim failCount As Long

    outPattern = "OUT_" & regionName & "_*"
    targetColor = MaterialColor(regionName)
    failCount = 0

    ' Pass 1: apply
    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        shpName = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then shpName = shp.name
        On Error GoTo 0

        If shpName Like outPattern Then
            ApplyMaterialStyle shp, targetColor
        End If
    Next i

    DoEvents

    ' Pass 2: verify + re-apply when needed
    For i = 1 To oSlide.Shapes.count
        Set shp = Nothing
        shpName = ""
        On Error Resume Next
        Set shp = oSlide.Shapes(i)
        If Not shp Is Nothing Then shpName = shp.name
        On Error GoTo 0

        If shpName Like outPattern Then
            If Not IsPanelStyleApplied(shp, targetColor) Then
                ApplyMaterialStyle shp, targetColor
                If Not IsPanelStyleApplied(shp, targetColor) Then
                    failCount = failCount + 1
                End If
            End If
        End If
    Next i

    If failCount > 0 Then
        MsgBox "Style apply warning: " & failCount & " OUT shape(s) in region [" & regionName & _
               "] could not be fully styled.", vbExclamation, "Generate Warning"
    End If
End Sub

Private Function IsPanelStyleApplied(ByVal shp As Shape, ByVal fillColor As Long) As Boolean
    On Error GoTo FAIL

    If shp Is Nothing Then GoTo FAIL
    If shp.Type = msoGroup Then
        IsPanelStyleApplied = False
        Exit Function
    End If

    IsPanelStyleApplied = (shp.Line.Visible = msoTrue) And _
                          (shp.Fill.Visible = msoTrue) And _
                          (shp.Line.ForeColor.RGB = fillColor) And _
                          (shp.Fill.ForeColor.RGB = fillColor) And _
                          (shp.Line.Transparency <= 0.001) And _
                          (shp.Fill.Transparency < 1#)
    Exit Function

FAIL:
    IsPanelStyleApplied = False
    Err.Clear
End Function

Public Sub RepairAllOutStylesHard()
    Dim sld As Slide
    Dim i As Long
    Dim shp As Shape
    Dim nm As String
    Dim regionName As String
    Dim totalOut As Long
    Dim failCount As Long

    Set sld = ActiveWindow.View.Slide
    totalOut = 0
    failCount = 0

    For i = 1 To sld.Shapes.count
        Set shp = Nothing
        nm = ""

        On Error Resume Next
        Set shp = sld.Shapes(i)
        If Not shp Is Nothing Then nm = shp.name
        On Error GoTo 0

        If nm Like "OUT_R_*_*" Then
            totalOut = totalOut + 1
            regionName = Mid$(nm, 5, InStrRev(nm, "_") - 5)
            If Not TryHardApply(shp, MaterialColor(regionName)) Then
                failCount = failCount + 1
            End If
        End If
    Next i

    If failCount > 0 Then
        MsgBox "OUT total=" & totalOut & ", failed=" & failCount, vbExclamation, "RepairAllOutStylesHard"
    End If
End Sub

Private Function TryHardApply(ByVal shp As Shape, ByVal fillColor As Long) As Boolean
    On Error GoTo FAIL

    If shp Is Nothing Then GoTo FAIL

    If shp.Type = msoGroup Then
        Dim gi As Long
        For gi = 1 To shp.GroupItems.count
            If Not TryHardApply(shp.GroupItems(gi), fillColor) Then GoTo FAIL
        Next gi
        TryHardApply = True
        Exit Function
    End If

    With shp.Line
        .Visible = msoTrue
        .ForeColor.RGB = fillColor
        .Transparency = 0
        .Weight = DEFAULT_OUTPUT_LINE_WEIGHT_PT
        .DashStyle = msoLineSolid
    End With

    With shp.Fill
        .Visible = msoTrue
        .Solid
        .ForeColor.RGB = fillColor
        .Transparency = 0
        .Transparency = EffectiveOutputTransparency()
    End With

    TryHardApply = True
    Exit Function

FAIL:
    TryHardApply = False
    Err.Clear
End Function


' ===========================================================================
' DoPreviewGrid_Ribbon
' ===========================================================================
Public Sub DoPreviewGrid_Ribbon(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide
    Dim shpCount As Integer
    On Error Resume Next
    shpCount = oSlide.Shapes.count
    On Error GoTo 0
    Dim si As Integer, tempShp As Shape, shpName As String
    Dim previewCount As Integer: previewCount = 0
    For si = 1 To shpCount
        Set tempShp = Nothing: shpName = ""
        On Error Resume Next
        Set tempShp = oSlide.Shapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0
        If shpName Like "H_*" Or shpName Like "V_*" Then
            ' Keep source divider lines visually on top for easier review.
            On Error Resume Next
            tempShp.ZOrder msoBringToFront
            On Error GoTo 0

            Dim hlShp As Shape
            Set hlShp = oSlide.Shapes.AddLine( _
                tempShp.Left, tempShp.Top, _
                tempShp.Left + tempShp.Width, tempShp.Top + tempShp.Height)
            hlShp.name = "PREVIEW_" & shpName & "_" & previewCount
            With hlShp.Line
                .ForeColor.RGB = RGB(255, 0, 0)
                .Weight = DEFAULT_OUTPUT_LINE_WEIGHT_PT
                .DashStyle = msoLineDash
            End With
            previewCount = previewCount + 1
        End If
    Next si
    If previewCount = 0 Then
        MsgBox "No cut lines (H_* / V_*) found.", vbExclamation, "Preview Grid"
    End If
End Sub

' ===========================================================================
' ClearPreview
' ===========================================================================
Public Sub ClearPreview(control As IRibbonControl)
    Dim oSlide As Slide
    Set oSlide = ActiveWindow.View.Slide
    Dim shpCount As Integer
    On Error Resume Next
    shpCount = oSlide.Shapes.count
    On Error GoTo 0
    Dim toDelete(255) As Shape
    Dim cnt As Integer: cnt = 0
    Dim si As Integer, tempShp As Shape, shpName As String
    For si = 1 To shpCount
        Set tempShp = Nothing: shpName = ""
        On Error Resume Next
        Set tempShp = oSlide.Shapes(si)
        If Not tempShp Is Nothing Then shpName = tempShp.name
        On Error GoTo 0
        If shpName Like "PREVIEW_*" Then
            Set toDelete(cnt) = tempShp: cnt = cnt + 1
        End If
    Next si
    Dim i As Integer
    For i = 0 To cnt - 1
        On Error Resume Next
        toDelete(i).Delete
        On Error GoTo 0
    Next i
End Sub

