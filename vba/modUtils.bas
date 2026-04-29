Attribute VB_Name = "modUtils"
Option Explicit

' ============================================================
'  modUtils - Common Utility Functions
' ============================================================

Public Function MakeUID(ByVal sec As String, ByVal zone As String, _
                        ByVal regIdx As Integer, _
                        ByVal row As Integer, ByVal col As Integer) As String
    MakeUID = sec & "-" & zone & "-REG" & Format(regIdx, "00") & "-R" & Format(row, "00") & "-C" & Format(col, "00")
End Function

Public Function NowIsoString() As String
    NowIsoString = Format(Now(), "yyyy-mm-dd") & "T" & Format(Now(), "hh:mm:ss")
End Function

Public Function EscapeJson(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    EscapeJson = s
End Function

Public Function DblToJson(ByVal d As Double) As String
    Dim s As String
    s = CStr(d)
    s = Replace(s, ",", ".") ' Fix for European locales
    If InStr(s, ".") = 0 And InStr(UCase(s), "E") = 0 Then
        s = s & ".0"
    End If
    DblToJson = s
End Function

Public Sub GetSlideSize(ByVal prs As Presentation, _
                         ByRef outW As Double, ByRef outH As Double)
    outW = prs.PageSetup.SlideWidth
    outH = prs.PageSetup.SlideHeight
End Sub

' --- JSON String Builders ---

Public Function jsonStr(ByVal s As String) As String
    jsonStr = """" & EscapeJson(s) & """"
End Function

Public Function JsonKV_Str(ByVal k As String, ByVal v As String) As String
    JsonKV_Str = """" & k & """: """ & EscapeJson(v) & """"
End Function

Public Function JsonKV_Num(ByVal k As String, ByVal v As Double) As String
    JsonKV_Num = """" & k & """: " & DblToJson(v)
End Function

Public Function JsonKV_Int(ByVal k As String, ByVal v As Long) As String
    JsonKV_Int = """" & k & """: " & CStr(v)
End Function

Public Function JsonKV_Bool(ByVal k As String, ByVal v As Boolean) As String
    JsonKV_Bool = """" & k & """: " & IIf(v, "true", "false")
End Function

Public Function JsonKV_Null(ByVal k As String) As String
    JsonKV_Null = """" & k & """: null"
End Function

' ============================================================
'  Color Definition Dictionary (Single Source of Truth)
' ============================================================
Public Function GetZoneColor(ByVal zoneType As String) As Long
    Dim safeZone As String: safeZone = UCase(Trim(zoneType))
    Select Case safeZone
        Case "GLASS", "G":     GetZoneColor = RGB(173, 216, 230) ' Light Blue
        Case "ALUM", "A":      GetZoneColor = RGB(160, 160, 160) ' Silver/Gray
        Case "SPG", "S":       GetZoneColor = RGB(144, 238, 144) ' Light Green
        Case "OPEN", "O":      GetZoneColor = RGB(255, 182, 193) ' Light Pink
        Case "LOUVER", "L":    GetZoneColor = RGB(222, 184, 135) ' Burlywood
        Case Else:             GetZoneColor = RGB(255, 255, 200) ' Default Yellow
    End Select
End Function
