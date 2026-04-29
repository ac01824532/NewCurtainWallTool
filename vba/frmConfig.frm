VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmConfig 
   Caption         =   "Curtain Wall Tool Settings"
   ClientHeight    =   3585
   ClientLeft      =   120
   ClientTop       =   470
   ClientWidth     =   7250
   OleObjectBlob   =   "frmConfig.frx":0000
   StartUpPosition =   1  'ËùŒÙÒ•´°ÖÐÑë
End
Attribute VB_Name = "frmConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public m_Confirmed As Boolean
Public m_Action    As Integer ' 1=Preview, 2=Current, 3=All

Public Property Get Confirmed() As Boolean
    Confirmed = m_Confirmed
End Property

Private Sub UserForm_Initialize()
    m_Confirmed = False
    m_Action = 0

    cboSection.Clear
    Dim sections As Variant, s As Variant
    sections = Array("YR-U", "T-P", "O-K", "J-F", "AR-E")
    For Each s In sections
        cboSection.AddItem CStr(s)
    Next s

    If g_ManualSection <> "" Then
        cboSection.Text = g_ManualSection
        optManual.Value = True
        cboSection.Enabled = True
    Else
        cboSection.ListIndex = 0
        optAutoDetect.Value = True
        cboSection.Enabled = False
    End If

    txtMinSize.Text = CStr(IIf(g_MinSizePt > 0, g_MinSizePt, 5))
    txtTolerance.Text = CStr(IIf(g_Tolerance > 0, g_Tolerance, 0.5))

    If g_OutputPath <> "" Then
        txtOutputPath.Text = g_OutputPath
    Else
        On Error Resume Next
        txtOutputPath.Text = ActivePresentation.Path & "\units_detected.json"
        On Error GoTo 0
    End If

    optAllSlides.Value = True
    chkPreviewFirst.Value = False
End Sub

Private Sub optAutoDetect_Click()
    cboSection.Enabled = False
End Sub

Private Sub optManual_Click()
    cboSection.Enabled = True
End Sub

Private Sub txtMinSize_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii <> 8 And KeyAscii <> 46 And (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

Private Sub txtTolerance_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii <> 8 And KeyAscii <> 46 And (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

Private Sub btnBrowse_Click()
    Dim fd As FileDialog
    Dim selectedPath As String
    
    On Error Resume Next
    ' Use 4 (msoFileDialogFolderPicker) because PPT doesn't support SaveAs
    Set fd = Application.FileDialog(4)
    On Error GoTo 0

    ' Fallback if FolderPicker fails or isn't supported
    If fd Is Nothing Then
        Dim manual As String
        manual = InputBox("Please enter the full folder path:", "Manual Input", txtOutputPath.Text)
        If Trim(manual) <> "" Then txtOutputPath.Text = Trim(manual)
        Exit Sub
    End If

    fd.Title = "Select Folder to Save JSON"
    
    ' If the user selects a folder
    If fd.Show = -1 Then
        selectedPath = fd.SelectedItems(1)
        ' Ensure the path ends with a backslash
        If Right(selectedPath, 1) <> "\" Then selectedPath = selectedPath & "\"
        
        ' Auto-append the filename to the selected folder path
        txtOutputPath.Text = selectedPath & "units_detected.json"
    End If
    
    Set fd = Nothing
End Sub

Private Sub btnOK_Click()
    If Not IsNumeric(txtMinSize.Text) Or CDbl(txtMinSize.Text) <= 0 Then
        MsgBox "Min grid size must be a positive number.", vbExclamation, "Validation"
        txtMinSize.SetFocus: Exit Sub
    End If

    If Not IsNumeric(txtTolerance.Text) Or CDbl(txtTolerance.Text) <= 0 Then
        MsgBox "Tolerance must be a positive number.", vbExclamation, "Validation"
        txtTolerance.SetFocus: Exit Sub
    End If

    If Trim(txtOutputPath.Text) = "" Then
        MsgBox "Please specify an output path.", vbExclamation, "Validation"
        txtOutputPath.SetFocus: Exit Sub
    End If

    g_MinSizePt = CDbl(txtMinSize.Text)
    g_Tolerance = CDbl(txtTolerance.Text)
    g_OutputPath = Trim(txtOutputPath.Text)

    If optManual.Value And cboSection.ListIndex >= 0 Then
        g_ManualSection = Trim(cboSection.Text)
    Else
        g_ManualSection = ""
    End If

    If chkPreviewFirst.Value Then
        m_Action = 1
    ElseIf optCurrentSlide.Value Then
        m_Action = 2
    Else
        m_Action = 3
    End If

    m_Confirmed = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    m_Confirmed = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        btnCancel_Click
    End If
End Sub
