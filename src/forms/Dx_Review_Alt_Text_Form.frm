VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Dx_Review_Alt_Text_Form 
   Caption         =   "Review Alt-Text (454)"
   ClientHeight    =   6210
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8640.001
   OleObjectBlob   =   "Dx_Review_Alt_Text_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Dx_Review_Alt_Text_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Dx_Review_Alt_Text_Form - Review Alt-Text (454), opened by Review/Edit/Delete Alt-Text on the
' braille Alt-Text Review (453) - Jerry, 12/29/2026
'
' The braille twin of 440, with Convert This to TN Style in place of the two box styles and their
' prefixes. The Alt-Text is shown and EDITED HERE, in AltWordsText. What is typed goes into the
' picture when the transcriber presses any button but Delete, presses F6, or clicks in the book.
'
' It stays open - shown with .Show vbModeless by Lp_Alt_Open. Every button calls a macro in
' LPandBrlMacros; nothing here touches the book. The controls the macros use have the same names as
' on 440 (Lp_Alt_Box). KeyDown on every button and the text box, because while this box has the
' keyboard Word never sees F6. QueryClose sends the X through Done.
'
' Version: 1.0  Date: 12/29/2026

Private Sub NextButton_Click()
    Lp_Alt_Next
End Sub

Private Sub PrevButton_Click()
    Lp_Alt_Previous
End Sub

Private Sub DeleteButton_Click()
    Lp_Alt_Delete
End Sub

Private Sub ConvertButton_Click()
    Dx_Alt_Convert
End Sub

Private Sub DoneButton_Click()
    Lp_Alt_Done
End Sub

Private Sub AltWordsText_Change()
    Lp_Alt_Typed
End Sub

Private Sub NextButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Lp_Alt_KeyToDocument
    End If
End Sub

Private Sub PrevButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Lp_Alt_KeyToDocument
    End If
End Sub

Private Sub DeleteButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Lp_Alt_KeyToDocument
    End If
End Sub

Private Sub ConvertButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Lp_Alt_KeyToDocument
    End If
End Sub

Private Sub DoneButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Lp_Alt_KeyToDocument
    End If
End Sub

Private Sub AltWordsText_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Lp_Alt_KeyToDocument
    End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Lp_Alt_Done
    End If
End Sub

Private Sub UserForm_Initialize()
    KeyHelp.Caption = "Use F6 or Shift+F6 to move between the document and this box. " _
                    & "Edit the Alt-Text of the selected picture above. Convert moves it into a " _
                    & "Transcriber Note below the picture."
    TallyText.Caption = ""
    AltWordsLabel.Caption = "Alt-Text"
    AltWordsLabel.Accelerator = "A"

    ' CENTERED ON THE WORD WINDOW, guarded as 404 and 440 are: reading Application.Left has hung
    ' a Word with no desktop.
    Dim wantLeft As Single, wantTop As Single
    Dim placed As Boolean

    On Error Resume Next
    wantLeft = Application.Left + (Application.Width - Me.Width) / 2
    wantTop = Application.Top + (Application.Height - Me.Height) / 2
    placed = (Err.Number = 0)
    Err.Clear
    If placed Then
        Me.StartUpPosition = 0
        Me.Left = wantLeft
        Me.Top = wantTop
        Err.Clear
    End If
    On Error GoTo 0
End Sub
