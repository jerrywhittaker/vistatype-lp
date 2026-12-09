VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Sh_Equation_Review_Form 
   Caption         =   "Review Equations (432)"
   ClientHeight    =   2895
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6165
   OleObjectBlob   =   "Sh_Equation_Review_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Sh_Equation_Review_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Sh_Equation_Review_Form  -  "Review Equations (432)"
'
' Version: 1.0  Date: 12/6/2026
'
' The box for Equation Review (Jerry, 12/6/2026), made from Locate This Picture (404). It stays
' open - shown with .Show vbModeless by Sh_Eqr_Open - so the transcriber can work on each equation
' between presses. Every button calls a macro in LPandBrlMacros; nothing here touches the book.
'
' KeyDown on every button, because while this box has the keyboard Word never sees F6 at all.
' QueryClose sends the title bar's X through the same Done as the button.

Private Sub NextButton_Click()
    Sh_Eqr_Next
End Sub

Private Sub PrevButton_Click()
    Sh_Eqr_Previous
End Sub

Private Sub DoneButton_Click()
    Sh_Eqr_Done
End Sub

Private Sub NextButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Sh_Eqr_KeyToDocument
    End If
End Sub

Private Sub PrevButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Sh_Eqr_KeyToDocument
    End If
End Sub

Private Sub DoneButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF6 Then
        KeyCode = 0
        Sh_Eqr_KeyToDocument
    End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Sh_Eqr_Done
    End If
End Sub

Private Sub UserForm_Initialize()
    ' The .frx is a copy of 404's and holds "Picture 1 of 1"; Sh_Eqr_Go writes the real line.
    StepText.Caption = ""
    KeyHelp.Caption = "Use F6 or Shift+F6 to move between the document and this box."

    ' CENTERED ON THE WORD WINDOW, guarded as 375 is: reading Application.Left has hung a Word
    ' with no desktop.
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
