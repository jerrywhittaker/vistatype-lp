VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Dx_Prodnotes_Or_Alt_Text_Form 
   Caption         =   "Prodnotes and Alt-Text (452)"
   ClientHeight    =   2790
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5820
   OleObjectBlob   =   "Dx_Prodnotes_Or_Alt_Text_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Dx_Prodnotes_Or_Alt_Text_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Dx_Prodnotes_Or_Alt_Text_Form - Prodnotes and Alt-Text (452), braille File Cleanup group
' Opened by Dx_Prodnotes_Alt_Text_Menu_Starter - Jerry, 12/29/2026. The braille twin of 438.
'
' Asks which the transcriber wants to work on, and hands the answer back in Lp_Pat_Choice. The
' starter opens Prodnote Review (417) or Alt-Text Review (453) once this box has gone. Cancel and
' the red X leave no answer, and nothing opens.
'
' Each button looks first (Sh_Pat_Has_Any). With none in the book it says so, 419 or 442, and this
' box stays up, so the other can be chosen; the macros on the two menus then need not look.
'
' Version: 1.1  Date: 12/29/2026 - the two buttons look before they answer (Jerry)
' Version: 1.0  Date: 12/29/2026

Private Sub ProdnotesButton_Click()
    If Not Sh_Pat_Has_Any("Prodnotes", True) Then Exit Sub
    Lp_Pat_Choice = "Prodnotes"
    Unload Me
End Sub

Private Sub AltTextButton_Click()
    If Not Sh_Pat_Has_Any("Alt-Text", True) Then Exit Sub
    Lp_Pat_Choice = "Alt-Text"
    Unload Me
End Sub

Private Sub Cmd_Cancel_Click()
    Lp_Pat_Choice = ""
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    'The red X is Cancel: it leaves no answer, and the box then closes by itself.
    If CloseMode = vbFormControlMenu Then Lp_Pat_Choice = ""
End Sub

Private Sub UserForm_Initialize()
    ' Start the form centered inside the Word window (for dual monitors)
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (0.5 * Application.Width) - (0.5 * Me.Width)
    Me.Top = Application.Top + (0.5 * Application.Height) - (0.5 * Me.Height)
End Sub
