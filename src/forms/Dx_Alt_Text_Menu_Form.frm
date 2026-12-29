VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Dx_Alt_Text_Menu_Form 
   Caption         =   "Alt-Text Review (453)"
   ClientHeight    =   3510
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5805
   OleObjectBlob   =   "Dx_Alt_Text_Menu_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Dx_Alt_Text_Menu_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Dx_Alt_Text_Menu_Form - Alt-Text Review (453), opened by Alt-Text on Prodnotes and Alt-Text (452)
' - Jerry, 12/29/2026. The same choices as the braille Prodnote Review (417), for the pictures'
' Alt-Text. The two picture tools that were on 417 are only on Background and Picture Tools (344)
' now (Jerry, 12/29/2026).
'
' EVERY BUTTON GOES THROUGH THE BRIDGE, as on 417: this menu is modal, and Review Alt-Text (454)
' stays open, which cannot paint or be clicked while a modal form's handler is still running.
'
' Version: 1.1  Date: 12/29/2026 - Jerry: Convert All is the middle button and Delete All the
'                                 bottom one, as on large print's 439. Layout only.
' Version: 1.0  Date: 12/29/2026

Private Sub Run_After_Menu(ByVal macroName As String)
    Me.Hide
    Sh_BridgeTargetMacro = macroName
    Application.OnTime Now, "Sh_StartSpinnerBridge"
    Unload Me
End Sub

Private Sub ReviewAltTextButton_Click()
    Run_After_Menu "Dx_Review_Alt_Text"
End Sub

Private Sub ConvertAllButton_Click()
    Run_After_Menu "Dx_Convert_All_Alt_Text_To_TN"
End Sub

Private Sub DeleteAllButton_Click()
    Run_After_Menu "Dx_Delete_All_Alt_Text"
End Sub

Private Sub Cmd_Cancel_Click()
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    ' Start the form centered inside the Word window (for dual monitors)
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (0.5 * Application.Width) - (0.5 * Me.Width)
    Me.Top = Application.Top + (0.5 * Application.Height) - (0.5 * Me.Height)
End Sub
