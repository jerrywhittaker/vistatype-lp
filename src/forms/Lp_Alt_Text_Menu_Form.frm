VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Lp_Alt_Text_Menu_Form 
   Caption         =   "Alt-Text Review (439)"
   ClientHeight    =   3630
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5820
   OleObjectBlob   =   "Lp_Alt_Text_Menu_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Lp_Alt_Text_Menu_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Lp_Alt_Text_Menu_Form - Alt-Text Review (439), opened by Alt-Text on Prodnotes and Alt-Text (438)
' - Jerry, 12/27/2026. The same choices as Prodnote Review (425), for the pictures' Alt-Text.
'
' EVERY BUTTON GOES THROUGH THE BRIDGE, as on 425: this menu is modal, and Review Alt-Text (440)
' stays open, which cannot paint or be clicked while a modal form's handler is still running.
'
' Version: 1.0  Date: 12/27/2026

Private Sub Run_After_Menu(ByVal macroName As String)
    Me.Hide
    Sh_BridgeTargetMacro = macroName
    Application.OnTime Now, "Sh_StartSpinnerBridge"
    Unload Me
End Sub

Private Sub ReviewAltTextButton_Click()
    Run_After_Menu "Lp_Review_Alt_Text"
End Sub

Private Sub ConvertAllButton_Click()
    Run_After_Menu "Lp_Convert_All_Alt_Text_To_Box"
End Sub

Private Sub DeleteAllButton_Click()
    Run_After_Menu "Lp_Delete_All_Alt_Text"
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
