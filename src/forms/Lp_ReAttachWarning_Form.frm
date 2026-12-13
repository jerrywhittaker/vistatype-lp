VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Lp_ReAttachWarning_Form 
   Caption         =   "Template Re-Attachment Cautions (349)"
   ClientHeight    =   8100
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12075
   OleObjectBlob   =   "Lp_ReAttachWarning_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Lp_ReAttachWarning_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Version: 1.2  Date: 12/13/2026 - new wording (Jerry): what form 338 is filled in with on a re-attach, what a
'                                 re-attach can correct, and what it can disturb. The form is wider to hold it.
' Version: 1.1  Date: 7/24/2026 - no longer runs "MS_Set_Word_Config_For_Large_Print" on form open
'
Private Sub CmdNoButton_Click()
    Unload Me
End Sub

Private Sub CmdYesButton_Click()
    ' 8/12/2026 - the "Lp_GP_String_1 = 'Doc_Is_Already_LP'" line that used to sit here is
    ' gone. Lp_Attach_Lp_Template now sets Lp_Doc_Was_Already_LP before it shows this form,
    ' and on every other path too. Writing the answer into the shared, never-cleared
    ' Lp_GP_String_1 was what made later attaches skip their file cleanup.
    Lp_ReAttachWarning_Form.Hide
    Lp_Attach_An_Lp_Template_Form.Show
    Unload Me
End Sub

Private Sub userform_terminate() 'red X was clicked
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    ' 7/24/2026 - removed "MS_Set_Word_Config_For_Large_Print": opening the document already
    '             configures Word for large print, and re-running it here reset the user's
    '             Styles-pane options (show filter / sort order) every time this form opened.
    ' From: https://www.thespreadsheetguru.com/the-code-vault/launch-vba-userforms-in-correct-window-with-dual-monitors
    ' Start Userform Centered inside Word Screen (for dual monitors)
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (0.5 * Application.Width) - (0.5 * Me.Width)
    Me.Top = Application.Top + (0.5 * Application.Height) - (0.5 * Me.Height)
End Sub
