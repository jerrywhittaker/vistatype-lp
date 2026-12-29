VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Dx_Prodnotes_Alt_Text_Menu_Form 
   Caption         =   "Prodnote Review (417)"
   ClientHeight    =   3510
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5805
   OleObjectBlob   =   "Dx_Prodnotes_Alt_Text_Menu_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Dx_Prodnotes_Alt_Text_Menu_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Dx_Prodnotes_Alt_Text_Menu_Form - Prodnote Review (417), braille File Cleanup group
' Opened by Dx_Prodnotes_Alt_Text_Menu_Starter, from Prodnotes on Prodnotes and Alt-Text (452).
'
' Version: 1.6  Date: 12/29/2026 - Jerry: Convert All is the middle button and Delete All the
'                                 bottom one, as on large print's 425. Layout only.
' Version: 1.5  Date: 12/29/2026 - Jerry: prodnotes only, as large print's Prodnote Review (425).
'                                 Titled Prodnote Review (it was Prodnotes and Alt-Text); Resize
'                                 Throughout Pictures and Locate the Picture are only on large
'                                 print's 344 now; the form is shorter. The name is from before.
' Version: 1.4  Date: 11/7/2026 - Review/Edit/Delete Prodnotes runs Dx_Review_Prodnotes, which
'                                 opens Review Prodnotes (418). Code only; Jerry's layout is
'                                 untouched.
' Version: 1.3  Date: 11/6/2026 - Jerry's Alt keys, made in the VBA editor: Convert All Prodnotes
'                                 to TN Style is Alt+A (was Alt+C, which Cancel also had), and
'                                 Review/Edit/Delete Prodnotes is Alt+R. All six keys now differ.
'                                 ReviewProdnotes still has no Click handler (Jerry is writing it).
' Version: 1.2  Date: 11/6/2026 - Jerry's second layout, made in the VBA editor: a new
'                                 Review/Edit/Delete Prodnotes button (ReviewProdnotes) at the
'                                 top, with Image8 moved up beside it; the other buttons moved
'                                 down; hover text for Delete and Resize corrected; form shorter.
'                                 ReviewProdnotes has no Alt key and no Click handler yet.
' Version: 1.1  Date: 11/6/2026 - Jerry's layout, made in the VBA editor: Delete All Prodnotes
'                                 (Alt+D), Convert All Prodnotes to TN Style (Alt+C), Resize
'                                 Throughout Pictures in a Selected Range - Edit Alt-Text (Alt+T),
'                                 Locate the Picture in the Clipboard (Alt+L), Cancel (Alt+C) full
'                                 width at the bottom; an icon beside each button; the form taller.
' Version: 1.0  Date: 11/6/2026 - new (Jerry). Delete Prodnotes and Prodnote to TN moved here off
'                                 the braille ribbon; Resize Throughout Pictures in a Selected
'                                 Range and Locate the Picture in the Clipboard are the same
'                                 macros as the buttons on the large-print Background and Picture
'                                 Tools (344). Alt+D, Alt+T, Alt+R, Alt+L, Alt+C.
'
' EVERY BUTTON GOES THROUGH THE BRIDGE. This menu is modal, and Review Prodnotes (418) stays open,
' which cannot paint or be clicked while a modal form's handler is still running.
' So the macro is named in Sh_BridgeTargetMacro and started by Application.OnTime once the menu
' has gone, as Background and Picture Tools (344) does. All three go the same way, so that they
' start alike, with nothing of this menu still on screen.
'
' The menu checks no template: each macro checks what it needs itself. Prodnote to TN asks for
' the BANA template (394); Delete Prodnotes works on any book. Review
' Prodnotes works on any book too, and asks for the BANA template only when Convert This to TN
' Style is pressed.

Private Sub Run_After_Menu(ByVal macroName As String)
    Dx_Prodnotes_Alt_Text_Menu_Form.Hide
    Sh_BridgeTargetMacro = macroName
    Application.OnTime Now, "Sh_StartSpinnerBridge"
    Unload Me
End Sub

Private Sub ReviewProdnotes_Click()
    Run_After_Menu "Dx_Review_Prodnotes"
End Sub

Private Sub DeleteProdnotesButton_Click()
    Run_After_Menu "Sh_Delete_Prodnote_Paragraphs"
End Sub

Private Sub ProdnoteToTNButton_Click()
    Run_After_Menu "Dx_Change_Prodnotes_To_Transcriber_Notes"
End Sub

Private Sub Cmd_Cancel_Click()
    Unload Me
End Sub

Private Sub userform_terminate() 'red X was clicked - nothing runs, the same as Cancel
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    ' Start the form centered inside the Word window (for dual monitors)
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (0.5 * Application.Width) - (0.5 * Me.Width)
    Me.Top = Application.Top + (0.5 * Application.Height) - (0.5 * Me.Height)
End Sub
