VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Sh_Equation_Review_Menu_Form 
   Caption         =   "Equation Review (431)"
   ClientHeight    =   3075
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "Sh_Equation_Review_Menu_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Sh_Equation_Review_Menu_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Sh_Equation_Review_Menu_Form  -  "Equation Review (431)", both ribbon tabs' File Cleanup group
'
' Version: 1.1  Date: 12/9/2026 - Jerry: each button shows its count ("All Equations - Count = 1,528"),
'                                set by Sh_Eqr_Menu_Start before Show
' Version: 1.0  Date: 12/6/2026 - Jerry
'
' Opened by Lp_Equation_Review_Menu_Starter and Dx_Equation_Review_Menu_Starter only when the
' document holds at least one equation (else message 435). Each choice opens Review Equations
' (432) through the OnTime bridge, as Prodnote Review (425) does: a box that stays open cannot be
' shown from under a modal form's click handler. Cancel and the red X run nothing.

Private Sub Run_After_Menu(ByVal macroName As String)
    Me.Hide
    Sh_BridgeTargetMacro = macroName
    Application.OnTime Now, "Sh_StartSpinnerBridge"
    Unload Me
End Sub

Private Sub AllButton_Click()
    Run_After_Menu "Sh_Eqr_All"
End Sub

Private Sub MathTypeButton_Click()
    Run_After_Menu "Sh_Eqr_MathType"
End Sub

Private Sub OMMLButton_Click()
    Run_After_Menu "Sh_Eqr_OMML"
End Sub

Private Sub CancelButton_Click()
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    ' Alt+A, Alt+M, Alt+O; Cancel's Alt+C is set in the form itself.
    AllButton.Accelerator = "A"
    MathTypeButton.Accelerator = "M"
    OMMLButton.Accelerator = "O"
    CancelButton.Cancel = True

    ' Centered on the Word window, guarded as 404 is: reading Application.Left has hung a Word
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
