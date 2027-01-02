Attribute VB_Name = "ShNonModalMessage"
Option Explicit
Public Sh_BridgeTargetMacro As String

' --- $pg validation helper state ------------------------------------------------------
' VBA requires every module-level declaration to sit ABOVE the first procedure. These
' lived at the foot of the module with the rest of the helper and would not compile:
' "Compile error in hidden module: ShNonModalMessage" (7/27/2026).
Private Sh_PgVal_TempDoc As Document        ' the tag list
Private Sh_PgVal_SourceDoc As Document      ' the document being validated
Private Sh_PgVal_LastParaStart As Long      ' character start of the tag last worked from
Private Sh_PgVal_TitleText As String        ' "VistaType LP" or "Braille Macros"

' Where each entry of the tag list came from in the book: one Range per entry, in list order, made
' when the list was built (10/16/2026). Word moves a Range along as the book is edited, so Locate
' can go to the very tag an entry stands for - the second copy of a page that is there twice, or an
' EBAE "$pg[[*ii*]]v" whose only visible text is "$pg" - where searching for the text would land
' on the first match. No bookmarks, so nothing is left behind in the book. Emptied by Done.
Private Sh_PgVal_Sources As Collection

' Which menu is on screen: 0 none, 2 Sh_Valid_Ref_Pg_No_2_Form (the tag list), 4
' Sh_Valid_Ref_Pg_No_4_Form (the document being validated). Tracked rather than asked, because
' READING .Visible ON AN UNLOADED FORM LOADS IT - touching any member of a UserForm's default
' instance creates it and runs its UserForm_Initialize there and then. Asking "is the menu up?"
' would therefore put one up. 8/23/2026.
Private Sh_PgVal_MenuIsOn As Long

' The two menus' window titles, written out here rather than read off the forms. Reading
' Sh_Valid_Ref_Pg_No_4_Form.Caption would CREATE the form if it were not loaded - the same trap as
' .Visible above - and the one moment that matters is exactly the moment it might not be loaded.
' These must match the Caption in each form's designer header, and they are also what the
' transcriber sees in the title bar. 8/23/2026.
'
' THE NUMBERS WERE MISSING HERE, 9/22/2026, issue 16: the forms gained their dialog numbers and
' these two were not brought along. Windows matches the WHOLE title when it looks a window up, so
' the handle came back 0, Sh_PgVal_FocusMenu read that as "no menu on screen", and F6 gave itself
' up on the first press. Found by reading; not pressed in Word.
' tests/test_form_caption_constants_match.py holds each constant to its form's caption from now on.
Private Const SH_PGVAL_TITLE_LIST As String = "Validate $pg Tags (364)"
Private Const SH_PGVAL_TITLE_DOC As String = "Delete/change/add $pg (366)"

' The macro is named in FULL - project, module, procedure - the same shape src/keymap uses, and
' for the same reason: a bare name is resolved when the key is PRESSED, against whatever projects
' are loaded then, and if it does not resolve the transcriber gets Word's "the macro cannot be
' found or has been disabled" instead of a menu. Note the module is ShNonModalMessage, not
' LPandBrlMacros - the natural mistake, since every other key assignment in this project points at
' LPandBrlMacros. (Until 9/23/2026 this named Sh_PgVal_ToggleFocus; the key is now shared by every
' box that stays open - see Sh_Box_Opened.)
Private Const SH_BOX_KEY_MACRO As String = "LPandBRL.ShNonModalMessage.Sh_Box_ToggleFocus"

' The newest box's own Alt keys, bound in Word while it is up (Sh_Box_AltKeys, 10/30/2026). One
' macro per key, named for the key - Alt+F runs Sh_Box_Alt_F - because a key binding cannot hand
' a macro an argument. Named in full for the same reason as SH_BOX_KEY_MACRO.
Private Const SH_BOX_ALT_MACRO As String = "LPandBRL.ShNonModalMessage.Sh_Box_Alt_"

' The boxes that stay open and are up now, oldest first, newest last: "" when none, else like
' "|pg|tocb|". The newest has F6, and only the newest watches the cursor. Wiped by End, like every
' module variable - and End takes the boxes down too, so the two stay in step; the binding left
' behind is removed by the first F6 afterwards (Sh_Box_ToggleFocus).
Private Sh_Box_Stack As String

' Which box's Alt keys are bound in Word now, by the name Sh_Box_AltName gives it ("pg2" or "pg4"
' for the $pg menus): "" when none. End wipes this and leaves the bindings behind; the next Sh_Box_BindKeys then binds afresh, and an Alt key pressed before that finds no
' box and takes the bindings away (Sh_Box_AltKey).
Private Sh_Box_AltFor As String

' The document the please-wait box was opened over, so focus can be handed back to it.
Private Sh_PleaseWait_Doc As Document

' The progress bar's two pieces of state - see Sh_Progress_Open near the bottom of this module.
' Sh_Progress_Up says whether a bar is on screen, so Sh_Progress_Say never has to ask the FORM
' (reading a property of an unloaded UserForm instantiates it and runs its Initialize, and this
' form's Initialize reads Application.Left, which hangs a Word with no desktop). Sh_Progress_Doc
' is the document the bar was opened over, so focus can be handed back to it - the same reason
' Sh_PleaseWait_Doc exists above.
'
' Module variables, and the End statement this project runs on ordinary paths wipes them - which
' is correct here rather than a trap, because End unloads every UserForm too. Flag and form go
' together either way.
Private Sh_Progress_Up As Boolean

' The slice of the bar the current sequence owns, 0 to 100. Added 9/6/2026, and it is what
' lets one counted sequence run INSIDE another without the two fighting over the bar.
'
' Attaching the template runs Lp_Fix_Common_File_Errors (32 counted passes) and
' Lp_Normalize_Styles (13) inside itself. Both report 0 to 100 of their own work, and
' without a span the bar would race to full twice and drop back twice - worse than no bar.
' With one, the attach says "you own 3 to 35" and the inner sequence's own 0-100 is mapped
' into it, so the bar only ever goes forwards.
'
' Defaults to the whole bar, and Sh_Progress_Open resets it - so a macro that knows nothing
' about spans behaves exactly as before.
Private Sh_Progress_Lo As Single
Private Sh_Progress_Hi As Single
Private Sh_Progress_Doc As Document
' The user has pressed the bar's X (1/2/2027). A job that is still running takes this back down the
' next time it says something or lets Word paint, so the other buttons stay refused (Sh_Box_Blocks).
' On a bar left behind by a macro that has gone, nothing does, and the buttons work again.
Private Sh_Progress_Dismissed As Boolean

' STAGE TIMING, for finding out where a slow macro spends its time. Added 9/20/2026 for issue 13:
' Re-attach LP Template took 75 seconds of fixed cost on any book, whatever its length, and
' reading the code could not say which stage paid for it.
'
' OFF unless the file VistaType-Timing.log already exists in %AppData%\VistaType LP Settings.
' Create an empty one to switch it on, delete it to switch it off. Nothing here ever creates it,
' so a transcriber never gets one. Every stage the bar announces is appended to it with the
' clock time and the seconds since the stage before - which is what the stage before COST.
'
' Asked ONCE, when the bar opens, and remembered. Sh_Progress_Say is called inside counted loops,
' and a file check on every call would be the very kind of cost this is here to find.
Private Const SH_TIMING_FOLDER As String = "VistaType LP Settings"
Private Const SH_TIMING_FILE As String = "VistaType-Timing.log"
Private Sh_Timing_Path As String       ' "" when timing is off
Private Sh_Timing_Start As Double      ' Timer when the bar opened
Private Sh_Timing_Last As Double       ' Timer at the stage before

' Handing focus back to the document needs the Windows API. Activating the document window
' through the object model is NOT enough: a modeless UserForm keeps the keyboard focus, so
' Word draws no caret and the arrow keys walk the form's buttons instead of the text
' (Jerry, 7/27/2026). Window.Hwnd is available here - verified on Word 16.0 build 20131.
' Sh_FindWindowApi is the other direction, added 8/23/2026 for the F6 loop: it turns a modeless
' UserForm's title into its window handle so the keyboard can be handed TO it. A modeless VBA
' UserForm's window class is "ThunderDFrame" (a modal one is ThunderXFrame), and the title is the
' form's Caption - which is one reason Sh_Valid_Ref_Pg_No_4_Form could not stay called "UserForm1".
#If VBA7 Then
    Private Declare PtrSafe Function Sh_SetFocusApi Lib "user32" Alias "SetFocus" _
        (ByVal hwnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function Sh_SetForegroundWindowApi Lib "user32" Alias "SetForegroundWindow" _
        (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function Sh_FindWindowApi Lib "user32" Alias "FindWindowA" _
        (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
#Else
    Private Declare Function Sh_SetFocusApi Lib "user32" Alias "SetFocus" _
        (ByVal hwnd As Long) As Long
    Private Declare Function Sh_SetForegroundWindowApi Lib "user32" Alias "SetForegroundWindow" _
        (ByVal hwnd As Long) As Long
    Private Declare Function Sh_FindWindowApi Lib "user32" Alias "FindWindowA" _
        (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
#End If

' Sh_SetOwnerApi, added 10/26/2026 for Sh_Progress_Over: it changes which Word window OWNS the
' progress bar. Word 365 gives each document a window of its own, and a modeless UserForm belongs
' to the window that was in front when it was shown - it sits above that window and goes behind
' any other. GWL_HWNDPARENT (-8) is the slot that holds a top-level window's owner.
' Three declarations, not two: 64-bit Office has SetWindowLongPtrA, but 32-bit Windows' user32
' has NO SetWindowLongPtrA at all (it is only a C macro there), so 32-bit Office - which is VBA7
' too - must name SetWindowLongA, where LongPtr is 4 bytes and matches its LONG exactly. Office
' before 2010 has no VBA7, no PtrSafe and no LongPtr.
#If VBA7 Then
    #If Win64 Then
        Private Declare PtrSafe Function Sh_SetOwnerApi Lib "user32" Alias "SetWindowLongPtrA" _
            (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    #Else
        Private Declare PtrSafe Function Sh_SetOwnerApi Lib "user32" Alias "SetWindowLongA" _
            (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    #End If
#Else
    Private Declare Function Sh_SetOwnerApi Lib "user32" Alias "SetWindowLongA" _
        (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
#End If
Private Const SH_GWL_HWNDPARENT As Long = -8

' Added 1/2/2027 for Sh_Box_Raise: a box that stays open belongs to one document's window, and
' Windows hides it while that window is minimized. These find the owner and put it back.
' GW_OWNER (4) asks for a window's owner; SW_RESTORE (9) undoes a minimize.
#If VBA7 Then
    Private Declare PtrSafe Function Sh_GetWindowApi Lib "user32" Alias "GetWindow" _
        (ByVal hwnd As LongPtr, ByVal uCmd As Long) As LongPtr
    Private Declare PtrSafe Function Sh_IsIconicApi Lib "user32" Alias "IsIconic" _
        (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function Sh_ShowWindowApi Lib "user32" Alias "ShowWindow" _
        (ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
#Else
    Private Declare Function Sh_GetWindowApi Lib "user32" Alias "GetWindow" _
        (ByVal hwnd As Long, ByVal uCmd As Long) As Long
    Private Declare Function Sh_IsIconicApi Lib "user32" Alias "IsIconic" _
        (ByVal hwnd As Long) As Long
    Private Declare Function Sh_ShowWindowApi Lib "user32" Alias "ShowWindow" _
        (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
#End If
Private Const SH_GW_OWNER As Long = 4
Private Const SH_SW_RESTORE As Long = 9

' Sh_SleepApi, added 10/28/2026 for Sh_Ask_Modeless: the wait while a question stays open sleeps
' between DoEvents, so the loop costs next to nothing and Word keeps up with typing and clicks.
#If VBA7 Then
    Private Declare PtrSafe Sub Sh_SleepApi Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sh_SleepApi Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#End If

' The question that stays open (Sh_Ask_Modeless, box 402): its own instance of Sh_Message_Form,
' its title (for F6 to find its window), the book it was asked over, and whether it is up.
Private Sh_AskBox_Form As Sh_Message_Form
Private Sh_AskBox_Title As String
Private Sh_AskBox_Doc As Document
Private Sh_AskBox_Up As Boolean

' Show/hide a command bar by name, tolerating bars that don't exist in this Word version
' (e.g. the legacy "Styles"/"Navigation" bars raise error 5 in Word 2016+). Non-critical UI.
Public Sub Sh_SetBarVisible(ByVal barName As String, ByVal vis As Boolean)
    On Error Resume Next
    Application.CommandBars(barName).Visible = vis
End Sub

Public Sub Sh_SpinTick()
    On Error Resume Next
    If Sh_NonModalMessageForm.Visible Then
        Sh_NonModalMessageForm.SpinTick
    End If
End Sub

' --- Sh_Please_Wait_Form: the same three moving parts, for the smaller "please wait" box ---
'
' Its own tick. Application.OnTime can only name a MODULE-level macro, never a method on a
' form, so each spinner form needs one of these. Sh_Please_Wait_Form was written from
' Sh_NonModalMessageForm and arrived pointing its OnTime at Sh_SpinTick above -- which ticks
' the OTHER form. Left that way its spinner advanced exactly one frame and stopped.
'
' Version: 1.0  Date: 8/3/2026

Public Sub Sh_PleaseWaitTick()
    On Error Resume Next
    If Sh_Please_Wait_Form.Visible Then
        Sh_Please_Wait_Form.SpinTick
    End If
End Sub

Public Sub Sh_Progress_Tick()
' The progress bar's own OnTime tick. One per spinner form, because OnTime can only name a
' module-level macro - see Sh_Convert_Progress_Form.SpinTick for what sharing one costs.
'
' Gated on Sh_Progress_Up, the FLAG, and never on the form's .Visible: reading a property of
' an unloaded UserForm instantiates it and runs its Initialize, and this form's Initialize
' reads Application.Left, which hangs a Word with no desktop.
'
' Version: 1.0  Date: 9/6/2026
    On Error Resume Next
    If Sh_Progress_Up Then Sh_Convert_Progress_Form.SpinTick
End Sub

Public Sub Sh_Spin_DoEvents()
' A DoEvents that also moves the spinner on one frame. Use it in place of a bare DoEvents
' inside a long macro.
'
' Why it is needed: DoEvents does NOT advance the spinner. The frame only moves when
' Application.OnTime fires, and OnTime cannot be scheduled closer than one SECOND apart, so
' during a short macro the spinner twitches two or three times and looks stuck no matter how
' many DoEvents the macro contains (Jerry, 8/3/2026). Driving it from the macro's own yields
' is what makes it turn.
'
' Calls Advance, not SpinTick: SpinTick queues another OnTime every time it runs, so using it
' here would leave one pending timer per DoEvents.
'
' Turns WHICHEVER progress box is showing. Lp_Fix_Common_File_Errors runs from two places and
' each brings its own: File Cleanup on the ribbon shows Sh_Please_Wait_Form, while the attach
' sequence already has Sh_NonModalMessageForm up and merely changes its message line. One
' helper covers both, so the macro does not need to know which way it was called.
'
' Does nothing but yield when neither is showing, so a macro carrying these calls still runs
' normally on its own.
'
' Version: 1.1  Date: 8/3/2026 - also advances Sh_NonModalMessageForm, for the attach sequence
' Version: 1.0  Date: 8/3/2026
    On Error Resume Next
    ' Sh_Please_Wait_Form is NOT asked any more, from 9/6/2026. Its last two callers moved
    ' onto the bar, so nothing shows it - and merely reading .Visible on an unloaded form
    ' LOADS it and runs its Initialize, which is the very trap noted in Sh_StartSpinnerBridge
    ' one screen above. That was happening on every one of the 43 yields in a File Cleanup
    ' run. The form and Sh_Show_Please_Wait / Sh_Hide_Please_Wait / Sh_PleaseWaitTick are
    ' left in place, unused, until the last spinner box goes - taking them out is a deletion
    ' to make on purpose, not a side effect of this change.
    ' Sh_NonModalMessageForm is not asked either, from 9/6/2026 - the two Export Selection
    ' macros were its last users and they are on the bar now. Same reason as the please-wait
    ' form above: reading .Visible on an unloaded form LOADS it and runs its Initialize.
    ' NEITHER FORM IS DELETED YET. Sh_Report_Error still takes both down, which costs
    ' nothing and is the right kind of net; and deleting a UserForm is a deliberate job -
    ' the code that names it has to go FIRST, or it reaches the transcriber as run-time
    ' error 424 when a dialog opens.
    ' The progress bar, from 9/6/2026 - and asked a different way on purpose. The two above
    ' are asked whether they are VISIBLE; this one is asked the FLAG, because reading any
    ' property of Sh_Convert_Progress_Form when it is not loaded runs its Initialize, which
    ' reads Application.Left and hangs a Word with no desktop. Same rule as Sh_Progress_Say.
    If Sh_Progress_Up Then Sh_Convert_Progress_Form.Advance
    On Error GoTo 0
    DoEvents
    ' After the DoEvents, which is when a press of the bar's X is taken: only a running job gets here.
    Sh_Progress_Dismissed = False       ' the job is alive, whatever became of its bar
End Sub

Public Sub Sh_Show_Please_Wait(ByVal sMessage As String)
' Opens the please-wait box modeless and starts the spinner turning. The caller carries on
' immediately; the long macro's own DoEvents calls are what let the OnTime tick fire.
'
' Safe to call with ScreenUpdating already off, which is the normal case -- the form holds and
' restores it around its own Repaint so the document underneath does not flash.
'
' Remembers the document it was opened over and hands the focus straight back to it. Showing
' a modeless form takes the focus, and Word could be left with a DIFFERENT document active --
' Jerry saw Full File Cleanup jump to the blank startup document part way through the run and
' again at the end (8/3/2026). The macro then works on the wrong file.
'
' Version: 1.1  Date: 8/3/2026 - remembers the document and gives the focus back to it
' Version: 1.0  Date: 8/3/2026
    On Error Resume Next
    Set Sh_PleaseWait_Doc = ActiveDocument
    On Error GoTo 0

    With Sh_Please_Wait_Form
        .ActivityMsg.Caption = sMessage
        .SpinnerBox.Caption = ""
        .Show vbModeless
        .StartSpinner
    End With

    Sh_Focus_Document Sh_PleaseWait_Doc
    DoEvents
End Sub

Public Sub Sh_Hide_Please_Wait()
' Stops the spinner and closes the box. Stopping first matters: it clears the flag SpinTick
' tests, so a tick already queued by OnTime does nothing instead of reopening the form.
'
' Then hands the focus back to the document the box was opened over, the same way
' Lp_Attach_The_Template re-asserts its document after unloading its own progress form.
' Without it Word is left on whatever window it fancies -- in Jerry's case the blank startup
' document (8/3/2026).
'
' Version: 1.1  Date: 8/3/2026 - gives the focus back to the document afterwards
' Version: 1.0  Date: 8/3/2026
    On Error Resume Next
    Sh_Please_Wait_Form.StopSpinner
    Unload Sh_Please_Wait_Form
    On Error GoTo 0
    DoEvents

    Sh_Focus_Document Sh_PleaseWait_Doc
    Set Sh_PleaseWait_Doc = Nothing
    DoEvents
End Sub

Public Sub Sh_ShowNonModalMessage(sCaption As String, sMessage As String)
    With Sh_NonModalMessageForm
        .StartUpPosition = 0
        .Caption = sCaption
        .LblMessage.Caption = sMessage
        .ActivityMsg.Caption = ""
        .SpinnerBox.Caption = ""
        .Show vbModeless
    End With
End Sub

Public Sub Sh_StartSpinnerBridge()
    ' It started Sh_NonModalMessageForm's spinner until 9/6/2026. Both macros reached
    ' through this bridge - the LP attach and the DAISY converter - now show the progress
    ' bar, which starts its own spinner in Sh_Progress_Open. Naming the old form here would
    ' LOAD it, since touching any member of a UserForm's default instance creates it: an
    ' invisible form running its Initialize for nothing.
    '
    ' The bridge itself stays exactly as it was, and must. A modeless box cannot paint until
    ' the modal dialog's Okay handler has reached End Sub, so the work has to be handed to
    ' Application.OnTime and started from out here.
    'Sh_NonModalMessageForm.SetActivityMessage "Attaching the LP template…"

    If Len(Sh_BridgeTargetMacro) > 0 Then
        Application.Run Sh_BridgeTargetMacro 'Sh_BridgeTargetMacro is the name of the macro to be run
    End If
End Sub

'=========================================================================================
' $pg reference-page validation helper
'
' Sh_Copy_Ref_Pg_Tags_To_Temp_File builds a temporary document listing every tagged
' paragraph, so the transcriber can spot missing numbers, bad tags and gaps in the sequence.
' Fixing one used to mean: Alt+Tab to the real document, paste the tag into the Navigation
' pane to find it, correct it, Alt+Tab back, and then hunt for your place in the list again.
'
' Two modeless forms replace that clerical half. Sh_Valid_Ref_Pg_No_2_Form rides above the
' temp document and Sh_Valid_Ref_Pg_No_4_Form above the document being validated; each
' button swaps them, so the form on screen always matches the document you are looking at.
'
' The cycle: Locate -> fix it -> Return -> already sitting on the NEXT tag down. Not losing
' your place in the list is the whole point (Jerry, 7/27/2026).
'
' Shared Sh_ code: Validate $pg Tags on BOTH the LP and Braille tabs comes through here.
' The dialog title is captured when the list is built, because once the temp document is
' active Dx_Is_The_Attached_Template_BANA_Braille would be answering about the wrong file.
'=========================================================================================

' Called by Sh_Copy_Ref_Pg_Tags_To_Temp_File once the list document exists.
'
' Version: 1.1  Date: 10/16/2026 - takes Sources, where each list entry came from in the book
Public Sub Sh_PgVal_Start(ByVal SourceDoc As Document, ByVal TempDoc As Document, _
                          ByVal TitleText As String, ByVal Sources As Collection)
    Set Sh_PgVal_SourceDoc = SourceDoc
    Set Sh_PgVal_TempDoc = TempDoc
    Set Sh_PgVal_Sources = Sources
    Sh_PgVal_TitleText = TitleText
    Sh_PgVal_LastParaStart = -1
    Sh_PgVal_BindKeys
    Sh_PgVal_SwapToTempForm
    Sh_PgVal_CursorToTopOfList
End Sub

' --- form 2 (temp document): "Locate the selected $pg code in the document" ---------------
'
' Version: 1.1  Date: 10/16/2026 - on a warning line (or the count at the top) it locates the entry
'                                 below it; and it goes to the very tag the entry came from, using
'                                 the Range kept when the list was built, before falling back to
'                                 searching the book for the text
Public Sub Sh_PgVal_LocateInDocument()
    Dim TagText As String
    Dim Hit As Range
    Dim tagPara As Range

    If Not Sh_PgVal_Ready() Then Exit Sub

    Sh_PgVal_TempDoc.Activate
    Set tagPara = Sh_PgVal_TagParaAtCursor()
    TagText = Sh_PgVal_TextOfCurrentTag()

    If Len(TagText) = 0 Or tagPara Is Nothing Then
        MsgBox "Click anywhere on the line holding the $pg tag you want to find, " _
             & "then press this button again.", vbInformation, Sh_PgVal_TitleText & " (368)"
        Exit Sub
    End If

    'Remember where we are in the list BEFORE leaving, so Return can move on from here. The
    'entry's line, not the cursor's: on a warning line the two differ, and Return must go on
    'from the entry.
    Sh_PgVal_LastParaStart = tagPara.start

    'The very tag this entry came from, if it is still there and still reads the same. Otherwise
    'search the book for the text, as before.
    Set Hit = Sh_PgVal_StoredHit(Sh_PgVal_EntryNumber(tagPara), TagText)
    If Hit Is Nothing Then Set Hit = Sh_PgVal_FindInSource(TagText)

    If Hit Is Nothing Then
        MsgBox "This tag is in the list but was not found in the document:" _
             & vbCrLf & vbCrLf & "    " & TagText & vbCrLf & vbCrLf _
             & "That is worth noting in itself - the tag may have been deleted or changed " _
             & "since this list was made.", vbExclamation, Sh_PgVal_TitleText & " (369)"
        Exit Sub
    End If

    Sh_PgVal_SourceDoc.Activate
    Hit.Select
    Selection.Collapse Direction:=wdCollapseStart
    Sh_Keep_Cursor_In_View
    Sh_PgVal_SwapToSourceForm
End Sub

' --- form 4 (source document): "Return to the validation document" ------------------------
'
' Version: 1.1  Date: 10/16/2026 - steps over the warning lines and the count at the top, so it
'                                 always lands on the next ENTRY
Public Sub Sh_PgVal_ReturnToTempAndAdvance()
    Dim p As Paragraph
    Dim NextPara As Paragraph

    If Not Sh_PgVal_Ready() Then Exit Sub

    Sh_PgVal_TempDoc.Activate

    'The next NON-EMPTY line after the one we last worked from. The list is built by pasting
    'a Find-All selection, so blank paragraphs can turn up between entries. Not a warning line
    'or the count either (10/16/2026): those are about an entry, and the entry is what to land on.
    For Each p In Sh_PgVal_TempDoc.Paragraphs
        If p.Range.start > Sh_PgVal_LastParaStart Then
            If Len(Trim$(Replace(p.Range.Text, Chr(13), ""))) > 0 Then
                If Not Sh_PgVal_Is_Note_Line(p.Range.Text) Then
                    Set NextPara = p
                    Exit For
                End If
            End If
        End If
    Next p

    If NextPara Is Nothing Then
        MsgBox "That was the last tag in the list." & vbCrLf & vbCrLf _
             & "Press 'Done - Exit validation' to close the list, or keep working through " _
             & "it by hand.", vbInformation, Sh_PgVal_TitleText & " (370)"
    Else
        NextPara.Range.Select
        Selection.Collapse Direction:=wdCollapseStart
        Sh_PgVal_LastParaStart = NextPara.Range.start
        Sh_Keep_Cursor_In_View
    End If

    Sh_PgVal_SwapToTempForm
End Sub

' --- either form: "Done - Exit validation" ------------------------------------------------
'
' Version: 1.1  Date: 10/16/2026 - lets go of the kept Ranges (Sh_PgVal_Sources) as well
Public Sub Sh_PgVal_Done()
    On Error Resume Next

    Sh_PgVal_MenuIsOn = 0

    'Hide before unloading: these run from a button on one of the forms being closed.
    Sh_Valid_Ref_Pg_No_2_Form.Hide
    Sh_Valid_Ref_Pg_No_4_Form.Hide

    If Sh_PgVal_DocIsOpen(Sh_PgVal_TempDoc) Then
        Sh_PgVal_TempDoc.Close SaveChanges:=wdDoNotSaveChanges
    End If
    If Sh_PgVal_DocIsOpen(Sh_PgVal_SourceDoc) Then
        Sh_PgVal_SourceDoc.Activate

        'Clear the Find All multiple selection before handing the document back. The temp-file
        'route selects EVERY $pg paragraph at once to copy them (Find In > Main Document), and
        'that selection outlives the validation. Word refuses most Selection work across a
        'multiple selection, so the next macro the user runs died with run-time error 4605.
        Sh_Clear_Multi_Selection
    End If

    Unload Sh_Valid_Ref_Pg_No_1_Form
    Unload Sh_Valid_Ref_Pg_No_2_Form
    Unload Sh_Valid_Ref_Pg_No_3_Form
    Unload Sh_Valid_Ref_Pg_No_4_Form

    ' The validation leaves the list of boxes LAST, 9/23/2026 - F6 goes to the box opened before it,
    ' or back to Word. Left earlier, the TOC box or 375 would be the newest while the cursor is
    ' moved back into the book above, and would say its out-of-range message about that.
    Sh_PgVal_UnbindKeys

    Set Sh_PgVal_TempDoc = Nothing
    Set Sh_PgVal_SourceDoc = Nothing
    Set Sh_PgVal_Sources = Nothing
    Sh_PgVal_LastParaStart = -1
End Sub

' --- F6 and Shift+F6: moving between the document and the menu ----------------------------
'
' Jerry, 8/23/2026, and it is for transcribers who are blind or have low vision - several of
' the people using this are. A modeless UserForm beside a document is easy to reach with a
' mouse and impossible to reach from the keyboard: Word's own F6 walks Word's panes and knows
' nothing about a UserForm.
'
' SO THE LOOP HAS TWO HALVES, AND NEITHER CAN DO THE OTHER'S JOB:
'
'   document -> menu   a Word key binding. Word only ever sees the keystroke while WORD has
'                      the focus, which is exactly when this direction is wanted.
'   menu -> document   the forms' own KeyDown handlers, calling Sh_PgVal_KeyToDocument below.
'                      While the form has the focus Word never sees the key at all, so no key
'                      binding could ever fire. This is why the handlers are on the buttons.
'
' F6 and Shift+F6 do the SAME thing, and that is not laziness: the loop has two stops, so
' forwards and backwards are the same move. Both are bound because a screen-reader user reaches
' for either out of habit.
'
' THE BINDING IS ONLY IN FORCE WHILE A BOX IS UP - from 9/23/2026 any box that stays open, since the
' key is shared (Sh_Box_Opened) - because F6 is Word's own "next pane" key and she is entitled to
' have it back. Three separate things see to that: the last box to close removes it; Sh_PgVal_ToggleFocus removes it itself if it ever fires with no menu on screen; and
' it is written into the ADD-IN's own template in memory only - never saved - so closing Word
' forgets it whatever happened in between.
'
' ThisDocument.Saved is put back to True after every change. Adding a key binding marks the
' template dirty, and a dirty global template makes Word ask "do you want to save changes to
' LPandBRL.dotm?" on the way out - a question no transcriber should ever be asked.
'
' Version: 1.2  Date: 9/23/2026 - F6 is SHARED by every box that stays open (Sh_Box_Opened); a
'                               validation joins the list instead of binding the key itself, so it
'                               no longer takes F6 from the TOC box or 375, nor strands them after.
' Version: 1.1  Date: 8/23/2026 - the macro name is qualified, and CustomizationContext is put back
' Version: 1.0  Date: 8/23/2026
Private Sub Sh_PgVal_BindKeys()
    Sh_Box_Opened "pg"
End Sub

' Version: 1.2  Date: 9/23/2026 - leaves the shared list; F6 goes to the box opened before, if any.
' Version: 1.1  Date: 8/23/2026 - CustomizationContext is put back; matches on the qualified name
' Version: 1.0  Date: 8/23/2026
Private Sub Sh_PgVal_UnbindKeys()
    Sh_Box_Closed "pg"
End Sub

' What F6 and Shift+F6 run while a validation is going on. Word has the focus - that is the only
' way this can have been reached - so the move is always "to the menu".
'
' Version: 1.0  Date: 8/23/2026
Public Sub Sh_PgVal_ToggleFocus()
    On Error Resume Next

    If Sh_PgVal_MenuIsOn = 0 Then
        ' No menu on screen, so this key is not ours. Hand F6 back to Word and do nothing else.
        ' This is the safety net: if a validation ever ends without Sh_PgVal_Done running, the
        ' very first F6 afterwards undoes the binding.
        Sh_PgVal_UnbindKeys
        Exit Sub
    End If

    Sh_PgVal_FocusMenu
End Sub

' The other half, called from every button's KeyDown on both menus. Puts the keyboard back in
' whichever document the menu on screen belongs to.
'
' Version: 1.0  Date: 8/23/2026
Public Sub Sh_PgVal_KeyToDocument()
    On Error Resume Next

    ' If the document this menu belongs to has been closed, Sh_PgVal_FocusDocument gives up
    ' quietly - and quietly is the wrong answer for the one transcriber who cannot reach for the
    ' mouse instead. Sh_PgVal_Ready says what happened and ends the validation tidily.
    If Sh_PgVal_MenuIsOn = 2 Then
        If Sh_PgVal_DocIsOpen(Sh_PgVal_TempDoc) Then
            Sh_PgVal_FocusDocument Sh_PgVal_TempDoc
        Else
            Sh_PgVal_Ready
        End If
    ElseIf Sh_PgVal_MenuIsOn = 4 Then
        If Sh_PgVal_DocIsOpen(Sh_PgVal_SourceDoc) Then
            Sh_PgVal_FocusDocument Sh_PgVal_SourceDoc
        Else
            Sh_PgVal_Ready
        End If
    End If
End Sub

' ALT KEYS FROM THE BOOK - Jerry, 10/30/2026, as for Type Fill-In Lines (357). The menus give the
' keyboard to the document, so their own Alt keys went to Word: Alt+W opened the View tab instead
' of the directions. While a menu is the newest box up, its Alt keys are bound in Word too
' (Sh_Box_AltKeys) and each comes here, through Sh_Box_AltKey. Each Case does what that button's
' _Click does on the menu on screen: on Validate $pg Tags (364), Alt+L Locate, Alt+D Done, Alt+W
' the directions (Sh_Valid_Ref_Pg_No_1_Form); on Delete/change/add $pg (366), Alt+R Return, Alt+D
' Done, Alt+W the directions (Sh_Valid_Ref_Pg_No_3_Form). Only that menu's letters are bound
' (Sh_Box_AltName), and a letter of the other menu does nothing here, in case one is ever left.
'
' Which menu is up is read from Sh_PgVal_MenuIsOn, never from the forms - touching one creates it.
'
' Version: 1.0  Date: 10/30/2026
Public Sub Sh_PgVal_AltKey(ByVal key As String)
    Dim menu As Long

    menu = Sh_PgVal_MenuIsOn

    ' The safety net, as for F6: fired with no menu up, it leaves the shared list.
    If menu = 0 Then
        Sh_PgVal_UnbindKeys
        Exit Sub
    End If

    Select Case UCase$(key)
        Case "L"
            If menu = 2 Then Sh_PgVal_LocateInDocument
        Case "R"
            If menu = 4 Then Sh_PgVal_ReturnToTempAndAdvance
        Case "D"
            Sh_PgVal_Done
        Case "W"
            If menu = 2 Then
                Sh_Valid_Ref_Pg_No_1_Form.Show
            Else
                Sh_Valid_Ref_Pg_No_3_Form.Show
            End If
    End Select
End Sub  '***** end of Sh_PgVal_AltKey *****

' Hand the keyboard to the menu that is up.
'
' Two ways of doing it, because the first one is better and the second one always works. Windows
' can be told to raise the form's own window, which needs its handle - a modeless UserForm is a
' "ThunderDFrame" window titled with the form's Caption. Failing that, hiding and re-showing a
' modeless form takes the focus by itself, which is the very behaviour complained about in
' Sh_PgVal_FocusDocument above; here it is what we want. It flickers, which is why it is second.
'
' Then the keyboard is put on the first button, so that a screen reader has something to announce
' and Tab walks the menu from a known place.
' Version: 1.1  Date: 8/23/2026 - the window is found by a CONSTANT title, and there is no
'                                 hide-and-show fallback. Both changes are the same fix: nothing
'                                 here may touch a form, because touching one CREATES it
' Version: 1.0  Date: 8/23/2026
Private Sub Sh_PgVal_FocusMenu()
    #If VBA7 Then
        Dim h As LongPtr
    #Else
        Dim h As Long
    #End If

    On Error Resume Next

    If Sh_PgVal_MenuIsOn = 2 Then
        h = Sh_FindWindowApi("ThunderDFrame", SH_PGVAL_TITLE_LIST)
    ElseIf Sh_PgVal_MenuIsOn = 4 Then
        h = Sh_FindWindowApi("ThunderDFrame", SH_PGVAL_TITLE_DOC)
    End If

    ' No window means no menu, whatever Sh_PgVal_MenuIsOn believes. DO NOTHING - and in
    ' particular do not put the form back up. An earlier version hid and re-showed it here as a
    ' fallback, which would have re-created a $pg menu over whatever unrelated document the
    ' transcriber had moved on to.
    If h = 0 Then
        Sh_PgVal_MenuIsOn = 0
        Sh_PgVal_UnbindKeys
        Exit Sub
    End If

    Sh_SetForegroundWindowApi h
    Sh_SetFocusApi h

    ' And the keyboard onto the first button, so a screen reader has something to announce and Tab
    ' walks the menu from a known place. Safe to touch the form by now: its window exists.
    If Sh_PgVal_MenuIsOn = 2 Then
        Sh_Valid_Ref_Pg_No_2_Form.LocateInDocButton.SetFocus
    Else
        Sh_Valid_Ref_Pg_No_4_Form.LocateInDocButton.SetFocus
    End If

    Err.Clear
End Sub

' --- helpers ------------------------------------------------------------------------------

' Unload before Show so UserForm_Initialize re-runs: it positions the form over the ACTIVE
' document using ActiveWindow.GetPoint, which is only right if it runs after the swap.
' The form being left is hidden, never unloaded, because its own click handler is on the stack.
'
' Each swap binds the Alt keys again, after Sh_PgVal_MenuIsOn has changed: the two menus have
' different letters (Sh_Box_AltName). Nothing changes when another box is the newest.
'
' Version: 1.1  Date: 10/30/2026 - binds the Alt keys of the menu now on screen
Private Sub Sh_PgVal_SwapToTempForm()
    On Error Resume Next
    Unload Sh_Valid_Ref_Pg_No_2_Form
    Sh_Valid_Ref_Pg_No_2_Form.Show vbModeless
    Sh_Valid_Ref_Pg_No_4_Form.Hide
    Sh_PgVal_MenuIsOn = 2
    Sh_Box_BindKeys
    Sh_PgVal_FocusDocument Sh_PgVal_TempDoc
End Sub

' Version: 1.1  Date: 10/30/2026 - binds the Alt keys of the menu now on screen
Private Sub Sh_PgVal_SwapToSourceForm()
    On Error Resume Next
    Unload Sh_Valid_Ref_Pg_No_4_Form
    Sh_Valid_Ref_Pg_No_4_Form.Show vbModeless
    Sh_Valid_Ref_Pg_No_2_Form.Hide
    Sh_PgVal_MenuIsOn = 4
    Sh_Box_BindKeys
    Sh_PgVal_FocusDocument Sh_PgVal_SourceDoc
End Sub

' Showing a modeless UserForm takes the keyboard focus, so Word stops drawing a caret
' in the document behind it - the cursor looks like it has vanished. The message box
' this feature replaced used to hand focus back when it was dismissed; nothing does now,
' so every swap has to do it deliberately (Jerry, 7/27/2026).
Private Sub Sh_PgVal_FocusDocument(ByVal d As Document)
    On Error Resume Next
    If Not Sh_PgVal_DocIsOpen(d) Then Exit Sub
    Sh_Focus_Document d
End Sub

' Brings a modeless UserForm of this project's to the front, by its window title.
'
' The Win32 declarations are private to this module, so this is how a macro elsewhere reaches
' them. The title must be the form's WHOLE caption: Windows matches the whole thing, not the
' start of it, and a caption that has gained a dialog number since the constant was written is
' how a keyboard route goes quietly dead.
'
' A modeless UserForm's window class is ThunderDFrame. A modal one is ThunderXFrame, and this is
' no use for one of those.
'
' Version: 1.0  Date: 9/22/2026
Public Sub Sh_Focus_Modeless_Form(ByVal titleText As String)
    ' LongPtr on 64-bit Word, Long on 32-bit, the same split the declarations above use. A window
    ' handle squeezed into a Long is a narrowing conversion, and this whole sub runs under
    ' On Error Resume Next, so an overflow would show as F6 silently doing nothing.
#If VBA7 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If

    On Error Resume Next
    h = Sh_FindWindowApi("ThunderDFrame", titleText)
    If h <> 0 Then Sh_SetForegroundWindowApi h
    Err.Clear
End Sub  '***** end of Sh_Focus_Modeless_Form *****

' ONE F6 FOR EVERY BOX THAT STAYS OPEN - Jerry's rule, 9/23/2026 (docs/UI-Conventions.md): F6 and
' Shift+F6 move the keyboard between the book and the box. The $pg menus, the TOC box (354),
' Resize Pictures in a Selected Range (375), Type Fill-In Lines (357) and Horizontal List to
' Vertical (348) can be up at the same time, and Word keeps ONE command
' per key - a second KeyBindings.Add replaces the first. Until today each box bound F6 for itself
' and stood aside for the others, and the review of that found every order of opening and closing
' that left a live box without F6, or a flag saying it had it when it did not.
'
' So the key is bound once, to Sh_Box_ToggleFocus, while ANY box is up, and a list says which
' boxes are up: the NEWEST gets F6, being the one the transcriber is working in, and closing it
' hands F6 to the one opened before. Each box joins with Sh_Box_Opened and leaves with
' Sh_Box_Closed. The way back from a box to the book is still each form's own KeyDown handlers.
'
' The same list says which box watches the cursor for the out-of-range message (389, 390): only the
' newest. With two up, each would otherwise say its message about every click the transcriber made
' in the other one's range - and about the other box's own selection moves.
'
' Version: 1.0  Date: 9/23/2026 - replaces Sh_PgVal_Is_Running and the three boxes' own bindings.
Public Sub Sh_Box_Opened(ByVal who As String)
    Sh_Box_Stack = Sh_Box_Push(Sh_Box_Stack, who)
    Sh_Box_BindKeys
End Sub  '***** end of Sh_Box_Opened *****

' Version: 1.1  Date: 10/30/2026 - with a box still up, binds again, so the Alt keys in Word become
'                                the ones of the box that is now the newest (Sh_Box_AltKeys).
' Version: 1.0  Date: 9/23/2026
Public Sub Sh_Box_Closed(ByVal who As String)
    Sh_Box_Stack = Sh_Box_Remove(Sh_Box_Stack, who)
    If Len(Sh_Box_Stack) = 0 Then
        Sh_Box_UnbindKeys
    Else
        Sh_Box_BindKeys
    End If
End Sub  '***** end of Sh_Box_Closed *****

' Which box has F6 and watches the cursor: "pg", "tocb", "rst", "locp", "rvp", "lrvp", "lalt", "dalt", "eqr", "fil", "hv", "msg" (a question
' that stays open, Sh_Ask_Modeless - it holds no range, so it watches nothing), or "" when none is up.
'
' Version: 1.0  Date: 9/23/2026
Public Function Sh_Box_On_Top() As String
    Sh_Box_On_Top = Sh_Box_Top(Sh_Box_Stack)
End Function  '***** end of Sh_Box_On_Top *****

' --- ONE AT A TIME: no other macro starts while a box that stays open is up ------------------
'
' Jerry, 1/2/2027. A box that stays open leaves the ribbon working, so during a $pg validation the
' user could attach the template or run Full File Cleanup on the book being validated. The same
' was true of every box on the list, and of the progress bar while a macro lets Word take clicks.
'
' ASKED IN ONE PLACE: RibbonAction (RibbonCallbacks), which every ribbon and Quick Access Toolbar
' button goes through, and at the top of each macro that src/keymap gives a shortcut, because a
' shortcut goes straight to its macro. Not asked by a box's own buttons or Alt keys.
'
' EVERYTHING IS REFUSED UNLESS Sh_Box_Press_Means SAYS OTHERWISE, so a button added later is
' refused without anyone remembering to list it.
'
' True means the press has been dealt with and the caller stops.
'
' NOBODY MAY BE LOCKED OUT. Windows is asked whether the box is really there; one that is not is
' taken off the list and the macro runs. Any error in here lets the macro run too. A progress bar
' left behind stops blocking once its X is pressed (Sh_Progress_Dismiss).
'
' The buttons are not grayed instead: many macros stop with End, which wipes the ribbon handle
' (gRibbon), and a grayed button could then not be put back until Word is restarted.
'
' Version: 1.0  Date: 1/2/2027
Public Function Sh_Box_Blocks(ByVal macroName As String) As Boolean
    Dim who As String
    Dim boxTitle As String
    Dim appTitle As String
    Dim bookInFront As Boolean
    Dim listInFront As Boolean

    On Error GoTo LetItRun

    Do
        who = Sh_Box_Top(Sh_Box_Stack)
        If Len(who) = 0 Then Exit Do
        boxTitle = Sh_Box_Title(who, Sh_PgVal_MenuIsOn, Sh_AskBox_Title)
        If Sh_Box_Is_There(boxTitle) Then Exit Do
        Sh_Box_Closed who
    Loop

    ' A job is running: a beep and nothing else, because a message here would hold the job up. Not
    ' while the question that stays open (402) is up - the job is waiting for the user then.
    If who <> "msg" And Sh_Progress_Up Then
        If Not Sh_Progress_Dismissed Then
            Beep
            Sh_Box_Blocks = True
            Exit Function
        End If
        ' Its X was pressed and no job has been heard from since: a bar left behind. Put it away.
        Sh_Progress_Close
    End If

    If Len(who) = 0 Then Exit Function

    If who = "pg" And Documents.count > 0 Then
        If Sh_PgVal_DocIsOpen(Sh_PgVal_SourceDoc) Then
            bookInFront = (ActiveDocument.FullName = Sh_PgVal_SourceDoc.FullName)
        End If
        If Sh_PgVal_DocIsOpen(Sh_PgVal_TempDoc) Then
            listInFront = (ActiveDocument.FullName = Sh_PgVal_TempDoc.FullName)
        End If
    End If

    appTitle = "VistaType LP"
    If LCase$(Left$(macroName, 3)) = "dx_" Then appTitle = "Braille Macros"

    Select Case Sh_Box_Press_Means(who, macroName, bookInFront, listInFront)
        Case "run"
            Exit Function
        Case "front"
            Sh_Box_Blocks = True
        Case "list"
            Sh_Box_Blocks = True
            Sh_Say "Manual Tag Ref Page works in the document, not in this list of tags." & vbCr & vbCr _
                 & "Press 'Locate the selected $pg code in the document' to go to the document, then " _
                 & "put the cursor on the line with the page number and try again.", appTitle & " (458)"
        Case Else
            Sh_Box_Blocks = True
            Sh_Say "This box is still open:" & vbCr & vbCr & "    " & boxTitle & vbCr & vbCr _
                 & "Press " & Sh_Box_Way_Out(who) & " there first, then try again.", appTitle & " (457)"
    End Select

    Sh_Box_Bring_Front who, boxTitle
    Exit Function

LetItRun:
    ' Whatever was decided before the error stands: False until a refusal has been decided on.
    Err.Clear
End Function  '***** end of Sh_Box_Blocks *****

' What a press means while the box who is up. Apart from the rest so that it can be tested:
' strings and True/False only (tests/vba/TestModelessBoxes.bas).
'
'   run      let the macro go ahead
'   front    the button that opened this box: bring the box forward, nothing to say
'   list     Manual Tag Ref Page with the $pg tag list in front: say where it works (458)
'   refuse   anything else: say which box is open (457)
'
' MANUAL TAG REF PAGE IS THE ONLY ONE ALLOWED, and only during a $pg validation with the book in
' front: the validation's own directions tell the user to add missing tags with it. Jerry decided
' against allowing the small paragraph buttons, 1/2/2027.
'
' Version: 1.0  Date: 1/2/2027
Public Function Sh_Box_Press_Means(ByVal who As String, ByVal macroName As String, _
                                   ByVal bookInFront As Boolean, ByVal listInFront As Boolean) As String
    Dim m As String

    m = LCase$(macroName)
    Sh_Box_Press_Means = "refuse"

    If who = "pg" Then
        If m = "lp_manual_tag_with_dollar_pg" Or m = "dx_manual_tag_with_dollar_pg" Then
            If listInFront Then
                Sh_Box_Press_Means = "list"
            ElseIf bookInFront Then
                Sh_Box_Press_Means = "run"
            End If
            Exit Function
        End If
    End If

    If Len(m) > 0 And InStr(1, Sh_Box_Own_Buttons(who), "|" & m & "|", vbBinaryCompare) > 0 Then
        Sh_Box_Press_Means = "front"
    End If
End Function  '***** end of Sh_Box_Press_Means *****

' The ribbon buttons that lead to each box, in lower case. The question that stays open (402) has
' none: pressing DAISY or NIMAS to Word again while a conversion waits is refused like the rest.
'
' Version: 1.0  Date: 1/2/2027
Public Function Sh_Box_Own_Buttons(ByVal who As String) As String
    Select Case who
        Case "pg"
            Sh_Box_Own_Buttons = "|lp_validate_dollar_pg|dx_ref_pg_number_sequence_menu|"
        Case "tocb"
            Sh_Box_Own_Buttons = "|lp_table_tools|"
        Case "rst", "locp"
            Sh_Box_Own_Buttons = "|lp_picture_tools_menu_starter|"
        Case "fil"
            Sh_Box_Own_Buttons = "|lp_type_fill_in_line|"
        Case "hv"
            Sh_Box_Own_Buttons = "|lp_horz_list_to_vertical|"
        Case "rvp"
            ' The large print Prodnotes menu can open the braille review as well
            Sh_Box_Own_Buttons = "|dx_prodnotes_alt_text_menu_starter|lp_prodnotes_menu_starter|"
        Case "dalt"
            Sh_Box_Own_Buttons = "|dx_prodnotes_alt_text_menu_starter|"
        Case "lrvp", "lalt"
            Sh_Box_Own_Buttons = "|lp_prodnotes_menu_starter|"
        Case "eqr"
            Sh_Box_Own_Buttons = "|lp_equation_review_menu_starter|dx_equation_review_menu_starter|"
    End Select
End Function  '***** end of Sh_Box_Own_Buttons *****

' Each box's whole window title, which is both what Windows is asked for and what the user is
' told. tests/test_one_box_at_a_time.py holds each one to its form's caption. A name that is not
' here gives "", which is never found, so it can never block anything.
'
' Version: 1.0  Date: 1/2/2027
Public Function Sh_Box_Title(ByVal who As String, ByVal pgMenu As Long, ByVal askTitle As String) As String
    Select Case who
        Case "pg"
            If pgMenu = 2 Then Sh_Box_Title = SH_PGVAL_TITLE_LIST
            If pgMenu = 4 Then Sh_Box_Title = SH_PGVAL_TITLE_DOC
        Case "tocb"
            Sh_Box_Title = "Format TOC - Add/Remove Color Bars (354)"
        Case "rst"
            Sh_Box_Title = "Resize Pictures in a Selected Range (375)"
        Case "locp"
            Sh_Box_Title = "Locate This Picture (404)"
        Case "rvp"
            Sh_Box_Title = "Review Prodnotes (418)"
        Case "lrvp"
            Sh_Box_Title = "Review Prodnotes (426)"
        Case "lalt"
            Sh_Box_Title = "Review Alt-Text (440)"
        Case "dalt"
            Sh_Box_Title = "Review Alt-Text (454)"
        Case "eqr"
            Sh_Box_Title = "Review Equations (432)"
        Case "fil"
            Sh_Box_Title = "Type Fill-In Lines (357)"
        Case "hv"
            Sh_Box_Title = "Convert Horizontal List to Vertical List (348)"
        Case "msg"
            Sh_Box_Title = askTitle
    End Select
End Function  '***** end of Sh_Box_Title *****

' The button that closes each box, as the user sees it.
'
' Version: 1.0  Date: 1/2/2027
Public Function Sh_Box_Way_Out(ByVal who As String) As String
    Select Case who
        Case "pg"
            Sh_Box_Way_Out = "'Done - Exit validation'"
        Case "msg"
            Sh_Box_Way_Out = "Okay or Cancel"
        Case Else
            Sh_Box_Way_Out = "Done"
    End Select
End Function  '***** end of Sh_Box_Way_Out *****

' Is there a window with this title? Not "is it visible": a box is hidden by Windows while its
' document is minimized, and it is still open then.
'
' Version: 1.0  Date: 1/2/2027
Private Function Sh_Box_Is_There(ByVal titleText As String) As Boolean
    If Len(titleText) = 0 Then Exit Function
    Sh_Box_Is_There = (Sh_FindWindowApi("ThunderDFrame", titleText) <> 0)
End Function  '***** end of Sh_Box_Is_There *****

' Brings the box forward with the keyboard on it. Its document's window is put back first if it is
' minimized. The $pg menus sit over one document each, so that document comes forward as well.
'
' Version: 1.0  Date: 1/2/2027
Private Sub Sh_Box_Bring_Front(ByVal who As String, ByVal titleText As String)
#If VBA7 Then
    Dim h As LongPtr
    Dim owner As LongPtr
#Else
    Dim h As Long
    Dim owner As Long
#End If

    On Error Resume Next
    h = Sh_FindWindowApi("ThunderDFrame", titleText)
    If h <> 0 Then
        owner = Sh_GetWindowApi(h, SH_GW_OWNER)
        If owner <> 0 Then
            If Sh_IsIconicApi(owner) <> 0 Then Sh_ShowWindowApi owner, SH_SW_RESTORE
        End If
    End If

    If who = "pg" Then
        If Sh_PgVal_MenuIsOn = 2 Then Sh_PgVal_FocusDocument Sh_PgVal_TempDoc
        If Sh_PgVal_MenuIsOn = 4 Then Sh_PgVal_FocusDocument Sh_PgVal_SourceDoc
        Sh_PgVal_FocusMenu
    Else
        Sh_Focus_Modeless_Form titleText
    End If
    Err.Clear
End Sub  '***** end of Sh_Box_Bring_Front *****

' What F6 and Shift+F6 run while any box is up and the book has the keyboard. Each box's own
' ToggleFocus does the move, and its own safety net: fired for a box that is not really up, it
' leaves the list, and one press goes by with nothing done. With nothing on the list at all - after
' an End, which wipes the list but not the binding - the key goes back to Word.
'
' Version: 1.7  Date: 12/29/2026 - "dalt", the braille Review Alt-Text (454)
' Version: 1.6  Date: 12/27/2026 - "lalt", Review Alt-Text (440)
' Version: 1.5  Date: 12/6/2026 - "eqr", Review Equations (432)
' Version: 1.4  Date: 11/7/2026 - "lrvp", the large print Review Prodnotes (426)
' Version: 1.3  Date: 11/7/2026 - "rvp", Review Prodnotes (418)
' Version: 1.2  Date: 11/1/2026 - "locp", Locate This Picture (404)
' Version: 1.1  Date: 10/28/2026 - "msg", the question that stays open (Sh_Ask_Modeless, box 402)
' Version: 1.0  Date: 9/23/2026
Public Sub Sh_Box_ToggleFocus()
    On Error Resume Next
    Select Case Sh_Box_Top(Sh_Box_Stack)
        Case "pg"
            Sh_PgVal_ToggleFocus
        Case "tocb"
            Lp_Tocb_ToggleFocus
        Case "rst"
            Lp_Rst_ToggleFocus
        Case "locp"
            Lp_Locp_ToggleFocus
        Case "rvp"
            Dx_Rvp_ToggleFocus
        Case "lrvp"
            Lp_Rvp_ToggleFocus
        Case "lalt"
            Lp_Alt_ToggleFocus
        Case "dalt"
            Dx_Alt_ToggleFocus
        Case "eqr"
            Sh_Eqr_ToggleFocus
        Case "fil"
            Lp_Fil_ToggleFocus
        Case "hv"
            Lp_Hvb_ToggleFocus
        Case "msg"
            Sh_Ask_Modeless_ToggleFocus
        Case Else
            Sh_Box_Stack = ""
            Sh_Box_UnbindKeys
    End Select
    Err.Clear
End Sub  '***** end of Sh_Box_ToggleFocus *****

' Bound again on every Opened - harmless, the same binding replaces itself - so a binding lost for
' any reason comes back with the next box. CustomizationContext and ThisDocument.Saved as the note
' above the old Sh_PgVal_BindKeys explains: Application state put back, and no "save changes to
' LPandBRL.dotm?" on the way out.
'
' THE NEWEST BOX'S ALT KEYS, 10/30/2026: the Alt key of each button on the newest box is bound in
' Word as well, so Alt+F pressed in the book runs Fill to Right Margin on 357 instead of opening
' Word's File tab. Only when the newest box has changed: this runs on every press of 357's
' buttons, and the same keys are bound already. The old box's keys are cleared first, because
' two boxes can share a letter - F is on both 357 and 375 - and Word keeps one command per key.
'
' The two $pg menus are both "pg" on the list but have different letters, so the name the keys are
' bound under is Sh_Box_AltName's - "pg2" or "pg4" - and each swap of menu binds again
' (Sh_PgVal_SwapToTempForm, Sh_PgVal_SwapToSourceForm).
'
' Version: 1.2  Date: 10/30/2026 - binds under Sh_Box_AltName, so the $pg menus' keys follow the
'                                menu on screen
' Version: 1.1  Date: 10/30/2026 - binds the newest box's Alt keys (Sh_Box_AltKeys)
' Version: 1.0  Date: 9/23/2026
Private Sub Sh_Box_BindKeys()
    Dim ctxWas As Object
    Dim who As String, keys As String, ch As String
    Dim i As Long

    On Error Resume Next
    Set ctxWas = CustomizationContext
    CustomizationContext = ThisDocument
    KeyBindings.Add KeyCode:=BuildKeyCode(wdKeyF6), _
                    KeyCategory:=wdKeyCategoryMacro, Command:=SH_BOX_KEY_MACRO
    KeyBindings.Add KeyCode:=BuildKeyCode(wdKeyShift, wdKeyF6), _
                    KeyCategory:=wdKeyCategoryMacro, Command:=SH_BOX_KEY_MACRO

    who = Sh_Box_AltName(Sh_Box_Top(Sh_Box_Stack), Sh_PgVal_MenuIsOn)
    If who <> Sh_Box_AltFor Or Len(who) = 0 Then
        Sh_Box_Clear_AltKeys
        Err.Clear
        keys = Sh_Box_AltKeys(who)
        For i = 1 To Len(keys)
            ch = Mid$(keys, i, 1)
            KeyBindings.Add KeyCode:=BuildKeyCode(wdKeyAlt, Asc(ch)), _
                            KeyCategory:=wdKeyCategoryMacro, Command:=SH_BOX_ALT_MACRO & ch
        Next i
        ' A failed Add leaves Sh_Box_AltFor alone, so the next button press binds again, as F6 does
        If Err.Number = 0 Then Sh_Box_AltFor = who
    End If
    ThisDocument.Saved = True
    If Not ctxWas Is Nothing Then CustomizationContext = ctxWas
    Err.Clear
End Sub  '***** end of Sh_Box_BindKeys *****

' Clears the shared binding, and any binding an earlier build left under the three boxes' own
' macro names, so this can always clean up after itself. Backwards: clearing a binding moves
' everything above it down, so a forward loop would step over the second one.
'
' Version: 1.1  Date: 10/30/2026 - clears the newest box's Alt keys too (Sh_Box_Clear_AltKeys)
' Version: 1.0  Date: 9/23/2026
Private Sub Sh_Box_UnbindKeys()
    Dim i As Long
    Dim cmd As String
    Dim ctxWas As Object

    On Error Resume Next
    Set ctxWas = CustomizationContext
    CustomizationContext = ThisDocument
    For i = KeyBindings.count To 1 Step -1
        cmd = KeyBindings(i).Command
        If InStr(1, cmd, "Sh_Box_ToggleFocus", vbTextCompare) > 0 _
           Or InStr(1, cmd, "Sh_PgVal_ToggleFocus", vbTextCompare) > 0 _
           Or InStr(1, cmd, "Lp_Rst_ToggleFocus", vbTextCompare) > 0 _
           Or InStr(1, cmd, "Lp_Tocb_ToggleFocus", vbTextCompare) > 0 _
           Or InStr(1, cmd, "Lp_Fil_ToggleFocus", vbTextCompare) > 0 _
           Or InStr(1, cmd, "Lp_Hvb_ToggleFocus", vbTextCompare) > 0 Then
            KeyBindings(i).Clear
        End If
    Next i
    Sh_Box_Clear_AltKeys
    ThisDocument.Saved = True
    If Not ctxWas Is Nothing Then CustomizationContext = ctxWas
    Err.Clear
End Sub  '***** end of Sh_Box_UnbindKeys *****

' Clears every Alt key bound for a box, whichever box it was bound for - matched on the macro
' name, so a binding left behind by End is found too. Backwards, as in Sh_Box_UnbindKeys. Called
' only from Sh_Box_BindKeys and Sh_Box_UnbindKeys, which have already set CustomizationContext
' to this add-in and put it back afterwards.
'
' Version: 1.0  Date: 10/30/2026
Private Sub Sh_Box_Clear_AltKeys()
    Dim i As Long

    On Error Resume Next
    For i = KeyBindings.count To 1 Step -1
        If InStr(1, KeyBindings(i).Command, "Sh_Box_Alt_", vbTextCompare) > 0 Then
            KeyBindings(i).Clear
        End If
    Next i
    Sh_Box_AltFor = ""
    Err.Clear
End Sub  '***** end of Sh_Box_Clear_AltKeys *****

' THE ALT KEYS OF A BOX THAT STAYS OPEN - Jerry, 10/30/2026. A box's own Alt keys work only while
' the box has the keyboard, and a box that stays open gives the keyboard to the book (the rule in
' docs/UI-Conventions.md). So Alt+F pressed in the book went to Word and opened the File tab,
' instead of pressing Fill to Right Margin on Type Fill-In Lines (357). While a box is the newest
' up, the keys listed here are bound in Word too, each to Sh_Box_Alt_<key>, and pressing one in
' the book does what pressing it on the box does. Word's own use of those keys - Alt+F for the
' File tab, Alt+P for Layout, Alt+R for Review, Alt+S for References, Alt+W for View, Alt+L for
' Developer, Alt+N for Insert (Locate This Picture, 404, and Review Prodnotes, 418), Alt+1 to
' Alt+0 for the Quick Access Toolbar - is not available while the box is up.
' Jerry accepted that for 357 and 375, 10/30/2026, and asked for the other boxes the same day.
'
' Each letter is the button's Accelerator, as the .frx sets it or as the form's
' UserForm_Initialize changes it; tests/test_box_alt_keys_in_book.py holds the two together.
' who is the name on the list of boxes, except the $pg menus: see Sh_Box_AltName.
'
' Version: 2.0  Date: 12/29/2026 - "dalt", the braille Review Alt-Text (454)
' Version: 1.9  Date: 12/27/2026 - "lalt", Review Alt-Text (440)
' Version: 1.8  Date: 12/6/2026 - Review Equations (432): Next, Previous, Done
' Version: 1.7  Date: 11/8/2026 - Box Red Prefix (E) and Box Blue Prefix (L) on 426
' Version: 1.6  Date: 11/7/2026 - the large print Review Prodnotes (426)
' Version: 1.5  Date: 11/7/2026 - Review Prodnotes (418)
' Version: 1.4  Date: 11/5/2026 - Edit Description (E) on 375
' Version: 1.3  Date: 11/1/2026 - Locate This Picture (404)
' Version: 1.2  Date: 10/30/2026 - the TOC box's Clean and format the TOC is C, not F
' Version: 1.1  Date: 10/30/2026 - every box that stays open: the TOC box (354), Horizontal List
'                                to Vertical (348), the two $pg menus (364, 366) and the question
'                                that stays open (402)
' Version: 1.0  Date: 10/30/2026
Public Function Sh_Box_AltKeys(ByVal who As String) As String
    Select Case who
        Case "fil"
            ' 357: the 1 to 10 buttons (0 is 10), Fill to Right Margin, Done
            Sh_Box_AltKeys = "1234567890FD"
        Case "rst"
            ' 375: Apply, Use Last Size, Done, Edit Description, the two Attach tick boxes
            ' (Follows, Precedes), and the three position buttons (Left, Center, leave as is)
            Sh_Box_AltKeys = "AUDEFPLCV"
        Case "locp"
            ' 404: Next, Previous, Done
            Sh_Box_AltKeys = "NPD"
        Case "rvp"
            ' 418: Next, Previous, Delete This Prodnote, Convert This to TN Style, Done (O)
            Sh_Box_AltKeys = "NPDTO"
        Case "lrvp"
            ' 426: Next, Previous, Delete This Prodnote, Convert This to a Box Red Style (R, Word's
            ' Review tab), Convert This to a Box Blue Style (B), Done (O), and the labels Box Red
            ' Prefix (E) and Box Blue Prefix (L, Word's Developer tab), which go to their text boxes
            Sh_Box_AltKeys = "NPDRBOEL"
        Case "lalt"
            ' 440: as 426, and the label Alt-Text (T), which goes to the place to type
            Sh_Box_AltKeys = "NPDRBOTEL"
        Case "dalt"
            ' 454: as 418 (T converts to TN Style), and the label Alt-Text (A), which goes to the
            ' place to type
            Sh_Box_AltKeys = "NPDTOA"
        Case "eqr"
            ' 432: Next, Previous, Done
            Sh_Box_AltKeys = "NPD"
        Case "tocb"
            ' 354: the three jobs (Clean and format the TOC, Add Color Bars, Remove Color Bars),
            ' Okay, and Done - the Cancel button. UserForm_Initialize makes Cancel's letter D and
            ' Clean and format the TOC's C (it was F, Word's File tab - Jerry, 10/30/2026)
            Sh_Box_AltKeys = "CAROD"
        Case "hv"
            ' 348: Okay, Done, the Sort in Ascending Order tick box, and the three kinds of list
            ' (Ordered, Spaced, Tabbed)
            Sh_Box_AltKeys = "ODSALT"
        Case "pg2"
            ' Validate $pg Tags (364), over the tag list: Locate, Done, the directions
            Sh_Box_AltKeys = "LDW"
        Case "pg4"
            ' Delete/change/add $pg (366), over the book: Return, Done, the directions
            Sh_Box_AltKeys = "RDW"
        Case "msg"
            ' 402, the question that stays open: Okay, Cancel
            Sh_Box_AltKeys = "OC"
    End Select
End Function  '***** end of Sh_Box_AltKeys *****

' The name a box's Alt keys are listed and bound under: the name on the list of boxes, except the
' two $pg menus. Both are "pg" on the list - one validation, one F6 - but each has its own letters,
' L on the tag list's menu and R on the book's, so they are "pg2" and "pg4" here, after
' Sh_PgVal_MenuIsOn (pgMenu); "pg0" binds nothing. Strings in and out, so
' tests/vba/TestModelessBoxes.bas can check it headlessly.
'
' Version: 1.0  Date: 10/30/2026
Public Function Sh_Box_AltName(ByVal who As String, ByVal pgMenu As Long) As String
    If who = "pg" Then
        Sh_Box_AltName = "pg" & CStr(pgMenu)
    Else
        Sh_Box_AltName = who
    End If
End Function  '***** end of Sh_Box_AltName *****

' What every Sh_Box_Alt_<key> runs: the key goes to the newest box, the one its keys were bound
' for. The safety net, as for F6: with no box on the list - after an End, which wipes the list but
' not the bindings - the keys go back to Word, and that one press goes by with nothing done.
'
' NO On Error Resume Next HERE. An error inside the box's own macro must show, as it does when
' the button is clicked - the _Click has no handler either. Under Resume Next an error in Locate
' or Return on the $pg menus (Sh_PgVal_LocateInDocument, Sh_PgVal_ReturnToTempAndAdvance, which
' have no handler) went by in silence from Alt+L and Alt+R, and the transcriber saw nothing
' happen. Each box's _AltKey keeps Resume Next only round its reads of the form, and turns it off
' before it calls the macro; the macros with their own handlers (Lp_Fil_Type, Lp_Tocb_Okay,
' Lp_Hvb_Okay) report as they always have. The two safety nets below, Sh_Box_UnbindKeys and
' Sh_Box_BindKeys, guard themselves.
'
' Version: 1.8  Date: 12/29/2026 - "dalt", the braille Review Alt-Text (454)
' Version: 1.7  Date: 12/27/2026 - "lalt", Review Alt-Text (440)
' Version: 1.6  Date: 12/6/2026 - Review Equations (432)
' Version: 1.5  Date: 11/7/2026 - the large print Review Prodnotes (426)
' Version: 1.4  Date: 11/7/2026 - Review Prodnotes (418)
' Version: 1.3  Date: 11/1/2026 - Locate This Picture (404)
' Version: 1.2  Date: 10/30/2026 - errors in the box's macro are no longer swallowed
' Version: 1.1  Date: 10/30/2026 - the TOC box, Horizontal List to Vertical, the $pg menus and 402
' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Box_AltKey(ByVal key As String)
    Select Case Sh_Box_Top(Sh_Box_Stack)
        Case "fil"
            Lp_Fil_AltKey key
        Case "rst"
            Lp_Rst_AltKey key
        Case "locp"
            Lp_Locp_AltKey key
        Case "rvp"
            Dx_Rvp_AltKey key
        Case "lrvp"
            Lp_Rvp_AltKey key
        Case "lalt"
            Lp_Alt_AltKey key
        Case "dalt"
            Dx_Alt_AltKey key
        Case "eqr"
            Sh_Eqr_AltKey key
        Case "tocb"
            Lp_Tocb_AltKey key
        Case "hv"
            Lp_Hvb_AltKey key
        Case "pg"
            Sh_PgVal_AltKey key
        Case "msg"
            Sh_Ask_Modeless_AltKey key
        Case ""
            Sh_Box_Stack = ""
            Sh_Box_UnbindKeys
        Case Else
            ' Bound for a box that is no longer the newest. Every change of newest binds again,
            ' so this should not happen; if it does, the newest box's keys are put in.
            Sh_Box_AltFor = ""
            Sh_Box_BindKeys
    End Select
End Sub  '***** end of Sh_Box_AltKey *****

' What each Alt key runs while a box is up and the book has the keyboard - one macro per key in
' Sh_Box_AltKeys, all the same. Public, because a key binding can reach nothing else.
'
' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Box_Alt_0()
    Sh_Box_AltKey "0"
End Sub  '***** end of Sh_Box_Alt_0 *****

Public Sub Sh_Box_Alt_1()
    Sh_Box_AltKey "1"
End Sub  '***** end of Sh_Box_Alt_1 *****

Public Sub Sh_Box_Alt_2()
    Sh_Box_AltKey "2"
End Sub  '***** end of Sh_Box_Alt_2 *****

Public Sub Sh_Box_Alt_3()
    Sh_Box_AltKey "3"
End Sub  '***** end of Sh_Box_Alt_3 *****

Public Sub Sh_Box_Alt_4()
    Sh_Box_AltKey "4"
End Sub  '***** end of Sh_Box_Alt_4 *****

Public Sub Sh_Box_Alt_5()
    Sh_Box_AltKey "5"
End Sub  '***** end of Sh_Box_Alt_5 *****

Public Sub Sh_Box_Alt_6()
    Sh_Box_AltKey "6"
End Sub  '***** end of Sh_Box_Alt_6 *****

Public Sub Sh_Box_Alt_7()
    Sh_Box_AltKey "7"
End Sub  '***** end of Sh_Box_Alt_7 *****

Public Sub Sh_Box_Alt_8()
    Sh_Box_AltKey "8"
End Sub  '***** end of Sh_Box_Alt_8 *****

Public Sub Sh_Box_Alt_9()
    Sh_Box_AltKey "9"
End Sub  '***** end of Sh_Box_Alt_9 *****

Public Sub Sh_Box_Alt_A()
    Sh_Box_AltKey "A"
End Sub  '***** end of Sh_Box_Alt_A *****

' Version: 1.0  Date: 11/7/2026 - Convert This to a Box Blue Style on Review Prodnotes (426)
Public Sub Sh_Box_Alt_B()
    Sh_Box_AltKey "B"
End Sub  '***** end of Sh_Box_Alt_B *****

Public Sub Sh_Box_Alt_C()
    Sh_Box_AltKey "C"
End Sub  '***** end of Sh_Box_Alt_C *****

Public Sub Sh_Box_Alt_D()
    Sh_Box_AltKey "D"
End Sub  '***** end of Sh_Box_Alt_D *****

Public Sub Sh_Box_Alt_E()
    Sh_Box_AltKey "E"
End Sub  '***** end of Sh_Box_Alt_E *****

Public Sub Sh_Box_Alt_F()
    Sh_Box_AltKey "F"
End Sub  '***** end of Sh_Box_Alt_F *****

Public Sub Sh_Box_Alt_L()
    Sh_Box_AltKey "L"
End Sub  '***** end of Sh_Box_Alt_L *****

' Version: 1.0  Date: 11/1/2026 - Next on Locate This Picture (404)
Public Sub Sh_Box_Alt_N()
    Sh_Box_AltKey "N"
End Sub  '***** end of Sh_Box_Alt_N *****

' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Box_Alt_O()
    Sh_Box_AltKey "O"
End Sub  '***** end of Sh_Box_Alt_O *****

Public Sub Sh_Box_Alt_P()
    Sh_Box_AltKey "P"
End Sub  '***** end of Sh_Box_Alt_P *****

' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Box_Alt_R()
    Sh_Box_AltKey "R"
End Sub  '***** end of Sh_Box_Alt_R *****

' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Box_Alt_S()
    Sh_Box_AltKey "S"
End Sub  '***** end of Sh_Box_Alt_S *****

' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Box_Alt_T()
    Sh_Box_AltKey "T"
End Sub  '***** end of Sh_Box_Alt_T *****

Public Sub Sh_Box_Alt_U()
    Sh_Box_AltKey "U"
End Sub  '***** end of Sh_Box_Alt_U *****

Public Sub Sh_Box_Alt_V()
    Sh_Box_AltKey "V"
End Sub  '***** end of Sh_Box_Alt_V *****

' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Box_Alt_W()
    Sh_Box_AltKey "W"
End Sub  '***** end of Sh_Box_Alt_W *****


' The list itself, as plain strings so tests/vba/TestModelessBoxes.bas can check it headlessly.
' A box opened again moves to the top rather than appearing twice.
'
' Version: 1.0  Date: 9/23/2026
Public Function Sh_Box_Push(ByVal stack As String, ByVal who As String) As String
    Dim s As String

    s = Sh_Box_Remove(stack, who)
    If Len(s) = 0 Then s = "|"
    Sh_Box_Push = s & who & "|"
End Function  '***** end of Sh_Box_Push *****

' Version: 1.0  Date: 9/23/2026
Public Function Sh_Box_Remove(ByVal stack As String, ByVal who As String) As String
    Dim s As String

    s = Replace(stack, "|" & who & "|", "|")
    If s = "|" Then s = ""
    Sh_Box_Remove = s
End Function  '***** end of Sh_Box_Remove *****

' Version: 1.0  Date: 9/23/2026
Public Function Sh_Box_Top(ByVal stack As String) As String
    Dim s As String

    If Len(stack) < 3 Then Exit Function
    s = Left$(stack, Len(stack) - 1)
    Sh_Box_Top = Mid$(s, InStrRev(s, "|") + 1)
End Function  '***** end of Sh_Box_Top *****

' The same job, for any caller. A modeless form takes the keyboard focus, and Word can end up
' showing a DIFFERENT document than the one being worked on - Jerry saw Full File Cleanup jump
' to the blank startup document part way through and again at the end (8/3/2026).
'
' Both halves are needed. Activating through the object model moves Word to the right document
' but leaves the keyboard focus on the form; only Windows can take that back.
'
' Version: 1.0  Date: 8/3/2026
Public Sub Sh_Focus_Document(ByVal d As Document)
    On Error Resume Next
    If d Is Nothing Then Exit Sub

    d.Activate
    d.ActiveWindow.Activate

    Sh_SetForegroundWindowApi d.ActiveWindow.hwnd
    Sh_SetFocusApi d.ActiveWindow.hwnd
End Sub

'=========================================================================================
' A QUESTION THAT STAYS OPEN while the transcriber works in Word - box 402 (Jerry, 10/28/2026:
' "the new message (402) should be a non-modal message so that the user can start and configure
' MathType").
'
' Sh_Ask's message, Okay and Cancel, in Sh_Message_Form like every other message, but shown
' vbModeless: the macro that asks WAITS here while Word stays usable, so the transcriber can open
' MathType and set it up with the instructions still on screen. Okay answers True; Cancel, Esc and
' the red X answer False, through Sh_Message_Form's own handlers, unchanged - the X is Cancel
' (Jerry's rule, 10/11/2026).
'
' ITS OWN INSTANCE of the form, not the default one Sh_Say and Sh_Ask use. Word is usable while
' this is up, so the transcriber can run another VistaType LP macro, and that macro's Sh_Say shows
' and then UNLOADS the default instance: with one shared instance, that would take this box off
' the screen and read as Cancel. The form reads its words from Sh_Msg_Body and Sh_Msg_Title when
' the instance is made, so a later Sh_Say changes nothing on this one. The answer still comes back
' through Sh_Msg_Answer; a Sh_Say in between sets it False when it starts, and the press on this
' box that ends the wait is the last thing to write it, read straight after.
'
' THE WAIT is DoEvents and a 50 ms Sleep. Reading Visible on this instance never re-creates it,
' as reading the default instance's would: the variable holds the loaded form. Not measured: the
' VBA macro is still running while it waits, and whether a ribbon button that runs another macro
' (MathType's Inline, say) works during it needs Word on a screen.
'
' A BOX THAT STAYS OPEN, so it follows the F6 rule (docs/UI-Conventions.md, 9/23/2026): it joins
' the list as "msg", so F6 and Shift+F6 in the book bring it forward (Sh_Ask_Modeless_ToggleFocus);
' F6 or Shift+F6 on any of its controls sends the keyboard back to the book
' (Sh_Ask_Modeless_KeyToDocument, from the form's KeyDown handlers); and it opens with the BOOK
' holding the keyboard. Cancel stays Cancel rather than becoming Done: here it is a real choice -
' not to go on with what the box is waiting for. No range is held, so there is no out-of-range
' message.
'
' The book d is brought forward BEFORE the box is shown, because a modeless form belongs to the
' window in front when it appears, sits above that window and goes behind any other (the #41 row
' of docs/Reported-Errors.md) - so the box rides with the book and never covers another program's
' window, MathType's included.
'
' Version: 1.0  Date: 10/28/2026 - new, for box 402 (Jerry)
Public Function Sh_Ask_Modeless(ByVal body As String, ByVal titleText As String, _
                                ByVal d As Document) As Boolean
    Dim stillUp As Boolean

    Sh_Msg_Body = body
    Sh_Msg_Title = titleText
    Sh_Msg_Offer_Cancel = True
    Sh_Msg_Answer = False

    On Error Resume Next
    If Not d Is Nothing Then
        d.Activate
        d.ActiveWindow.Activate
    End If
    Err.Clear

    Set Sh_AskBox_Form = New Sh_Message_Form
    If Err.Number = 0 Then Sh_AskBox_Form.Show vbModeless
    If Err.Number <> 0 Then
        ' The words matter more than the box staying open: ask it the ordinary way, as Sh_Ask
        ' does, which has its own fallback if even that cannot be shown.
        Err.Clear
        If Not Sh_AskBox_Form Is Nothing Then Unload Sh_AskBox_Form
        Set Sh_AskBox_Form = Nothing
        Err.Clear
        On Error GoTo 0
        Sh_Ask_Modeless = Sh_Ask(body, titleText)
        Exit Function
    End If

    Sh_AskBox_Title = titleText
    Set Sh_AskBox_Doc = d
    Sh_AskBox_Up = True
    Sh_Box_Opened "msg"
    Sh_Focus_Document d

    Do
        DoEvents
        Sh_SleepApi 50
        stillUp = False
        stillUp = Sh_AskBox_Form.Visible
    Loop While stillUp

    Sh_Ask_Modeless = Sh_Msg_Answer
    Sh_AskBox_Up = False
    Unload Sh_AskBox_Form
    Set Sh_AskBox_Form = Nothing
    Sh_Focus_Document d
    Sh_Box_Closed "msg"
    Set Sh_AskBox_Doc = Nothing
    Err.Clear
    On Error GoTo 0

End Function  '***** end of Sh_Ask_Modeless *****

' What F6 runs, through Sh_Box_ToggleFocus, while the question is the newest box up and the book
' has the keyboard. The safety net: fired with no question up, it leaves the shared list.
'
' Version: 1.0  Date: 10/28/2026
Public Sub Sh_Ask_Modeless_ToggleFocus()
    On Error Resume Next
    If Not Sh_AskBox_Up Then
        Sh_Box_Closed "msg"
        Exit Sub
    End If
    Sh_Focus_Modeless_Form Sh_AskBox_Title
    Err.Clear
End Sub  '***** end of Sh_Ask_Modeless_ToggleFocus *****

' The other half, from every control's KeyDown on Sh_Message_Form: the keyboard back to the book.
' Only for the instance Sh_Ask_Modeless is waiting on - on a message shown the ordinary, modal
' way, F6 does nothing, as before. The book it was asked over if that is still open, else the
' document in front.
'
' Version: 1.0  Date: 10/28/2026
Public Sub Sh_Ask_Modeless_KeyToDocument(ByVal f As Object)
    On Error Resume Next
    If Not Sh_AskBox_Up Then Exit Sub
    If Not f Is Sh_AskBox_Form Then Exit Sub
    If Sh_Doc_Is_Open(Sh_AskBox_Doc) Then
        Sh_Focus_Document Sh_AskBox_Doc
    ElseIf Documents.count > 0 Then
        Sh_Focus_Document ActiveDocument
    End If
    Err.Clear
End Sub  '***** end of Sh_Ask_Modeless_KeyToDocument *****

' ALT KEYS FROM THE BOOK - Jerry, 10/30/2026, as for Type Fill-In Lines (357). The question opens
' with the book holding the keyboard, so Alt+O and Alt+C went to Word. While it is the newest box
' up, both are bound in Word too (Sh_Box_AltKeys) and each comes here, through Sh_Box_AltKey, and
' does what that button's _Click on Sh_Message_Form does: the answer is set and the box is hidden.
'
' NOTHING ELSE. The wait in Sh_Ask_Modeless sees the box go, exactly as after a click, and it is
' the wait that unloads the box and leaves the list of boxes - and leaving the list is what hands
' the Alt keys back to a box underneath, 357 or 375 (Sh_Box_Closed binds that box's keys again).
' This runs INSIDE the wait's DoEvents, so unloading the form or leaving the list here would pull
' them out from under the wait.
'
' Only the instance Sh_Ask_Modeless is waiting on, and only while it is up. It is held in a
' variable, not the form's default instance, so touching it cannot create a form.
'
' Version: 1.0  Date: 10/30/2026
Public Sub Sh_Ask_Modeless_AltKey(ByVal key As String)
    ' The safety net, as for F6: fired with no question up, it leaves the shared list.
    If Not Sh_AskBox_Up Then
        Sh_Box_Closed "msg"
        Exit Sub
    End If
    If Sh_AskBox_Form Is Nothing Then Exit Sub

    On Error Resume Next
    Select Case UCase$(key)
        Case "O"
            Sh_Msg_Answer = True
            Sh_AskBox_Form.Hide
        Case "C"
            Sh_Msg_Answer = False
            Sh_AskBox_Form.Hide
    End Select
    Err.Clear
    On Error GoTo 0
End Sub  '***** end of Sh_Ask_Modeless_AltKey *****

' True while document d is still open. Touching a closed Document raises rather than answering
' Nothing, so the test is to read its name and see. Never raises. The same test as
' Sh_PgVal_DocIsOpen, for any caller.
'
' Version: 1.0  Date: 10/28/2026
Public Function Sh_Doc_Is_Open(ByVal d As Document) As Boolean
    Dim s As String
    If d Is Nothing Then Exit Function
    On Error Resume Next
    Err.Clear
    s = d.Name
    Sh_Doc_Is_Open = (Err.Number = 0) And (Len(s) > 0)
    Err.Clear
    On Error GoTo 0
End Function  '***** end of Sh_Doc_Is_Open *****

' Open the list with the cursor on its first real line, ready for Locate. Straight to
' the top, then past any leading blank paragraph the paste may have left behind.
Private Sub Sh_PgVal_CursorToTopOfList()
    Dim p As Paragraph
    On Error Resume Next
    If Not Sh_PgVal_DocIsOpen(Sh_PgVal_TempDoc) Then Exit Sub

    Sh_PgVal_FocusDocument Sh_PgVal_TempDoc
    Selection.HomeKey Unit:=wdStory

    If Len(Trim$(Replace(Selection.Paragraphs(1).Range.Text, Chr(13), ""))) = 0 Then
        For Each p In Sh_PgVal_TempDoc.Paragraphs
            If Len(Trim$(Replace(p.Range.Text, Chr(13), ""))) > 0 Then
                p.Range.Select
                Selection.Collapse Direction:=wdCollapseStart
                Exit For
            End If
        Next p
    End If

    Sh_Keep_Cursor_In_View
End Sub

' The list entry the cursor is on. Usually the line the cursor sits in; but on a warning line, or
' on the count at the top, it is the next line below that is an entry - so Locate on
' "217 twice" goes to that second 217. Nothing when there is no entry below.
'
' Version: 1.0  Date: 10/16/2026
Private Function Sh_PgVal_TagParaAtCursor() As Range
    Dim para As Range
    Dim p As Paragraph

    On Error Resume Next
    Set para = Selection.Paragraphs(1).Range
    If para Is Nothing Then Exit Function

    If Not Sh_PgVal_Is_Note_Line(para.Text) Then
        Set Sh_PgVal_TagParaAtCursor = para
        Exit Function
    End If

    Set p = para.Paragraphs(1).Next
    Do While Not p Is Nothing
        If Len(Trim$(Replace(Replace(p.Range.Text, Chr(13), ""), Chr(7), ""))) > 0 Then
            If Not Sh_PgVal_Is_Note_Line(p.Range.Text) Then
                Set Sh_PgVal_TagParaAtCursor = p.Range
                Exit Function
            End If
        End If
        Set p = p.Next
    Loop
End Function

' Which entry of the list tagPara is: 1 for the first, counting only entries - not blank lines,
' warning lines or the count at the top. The same order the Ranges in Sh_PgVal_Sources were kept in.
'
' Version: 1.0  Date: 10/16/2026
Private Function Sh_PgVal_EntryNumber(ByVal tagPara As Range) As Long
    Dim p As Paragraph
    Dim n As Long

    On Error Resume Next
    For Each p In Sh_PgVal_TempDoc.Paragraphs
        If p.Range.start >= tagPara.start Then Exit For
        If Len(Trim$(Replace(Replace(p.Range.Text, Chr(13), ""), Chr(7), ""))) > 0 Then
            If Not Sh_PgVal_Is_Note_Line(p.Range.Text) Then n = n + 1
        End If
    Next p
    Sh_PgVal_EntryNumber = n + 1
End Function

' The tag entry number entryNo came from, as kept when the list was built - but only if it is still
' there and still begins with TagText. If the transcriber has deleted or changed the tag, or edited
' the list so the count no longer lines up, the answer is Nothing and Locate searches for the text
' instead, as it always did.
'
' Version: 1.0  Date: 10/16/2026
Private Function Sh_PgVal_StoredHit(ByVal entryNo As Long, ByVal TagText As String) As Range
    Dim r As Range

    On Error GoTo Gone
    If Sh_PgVal_Sources Is Nothing Then Exit Function
    If entryNo < 1 Or entryNo > Sh_PgVal_Sources.Count Then Exit Function
    If Len(TagText) = 0 Then Exit Function

    Set r = Sh_PgVal_Sources.Item(entryNo)
    If r.End <= r.start Then Exit Function
    If StrComp(Left$(r.Text, Len(TagText)), TagText, vbBinaryCompare) <> 0 Then Exit Function

    Set Sh_PgVal_StoredHit = r.Duplicate
    Exit Function
Gone:
    Set Sh_PgVal_StoredHit = Nothing
End Function

' Text of the entry the cursor is on (Sh_PgVal_TagParaAtCursor), stripped of the paragraph mark.
' Deliberately the whole paragraph rather than the selection, so clicking anywhere on the line is
' enough.
'
' Version: 1.1  Date: 10/16/2026 - reads the entry below a warning line, not the warning itself
Private Function Sh_PgVal_TextOfCurrentTag() As String
    Dim s As String
    Dim ch As Range
    Dim para As Range

    On Error Resume Next

    ' THE LEADING VISIBLE RUN, and nothing from the first hidden character onward.
    '
    ' Jerry, 8/26/2026: on the braille side an entry is a page number followed by a Duxbury code,
    ' and THOSE CODES ARE HIDDEN TEXT. Range.Text hands them over regardless of whether they are
    ' on screen, so the string being searched for held characters the reader cannot see - and
    ' neither this Locate nor Word's own Navigation pane could find them in the book.
    '
    ' Searching only the visible run sidesteps the question of whether Word's Find matches hidden
    ' text at all, which depends on whether the source document's window happens to be showing
    ' it. Not worth depending on something that changes with a display setting.
    '
    ' STOPPING at the first hidden character, rather than collecting every visible one and
    ' skipping the hidden, is deliberate: what is left has to be CONTIGUOUS in the document or
    ' Find cannot match it. A line stitched together across a hidden gap is not.
    '
    ' THE COMMON SHAPE, which this handles well - a continuation page, built by the passes in
    ' Dx_AutoTag_Page_Numbers:
    '
    '        $pg12-14[[*lec*]][[*i*]]14
    '        \_visible_/\___hidden___/\/  visible
    '
    ' The leading visible run is "$pg12-14" - the tag and the page number, which is exactly what
    ' identifies the entry, and contiguous in the book.
    '
    ' THE WEAK ONE: the EBAE lower-roman case inserts "$pg[[*ii*]]" ahead of the number, so the
    ' leading visible run is the bare tag "$pg", and a SEARCH for it lands on the first tag in the
    ' book. Cured 10/16/2026 by remembering where each entry came from when the list is built -
    ' Locate goes there first (Sh_PgVal_StoredHit) and only searches when that has gone.
    Set para = Sh_PgVal_TagParaAtCursor()
    If para Is Nothing Then Exit Function
    For Each ch In para.Characters
        If ch.Font.Hidden Then Exit For
        s = s & ch.Text
    Next ch

    ' A line that BEGINS hidden would leave nothing to search for. Fall back to the whole text,
    ' which is what this did before - no worse than it was, and it keeps Locate answering.
    If Len(Trim$(Replace(Replace(s, Chr(13), ""), Chr(7), ""))) = 0 Then
        s = para.Text
    End If

    s = Replace(s, Chr(13), "")
    s = Replace(s, Chr(7), "")
    s = Trim$(s)

    ' AND THE ELLIPSIS OFF THE END. From 8/23/2026 a line longer than 23 characters is shown cut
    ' short with "..." on it - see Sh_PgVal_Copy_Tags_Into. That is display only: the book does not
    ' contain the ellipsis, so searching for it would find nothing and every long line would come
    ' back "in the list but not found in the document". What is left is a PREFIX of the real
    ' paragraph, which is all Find needs.
    If Right$(s, Len(SH_PGVAL_ELLIPSIS)) = SH_PGVAL_ELLIPSIS Then
        s = RTrim$(Left$(s, Len(s) - Len(SH_PGVAL_ELLIPSIS)))
    End If

    Sh_PgVal_TextOfCurrentTag = s
End Function

Private Function Sh_PgVal_FindInSource(ByVal TagText As String) As Range
    Dim r As Range
    On Error Resume Next
    Set r = Sh_PgVal_SourceDoc.Content
    With r.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = Left$(TagText, 250)        'Word's Find gives up beyond 255 characters
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = True
        .MatchWholeWord = False
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        If .Execute Then Set Sh_PgVal_FindInSource = r
    End With
End Function

' Both documents still open? Touching a closed Document object raises an error rather than
' returning Nothing, so the only reliable test is to read a property and see what happens.
Private Function Sh_PgVal_DocIsOpen(ByVal d As Document) As Boolean
    Dim s As String
    If d Is Nothing Then Exit Function
    On Error Resume Next
    Err.Clear
    s = d.Name
    Sh_PgVal_DocIsOpen = (Err.Number = 0) And (Len(s) > 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Function Sh_PgVal_Ready() As Boolean
    If Not Sh_PgVal_DocIsOpen(Sh_PgVal_TempDoc) Then
        MsgBox "The validation list has been closed, so there is nothing to work from." _
             & vbCrLf & vbCrLf & "Run Validate $pg Tags again to start another pass.", _
               vbInformation, Sh_PgVal_TitleText & " (371)"
        Sh_PgVal_Done
        Exit Function
    End If
    If Not Sh_PgVal_DocIsOpen(Sh_PgVal_SourceDoc) Then
        MsgBox "The document being validated has been closed." & vbCrLf & vbCrLf _
             & "Run Validate $pg Tags again to start another pass.", _
               vbInformation, Sh_PgVal_TitleText & " (372)"
        Sh_PgVal_Done
        Exit Function
    End If
    Sh_PgVal_Ready = True
End Function
'*** end of $pg reference-page validation helper ***

' --- Sh_Convert_Progress_Form: the BAR, for a macro that knows how far through it is ----------
'
' Added 8/29/2026 at Jerry's request: braille Full File Cleanup and Remove Empty Paragraphs show
' a bar on a large file, so nobody thinks Word has frozen. Same reason the DAISY converter was
' given one on 8/3/2026 - his words then were that without a visible indicator "many will think
' the computer is frozen and well... reboot time".
'
' NOT the same thing as the please-wait box above. That one turns a spinner and says nothing
' about how far along the work is; this says how far along it is. Use the spinner where the
' macro cannot know, and the bar where it can.
'
' Three wrappers rather than reaching for the form directly, for two reasons: a caller cannot
' leave the box on screen, and a progress box can never be the thing that stops a cleanup - every
' one of them traps. Sh_Progress_Say on a box that was never opened does nothing at all, which is
' what makes it safe to leave those calls in a macro that is sometimes run without a box.
'
' The form's designer caption reads "Converting - Please Wait", which is what the converter
' wanted. Sh_Progress_Open sets it at RUN TIME instead, so the .frx is not touched - a caption is
' one of the few things about a UserForm that can be changed without opening the designer in Word.
'
' Version: 1.0  Date: 8/29/2026
'
' Author: Jerry Whittaker -  jerry@vistatypelp.org

Public Sub Sh_Progress_Open(ByVal boxTitle As String)
' Puts the bar on screen, empty, and titles it. Modeless, so the macro carries straight on.
'
' HANDS FOCUS BACK TO THE DOCUMENT afterwards, and that is not tidiness. Showing a modeless form
' takes the focus, and Word can then make a DIFFERENT document active - Jerry saw exactly that on
' 8/3/2026 with the please-wait box: "Full File Cleanup jump to the blank startup document part
' way through the run", after which the macro works on the wrong file. Every pass these bars sit
' over addresses ActiveDocument, and several use Selection.Find, so the same mistake here would
' clean the empty Document1 and leave her book untouched. Sh_Show_Please_Wait and
' Sh_Hide_Please_Wait have carried this call since that day; these do too.

    On Error Resume Next
    Set Sh_Progress_Doc = ActiveDocument
    ' The number is appended HERE and not in the form's designer caption, because that
    ' caption is overwritten on every open by whatever the caller names the job. 373 is
    ' the progress box itself, whatever job it happens to be showing (Jerry, 9/17/2026).
    Sh_Progress_Dismissed = False
    Sh_Convert_Progress_Form.Caption = boxTitle & " (373)"
    Sh_Convert_Progress_Form.SetProgress 0, ""
    Sh_Convert_Progress_Form.Show vbModeless
    Sh_Progress_Up = True
    Sh_Progress_Lo = 0
    Sh_Progress_Hi = 100
    Sh_Timing_Begin boxTitle
    ' Started AFTER the flag is raised: SpinTick queues Sh_Progress_Tick, which is gated on
    ' that flag and would stop the spinner dead on its first tick if it were still False.
    Sh_Convert_Progress_Form.StartSpinner
    Sh_Focus_Document Sh_Progress_Doc
    Err.Clear
    On Error GoTo 0

End Sub  '*** end of Sh_Progress_Open ***

Public Sub Sh_Progress_Say(ByVal pct As Single, ByVal what As String)
' Moves the bar and says what is happening. SetProgress clamps pct to 0-100 itself and holds
' ScreenUpdating across its own repaint, so a caller with the screen switched off - which is
' every caller here - does not get a flash of half-cleaned document.
'
' Gated on Sh_Progress_Up, a FLAG, and not on the form's own .Visible: reading any property of an
' unloaded UserForm instantiates it and runs UserForm_Initialize, which for this form reads
' Application.Left - and that is the line that hangs a Word driven over SSH with no desktop. A
' flag means a Say with no bar open costs nothing and touches nothing, which is what makes it
' safe to leave these calls in a macro that is sometimes run without a box.

    ' The "Where:" line in the error log, recorded BEFORE the flag test and deliberately.
    ' Lp_Normalize_Styles runs from Lp_Import_Exported_Selection_File with no bar open at
    ' all, and its thirteen messages used to go through Sh_NonModalMessageForm, which
    ' records this unconditionally. Testing the flag first would mean an import that failed
    ' logged a "Where:" line belonging to whatever ran before it - worse than none, because
    ' it points at the wrong macro.
    If Len(what) > 0 Then Sh_Last_Activity = what

    If Not Sh_Progress_Up Then Exit Sub
    Sh_Progress_Dismissed = False       ' the job is alive, whatever became of its bar

    ' Written with the percentage the CALLER gave, not the mapped one, so a stage inside a span
    ' reads the way its own code numbers it. Costs nothing when timing is off.
    If Len(what) > 0 Then Sh_Timing_Write pct, what

    On Error Resume Next

    ' That line is the ONLY position marker a failure report carries - VBA gives a handler a
    ' number and a description and nothing else. Sh_NonModalMessageForm.SetActivityMessage
    ' has written it since the log was built; writing it here too is what stops a macro
    ' losing its "Where:" line when it moves onto the bar, and gives one to every macro
    ' that was already on the bar - the braille cleanups and the DAISY converter.

    Sh_Convert_Progress_Form.SetProgress Sh_Progress_Lo _
                                       + (Sh_Progress_Hi - Sh_Progress_Lo) * (pct / 100#), what
    Err.Clear
    On Error GoTo 0

End Sub  '*** end of Sh_Progress_Say ***

Public Sub Sh_Progress_Span(ByVal lo As Single, ByVal hi As Single)
' Hand the next stretch of the bar to a sequence that counts its own work from 0 to 100.
'
'     Sh_Progress_Say 3, "Fixing common file errors"
'     Sh_Progress_Span 3, 35
'     Lp_Fix_Common_File_Errors           ' its own 0-100 now lands between 3 and 35
'     Sh_Progress_Span 0, 100             ' give the whole bar back
'
' GIVE THE BAR BACK. A span left in place makes every later Say land inside it, so the bar
' stops a third of the way along and stays there. Reset it the moment the inner sequence
' returns - including on the way out of an error handler.
'
' Refuses a backwards or empty span rather than accepting one: hi <= lo would freeze the bar
' at lo for the whole of the inner sequence, which reads exactly like a hang.
'
' Version: 1.0  Date: 9/6/2026

    If hi <= lo Then Exit Sub
    If lo < 0 Then lo = 0
    If hi > 100 Then hi = 100

    Sh_Progress_Lo = lo
    Sh_Progress_Hi = hi

End Sub  '*** end of Sh_Progress_Span ***

Public Sub Sh_Progress_Hide()
' Take the bar off the screen for a moment WITHOUT closing it, and put it back with
' Sh_Progress_Show. Needed where a modal dialog of Word's own has to come forward - the Save As
' dialog in Lp_Attach_The_Template - because a modeless form sitting over it confuses the focus.
'
' Hide, not Close, and the difference matters: Close lowers Sh_Progress_Up, and every Say after
' that does nothing. Closing here instead of hiding is what made the attach's last two stages
' and its "Finished" vanish before anyone saw them (found in review, 9/6/2026).
'
' Gated on the flag like every other helper here, so it is safe to call when no bar is open and
' can never be the thing that instantiates the form. Reading a property of an unloaded UserForm
' runs its Initialize, which for this form reads Application.Left and hangs a headless Word.
'
' Version: 1.0  Date: 9/6/2026

    If Not Sh_Progress_Up Then Exit Sub

    On Error Resume Next
    Sh_Convert_Progress_Form.Hide
    Err.Clear
    On Error GoTo 0

End Sub  '*** end of Sh_Progress_Hide ***

Public Sub Sh_Progress_Show()
' Put a hidden bar back on screen. The counterpart to Sh_Progress_Hide; see the note there.
'
' Also hands the bar back to the window of the document it was opened over, before bringing that
' document forward, in case Sh_Progress_Over lent it to another one (the DAISY converter does,
' for MathType's Format Equations). Otherwise the bar would stay with the other window and
' vanish behind the document brought forward here. When nothing lent it, the owner is set to the
' window that already owns it, and nothing changes.
'
' Version: 1.1  Date: 10/26/2026 - hands the bar back to its own document's window (Sh_Progress_Over)
' Version: 1.0  Date: 9/6/2026

    If Not Sh_Progress_Up Then Exit Sub
    Sh_Progress_Dismissed = False       ' the job is alive, whatever became of its bar

    On Error Resume Next
    Sh_Convert_Progress_Form.Show vbModeless
    Sh_Progress_Over Sh_Progress_Doc
    Sh_Focus_Document Sh_Progress_Doc
    Err.Clear
    On Error GoTo 0

End Sub  '*** end of Sh_Progress_Show ***

Public Sub Sh_Progress_Over(ByVal d As Document)
' Keeps the bar in front of document d's window, WITHOUT bringing d forward and without moving
' the keyboard. Call it BEFORE d is brought forward; the next Sh_Progress_Show gives the bar back
' to the document it was opened over.
'
' Why it is needed: Word 365 gives each document a window of its own, and the bar belongs to the
' window that was in front when Sh_Progress_Open showed it. It sits above that window and goes
' BEHIND any other. The DAISY converter opens the bar over the transcriber's own document (the
' blank Document1, often) and then brings the converted book forward for MathType's Format
' Equations, which works only on the active document - so for the whole format, about 12 minutes
' on a big book, the bar was out of sight, showing only when the pointer rested on Document1 on
' the taskbar (Jerry, 3.0.610, 10/26/2026). Bringing Document1 forward instead would cover the
' book, which must be in front and painted for MathType (issue #39).
'
' The window is changed underneath the form, not the form re-shown: unloading and showing it
' again would lose the fill, the message and the spinner. The bar's window is found by its title,
' which Sh_Progress_Open set; the caption is read only while the flag is up, so the form is never
' loaded by asking.
'
' Version: 1.0  Date: 10/26/2026
#If VBA7 Then
    Dim bar As LongPtr
#Else
    Dim bar As Long
#End If

    If Not Sh_Progress_Up Then Exit Sub
    If d Is Nothing Then Exit Sub

    On Error Resume Next
    bar = Sh_FindWindowApi("ThunderDFrame", Sh_Convert_Progress_Form.Caption)
    If bar <> 0 Then Sh_SetOwnerApi bar, SH_GWL_HWNDPARENT, d.ActiveWindow.hwnd
    Err.Clear
    On Error GoTo 0

End Sub  '*** end of Sh_Progress_Over ***

Public Sub Sh_Progress_Rehome(ByVal d As Document)
' Makes document d the bar's home for the rest of the run: from here on, every Sh_Progress_Show
' and the Sh_Progress_Close bring d forward and give the bar to d's window, instead of the
' document that was in front when Sh_Progress_Open put the bar up.
'
' Why it is needed: the DAISY converter opens the bar over the document in front at the start -
' the blank Document1, often - and builds the book in a new window. Once the book is saved and on
' screen there is no reason to keep showing Document1, but every Show and the Close still brought
' it forward: after MathType's Format Equations, the repaginate, the second save and the end of
' the run all happened with Document1 in front, and closing the bar handed the activation to
' Document1, its owner window (Jerry, 10/27/2026). Changing the home changes nothing else - the
' fill, the message and the spinner stay as they are.
'
' Gated on the flag like every other helper here: with no bar up it does nothing, and it never
' loads the form by asking.
'
' Version: 1.0  Date: 10/27/2026 - new.

    If Not Sh_Progress_Up Then Exit Sub
    If d Is Nothing Then Exit Sub

    On Error Resume Next
    Set Sh_Progress_Doc = d
    Sh_Progress_Over d
    Err.Clear
    On Error GoTo 0

End Sub  '*** end of Sh_Progress_Rehome ***

Public Sub Sh_Progress_Dismiss()
' The bar's X, from its QueryClose. The bar is hidden, not unloaded: unloaded, the job's next step
' would load a fresh one with the wrong title. The job itself carries on.
'
' Version: 1.0  Date: 1/2/2027

    If Not Sh_Progress_Up Then Exit Sub
    Sh_Progress_Dismissed = True
    Sh_Progress_Hide

End Sub  '*** end of Sh_Progress_Dismiss ***

Public Sub Sh_Progress_Close()
' Takes the bar off screen. Unload rather than Hide, so the next Open starts from a fresh form
' and cannot show the last run's message for a moment before the first step arrives.
'
' Safe to call when no bar is open, and safe to call twice - which is the point: every path out
' of a macro that opened one can end with this, including an error handler.

    If Not Sh_Progress_Up Then Exit Sub

    Sh_Timing_Write -1, "Finished"
    Sh_Timing_Path = ""

    On Error Resume Next
    ' Stop the spinner BEFORE lowering the flag and unloading. A tick already queued with
    ' Application.OnTime fires up to a second after this runs, and a tick reaching an
    ' unloaded form would load it again - the box coming back after the macro finished.
    ' Sh_Hide_Please_Wait has done it in this order since 8/3/2026.
    Sh_Convert_Progress_Form.StopSpinner
    Sh_Progress_Up = False
    Sh_Progress_Lo = 0
    Sh_Progress_Hi = 100
    Unload Sh_Convert_Progress_Form
    Sh_Focus_Document Sh_Progress_Doc
    Set Sh_Progress_Doc = Nothing
    Err.Clear
    On Error GoTo 0

End Sub  '*** end of Sh_Progress_Close ***

Private Sub Sh_Timing_Begin(ByVal boxTitle As String)
' Decides whether this run is timed, and if so starts the clock and writes a header line.
' See the note on SH_TIMING_FILE at the top of the module.
'
' Version: 1.0  Date: 9/20/2026 - new, for issue 13.

    Dim fso As Object
    Dim logPath As String

    Sh_Timing_Path = ""
    On Error GoTo NoTiming

    logPath = Environ$("APPDATA")
    If Len(logPath) = 0 Then Exit Sub
    logPath = logPath & "\" & SH_TIMING_FOLDER & "\" & SH_TIMING_FILE

    ' FileSystemObject rather than Dir(): Dir is stateful, and a Dir loop running anywhere else
    ' would be silently restarted by a call from here.
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(logPath) Then Exit Sub

    Sh_Timing_Path = logPath
    Sh_Timing_Start = Timer
    Sh_Timing_Last = Sh_Timing_Start
    Sh_Timing_Append ""
    Sh_Timing_Append Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & boxTitle _
                     & "  (" & ActiveDocument.Name & ")"
    Exit Sub

NoTiming:
    Sh_Timing_Path = ""
End Sub  '*** end of Sh_Timing_Begin ***

Private Sub Sh_Timing_Write(ByVal pct As Single, ByVal what As String)
' One line per stage: the clock, seconds since the bar opened, seconds since the stage before,
' and the stage now starting. The "since the stage before" figure is what that stage COST.
' pct below zero means "no percentage" and is left blank.
'
' Version: 1.0  Date: 9/20/2026 - new, for issue 13.

    Dim nowT As Double
    Dim pctText As String

    If Len(Sh_Timing_Path) = 0 Then Exit Sub
    On Error Resume Next

    nowT = Timer
    ' Timer goes back to zero at midnight. A run that crosses it reads one wrong gap, which is
    ' not worth more code in a diagnostic.
    If pct >= 0 Then pctText = Format$(pct, "0") & "%" Else pctText = ""

    Sh_Timing_Append Format$(Now, "hh:nn:ss") _
                     & "  total " & Format$(nowT - Sh_Timing_Start, "0.0") & "s" _
                     & "  step " & Format$(nowT - Sh_Timing_Last, "0.0") & "s" _
                     & "  " & pctText & "  " & what
    Sh_Timing_Last = nowT
    Err.Clear
End Sub  '*** end of Sh_Timing_Write ***

Public Sub Sh_Timing_Mark(ByVal what As String)
' A line in the timing log for something that has no stage on the bar, such as a message closing.
' Does nothing when timing is off. The "step" figure on the line is what came BEFORE it.
'
' Version: 1.0  Date: 12/16/2026 - new: where the time goes between the converter's message and
'                                the Save As window (Jerry).

    Sh_Timing_Write -1, what
End Sub  '*** end of Sh_Timing_Mark ***

Private Sub Sh_Timing_Append(ByVal lineText As String)
' Appends one line and closes the file again at once, so a run that dies part way through still
' leaves every stage it reached on disk - the same reason the VBA test runner writes its results
' a line at a time.
'
' Version: 1.0  Date: 9/20/2026 - new, for issue 13.

    Dim fh As Integer

    If Len(Sh_Timing_Path) = 0 Then Exit Sub
    On Error GoTo Failed

    fh = FreeFile
    Open Sh_Timing_Path For Append As #fh
    Print #fh, lineText
    Close #fh
    Exit Sub

Failed:
    ' A log that cannot be written must never stop the macro it is timing.
    On Error Resume Next
    If fh <> 0 Then Close #fh
    Sh_Timing_Path = ""
End Sub  '*** end of Sh_Timing_Append ***
'*** end of the progress bar helpers ***
