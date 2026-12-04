Attribute VB_Name = "LpExportImportSelectedText"
Option Explicit

'=== API DECLARATIONS ===
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Sub Lp_Export_Selection_To_NewFile()
    '
    ' copies selected text to a new file - Exact Clone of Master DNA
    '
    ' Version 1.4 Date: 12/4/2026
    '   - THE EXPORT HAS THE PAGE SETUP OF THE SECTION THE SELECTION IS IN (found while fixing
    '     issue #63). Emptying the clone leaves it one section with the book's LAST section's
    '     page setup, so text exported from a portrait page of a book that ends on a landscape
    '     page came out landscape, with that section's margins (measured 12/4/2026). The line
    '     "destDoc.PageSetup = srcDoc.PageSetup" that was meant to put it right copied nothing
    '     at all - measured, even between two one-section documents - and raised nothing, so it
    '     is gone. The clone's emptying, the paste and the section-break cleanup moved into
    '     Lp_Fill_Export_Doc, which then copies the page setup section by section
    ' Version 1.3 Date: 9/18/2026
    '   - says so when no document is open, instead of failing on its first line. It read
    '     ActiveDocument straight away, which with nothing on screen is run-time error 4248.
    '     The handler was already set, so what the transcriber saw was dialog 253, "Export
    '     failed in Lp_Export_Selection_To_NewFile. Error 4248" - true, and no use at all.
    '     Message 293 now, the same one every other button gives (Jerry, 9/18/2026)
    ' Version 1.2 Date: 8/30/2026
    '   - HAS AN ERROR HANDLER. It had none: CleanExit was never jumped to, so any
    '     failure left Application.Options.BackgroundSave switched OFF for Word itself,
    '     application-wide and surviving a restart, plus ScreenUpdating off and the
    '     hidden export document open
    '   - BackgroundSave is only restored if it was actually captured. Restoring an
    '     uninitialized Boolean would have WRITTEN False, causing the very fault the
    '     restore exists to prevent
    '   - the delete offered at the end is wrapped in an undo record, so Ctrl+Z brings
    '     the text back, and the dialog says so
    '   - the delete no longer absorbs a character it was not given: it only reaches
    '     past the selection when the next character IS a paragraph mark
    '   - the export name is forced to .docx, which is the format actually written
    '   - Application.StatusBar = "" rather than False. StatusBar is a String in Word
    '     (it is Excel where False restores the default), so False put the word "False"
    '     on the status bar
    ' Version 1.1 Date: 2/13/2026
    '
    Dim srcDoc As Document, destDoc As Document
    Dim exportPath As String, originalPath As String
    Dim masterTemplate As String
    Dim originalBackgroundSave As Boolean
    Dim bgSaveCaptured As Boolean
    Dim userChoice As VbMsgBoxResult
    Dim selStart As Long, selEnd As Long
    Dim undoRec As UndoRecord
    Dim errNum As Long
    Dim errText As String

    ' A DOCUMENT HAS TO BE ON SCREEN, and this is the first thing the macro does, because the
    ' very next statement reads ActiveDocument. Sh_Is_Doc_Open stops the macro itself.
    Application.Run MacroName:="Sh_Is_Doc_Open"

    On Error GoTo ErrHandler


    ' 1. VALIDATION & MASTER SAVE
    Set srcDoc = ActiveDocument
    If srcDoc.ReadOnly Then MsgBox "Selections cannot be exported from this file because it is marked as Read-Only.", vbCritical, "VistaType LP (296)": Exit Sub
    If Selection.Type = wdSelectionIP Then
        MsgBox "Select text to be exported first.", vbExclamation, "VistaType LP (224)"
        Exit Sub
    End If
    
    ' Ensure the master is saved so we have a valid path for cloning
    If srcDoc.Path = "" Then
        userChoice = MsgBox("This document must be saved before exporting." & vbCrLf & vbCrLf & _
                            "Click OK to save now.", vbOKCancel + vbInformation, "VistaType LP (251)")
        If userChoice = vbOK Then
            If Dialogs(wdDialogFileSaveAs).Show = 0 Then Exit Sub
            Set srcDoc = ActiveDocument
        Else
            Exit Sub
        End If
    End If

    selStart = Selection.start
    selEnd = Selection.End
    originalPath = srcDoc.fullName
    masterTemplate = srcDoc.AttachedTemplate.fullName ' Capture the actual template
    srcDoc.Save

    ' 2. EXPORT FILE DIALOG
    Do
        With Application.FileDialog(msoFileDialogSaveAs)
            .Title = "Export Selection As..."
            .InitialFileName = srcDoc.Path & "\"
            If .Show = -1 Then
                exportPath = .SelectedItems(1)

                ' Force .docx, because wdFormatXMLDocument is what SaveAs2 writes below.
                ' Without this, naming the file .docm produced a file whose contents and
                ' whose name disagreed, and Word complains when it is opened.
                exportPath = Lp_Force_Docx_Extension(exportPath)

                If LCase(exportPath) = LCase(originalPath) Then
                    MsgBox "You cannot use the current file as the target file for export!", vbExclamation, "VistaType LP (225)"
                Else
                    Exit Do
                End If
            Else
                Exit Sub
            End If
        End With
    Loop

    ' THE BAR OPENS HERE, NOT AT THE TOP OF THE MACRO - Jerry, 9/6/2026, testing 3.0.386:
    ' "selecting the export macro in braille immediatly brings up the progress bar (reading the
    ' file) and that happens before the exported file gets a location or name".
    '
    ' Nothing should report progress on a job the user has not finished asking for. It also
    ' avoids two real faults: a modeless box sitting over Word's own Save As dialog confuses
    ' Windows about which window is in front, and CANCELLING that dialog leaves by a route that
    ' does not always pass through CleanExit - the large print half exits straight out of the
    ' loop - so a bar opened earlier could be left on screen with nothing to take it down.
    Sh_Progress_Open "Exporting the selection to a new file"
    Sh_Progress_Say 10, "Preparing the selection"


    ' 3. PREP
    Application.ScreenUpdating = False
    originalBackgroundSave = Application.Options.BackgroundSave
    bgSaveCaptured = True
    Application.Options.BackgroundSave = False
    
    ' 4. THE EXPORT (INHERITING MASTER CHARACTERISTICS)
    Lp_UpdateProgressBar "Copying the large print template settings", 30
    
    ' Copy selection using FormattedText to preserve every single detail
    Dim rangeToCopy As Range
    Set rangeToCopy = Selection.Range
    
    ' Create the new document based on the Master File itself
    ' This is the only way to avoid the "Normal.dotm" attachment
    On Error Resume Next
    Set destDoc = Documents.Add(Template:=originalPath, Visible:=False)
    
    ' FALLBACK: If OneDrive blocks Template-loading, create blank and force-attach
    If Err.Number <> 0 Then
        Err.Clear
        Set destDoc = Documents.Add(Visible:=False)
        destDoc.AttachedTemplate = masterTemplate
    End If
    ' Back onto the handler - On Error GoTo 0 here would have left the rest of the macro
    ' unguarded, which is what this version exists to stop.
    On Error GoTo ErrHandler

    ' If the fallback failed too, destDoc is Nothing and the next line would raise 91 with
    ' nothing to say for itself. Say what actually went wrong instead.
    If destDoc Is Nothing Then
        Err.Raise 5, , "The export document could not be created from " & originalPath
    End If

    Lp_UpdateProgressBar "Setting up the new document", 60
    ' Empty the clone, paste the selection, and give it the page setup of the section the
    ' selection is in (issue #63 follow-on, 12/4/2026) - see Lp_Fill_Export_Doc.
    Lp_Fill_Export_Doc destDoc, rangeToCopy
    
    ' OUR BAR STAYS UP ACROSS THE SAVE, and this was tried the other way first.
    '
    ' Word draws its OWN indicator while it writes the file and, on OneDrive, while it
    ' uploads - a message and a bar of its own in the status line, which an add-in cannot
    ' remove or restyle. 3.0.384 hid our bar across the save so that only Word's would show.
    ' Jerry, testing it: the bar "briefly appears, then closes, then the Windows generated
    ' bar appears and finishes, then the blue progress bar appears again at 100% done".
    '
    ' An export is quick apart from the upload, so hiding turned one steady box into three
    ' events. A box that flickers reads as something going wrong. One steady box plus Word's
    ' own status line - which is where Word has always reported - is calmer than either two
    ' boxes fighting or one blinking.
    '
    ' The attach still hides its bar for the Save As DIALOG, and that is a different case:
    ' a modal dialog needs the focus, and a modeless form over it confuses Windows about
    ' which window is in front.

    ' Save and close the background doc
    destDoc.SaveAs2 fileName:=exportPath, FileFormat:=wdFormatXMLDocument
    destDoc.Close SaveChanges:=wdDoNotSaveChanges

    Set destDoc = Nothing
    
    ' 5. RESTORE UI & FOCUS
    Lp_UpdateProgressBar "Saving the new document", 90
    srcDoc.Activate
    srcDoc.Range(selStart, selEnd).Select
    
    Application.ScreenUpdating = True
    Lp_UpdateProgressBar "Finished", 100
    DoEvents

    ' THE BAR COMES DOWN BEFORE THE QUESTION BELOW, the same as the braille half (Jerry,
    ' 9/6/2026). The export is finished by this point; 227 asks about the PARENT document,
    ' which is not part of the job the bar was reporting, and a bar sitting behind a question
    ' reads as though something is still running. Sh_Progress_Close stays in CleanExit too -
    ' it is safe to call twice, and CleanExit is reached by paths that never got this far.
    Sh_Progress_Close
    
    ' 6. FINAL CHOICE (STILL IN MASTER)
    userChoice = MsgBox("Export Successful." & vbCrLf & vbCrLf & _
                        "The exported file will appear in Word's recent file list." & vbCrLf & vbCrLf & _
                        "Delete the selected text from this file?", _
                        vbYesNo + vbQuestion, "VistaType LP (227)")

    If userChoice = vbYes Then
        ' Wrapped in an undo record so the whole deletion comes back as ONE Ctrl+Z.
        ' Without it the tidy-up below could need several presses, and a transcriber who
        ' answered Yes by mistake had no obvious way back.
        Set undoRec = Application.UndoRecord
        undoRec.StartCustomRecord "VistaType LP Export Deletion"

        ' SMART DELETE
        ' Reach one character past the selection ONLY when that character is a paragraph
        ' mark, so a whole-paragraph export does not leave an empty paragraph behind.
        ' It used to extend by one character WITHOUT looking at it, so exporting part of a
        ' paragraph and answering Yes deleted one character of text nobody had selected.
        If Right(Selection.Text, 1) <> Chr(13) And Selection.End < srcDoc.Content.End - 1 Then
            If srcDoc.Range(Selection.End, Selection.End + 1).Text = Chr(13) Then
                Selection.MoveEnd Unit:=wdCharacter, count:=1
            End If
        End If
        Selection.Delete
        
        ' END OF DOCUMENT GUARD
        If Selection.End >= srcDoc.Content.End - 1 Then
            If srcDoc.Characters.count > 1 Then
                If srcDoc.Characters(srcDoc.Characters.count - 1).Text <> Chr(13) Then
                    srcDoc.Content.InsertAfter vbCr
                End If
            Else
                srcDoc.Content.InsertAfter vbCr
            End If
        End If

        undoRec.EndCustomRecord
        Application.ScreenRefresh

        Sh_Say "The text has been exported and removed from this document." & vbCr & _
               "Press Ctrl+Z to bring it back.", "VistaType LP (252)"
    End If

CleanExit:
    ' Nothing here may raise: this runs on a path that has already gone wrong as often as
    ' not, and a second error would reach the transcriber as Word's own run-time dialog.
    On Error Resume Next

    If Not destDoc Is Nothing Then destDoc.Close SaveChanges:=wdDoNotSaveChanges
    Set destDoc = Nothing

    ' ONLY if it was actually read. Writing back an uncaptured Boolean would switch
    ' background saving off for Word - the exact fault this restore is here to prevent.
    If bgSaveCaptured Then Application.Options.BackgroundSave = originalBackgroundSave

    Application.ScreenUpdating = True
    ' "" and not False: in Word StatusBar is a String, so False showed the word "False".
    ' The bar comes down here, on every path out of this macro.
    Sh_Progress_Close

    ' AND Word's status line is cleared, still. Removing this on 9/6/2026 was a mistake:
    ' Application.StatusBar is STICKY - whatever is written there stays until something
    ' overwrites it or Word restarts. VistaType LP no longer writes it, but this macro
    ' ran for months in builds that did, and clearing it costs one statement and protects
    ' against anything else that leaves text there. "" and not False: in Word StatusBar
    ' is a String, so False showed the word "False".
    Application.StatusBar = ""
    Exit Sub

ErrHandler:
    ' Number and wording first: VBA clears Err on ANY On Error statement, and the number
    ' is one of the four things docs/Reported-Errors.md is keyed on.
    errNum = Err.Number
    errText = Err.Description

    Application.ScreenUpdating = True
    Sh_Say "Export failed in Lp_Export_Selection_To_NewFile." & vbCr & _
           "Error " & errNum & ": " & errText, _
           "VistaType LP (253)"
    Resume CleanExit

End Sub '  *** end of Lp_Export_Selection_To_NewFile macro ***

'=== FILL THE EXPORT DOCUMENT ===
Private Sub Lp_Fill_Export_Doc(ByVal destDoc As Document, ByVal rangeToCopy As Range)
    '
    ' Fills the export document - a clone of the book - with the selection, and gives it the
    ' page setup of the section(s) the selection came from.
    '
    ' Version: 1.0  Date: 12/4/2026 (found while fixing issue #63)
    '   WHY THE PAGE SETUP HAS TO BE COPIED. The clone starts with every section of the book.
    '   Emptying it removes the section breaks, and what is left is ONE section carrying the
    '   page setup of the book's LAST section. Measured on the build box 12/4/2026: a selection
    '   in section 1 (portrait) of a book whose section 2 is landscape exported as landscape,
    '   with section 2's margins. The paste only brings a section break's own page setup with
    '   it when the selection crosses one, and the "^b" cleanup below then takes those breaks
    '   out again, which leaves the last section's page setup over all of it.
    '
    '   WHY NOT destDoc.PageSetup = srcDoc.PageSetup, which is what the macro used to do: it
    '   copies nothing. Measured 12/4/2026 between two one-section documents, and on books whose
    '   sections differ in line pitch, orientation or margins: no error, and no change.
    '
    '   So each section of the export takes its page setup from the matching section of the
    '   selection, one property at a time, onto ONE section's PageSetup - never the whole
    '   document's, which refuses every assignment when its sections differ in grid line pitch
    '   (4608, issue #63). Once the cleanup has taken the breaks out there is one section, and
    '   it takes the page setup of the section the selection STARTS in.
    '
    Dim k As Long
    Dim fromSetup As PageSetup

    ' Wipe the body content of the clone (Headers/Styles remain)
    destDoc.Content.Delete

    ' Paste the selection
    destDoc.Range(0, 0).FormattedText = rangeToCopy.FormattedText

    ' Standard cleanup
    With destDoc.Range.Find
        .Text = "^b": .Replacement.Text = "^p": .Execute Replace:=wdReplaceAll
    End With

    For k = 1 To destDoc.Sections.count
        If k > rangeToCopy.Sections.count Then Exit For
        Set fromSetup = rangeToCopy.Sections(k).PageSetup
        With destDoc.Sections(k).PageSetup
            If .Orientation <> fromSetup.Orientation Then
                On Error Resume Next
                .Orientation = fromSetup.Orientation   ' portrait raises if the first item is a drop cap
                Err.Clear
                On Error GoTo 0
            End If
            .PageWidth = fromSetup.PageWidth
            .PageHeight = fromSetup.PageHeight
            .TopMargin = fromSetup.TopMargin
            .BottomMargin = fromSetup.BottomMargin
            .LeftMargin = fromSetup.LeftMargin
            .RightMargin = fromSetup.RightMargin
            .GutterPos = fromSetup.GutterPos
            .MirrorMargins = fromSetup.MirrorMargins
            .Gutter = fromSetup.Gutter
            .HeaderDistance = fromSetup.HeaderDistance
            .FooterDistance = fromSetup.FooterDistance
            .VerticalAlignment = fromSetup.VerticalAlignment
        End With
    Next k
End Sub '*** end of Lp_Fill_Export_Doc ***

'=== FORCE THE .docx EXTENSION ===
'
' Version 1.0 Date: 8/30/2026
'
' Both export macros write wdFormatXMLDocument, so the name must end .docx or the file's
' contents and its name disagree and Word objects when the transcriber opens it.
' The dot is only treated as an extension when it comes AFTER the last backslash -
' "C:\Braille Books 2026\chapter one" has a dot in the folder and none in the name.
'
Private Function Lp_Force_Docx_Extension(ByVal filePath As String) As String
    Dim lastDot As Long, lastSlash As Long

    If LCase(Right(filePath, 5)) = ".docx" Then
        Lp_Force_Docx_Extension = filePath
        Exit Function
    End If

    lastDot = InStrRev(filePath, ".")
    lastSlash = InStrRev(filePath, "\")
    If lastDot > lastSlash And lastDot > 0 Then filePath = Left(filePath, lastDot - 1)

    Lp_Force_Docx_Extension = filePath & ".docx"
End Function '*** end of Lp_Force_Docx_Extension ***

Private Sub Lp_UpdateProgressBar(ByVal msg As String, ByVal pct As Long)
'
' Version 2.0 Date: 9/6/2026 - THE BAR. Jerry, 9/6/2026: one progress indicator across the
'                              add-in. This drew a bar out of pipe characters in Word's status
'                              line - "[||||||||    ] 40%" - AND put a copy of it inside
'                              Sh_NonModalMessageForm, so an export showed the transcriber two
'                              indicators at once, in two places, in two shapes. Neither is
'                              drawn now; Sh_Progress_Say moves the one bar.
' Version 1.1 Date: 2/13/2026
'
' THE "CLOSE EVERY FORM" LOOP IS GONE, and it is worth saying why rather than just removing it.
' At 100% this ran "For Each frm In VBA.UserForms: Unload frm", which closes every loaded
' UserForm in the project and not merely this macro's own. Under the old two-indicator scheme it
' was how the non-modal box got shut. It would now take the progress bar down mid-run - and
' anything else that happened to be loaded. The bar is opened and closed by the export macro
' itself, on every path including its error handler, which is where that responsibility belongs.
'
' The brief pause stays. It is what makes a jump from 30% to 60% readable rather than a flicker.

    Dim endTime As Double

    Sh_Progress_Say pct, msg

    DoEvents
    endTime = Timer + 0.3
    Do While Timer < endTime
        DoEvents
    Loop

End Sub '*** end of Lp_UpdateProgressBar ***

'=====================================================================

Sub Lp_Import_Exported_Selection_File()
    '
    ' Imports another Word file into this one at the cursor.
    '
    ' Version: 1.5  Date: 12/4/2026
    '   - REFERENCE PAGE NUMBERS AND TOC LINES REACH THIS BOOK'S MARGIN (reported by Jerry on
    '     3.0.754): text imported from a portrait document onto a landscape page kept the
    '     portrait right tab - a tab of its own came with it, and the rest took this book's
    '     style, which holds section 1's width. Step 8 runs Lp_Fit_Page_Number_And_TOC_Tabs on
    '     this book, the same fitting the attach does
    ' Version: 1.4  Date: 11/24/2026
    '   - the imported text takes THIS BOOK'S spacing and italics settings (Jerry): the book's
    '     line spacing, letter spacing and italics marker are copied onto the hidden file
    '     before Normalize Styles runs on it, and italics the file already marked another way
    '     are converted to this book's marker. The file is closed without saving, so it is
    '     not changed on disk
    ' Version: 1.3  Date: 9/18/2026
    '   - says so when no document is open, instead of failing on its first line. It read
    '     ActiveDocument straight away, which with nothing on screen is run-time error 4248.
    '     No handler was set yet, so RibbonAction caught it and the transcriber got the error
    '     report dialog 240 and a line in the log. Message 293 now, the same one every other
    '     button gives (Jerry, 9/18/2026)
    ' Version: 1.2  Date: 8/30/2026
    '   - one failure message shared with the braille macro: it now names the macro AND
    '     carries the error number, and goes through Sh_Say rather than MsgBox
    '   - the source document is closed before the message, and under Resume Next
    ' Version: 1.1  Date: 8/30/2026
    '   - refuses to import the document into itself (see step 2a)
    '
    Dim fd As FileDialog
    Dim strFilePath As String
    Dim sourceDoc As Document
    Dim destDoc As Document
    Dim sourceRange As Range
    Dim targetRange As Range
    Dim errNum As Long
    Dim errText As String
    Dim srcMarker As String
    Dim bookMarker As String

    ' A DOCUMENT HAS TO BE ON SCREEN, and this is the first thing the macro does, because the
    ' very next statement reads ActiveDocument. Sh_Is_Doc_Open stops the macro itself.
    Application.Run MacroName:="Sh_Is_Doc_Open"

    Set destDoc = ActiveDocument
    
    ' 1. Anchor the destination immediately
    ' We collapse the range to a point so we don't overwrite existing text
    Set targetRange = Selection.Range
    targetRange.Collapse Direction:=wdCollapseStart
    
    ' 2. Select the file
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select the Word file to import"
        .Filters.Clear
        .Filters.Add "Word Documents", "*.docx; *.doc; *.docm", 1
        If .Show = -1 Then
            strFilePath = .SelectedItems(1)
        Else
            Exit Sub
        End If
    End With

    ' 2a. A document cannot import itself.
    ' Documents.Open on a file that is already open hands back THAT SAME document,
    ' so sourceDoc and destDoc become one and the same. Step 7 then closes the
    ' document being written into, and every range still pointing at it dies -- which
    ' reaches the user as run-time error 5825, "Object has been deleted", after the
    ' text has already been inserted.
    If StrComp(strFilePath, destDoc.FullName, vbTextCompare) = 0 Then
        Sh_Say "This is the document you are importing into." & vbCr & _
               "A file cannot import itself. Choose a different file.", _
               "VistaType LP (247)"
        Exit Sub
    End If

    On Error GoTo ErrorHandler
    
    ' THE BAR, from 9/6/2026 - opened only once the file has been chosen and checked, for
    ' the reason written at the export: nothing should report progress on a job the user has
    ' not finished asking for, and a modeless box over Word's own file dialog confuses
    ' Windows about which window is in front.
    Sh_Progress_Open "Importing a file into this document"

    ' 3. Open Source (Hidden)
    Sh_Progress_Say 15, "Opening the file to import"
    Application.ScreenUpdating = False
    Set sourceDoc = Documents.Open(fileName:=strFilePath, Visible:=False)

    ' 4. Normalize
    sourceDoc.Activate
    ' Using a separate function check
    If Lp_Is_The_Attached_Template_LP = True Then
        ' THIS BOOK'S SETTINGS, not the file's (Jerry, 11/24/2026). Normalize Styles and its
        ' italics step read the document they run on, which here is the hidden file - so the
        ' book's three settings are put on it first. Italics the file had already marked its own
        ' way (another color, or dashes) are converted to the book's marker. Read the file's
        ' marker BEFORE the book's settings overwrite it.
        srcMarker = Lp_Pref_Italics_Marker(sourceDoc)
        bookMarker = Lp_Pref_Italics_Marker(destDoc)
        Lp_Pref_Set_For_Doc sourceDoc, Lp_Pref_Line_Multiple(destDoc), _
                            Lp_Pref_Letter_Spacing(destDoc), bookMarker
        If StrComp(srcMarker, bookMarker, vbBinaryCompare) <> 0 Then
            Call Lp_Italics_Convert_Marker(srcMarker, bookMarker)
        End If

        ' Normalize Styles counts thirteen passes of its own, so it is handed a slice of the
        ' bar rather than being allowed to drive the whole of it - see Sh_Progress_Span. This
        ' is the slow part of an import, which is why the slice is the widest.
        Sh_Progress_Say 30, "Normalizing the styles of the imported text"
        Sh_Progress_Span 30, 80
        Call Lp_Normalize_Styles
        Sh_Progress_Span 0, 100
    End If
    
    ' 5. Define Source Content (Excluding the final paragraph mark)
    Set sourceRange = sourceDoc.Content
    Do While sourceRange.Characters.count > 1 And _
       (sourceRange.Characters.Last.Previous.Text = vbCr Or _
        sourceRange.Characters.Last.Previous.Text = Chr(13))
        sourceRange.End = sourceRange.End - 1
    Loop
    
    ' 6. The "Fix" - Direct Range Transfer
    Sh_Progress_Say 85, "Placing the text in your document"
    ' This replaces Copy/Paste and avoids Error 4605
    targetRange.FormattedText = sourceRange.FormattedText
    
    ' 7. Cleanup
    Sh_Progress_Say 95, "Closing the imported file"
    sourceDoc.Close SaveChanges:=False
    Set sourceDoc = Nothing
    
    destDoc.Activate

    ' 8. Reference page numbers and TOC lines reach THIS book's margins (Jerry, 12/4/2026, on
    ' 3.0.754). The lines come in with the right tab of the file they came from: a tab of their
    ' own travels with them, and the rest follow this book's style, which holds section 1's
    ' width - so on a landscape page of a portrait book, or with a tab from the file, the number
    ' stopped short (measured on the build box). The attach's own fitting runs over the whole
    ' book: a line already right is not touched, and the styles are not changed. Large print
    ' books only - a TOC in any other document is not the add-in's to move.
    If Lp_Is_The_Attached_Template_LP = True Then
        Sh_Progress_Say 97, "Setting the page number tabs"
        Lp_Fit_Page_Number_And_TOC_Tabs destDoc
    End If

    Application.ScreenUpdating = True
    
    ' Final UI Polish: Move cursor to the end of the newly inserted text
    targetRange.Select
    Selection.Collapse Direction:=wdCollapseEnd
    ActiveWindow.ScrollIntoView Selection.Range, True

    Sh_Progress_Say 100, "Finished"
    Sh_Progress_Close
    
    Exit Sub

ErrorHandler:
    ' Take the number and the wording NOW, before anything else. VBA clears the Err
    ' object on ANY On Error statement, so reading Err after the one below would report
    ' error 0 with no description -- and the number is one of the four things
    ' docs/Reported-Errors.md is keyed on.
    errNum = Err.Number
    errText = Err.Description

    ' The bar comes down before anything else is drawn. It is opened only on the working half
    ' of this macro, so it may not be up at all - Sh_Progress_Close is gated on the flag and
    ' costs nothing when it is not.
    Sh_Progress_Close

    Application.ScreenUpdating = True

    ' Close the hidden source document BEFORE saying anything, so it cannot be stranded
    ' by a message that fails to appear. Resume Next because a failure in the cleanup of
    ' a path that has already gone wrong would reach the user as Word's own run-time
    ' error dialog -- the one offering Debug, which opens this source on their machine.
    On Error Resume Next
    If Not sourceDoc Is Nothing Then sourceDoc.Close SaveChanges:=False
    On Error GoTo 0

    Sh_Say "Import failed in Lp_Import_Exported_Selection_File." & vbCr & _
           "Error " & errNum & ": " & errText, _
           "VistaType LP (249)"
End Sub

