Attribute VB_Name = "VtRunTests"
'
' The entry point. Run-VbaTests.ps1 injects this module, substitutes the result path below,
' and calls VtRunAllTests.
'
' The path is a placeholder rather than something built in VBA on purpose: Environ$("APPDATA")
' inside an automation Word points at the SYSTEM profile, not at the user's, which cost a run
' on 9/1/2026. Every path is built in PowerShell and substituted into the text.
'
' Nothing here may raise. An unhandled VBA error puts up a modal dialog behind an invisible
' Word and hangs the SSH command until it times out, leaving a Word to kill and lock files to
' sweep. The trap writes RESULT ERROR to the file instead, so the run always ends and always
' says why.
'
' Version: 1.0  Date: 9/20/2026
'
Option Explicit

Private Const VT_RESULT_PATH As String = "__VT_RESULT_PATH__"

Public Sub VtRunAllTests()
    Dim Reporter As New VtFileReporter
    Dim Suite As TestSuite

    On Error GoTo Failed

    Reporter.StartFile VT_RESULT_PATH

    Reporter.Trace "building Roman page numbers"
    Set Suite = TestRomanNumerals_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Reference page numbers"
    Set Suite = TestPageNumbers_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Contents lines and their page numbers"
    Set Suite = TestTocPageNumbers_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Contents lines that get a blank line in front"
    Set Suite = TestTocBlankLine_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Contents lines with a blue page number"
    Set Suite = TestTocLinkEntry_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Contents pages bold throughout, and line breaks after a page number"
    Set Suite = TestTocBoldEntries_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Contents entries shorter than the hanging indent"
    Set Suite = TestTocShortTitle_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Resizing one picture wherever it repeats"
    Set Suite = TestSamePicture_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Resized pictures stay inside the margins"
    Set Suite = TestResizePictures_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building No picture smaller than the text"
    Set Suite = TestMinPictureSize_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building The TOC box that stays open"
    Set Suite = TestTocBox_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Locate This Picture steps through the copies"
    Set Suite = TestLocatePicture_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Review Prodnotes goes through the prodnotes one at a time"
    Set Suite = TestReviewProdnotes_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Alt-Text on the large print tab"
    Set Suite = TestAltText_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Boxes that stay open share F6"
    Set Suite = TestModelessBoxes_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Shared text helpers"
    Set Suite = TestTextHelpers_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Checking the $pg tag list"
    Set Suite = TestPgValCheck_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building The error log"
    Set Suite = TestErrorLog_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building MathML equations"
    Set Suite = TestMathML_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building MathType equations (MTEF)"
    Set Suite = TestMTEF_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Empty page number elements (DAISY from EPUB)"
    Set Suite = TestEmptyPagenums_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Page numbers at the end of the book dropped (DAISY/NIMAS)"
    Set Suite = TestTrailingPagenums_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Typed fractions to compact ones, in and out of tables"
    Set Suite = TestCompactFractions_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Text equations with an answer blank compressed"
    Set Suite = TestTextEquationBlanks_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Re-attach: form 338's output media worked out from the page"
    Set Suite = TestAttachPresetMatch_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Equations hidden in comments (DAISY from EPUB)"
    Set Suite = TestMathMLComments_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Tables of equations taken apart (DAISY/NIMAS)"
    Set Suite = TestMathMLTables_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Web links on pictures become text (issue #54)"
    Set Suite = TestHyperlinksToText_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Word equations, superscripts and subscripts at the book's size"
    Set Suite = TestEquationSize_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Spacing and Italics Settings"
    Set Suite = TestLpPrefs_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building $pg tags are never italic or underlined"
    Set Suite = TestPgTags_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building NIMAS or DAISY from the book's folder"
    Set Suite = TestBookType_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Page setup goes on each section (issue #63)"
    Set Suite = TestPageSetupSections_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building The document is found again after a save to OneDrive (issue #55)"
    Set Suite = TestDocAfterSaveAs_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building A TOC line's right tab is at its own section's margin"
    Set Suite = TestTocSectionTabs_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Export Selected Text keeps the selection's page setup"
    Set Suite = TestExportPageSetup_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building The $pg validation menus sit above the page"
    Set Suite = TestPgValFormPlacement_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Validate $pg Tags pressed while a validation is already open"
    Set Suite = TestPgValAlreadyOpen_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Braille Export Selected Text ends with the selection"
    Set Suite = TestDxExportTrailingPara_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Import Selected Text: page numbers and TOC lines reach the margin"
    Set Suite = TestImportPageNumTabs_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building A save that fails during the conversion (issue #58)"
    Set Suite = TestSaveFailed_Suite()
    Reporter.ListenTo Suite

    Reporter.Trace "building Equation Review"
    Set Suite = TestEquationReview_Suite()
    Reporter.ListenTo Suite

    ' LAST: it opens documents on screen, and after that Word would not read an .svg's proportions in
    ' TestMathML's hidden document (-2147467259, a Word fault noted there; measured 12/28/2026).
    Reporter.Trace "building The three AutoCorrect lists"
    Set Suite = TestAutoCorrectTables_Suite()
    Reporter.ListenTo Suite

    Reporter.Finish
    Exit Sub

Failed:
    Reporter.Abort "VBA error " & Err.Number & " - " & Err.Description
End Sub
