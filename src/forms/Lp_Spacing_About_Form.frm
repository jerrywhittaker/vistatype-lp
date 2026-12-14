VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Lp_Spacing_About_Form 
   Caption         =   "About These Settings (429)"
   ClientHeight    =   9015.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   11760
   OleObjectBlob   =   "Lp_Spacing_About_Form.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Lp_Spacing_About_Form"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

' Lp_Spacing_About_Form - About These Settings (429), opened by the About these
' settings button (Alt+A) on Spacing, Italics, & Font Choice (424). A read-only note: Jerry's
' explanation of the spacing standards, the default and the italics choices.
'
' The note runs to about 3,200 characters, past what a MsgBox shows (about 1,024), so it is a
' form. The text is set in UserForm_Initialize, so it can be read here and not only in the .frx.
' The box scrolls; it opens at the first line. Okay (Alt+O, Enter, Esc) and the red X only close
' it - there is nothing to keep, so a plain close is already Cancel and the form has no
' UserForm_QueryClose.
'
' Version: 1.5  Date: 12/13/2026 - the preferred font is remembered even with This Document Only (Jerry)
' Version: 1.4  Date: 12/13/2026 - title was About Line and Letter Spacing (Jerry)
' Version: 1.3  Date: 12/13/2026 - headings in capitals, Jerry's own words for the preferred font, and
'                                This Document Only and Save as My Default moved to the end (Jerry)
' Version: 1.2  Date: 12/13/2026 - the new name of 424, and Preferred Font for New Documents (Jerry)
' Version: 1.1  Date: 11/26/2026 - the scroll bar never showed and the note's end was out of
'                                reach (Jerry, 3.0.720: "the text has been truncated and needs a
'                                scrollbar"). The layout was right (read from the .frx: a
'                                MultiLine, WordWrap, locked text box, vertical scroll bar, 564 x 390
'                                points, inside a 588 x 450.75 client area, Okay below it), but the
'                                box never has the focus (TabStop is off), and MSForms does not draw
'                                a text box's scroll bar for text put in before the form is shown
'                                until the box has had the focus. UserForm_Activate gives it the
'                                focus once, puts the caret on the first line, and hands the focus
'                                to Okay so Enter still closes it
' Version: 1.0  Date: 11/26/2026 - Jerry's text

Private Sub Close_Me_Click()
    Unload Me
End Sub

' The note, paragraph by paragraph. A heading is a paragraph of its own, in capitals (a text box has no bold).
Private Function AboutText() As String
    Dim m As String

    m = "USING THE ""SPACING, ITALICS, & FONT CHOICE"""
    m = m & vbCrLf & vbCrLf _
      & "The two most important readability factors for large print are font size and white " _
      & "space. White space includes margin sizes, line spacing (the size of white space " _
      & "between lines of text), and letter spacing (the size of white space between letters " _
      & "within a line). This form provides a method for increasing or decreasing the size of" _
      & " the white space between lines of text and/or the white space between letters. In " _
      & "addition, it provides the ability to choose color text to indicate the use of " _
      & "italics in place of the dashed underline."
    m = m & vbCrLf & vbCrLf _
      & "The size of the white space is proportionate to the size of the font used in the " _
      & "document; the larger the font, the larger the white space for both line spacing and " _
      & "letter spacing. VistaType LP handles this automatically and it shows the point size " _
      & "of that spacing based on the chosen point size."
    m = m & vbCrLf & vbCrLf _
      & "CHOICE BUTTONS CONTROLLING WHITE SPACE SIZE"
    m = m & vbCrLf & vbCrLf _
      & """VTLP V2 (APH)"" - the starting settings. The ""VistaType LP Version 2 (APH)"" " _
      & "setting is close to the spacing in earlier versions of VistaType LP, and close to " _
      & "the spacing used by the American Printing House for the Blind."
    m = m & vbCrLf & vbCrLf _
      & """W3C WCAG"" - These white space settings match the World Wide Web Consortium's Web " _
      & "Content Accessibility Guidelines and produce white space at the double-A (AA) level." _
      & " These settings give more white space than the ""VTLP V2 (APH)"" settings."
    m = m & vbCrLf & vbCrLf _
      & "When you attach the large print template to a new document, it uses the settings " _
      & "from this form."
    m = m & vbCrLf & vbCrLf _
      & "A large print book keeps its own line and letter spacing. Editing the book does not " _
      & "change it, and neither does re-attaching the template, unless you pick new settings " _
      & "in this form during the re-attach."
    m = m & vbCrLf & vbCrLf _
      & "An older book that has no settings of its own gets your default when you re-attach " _
      & "the template. If you have never saved a default, it gets the VTLP V2 (APH) settings."
    m = m & vbCrLf & vbCrLf _
      & "PREFERRED FONT FOR NEW DOCUMENTS"
    m = m & vbCrLf & vbCrLf _
      & "This will change the font choice for new documents. A font choice of ""None"" will " _
      & "force you to choose the font for the new document on the ""Attach LP Template & " _
      & "Select Output Media (338)"" form. It is remembered even when you choose This Document " _
      & "Only."
    m = m & vbCrLf & vbCrLf _
      & "ITALICS"
    m = m & vbCrLf & vbCrLf _
      & "Large print does not use italic type, because slanted letters are harder to read. " _
      & "VistaType LP takes the slant away and marks those words another way."
    m = m & vbCrLf & vbCrLf _
      & "The starting choice is a dashed underline. You can choose a color instead: blue, " _
      & "green, orange, red or violet. The words then appear in that color, with no " _
      & "underline."
    m = m & vbCrLf & vbCrLf _
      & "Caution: Choose a color the book does not already use for something else. If the " _
      & "book has words in green for another reason, green italics would look the same as " _
      & "those words, and the reader could not tell them apart."
    m = m & vbCrLf & vbCrLf _
      & "THIS DOCUMENT ONLY"
    m = m & vbCrLf & vbCrLf _
      & "Choose this for one special book. The settings go into this book and nowhere else. " _
      & "Your default stays the same."
    m = m & vbCrLf & vbCrLf _
      & "SAVE AS MY DEFAULT"
    m = m & vbCrLf & vbCrLf _
      & "Choose this when you want these settings for most of your books."
    m = m & vbCrLf & vbCrLf _
      & "VistaType LP uses them for this book, and it also remembers them. From then on, they" _
      & " are your starting settings for every new book you attach."
    m = m & vbCrLf & vbCrLf _
      & "Your default does not change a book that already has its own settings. That book " _
      & "keeps what it has. To change it, open this form when you re-attach the template, and" _
      & " pick new settings."
    m = m & vbCrLf & vbCrLf _
      & "Your default is saved on this computer, for your Windows sign-in only. Someone else " _
      & "who signs in on the same computer has their own default."
    m = m & vbCrLf & vbCrLf _
      & "Note: Nothing is saved until you press Okay on Attach Template Form (338). If you " _
      & "press Cancel there, your default stays as it was."

    AboutText = m
End Function

Private Sub UserForm_Initialize()
    Info_Text.Text = AboutText()
    ' Open at the first line, not the last.
    Info_Text.selStart = 0

    ' Centered inside the Word window, which also puts it on the right screen when there are
    ' two. Same approach as Sh_Prodnote_Info_Form.
    Me.StartUpPosition = 0
    Me.Left = Application.Left + (0.5 * Application.Width) - (0.5 * Me.Width)
    Me.Top = Application.Top + (0.5 * Application.Height) - (0.5 * Me.Height)
End Sub

' Draws the scroll bar. Text put into a text box before the form is on screen gets no scroll
' bar until the box has had the focus, and this one never would (TabStop is off), so the note's
' end could not be reached. Now the form is showing, the box has the focus once, the caret goes
' to the first line, and the focus goes to Okay, so Enter still closes the form.
Private Sub UserForm_Activate()
    With Info_Text
        .SetFocus
        .selStart = 0
        .CurLine = 0
    End With
    Close_Me.SetFocus
End Sub
