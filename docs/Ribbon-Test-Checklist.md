# VistaType LP - Ribbon Test Checklist

**The single ribbon test document.** Every button on both tabs, the Quick Access Toolbar
icons and the retired-buttons tab, with the dialogs each one opens.

Built 7/26/2026 from `src/ribbon/customUI14.xml` and the UserForms, originally for the
"return the cursor where I left it" change - which is why the **RETURNS YOU** marking runs
through it. `LP-Ribbon-Test-List.md` was a second rendering of the same data covering only
the large-print half; it was merged in here and deleted on 9/20/2026, since two copies of
one inventory had already drifted apart.

> **This ought to be generated, not maintained by hand.** Every stale entry found on
> 9/20/2026 - a dialog that no longer exists, two QAT buttons that were never listed, a form
> named for the wrong tab - is the kind of drift `build_ribbon_dispatch.py` and
> `build_ribbon_tabs.py` already prevent for their own outputs. A
> `tools/lib/build_ribbon_test_list.py` beside them would end it. The dialog button lists
> below are also still truncated ("+22 more"), which a generator would fix for free.

## One box at a time (from 1/2/2027)

With any box that stays open on screen, every other VistaType LP button and shortcut is refused:
**LP user message "VistaType LP" (457)**, or **Braille user message "Braille Macros" (457)**, names
the open box and Okay goes back to it. The box's own button brings it forward with no message.
Manual Tag Ref Page is the one button that still runs, during Validate $pg Tags with the book in
front; over the tag list it gives 458. While the progress bar (373) is up, a press only beeps.

## How to test the cursor fix

For every item marked **RETURNS YOU**, do this:

1. Open a long document (20+ pages) and click somewhere well down it - say page 12.
2. Note the page number and the paragraph you are sitting in.
3. Run the macro.
4. **You should be looking at that same paragraph again**, or within a line or two of it.
   The document may have got shorter, so a small drift is expected and fine.

If you land at the top of the document instead, press an arrow key. If the view jumps
back to page 12, the cursor was right and only the screen failed to follow - tell me,
that is a different fault from the cursor genuinely being lost.

Items marked *should not land at the top* are a weaker promise: the operation itself does
not save your place, but the cleanup steps inside it now do, so you should end up near
where you were rather than on page 1. Worth a look, but don't treat drift as a failure.

Items with no marking are either untouched by this work, or are meant to leave you
somewhere else on purpose:

| Left alone deliberately | Why |
|---|---|
| **Validate $pg Tags** (LP) | Stops at the tag it is complaining about - that is the point of it |
| **Export Sel to New Doc** / **Import to Current Doc** (both tabs) | Work on a selection; the import leaves you at what was inserted |
| **Move Paragraph to Next Page** (QAT) | You want to see where the paragraph landed |
| **Attach LP Template** / **Attach BANA Template** | These do a Save As, so the document is no longer the one your position was measured in |
| **Convert Paragraph to Title Case**, **Keep With Next**, **No Space After**, **Do Not Split** (QAT) | Point operations on the paragraph you are already sitting in - they never move you |

---


## Tab: Braille Macros


### Attach

- [ ] **Attach BANA Template**  `Dx_Attach_BANA_Template`  -- **RETURNS YOU**
  - opens dialog **Dx Choose BANA Template Form**
  - opens dialog **Dx Choose Translation Form**: Cmd BANA EBAE Button, Cmd BANA EBAE Nemeth Button, Cmd BANA UEB Button, Cmd BANA UEB Nemeth Button


### File Cleanup

- [ ] **Full File Cleanup**  `Dx_File_Fix_Sequence`  -- **RETURNS YOU**
  - opens dialog **Dx File Cleanup Sub Menu Form**: Fix Errors Button, Del Para Marks Button
- [ ] **Selection Clean Up**  `Dx_Selected_File_CleanUp`  -- **RETURNS YOU**
  - opens dialog **Dx Selected Cleanup Form**: Okay
- [ ] **Prodnotes and Alt-Text**  `Dx_Prodnotes_Alt_Text_Menu_Starter`  (11/6/2026)
  - asks on **Braille user form Prodnotes and Alt-Text (452)**: Prodnotes (Alt+P), Alt-Text (Alt+A),
    Cancel (Alt+C) (12/29/2026)
    - [ ] with no prodnotes, Prodnotes gives **Braille message Braille Macros (419)**; with no
          Alt-Text, Alt-Text gives **Braille message Braille Macros (442)**; 452 stays up after each
  - Prodnotes opens dialog **Braille user form Prodnote Review (417)**
    - [ ] Review/Edit/Delete Prodnotes (Alt+R) - opens **Braille user form Review Prodnotes (418)**
    - [ ] Convert All Prodnotes to TN Style (Alt+A)  `Dx_Change_Prodnotes_To_Transcriber_Notes`  -- **RETURNS YOU**
    - [ ] Delete All Prodnotes (Alt+D)  `Sh_Delete_Prodnote_Paragraphs`
    - [ ] Cancel (Alt+C)
  - Alt-Text opens dialog **Braille user form Alt-Text Review (453)**
    - [ ] Review/Edit/Delete Alt-Text (Alt+R) - opens **Braille user form Review Alt-Text (454)**
        - [ ] the picture is selected and its Alt-Text shows in the box; Alt+A goes to it from the book
        - [ ] typing there and pressing Next, Done or F6 changes the picture's own Alt-Text
        - [ ] Convert This to TN Style (Alt+T) puts a TranscriberNote paragraph below the picture and
              empties the picture's Alt-Text; one Ctrl+Z takes both back; with no BANA template,
              **Braille message Braille Macros (394)**
    - [ ] Convert All Alt-Text to TN Style (Alt+A) - with no BANA template, **Braille message Braille
          Macros (394)**; otherwise asks **Braille message Braille Macros (456)**, then **Braille message
          Braille Macros (448)**
    - [ ] Delete All Alt-Text (Alt+D) - asks **Braille message Braille Macros (446)**, then **Braille
          message Braille Macros (447)**; the pictures stay
    - [ ] Cancel (Alt+C)
- [ ] **Equation Review**  `Dx_Equation_Review_Menu_Starter`  (12/6/2026; the last button in File Cleanup)
  - on a document with no equations: **Braille Macros message (435)** "There are no equations in this
    document." and nothing opens
  - otherwise opens **Braille and LP user form Equation Review (431)**
    - [ ] All Equations (Alt+A), MathType Equations (Alt+M), OMML Equations (Alt+O), Cancel (Alt+C);
          the red X runs nothing
    - [ ] a choice with none of that kind: **Braille Macros message (433)**
    - [ ] a choice opens **Braille and LP user form Review Equations (432)**, which stays open:
          Next (Alt+N), Previous (Alt+P), Done (Alt+D); "Equation 3 of 120" at the top (All adds
          " - MathType" or " - OMML"); Next and Previous go round the ends; F6 / Shift+F6 move
          between the box and the document; clicking into another equation makes it the current one
    - [ ] the document closed while the box is up, then Next: **Braille Macros message (434)**
    - [ ] Cancel (Alt+C), and the red X: nothing runs


### Reference Page Number Formatting

- [ ] **AutoTag Ref Pages**  `Dx_AutoTag_Page_Numbers`  -- **RETURNS YOU**
  - opens dialog **Sh Validation Choices Form**: Navigation Button, Temp File Button, Show More Button
    - opens dialog **Sh Pg Validation Overview Form**
- [ ] **Validate $pg Tags**  `Dx_Ref_Pg_Number_Sequence_Menu`  -- *should not land at the top*
  - opens dialog **Sh Validation Choices Form**: Navigation Button, Temp File Button, Show More Button
    - opens dialog **Sh Pg Validation Overview Form**
- [ ] **Manual Tag Ref Page**  `Dx_Manual_Tag_with_Dollar_pg`  -- *should not land at the top*
- [ ] **Format $pg Tags**  `Dx_Format_Tagged_Page_Numbers`  -- *should not land at the top*
- [ ] **Embed Ref Pg Numb**  `Dx_Embed_Ref_Pg_No`  -- *should not land at the top*
- [ ] **UnEmbed Ref Pg Numb**  `Dx_UnEmbed_Ref_Pg_No`  -- *should not land at the top*


### Other Formatting Tools

- [ ] **Foreign Lang in Color**  `Dx_Add_Color_To_Foreign_Language_Words`  -- *should not land at the top*
- [ ] **Format Spelling List**  `Dx_Spelling_List`  -- *should not land at the top*
  - opens dialog **Dx Spelling List Options Form**: Cmd Ok
- [ ] **Horiz List to Vertical**  `Lp_Horz_List_To_Vertical`  -- **BOX STAYS OPEN** from 3.0.499 (shared with the LP tab from 3.0.140)
  - opens box **Lp Horz To Vert List Form** (348): Okay converts the list at the cursor each time; F6 / Shift+F6; Done closes it  (the braille button uses the large-print form)
- [ ] **Exercise Levels 1 && 2**  `Dx_Format_Exercise_Lv_1_and_Lv_2`  -- **RETURNS YOU**
  - opens dialog **Dx UEB EBAE Fill In YN Form**: Cmd NO, Cmd YES
- [ ] **Dashes/Primes/Fractions**  `Dx_Type_Dashes`  -- *should not land at the top*
  - opens dialog **Dx Type Dashes Form**: Cmd Em, Cmd En, Cmd Encode, Cmd Long, Cmd Minus, Cmd Single, Cmd Double, Button Five Eighths ... (+20 more)
- [ ] **Compress Linear Math**  `Dx_Compress_Linear_Math`  -- *should not land at the top*


### Export/Import

- [ ] **Export Sel to New Doc**  `Dx_ExportSelectionToNewFile`
- [ ] **Import to Current Doc**  `Dx_Import_Exported_Selection_File`


### DAISY, NIMAS, and Text Tools

- [ ] **DAISY or NIMAS to Word**  `DN_Menu_Starter`
  - opens Braille user form **Convert DAISY or NIMAS .xml to Word (327)**, then Braille user
    form **Large Print or Braille (325)** (it asked keep or omit images until 10/18/2026; both
    answers now keep the pictures). The manual route and `DN Auto Or Manual Form` were removed
    9/17/2026.
  - [ ] **Compress Linear Math** on a selected expression in a book with other x's in it:
        Braille message **Braille Macros (273)**, Yes - only the selection changes; an x
        elsewhere (in "next", say) is still an x.
- [ ] **Text File Para Fix**  `DN_Remove_Para_Formatting_From_Text_Files`
  - opens dialog **DN Text File Para Fix Warning**: Continue Button


### Help

- [ ] **Video Links && Practice Files**  `Dx_Video_Links`
  - opens dialog **Dx Video Download Link Page**: View the Page
- [ ] **Version && Updates**  `Dx_About`
  - opens dialog **Dx About Title And Agreement**: View Version


## Tab: VistaType LP


### Attach

- [ ] **Attach LP Template** &nbsp;`Lp_Attach_Lp_Template`
    - dialog **Lp Re Attach Warning Form**
        - [ ] Cmd No Button
        - [ ] Cmd Yes Button - "Yes Buttonon"
      - dialog **LP Attach An Lp Template Form**
          - [ ] Attach Okay
          - [ ] Mirrored Check Box
          - [ ] Attach Okay
          - [ ] Custom Orient Landscape
          - [ ] Custom Orient Portrait
          - [ ] Customize Check Box - "Customize paper or screen settings check box"
          - [ ] Margin Half Inch - "8.5 x 11 Paper - portrait orientation with 1/2 inch margin"
          - [ ] Margin Thee Fourths Inch - "8.5 x 11 Paper - portrait orientation with 3/4 inch margin"
          - [ ] Margin One Inch - "8.5 x 11 Paper - portrait orientation with 1 inch margin"
          - [ ] Nine Point Seven Tablet
          - [ ] ...and 20 more buttons on this dialog


### File Cleanup

- [ ] **Full File Cleanup** &nbsp;`Lp_File_Fix_Sequence`  **RETURNS YOU**
    - dialog **Lp File Cleanup Sub Menu Form**
        - [ ] Okay Button - "Okay Button"
- [ ] **Selection Cleanup** &nbsp;`Lp_Selected_File_CleanUp`  **RETURNS YOU**
    - dialog **Lp Selected Cleanup Form**
        - [ ] Okay Button
        - [ ] Compress Linear Math - "Compress the spacing in text math equations*" (9/15/2026: moved here off the ribbon; also runs in Fix Common File Errors)
- [ ] **Prodnotes and Alt-Text** &nbsp;`Lp_Prodnotes_Menu_Starter`  (Prodnote Review until 12/27/2026)
    - same name and icon as the braille **Prodnotes and Alt-Text** button
    - asks on **LP user form Prodnotes and Alt-Text (438)**: Prodnotes (Alt+P), Alt-Text (Alt+A), Cancel (Alt+C)
    - [ ] with no prodnotes, Prodnotes gives **LP message VistaType LP (419)**; with no Alt-Text,
          Alt-Text gives **LP message VistaType LP (442)**; 438 stays up after each (12/29/2026)
    - Prodnotes opens dialog **LP user form Prodnote Review (425)**, buttons top to bottom (11/8/2026):
        - [ ] Review/Edit/Delete Prodnotes (Alt+R) - opens **LP user form Review Prodnotes (426)**
            - [ ] Box Red Prefix (Alt+E) shows "Description:", Box Blue Prefix (Alt+L) shows "Note:"
                  (11/8/2026); Alt+E and Alt+L work from the book too, and F6 leaves either box
            - [ ] a converted prodnote starts with the prefix in bold, then a space that is not bold;
                  an emptied prefix adds nothing; one Ctrl+Z takes prefix and style back
        - [ ] Convert All Prodnotes to red or blue box styles (Alt+A, two lines, clear of its icon) -
              opens **LP user form Convert All Prodnotes (427)**
            - [ ] the same two prefix boxes (Alt+E, Alt+L), showing what was typed on 426
        - [ ] Delete All Prodnotes (Alt+D) - asks **LP message VistaType LP (229)**, Yes/No, then deletes
              every prodnote, table cells too, and says how many on **LP message VistaType LP (230)**
        - [ ] Cancel (Alt+C)
    - Alt-Text opens dialog **LP user form Alt-Text Review (439)** (12/27/2026):
        - [ ] Review/Edit/Delete Alt-Text (Alt+R) - opens **LP user form Review Alt-Text (440)**
            - [ ] the picture is selected and its Alt-Text shows in the box; Alt+T goes to it from the book
            - [ ] typing there and pressing Next, Done or F6 changes the picture's own Alt-Text
            - [ ] clicking another picture in the book brings up that one's Alt-Text
            - [ ] each Convert puts a box below the picture and empties the picture's Alt-Text; one
                  Ctrl+Z takes both back; with no LP template, **LP message VistaType LP (135)**
            - [ ] a box touching a red caption stays a box of its own; Default Paragraph Font does not
                  appear in the Styles pane
            - [ ] the picture's paragraph has Keep with next on, so picture and box share a page
        - [ ] Convert All Alt-Text to red or blue box styles (Alt+A) - with no LP template, **LP message
              VistaType LP (135)**; otherwise **LP user form Convert All Alt-Text (441)**, then **LP message
              VistaType LP (448)**
        - [ ] Delete All Alt-Text (Alt+D) - asks **LP message VistaType LP (446)**, then **LP message
              VistaType LP (447)**; the pictures stay
        - [ ] Cancel (Alt+C)

- [ ] **Equation Review** &nbsp;`Lp_Equation_Review_Menu_Starter`  (12/6/2026; the last button in File Cleanup)
    - the same box and messages as the braille **Equation Review** button, titled VistaType LP:
      no equations gives **VistaType LP message (435)**; otherwise
      **Braille and LP user form Equation Review (431)**, then **Review Equations (432)**

### Reference Page Numbers

- [ ] **AutoTag Ref Pages** &nbsp;`Lp_AutoTag_Page_Numbers`  **RETURNS YOU**
- [ ] **Validate $pg Tags** &nbsp;`Lp_Validate_Dollar_PG`
    - dialog **Sh Validation Choices Form**
        - [ ] Navigation Button
        - [ ] Temp File Button - "Validate by copying the tags to a temporary document"
        - [ ] Show More Button - "Show me more information"
      - dialog **Sh Pg Validation Overview Form**
          - [ ] Close Button
- [ ] **Manual Tag Ref Page** &nbsp;`Lp_Manual_Tag_with_Dollar_pg`
- [ ] **Format $pg Tags** &nbsp;`Lp_Format_Page_Numbers`  **RETURNS YOU**


### Other Formatting Tools

- [ ] **Format Exercise** &nbsp;`Lp_Format_Exercise_Lv_1_and_Lv_2`  **RETURNS YOU**
- [ ] **Fill-In Line** &nbsp;`Lp_Type_Fill_In_Line`
    - dialog **Lp Type Fill In Line Form**
        - [ ] Command Button1
        - [ ] Command Button2 - "Type 2 fill-in characters"
        - [ ] Command Button3 - "Type 3 fill-in characters"
        - [ ] Command Button4 - "Type 4 fill-in characters"
        - [ ] Command Button5 - "Type 5 fill-in characters"
        - [ ] Command Button6 - "Type 6 fill-in characters"
        - [ ] Command Button7 - "Type 7 fill-in characters"
        - [ ] Command Button8 - "Type 8 fill-in characters"
        - [ ] Command Button9 - "Type 9 fill-in charactersM"
        - [ ] Command Button10 - "Type 10 fill-in characters"
        - [ ] ...and 12 more buttons on this dialog
- [ ] **Horiz List to Vertical** &nbsp;`Lp_Horz_List_To_Vertical`  **BOX STAYS OPEN** from 3.0.499
    - box **Lp Horz To Vert List Form** (348): Okay converts the list at the cursor each time; F6 / Shift+F6; Done closes it
        - [ ] Cmd Ok
- [ ] **Table and TOC Tools** &nbsp;`Lp_Table_Tools`  **RETURNS YOU**
    - dialog **Lp Table Tools Menu Form**
        - [ ] Default Color Selected
        - [ ] Yellow Color Selected
        - [ ] Gray Color Selected
        - [ ] Black And White Selected - "Change selected table to plain black and white."
        - [ ] List Button
        - [ ] Pseudo Button - "Pseudo Columns: A Table With no Borders"
        - [ ] Pseudo Question - "Information about pseudo columns button"
        - [ ] Real Button - "Convert Table to Real Columns Button"
        - [ ] Real Question
        - [ ] Rotate Button - "Rotate Table 90 Degrees  button"
        - [ ] ...and 4 more buttons on this dialog
      - dialog **Lp Table Convert Options Form**
          - [ ] Cmd Okay - "Okay ButtonB"
          - [ ] RCTable Image Button
          - [ ] Column Only Table Image Button - "Table has column headers only"
          - [ ] Row Only Image Button
          - [ ] No Row Column Image Button - "Table has row headers only"
          - [ ] Row And Column Table - "Table has row and columns headings radio button"
          - [ ] Column Only Table - "Table has column heading only radio button"
          - [ ] Row Only Table - "Table has row headings only radio button"
          - [ ] No Row Or Column
          - [ ] Use Colors
          - [ ] ...and 6 more buttons on this dialog
      - dialog **LP Pseudo Column Info Form**
          - [ ] Command Button1
      - dialog **LP Real Column Info Form**
          - [ ] Command Button1
    - dialog **Lp TOC Format And Color Form**
        - [ ] Okay Button
      - dialog **Lp TOC Color Bars Form**
          - [ ] Yellow Image Button
          - [ ] Pink Image Button
          - [ ] Tan Image Button
          - [ ] Blue Image Button
          - [ ] Aqua Image Button
          - [ ] Green Image Button
          - [ ] Okay Button
- [ ] **Bkgrnd && Picture Tools** &nbsp;`Lp_Picture_Tools_Menu_Starter`  **RETURNS YOU**
    - dialog **Lp Bakgrnd Picture Menu Form**
        - [ ] Background Color Button - "Document Backgroud Color Button"
        - [ ] Image Size Button - "Resize Pictures Buttonor"
        - [ ] Pictures To Inline Button - "     All Pictures to Inline with fixed aspect ratio"
        - [ ] Pictures Color Grayscale Button - "Pictures Color/Grayscale Button"
        - [ ] Center Or Left Align Pictures Button - "Center or Left Align Pictures Button"
        - (Same Picture Size Button, "Resize This Picture Throughout the Book", was removed 9/22/2026 - the selected-range loop below does the whole book with Ctrl+A)
        - [ ] Same Picture Range Button - "Resize Throughout Pictures in a Selected Range (Use Ctrl+A for Whole Doc)" (9/22/2026, the loop). What to press:
            - [ ] nothing selected, then press it - dialog **376**, nothing happens
            - [ ] select a stretch with no in-line pictures - dialog **377**
            - [ ] select a stretch with pictures - the box **Resize Pictures in a Selected Range (375)** opens centered, the caret goes to the top of the range, and the highlight clears
            - [ ] Ctrl+A first, then press it - the range is the whole book, which is what replaced Resize This Picture Throughout the Book
            - [ ] press Apply once, then click another picture and press **Use Last Size** - that picture and its copies in the range take the earlier size
            - [ ] press Use Last Size before any Apply - dialog **384**, nothing changes
            - [ ] press Done - the last picture is no longer selected, and the cursor sits after it
            - [ ] click a picture inside the range, drag a handle, press Apply - its copies **inside** the range change; a copy of the same picture outside the range does not
            - [ ] click a picture outside the range, press Apply - dialog **379**, nothing changes
            - [ ] press Apply with nothing selected, and with text selected - dialog **378**
            - [ ] Left, Center, Leave as is - each applied, and still set on the next press
            - [ ] the tick box on and off; and the marks that must be left alone: the end of a table cell, the last mark in the book, a mark with a table on the next line, a table nested in the picture's own cell
            - [ ] a picture whose next line is a heading - it joins the heading and takes the heading's style (Jerry's choice, 9/22/2026)
            - [ ] one Ctrl+Z after one press of Apply puts that press back; three presses need three; the next press reaches your own hand resize
            - [ ] type in the book between two presses - the range still covers what it covered
            - [ ] close the book with the box open, then press Apply - dialog **380**, the box goes, nothing is left behind
            - [ ] press the X on the box - the same as Done; then press F6 - nothing happens and no macro-not-found dialog appears
            - [ ] F6 from the book into the box, Shift+F6 back; Alt+A applies, Alt+D finishes, Esc finishes
            - [ ] start a $pg validation first, then this - the box comes up with no F6 line, and F6 still reaches the $pg list afterwards
            - [ ] the other order: open this box first, then start a $pg validation - the $pg box takes F6, and when it is closed this box's F6 line is a promise it cannot keep (known, 9/22/2026)
            - [ ] click into another open document, then press Apply - dialog **382**, the range is STILL held, and you are put back in the book
            - [ ] a picture with no description that cannot be read - dialog **383**
            - [ ] Esc closes the box (DoneButton carries Cancel = True in the designer; press it to be sure)
            - [ ] press Apply twice quickly on a long range - the second press is ignored, not run twice
      - dialog **Resize Selected Pictures (350)** - a selection is required (Jerry, 10/14/2026)
          - [ ] bare cursor, in text and in a table - message **142**, the box does not open
          - [ ] text with no pictures, or a clicked floating picture - message **397**
          - [ ] one clicked picture, a dragged stretch, table rows, and Ctrl+A - each resizes only the in-line pictures in it
          - [ ] 600 - message **300**, nothing resized; "50%" typed with the sign works
          - [ ] a large percent - each picture stops at the margins, wide ones at left/right and tall ones at top/bottom, none distorted; one Ctrl+Z undoes it
      - dialog **Lp Change Image Color Form**
          - [ ] Okay Button
      - dialog **LP Picture Alignment Form**
          - [ ] Cmd Okay


### Export/Import

- [ ] **Export Sel to New Doc** &nbsp;`Lp_Export_Selection_To_NewFile`
- [ ] **Import to Current Doc** &nbsp;`Lp_Import_Exported_Selection_File`


### DAISY, NIMAS and Text Tools

- [ ] **DAISY or NIMAS to Word** &nbsp;`DN_Menu_Starter`
    - dialog **DN XML Type Form**
        - [ ] (the manual route and `DN Auto Or Manual Form` were removed 9/17/2026;
              `DN_Menu_Starter` now calls `Sh_Convert_XML_File_To_Word_Document` directly)
    - LP user form **Large Print or Braille (325)** (asked keep or omit images until
      10/18/2026; both answers now keep the pictures)
        - [ ] Large print, on a book with MathML (the Imagine IM A1 7&8 NIMAS book): LP user
              form **Large Print or Braille (325)**, choose large print, then LP user form
              **Equations (398)** appears before anything is done to the book.
        - [ ] LP user form **Equations (398)**, Word equations: the equations come in as Word
              equations, inline; LP message **Operation Complete (313)** says how many, if any,
              went in as their pictures instead.
        - [ ] LP user form **Equations (398)**, EQ pictures: each equation comes in as its EQ
              picture, embedded (the book still shows them after the book folder is renamed).
        - [ ] LP user form **Equations (398)**: "MathType equations" (Alt+M) is always there,
              under the other two, whether or not MathType is installed.
        - [ ] Braille, on a book with MathML: LP user form **Large Print or Braille (325)**, choose
              braille, then LP user form **Equations (398)** appears with "Pictures of the
              equations" grayed out.
        - [ ] On a machine WITHOUT MathType, LP user form **Equations (398)**, MathType equations,
              Okay: LP message **VistaType LP (400)** asks whether to go on. Cancel (and Esc, and
              the red X) comes back to 398 for another choice. Okay goes on: the equations show
              their pictures, and LP message **Operation Complete (313)** says MathType is not
              installed and they cannot be edited on this computer. Do it for large print and for
              braille.
        - [ ] LP user form **Equations (398)**, MathType equations (Section D, 470 equations):
              each comes in as a MathType equation (double-click opens it in MathType), MathType
              redraws them all near the end of the bar, and LP message **Operation Complete (313)**
              says how many, if any, went in as Word equations or pictures instead. Measured
              headlessly 10/20/2026: 470 of 470 went in, 21 s; Format Equations 91 s.
        - [ ] The same with MathType's tab not loaded in Word: the conversion still finishes, the
              equations show their pictures, and LP message **Operation Complete (313)** says to
              click Format Equations once on the MathType tab.
        - [ ] A DAISY book whose equation pictures are named differently from the .xml (the Core
              Curriculum DAISY book), MathType equations, then Cancel on LP message
              **VistaType LP (402)**: the equations show their pictures, not empty boxes.
        - [ ] Braille, a book whose equation pictures are .svg (the Physics DAISY book), MathType
              equations: LP message **VistaType LP (437)** says the equations are empty and that
              MathType will draw them with its factory settings; after the save they are drawn at
              Times New Roman 12 point, and the book is saved again. LP message **VistaType LP
              (402)** does not appear. A braille book whose pictures Word can use still gets LP
              message **VistaType LP (295)**, not 437.
        - [ ] The same Core Curriculum book, Word or MathType equations: a red note at the top of
              the converted book says 6 equations have a square root sign typed as a symbol, on
              reference pages 2, 3 (2 equations), 17 (2 equations), 20, and LP message **Operation
              Complete (313)** says to read it. With pictures of the equations, or the Imagine IM
              book, there is no note.
        - [ ] LP user form **Equations (398)**, Cancel, and again with the red X: LP message
              **VistaType LP (399)** says the book has not been converted, and nothing is.
        - [ ] A book with no MathML: LP user form **Equations (398)** never appears.
- [ ] **Text File Para Fix** &nbsp;`DN_Remove_Para_Formatting_From_Text_Files`
    - dialog **DN Text File Para Fix Warning**
        - [ ] Continue Button - "Continue Button"


### Help

- [ ] **Videos and Practice Files** &nbsp;`Lp_Video_Links`
    - dialog **Lp Video Download Link Page**
        - [ ] View the Page - "View/Download Link Page"
- [ ] **Version && Updates** &nbsp;`Lp_About`
    - dialog **Lp About Title And Agreement**
        - [ ] Label6
        - [ ] View Version


## Tab: VTLP QAT Icons

> Unticked by default since 12/8/2026 (Jerry): it is listed in File > Options > Customize the
> Ribbon, and a transcriber ticks it to see it, then right-clicks any of its icons and chooses
> **Add to Quick Access Toolbar**. Until then it was not reachable at all. It holds only the **eight**
> VistaType LP buttons the installer puts on the Quick Access Toolbar; until 12/8/2026 it was
> labeled "LP and BRL QAT Icons" and also carried 14 of Word's own commands. Test each one
> from this tab AND from the Quick Access Toolbar, and right-click one onto the toolbar.
> On a 2.2 upgrade, the old "LP and BRL QAT Icons" tab must be GONE.
> Document Settings has no keyboard shortcut (dropped 12/21/2026, issue #67).

### QAT icons

- [ ] **Document Settings**  `Sh_Doc_Info`
- [ ] **No Space After this Paragraph**  `Lp_Toggle_Space_After_Current_Para`
- [ ] **Keep Paragraph With Next Paragraph**  `Lp_Keep_With_Next_Para`
- [ ] **Move Paragraph to Next Page**  `Sh_Move_Paragraph_To_Next_Page`
- [ ] **Do Not Split Paragraph Across Pages**  `Sh_Keep_Lines_Of_Para_Together`
- [ ] **Convert Paragraph to Title Case**  `Sh_Apply_Title_Case_Capitalization`
- [ ] **Styles Pane: Recommended**  `Sh_Show_Recommended_Styles_Pane`
- [ ] **Reset Word Configuration**  `MS_Reset_Word_Configuration`

## Tab: VistaType LP Retired Buttons

> Also hidden. A button is moved here rather than deleted, because every toolbar already
> installed in the field references it by id and a deleted id draws as a blank button.
> **The test is that a retired button still works when pressed from an old toolbar.**

- [ ] **Compress Linear Math** (large print)  `Lp_Compress_Linear_Math` — retired 9/15/2026
