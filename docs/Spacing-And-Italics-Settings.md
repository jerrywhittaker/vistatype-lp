# Spacing, Italics, & Font Settings (LP, dialog 424)

Three choices a transcriber can make for a large print book, and a preferred font for new
documents, from the **Spacing, Italics, & Font Settings** button (Alt+T) on Attach LP Template & Select Output Media (338). They were set by
Jerry on 11/24/2026 and first built in 3.0.717.

| Setting | Choices | Built-in default |
|---|---|---|
| Line spacing | Multiple 1.00 to 2.00, in steps of 0.05 | 1.00, VTLP V2 (APH) |
| Letter spacing | 0.00 to 0.25 × the type size, in steps of 0.01 | 0.07, VTLP V2 (APH) |
| Preferred font for new documents | VistaTypeLP Sans, Tahoma, None | VistaTypeLP Sans |
| Italics shown as | Dashed underline, Blue, Green, Orange, Red, Violet | Dashed underline |

The two spacing rows each have two buttons, one for each spacing standard (Jerry, 11/25/2026):

| Button | Line spacing | Letter spacing | Alt keys |
|---|---|---|---|
| **W3C WCAG** | 1.25 (1.5 × the type size in Tahoma, WCAG 1.4.8) | 0.12 (WCAG 1.4.12) | Alt+W line, Alt+G letter |
| **VTLP V2 (APH)** | 1.00 | 0.07 | Alt+V line, Alt+P letter |

The VTLP V2 (APH) values are the ones the box starts with, and what a book gets when neither it
nor the user has a value saved. From 11/24 to 11/25/2026 the built-in values were the W3C WCAG
ones, and the W3C WCAG buttons were called Reset. A book attached in that time keeps 1.25 and
0.12, because they were written into it.

The buttons only change the list: nothing is kept until Okay. The italics row has a
**Reset to dashed underline** button (Alt+S) that puts back the dashed underline (until
11/26/2026 it said only Reset). **About line/letter spacing**
(Alt+A) opens **About Line and Letter Spacing (429)** (`Lp_Spacing_About_Form`), Jerry's
explanation of the two standards, the default and the italics choices. It is a read-only form
rather than a message because the text, about 3,200 characters, is too long for one; it scrolls,
and Okay (Alt+O) or the red X closes it. From 11/25 to 11/26/2026 the button showed a message
numbered 429 saying the explanation was still to come. At the bottom, **This document only** or **Save as my default**
decides where the choice is kept.

## Where the values live

- **The book's own settings:** document variables `LpLineMultiple`, `LpLetterSpacing` and
  `LpItalicsMarker`, written when the template is attached. A reopened book keeps them.
- **The user's saved defaults:** `%AppData%\VistaType LP Settings\VistaType.ini`, section
  `[LpBookDefaults]`. The uninstaller leaves this file alone.
- **Built-in:** the constants `LP_LINE_MULTIPLE`, `LP_LETTER_SPACING` and `LP_ITALICS_DEFAULT`
  in `LPandBrlMacros.bas`. The W3C WCAG buttons' values are `LP_WCAG_LINE_MULTIPLE` and
  `LP_WCAG_LETTER_SPACING`.

## Which value is used (Jerry's rules, 11/24/2026)

- **The book's own settings win** on a re-attach.
- **Spacing:** the book's own value, then the saved default, then the built-in.
- **Italics:** the book's own marker, otherwise **Dash**. The saved default marker applies only
  to a **new** book on its first attach (`Lp_Pref_Attach_Marker`). A book made before this
  feature counts as Dash until someone chooses otherwise for it in 424.
- **Importing a file** (`Lp_Import_Exported_Selection_File`) gives the imported text this
  book's three settings, and converts italics the file had marked another way.

## The preferred font for new documents (Jerry, 12/13/2026)

- It is the font already chosen when Attach LP Template & Select Output Media (338) opens on a
  document that is not yet large print. The other font can still be chosen for that document.
- **None** leaves neither chosen, and message 430 asks for one, as it did for every new document
  from 11/29/2026.
- It is saved in VistaType.ini (`[LpBookDefaults]`, `PreferredFont`) on Okay in 338, whichever of
  "This document only" and "Save as my default" is picked. Nothing is written into the book.
- A re-attach shows the document's own font and never uses the preference.
- When VistaTypeLP Sans is not installed, Tahoma is chosen whatever the preference.

## Seeing a book's spacing

**Document Settings (100)** lists the book's line and letter spacing in points, after the
typeface lines (from 11/28/2026): for example *Line Spacing = 27 pt (Multiple 1.25)* and
*Letter Spacing = 2.15 pt (0.12 of type size)* in an 18 point book. The values are read the
same way as above, and the points are worked out as in dialog 424, so the two always agree.
The line spacing figure assumes Tahoma's single spacing (1.207 × the type size); for another
typeface it is close but not exact.

## The color markers

- A color marker uses its own character styles, **Italics Blue / Green / Orange / Red /
  Violet**, each based on the matching **Text** color style, so it looks the same. The
  add-in creates them in the book when they're first needed, and re-attach keeps them
  (`Lp_Remove_All_Styles_Except_Lp_Styles`).
- Changing the marker converts what was marked before. Going from Dash converts **every**
  dash-underlined run, including any the publisher put there (Jerry accepted this). Going
  from a color converts **only** that Italics style, so text colored Text Red by hand stays
  red.
- Text in another character style is left as it was and stays dashed: a footnote number, a
  TOC color bar (Words …), a hyperlink. A word that mixes them, like a word before a footnote
  number or one with a superscript inside it, is split, so the plain letters get the color
  and the rest keeps its own look.
- **A `$pg` tag is never italic or underlined**, whichever marker is set (Jerry, 11/26/2026).
  `Sh_Color_Dollar_PG_Red` runs after the italics step in File Cleanup and Normalize Styles.
  It takes any character style off the tag (an Italics style, say), keeping its font and
  size. Then it sets the tag red, not bold, not italic and not underlined. The page number
  after the tag keeps whatever it had.
- If an italic phrase had its own color, the marker's color replaces it, and going back to
  Dash makes it automatic. The original color isn't brought back.
- The conversion is a Find that steps through the text, with no Replace All and no
  `DoEvents` (issue #56). The book's `LpItalicsMarker` is written only after the conversion.

## Measured

- **Color markers:** on vistabuild with 3.0.716 and 3.0.717, plain, bold and superscript
  italics turn into the Italics style with bold and superscript kept. Footnote references,
  Words bars, hyperlinks and hand-applied Text Red are left alone. Back to Dash and on to Red
  convert exactly as above. Each pass took well under a second on the sample.
- **Line spacing:** Multiple 1.25 at 18 to 28 pt gives 1.51 × the type size. Multiple 1.00 is
  Word's single spacing, about 1.21 × the type size in Tahoma (worked out from the same
  measurement, not measured on its own).

## Not yet measured

- Speed on a large book with many italics.
