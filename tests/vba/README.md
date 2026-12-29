# The VBA tests

Run them with `make vba-test`. Word must be **closed** on the build box.

They take about a minute, most of which is copying the source up. Nothing is installed, Word
is never visible, and the throwaway document is closed without being saved.

## What this actually runs

Not the built add-in. `tools/lib/build_vba_test_bundle.py` reads the `'@uses` lines at the top
of each test module, lifts those procedures out of `src/vba` **as they stand now**, follows
what they call, brings the module-level declarations they need, and writes one module. The
runner imports that plus these test modules into a new invisible document and calls
`VtRunAllTests`.

Two reasons it works that way:

- It tests **the source in front of you**, not the last build.
- Most of the helpers worth testing are `Private`. A test document that merely referenced the
  add-in could not call them at all.

Adding a test means writing the assertions and adding a `'@uses Name` line. If that name is
not in `src/vba` the bundle is refused, by name — because a missing procedure is not an error
here, it is a hang.

## What CANNOT be tested this way

Every one of these was measured, and each cost at least one run that ended in a Word to kill
and stale lock files to sweep.

| Not testable | What you see |
|---|---|
| Anything that reaches a `Document`, `Selection` or `Range` | Usually a hang, sometimes a wrong answer from an empty document |
| A macro that ends in `MsgBox` | The modal dialog is behind an invisible Word; the run hangs until it times out |
| A UserForm | `.Show` blocks even modeless, and so does `Load` — the centering code reads `Application.Left` |
| `Tables.Add`, `ContentControls.Add` | Hang outright |
| The event path — `AutoExec`, `App_DocumentOpen`, the configuration subs | A Word started over SSH does not load the STARTUP add-in at all, so nothing fires and it looks exactly like a real fault |
| A discontiguous (Find All) selection | A UI-only state; it cannot be built from VBA |

So this suite is for **pure helpers**: a string or a number in, a string or a number out. There
are roughly 36 of those in `LPandBrlMacros`. Everything else is still a job for real Word, and
`docs/Ribbon-Test-Checklist.md` and `DEVELOPMENT.md` cover that.

**`TestErrorLog.bas`** (issue #24) writes a scratch file in `%TEMP%` and runs the real
`Sh_Log_Newest_First` on it. File reads and writes do not hang; it never goes near the real log,
and it deletes the scratch file when it is done.

**`TestReviewProdnotes.bas`** (Review Prodnotes, 418, 11/7/2026) does reach a document, and it
does not hang: measured on the build box 11/7/2026, a scratch book made with
`Documents.Add(Visible:=False)` inside the test, with its own Prodnote and TranscriberNote styles,
could have its paragraphs read, deleted and restyled through Ranges. What it never touches is the
`Selection`, a table (`Tables.Add` still hangs), or a template. It closes the book unsaved and
catches every error as a failure. The same run found a real fault before it shipped: deleting a
Range that holds the book's last paragraph mark raises 4608. Since 11/7/2026 it also covers the
large print box (426): a second scratch book with its own Box Red and Box Blue styles.

**`TestAltText.bas`** (Alt-Text on the large print tab, 12/27/2026, and on the braille tab, 12/29/2026) uses the same kind of scratch
book with real pictures in it, in line and floating, from a small .bmp it writes in `%TEMP%`. Two things measured with it:
`Content.Text` set to text that starts with `Chr$(12)` never comes back, so put a page break in with
`InsertBreak`; and `Document.Undo` on a hidden book is only a fair test under `Run-VbaTests.ps1`.

**`TestPgTags.bas`** ($pg tags never italic or underlined, 11/26/2026) uses the same kind of
hidden scratch book, with its own "Italics Red" character style, and runs the two Range-based
steps of `Sh_Color_Dollar_PG_Red` on it. It never touches the Selection.

**`TestPageSetupSections.bas`** (issue #63, 12/4/2026) makes a hidden two-section scratch book whose
sections differ in grid line pitch, section 2 landscape, and first checks that the whole
document's PageSetup refuses a margin with 4608 - the fault itself. Then it runs
`Lp_Set_Book_Page_Setup` three ways and `Lp_Fit_Style_Tab_To_Sections` twice. Building the
section break with `Range.InsertBreak` and setting `LinesPage` does not hang.

**`TestTocSectionTabs.bas`** (a TOC line's right tab, Jerry, 12/4/2026, after #63) makes hidden scratch
books - a portrait book with a landscape section holding a TOC, whole-landscape books at 11 by 8.5 and
17 by 11 with a hand-tabbed TOC line, and a mirrored book with a half-inch gutter - checks each for the
fault first, then runs `Lp_Fit_Style_Tab_To_Sections` twice on TOC 1 (and Print Pg Num). The gutter case
reads a layout position, `Information(wdHorizontalPositionRelativeToPage)`, which works in a hidden book.

**`TestExportPageSetup.bas`** (Export Selected Text, found while fixing #63, 12/4/2026) saves a hidden
two-section scratch book to `%TEMP%` - sections differing in grid line pitch, orientation and margins -
and clones it with `Documents.Add(Template:=...)` as the export does. It first checks the book has the
#63 fault and that the old steps export a section 1 selection landscape, then runs `Lp_Fill_Export_Doc`
inside section 1, inside section 2 and across both. It deletes the scratch file afterwards.

**`TestImportPageNumTabs.bas`** (Import Selected Text, reported by Jerry 12/4/2026 on 3.0.754) saves a
portrait source to `%TEMP%` and puts it into hidden books with the import's own steps - `Documents.Open`
hidden, then `Range.FormattedText` - into a landscape section of a portrait book and into a
whole-landscape book. It checks the fault first, then runs `Lp_Fit_Page_Number_And_TOC_Tabs` twice. The
import macro itself is not run (its file dialog). It deletes the scratch file afterwards.

**`TestMathML.bas`'s .svg tests** (equation pictures, Jerry, 12/18/2026) write two small .svg files
to `%TEMP%\VistaType-svgtest`, have `Sh_Svg_Png_Chunk` make a PNG of one in a hidden scratch
document saved as filtered HTML, then put a MathType equation and an equation picture into hidden
books. Two things were measured on the way, and the test is shaped round them. After MathType
equations had gone into one hidden book, Word raised -2147467259 on READING an .svg's
`LockAspectRatio` in the next one, and once ignored its new size - so the picture test runs before
the MathType test. And `Documents.Count` once lagged a close by one, so the scratch document is
checked for by name. The folder is deleted at the end.

Measured later the same day, after `make installer` failed twice on "the test's own folder is
deleted": a hidden book saved as filtered HTML on Word's own page size is, most times, NOT really
closed by `Close` - no error, but Word holds its `.htm` until Word quits (error 70 on the delete).
Given the 1584-point page `Sh_Svg_Png_Chunk` uses, it is let go every time. Why, not known. So the
test's Unicode book gets that page size too. The `Documents.Count` lag above is probably the same
thing. An automation Word's TEMP is `C:\Windows\Temp`, not the user's.

From the review the same day: it also saves a hidden book as filtered HTML with its Web Options set
to Unicode, to show the fault (no `<img>` tags can be read), then sets Word's own default
(`Application.DefaultWebOptions.Encoding`) to Unicode around `Sh_Svg_Png_Chunk` and puts it back.
`Sh_Svg_Sweep_Old` is run on a folder of the test's own, never on the real `%TEMP%`; a file held
open with `Lock Read Write` is what keeps one folder from being renamed. `TestMinPictureSize.bas`
enlarges an .svg (Word's type 17) through `Lp_Enlarge_One_Picture`.

**One more exception, and it is careful: `TestAutoCorrectTables.bas`** runs `Sh_AutoCorrect_Switch`
against Word's real AutoCorrect list and the real list files (issue #21). Word's list belongs to
the application, not a document, so it does not hang. It backs up the three
`AutoCorrect-*.txt` files and the record in VistaType.ini, and puts them back, along with Word's
list, whatever happens. The runner quits Word cleanly, and Word then stores whatever list the
test left behind. Inside a Word started over SSH, `%AppData%` is the **system profile**
(`C:\Windows\System32\config\systemprofile\AppData\Roaming`), so the files it touches are
there, not in the user's own profile. Measured 9/29/2026.

## When a run hangs

`vbatests/results.txt` on the build box is written a line at a time and closed after each one,
on purpose, so a run that is killed still says how far it got. Read it first.

The usual cause is that the bundled module did not compile. In an invisible Word a compile
error is a modal dialog nobody can answer, which is why it hangs rather than failing. Look at
whatever was about to be called when the trace stops.

Afterwards there will be a `WINWORD.EXE` left on the box. **Read the process list before
ending anything**: `SessionId` 0 with `/Automation -Embedding` is one of these runs and is
safe to end; any other session is somebody's own Word with unsaved work in it. Then clear the
hidden `~$*` files, or the next run meets Word's "File In Use" dialog and hangs the same way.
`Run-VbaTests.ps1` refuses to start while any Word is running and prints the list.

## The library

`lib/TestSuite.cls` and `lib/TestCase.cls` are [vba-test](https://github.com/VBA-tools/vba-test)
by Tim Hall, MIT — see `lib/LICENSE-vba-test.txt`. It is plain VBA with no Excel dependency, it
runs from an ordinary Sub, and it is the only maintained option: Rubberduck, the name everyone
reaches for, was archived in March 2026 and could only ever run tests from its own window
inside the VBA editor, which is unreachable from here.

**`TestCase.cls` is modified in one place**, marked in the file. It held `Context As Dictionary`,
early bound against Microsoft Scripting Runtime. Adding that reference to the test document
succeeds — it is listed on the project afterwards — and the early-bound type still does not
resolve. That is a compile error, so it hung, at `S.Test(...)`, with no message. Late binding
works and needs no reference at all.

`lib/VtFileReporter.cls` is ours. vba-test's own reporter writes to the Immediate Window, which
nothing can read back out of a Word started over SSH.
