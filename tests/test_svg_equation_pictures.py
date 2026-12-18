""".svg equation pictures show inside MathType equations (Jerry, 12/18/2026).

The Physics DAISY book's 1,820 equation pictures are all .svg. A MathType equation cannot show an
.svg (measured 12/18/2026: red X boxes, and the picture dropped on save), so until now each got the
blank 12 point stand-in, and a braille book was told so by message 437 and formatted by MathType.

Now, for MathType equations only, Word itself makes a PNG of every .svg first - in one hidden
scratch document per 200 pictures, saved as filtered HTML into a folder of its own in %TEMP% - and
that PNG is the stand-in, at the .svg's viewBox size read as points. An .svg that cannot be made
into a PNG still gets the blank stand-in, still counted, so the 437 path stays as the fallback.
The helpers run for real in tests/vba/TestMathML.bas; these check the wiring in the source.
"""
from test_toc_never_deletes_a_line import module_text, procedures

CONVERTER = "Sh_Convert_XML_File_To_Word_Document"


def _procs(repo_root):
    return procedures(module_text(repo_root))


def _body(repo_root, name):
    return "\n".join(_procs(repo_root)[name])


def test_mathtype_walk_makes_the_pngs_before_the_first_equation(repo_root):
    body = _body(repo_root, "Sh_MathML_Put_In")
    files = body.index("picFiles = Sh_MathML_Picture_Files(folderPath, fragments)")
    folder = body.index("svgDir = Sh_Svg_Temp_Folder()")
    make = body.index("Set svgPics = Sh_Svg_Stand_Ins(picFiles, svgDir, pctFrom,")
    loop = body.index("For i = 1 To n")
    assert files < folder < make < loop
    # Only the MathType choice: the other two put the .svg itself in, which Word draws.
    assert body.count("Sh_Svg_Stand_Ins(") == 1
    assert body.index('If mode = "MATHTYPE" Then\n        For sv = LBound(picFiles)') < folder
    # The PNGs reach the equations, and only the MathType ones.
    assert body.count("Sh_MathML_Put_MathType(r, mathml, picPath, svgPics)") == 1
    assert "Sh_MathML_Put_Picture(r, picPath)" in body


def test_the_bar_never_goes_back_after_the_pictures(repo_root):
    """Review, 12/18/2026: the bar moved on only when PNGs were made, so with .svg pictures but no
    PNGs it went back from the last chunk's place to the walk's start."""
    body = _body(repo_root, "Sh_MathML_Put_In")
    make = body.index("Set svgPics = Sh_Svg_Stand_Ins(")
    move = body.index("pctFrom = pctFrom + (pctTo - pctFrom) / 4")
    assert make < move
    assert "svgPics.Count > 0 Then pctFrom" not in body
    # Moved inside "If hasSvg Then", the same block that made the pictures.
    assert body.rindex("If hasSvg Then", 0, make) < make < move < body.index("End If", move)


def test_an_svg_routes_to_its_png_and_is_not_scaled_again(repo_root):
    body = _body(repo_root, "Sh_MathML_Put_MathType")
    assert "ByVal svgPics As Object" in _procs(repo_root)["Sh_MathML_Put_MathType"][0] + body
    svg = body.index("If Sh_Picture_Is_Svg(picPath) Then")
    other = body.index("pic = Sh_Read_File_Bytes(picPath)")
    blank = body.index("If Not shown Then\n")
    assert svg < other < blank
    svg_branch = body[svg:other]
    assert "svgPics.Exists(LCase$(picPath))" in svg_branch
    # The PNG is read from its file as the equation goes in, not held in memory (review).
    assert "pic = Sh_Read_File_Bytes(CStr(svgPic(0)))" in svg_branch
    assert "picB64 = Sh_Base64(pic)" in svg_branch
    assert "Sh_Math_Pic_Scale" not in svg_branch, "the viewBox size is already the true size"
    assert "shown = (picB64 <> \"\")" in svg_branch
    # Blank is still counted, so 437 still comes for an .svg with no PNG.
    assert "If Not shown Then Sh_Math_MT_Blank = Sh_Math_MT_Blank + 1" in body


def test_no_png_bytes_are_kept_for_the_whole_book(repo_root):
    chunk = _body(repo_root, "Sh_Svg_Png_Chunk")
    assert "standIns.Add key, Array(png, ps(2), ws(j), hs(j))" in chunk
    assert "Sh_Base64" not in chunk


def test_picture_mode_sizes_an_svg_from_its_viewbox(repo_root):
    body = _body(repo_root, "Sh_MathML_Put_Picture")
    svg = body.index("If Sh_Picture_Is_Svg(picPath) Then")
    assert "If Not IsEmpty(size) Then Sh_Pic_Set_Size pic, size(0), size(1)" in body[svg:]
    assert body.index("If Sh_Math_Pic_Scale < 1 Then") > svg


def test_a_size_word_did_not_take_is_read_back_and_tried_again(repo_root):
    """Review, 12/18/2026: Word once ignored a new size on an .svg in a hidden document."""
    setter = _body(repo_root, "Sh_Pic_Set_Size")
    assert "LockAspectRatio" not in setter
    first = setter.index("pic.Width = w")
    check = setter.index("If Sh_Pic_Size_Is(pic, w, h) Then")
    again = setter.index("pic.ScaleWidth = pic.ScaleWidth * w / cw")
    assert first < check < again < setter.index("Sh_Pic_Set_Size = Sh_Pic_Size_Is(pic, w, h)")
    assert setter.index("On Error Resume Next") < first
    # In the chunk, a picture Word will not size is taken out again: no mis-shaped PNG.
    chunk = _body(repo_root, "Sh_Svg_Png_Chunk")
    sized = chunk.index("sized = Sh_Pic_Set_Size(pic, size(0) * f, size(1) * f)")
    assert sized < chunk.index("If sized And Err.Number = 0 Then") < chunk.index("pic.Delete")
    assert "pic.Width =" not in chunk and "LockAspectRatio" not in chunk


def test_enlarging_an_svg_does_not_go_through_its_aspect_lock(repo_root):
    body = _body(repo_root, "Lp_Enlarge_One_Picture")
    svg = body.index("If picType = 17 Then")
    assert "If Not Sh_Pic_Set_Size(s, newW, newH) Then Sh_Pic_Set_Size s, oldW, oldH" in body
    assert svg < body.index("Exit Sub") < body.index("On Error GoTo NotThisOne") \
        < body.index("s.LockAspectRatio = msoFalse")


def test_the_enlarging_loop_does_not_pass_an_svg_over(repo_root):
    # 12/18/2026: Lp_Enlarge_Tiny_Pictures took only what Lp_Same_Pic_Is_Picture calls a
    # picture, and an .svg is Word's type 17 - so the .svg route in Lp_Enlarge_One_Picture was
    # never reached, and the VBA test, calling that sub straight, could not see it.
    body = _body(repo_root, "Lp_Enlarge_Tiny_Pictures")
    assert "Lp_Same_Pic_Is_Picture(s) Or s.Type = 17" in body


def test_the_scratch_document_is_hidden_and_always_closed_unsaved(repo_root):
    body = _body(repo_root, "Sh_Svg_Png_Chunk")
    assert "Set sc = Documents.Add(Visible:=False)" in body
    save = body.index("sc.SaveAs2 fileName:=htm, FileFormat:=wdFormatFilteredHTML, "
                      "AddToRecentFiles:=False")
    # Word's alerts off for the save only, and back however it ends.
    assert body.count("Application.DisplayAlerts = wdAlertsNone") == 1
    assert body.count("Application.DisplayAlerts = alerts") == 2
    # Closed without saving on the way out, and on the way out of an error.
    assert body.count("Sh_Close_Unsaved sc") == 2
    failed = body.index("Failed:")
    assert body.index("On Error GoTo -1", failed) < body.rindex("Sh_Close_Unsaved sc")
    close = _body(repo_root, "Sh_Close_Unsaved")
    assert close.count("d.Close SaveChanges:=wdDoNotSaveChanges") == 2 and "d.Saved = True" in close
    assert close.index("On Error Resume Next") < close.index("d.Close")
    # A PNG is used only when there is exactly one <img> per picture put in.
    assert "If srcs.Count = k Then" in body
    assert "MsgBox" not in body and "Sh_Say" not in body
    assert save > 0


def test_the_web_options_are_pinned_on_the_scratch_document(repo_root):
    """Review, 12/18/2026: a user whose Web Options save as Unicode would get no readable <img>
    tags, so every chunk dropped, every equation blank and 437, without a word. Set on the scratch
    document only, so the user's own settings are not touched."""
    body = _body(repo_root, "Sh_Svg_Png_Chunk")
    save = body.index("sc.SaveAs2 fileName:=htm")
    web = body.index("With sc.WebOptions")
    assert web < save
    block = body[web:save]
    for line in (".Encoding = 65001", ".AllowPNG = True", ".PixelsPerInch = 96"):
        assert line in block, line
    assert "DefaultWebOptions" not in "\n".join("\n".join(v) for v in _procs(repo_root).values())


def test_the_temp_folder_is_deleted_error_or_not(repo_root):
    walk = _body(repo_root, "Sh_MathML_Put_In")
    loop_end = walk.index("Sh_Reset_Find_Parameters\n    If svgDir <> \"\" Then Sh_Delete_Folder svgDir")
    failed = walk.index("PutInFailed:")
    assert walk.index("If svgDir <> \"\" Then Sh_Delete_Folder svgDir", failed) < walk.index("Err.Raise", failed)
    assert loop_end < failed
    # Stand_Ins and the chunk leave the folder alone: the PNGs are read during the walk.
    for name in ("Sh_Svg_Stand_Ins", "Sh_Svg_Png_Chunk"):
        assert "Sh_Delete_Folder" not in _body(repo_root, name), name
    stand = _body(repo_root, "Sh_Svg_Stand_Ins")
    assert '"Making pictures of the equations."' in stand
    assert "MsgBox" not in stand and "Sh_Say" not in stand
    # The folder: its own name in %TEMP%, after the leftovers of a crash are taken away.
    tmp = _body(repo_root, "Sh_Svg_Temp_Folder")
    assert tmp.index("Sh_Svg_Sweep_Old base, Now - 0.5") < tmp.index("MkDir p")
    assert 'Environ$("TEMP")' in tmp and '"\\VistaType-svg-"' in tmp
    sweep = _body(repo_root, "Sh_Svg_Sweep_Old")
    assert 'If LCase$(Left$(fld.Name, 14)) = "vistatype-svg-" Then' in sweep
    assert "If fld.DateLastModified < olderThan Then" in sweep
    # Renamed first - refused while a file in it is open - and only then deleted.
    assert sweep.index("Name tempDir") < sweep.index("If Err.Number = 0 Then Sh_Delete_Folder")
    # The folder deleter never raises and never takes a drive's top folder.
    d = _body(repo_root, "Sh_Delete_Folder")
    assert d.index("On Error Resume Next") < d.index("DeleteFolder")
    assert "If Len(path) < 4 Then Exit Sub" in d


def test_437_and_the_factory_settings_stay_as_the_fallback(repo_root):
    """Jerry, 12/18/2026: keep the empty-equations path for any picture still unusable."""
    procs = _procs(repo_root)
    conv = "\n".join(procs[CONVERTER])
    assert 'ElseIf Sh_GP_String_2 = "BRL" And Sh_Math_MT_Blank = 0 Then' in conv
    assert '"VistaType LP (437)"' in conv
    assert 'If Not Sh_MathType_Format_Equations(finalDoc, (Sh_GP_String_2 = "BRL")) Then' in conv


def test_every_new_helper_takes_its_arguments_by_value(repo_root):
    procs = _procs(repo_root)
    for name in ("Sh_Picture_Is_Svg", "Sh_Svg_Size_Pt", "Sh_Svg_ViewBox_Pt", "Sh_Html_Img_Sources",
                 "Sh_Svg_Png_Chunk", "Sh_Svg_Stand_Ins", "Sh_Delete_Folder", "Sh_Pic_Set_Size",
                 "Sh_Pic_Size_Is", "Sh_Close_Unsaved", "Sh_Svg_Sweep_Old"):
        lines = procs[name]
        head = ""
        for line in lines:
            head += line
            if ")" in line and not line.rstrip().endswith("_"):
                break
        args = head[head.index("(") + 1:head.rindex(")")]
        for arg in args.replace("_", " ").split(","):
            if arg.strip():
                assert arg.strip().startswith("ByVal "), f"{name}: {arg.strip()}"
