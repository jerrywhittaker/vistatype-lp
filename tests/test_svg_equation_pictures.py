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
    gate = body.index('If mode = "MATHTYPE" Then\n        Set svgPics = Sh_Svg_Stand_Ins(picFiles, pctFrom,')
    loop = body.index("For i = 1 To n")
    assert files < gate < loop
    # Only the MathType choice: the other two put the .svg itself in, which Word draws.
    assert body.count("Sh_Svg_Stand_Ins(") == 1
    # The PNGs reach the equations, and only the MathType ones.
    assert body.count("Sh_MathML_Put_MathType(r, mathml, picPath, svgPics)") == 1
    assert "Sh_MathML_Put_Picture(r, picPath)" in body
    # The bar: the first quarter of the walk's stretch, only when there was something to make.
    assert "If svgPics.Count > 0 Then pctFrom = pctFrom + (pctTo - pctFrom) / 4" in body


def test_an_svg_routes_to_its_png_and_is_not_scaled_again(repo_root):
    body = _body(repo_root, "Sh_MathML_Put_MathType")
    assert "ByVal svgPics As Object" in _procs(repo_root)["Sh_MathML_Put_MathType"][0] + body
    svg = body.index("If Sh_Picture_Is_Svg(picPath) Then")
    other = body.index("pic = Sh_Read_File_Bytes(picPath)")
    blank = body.index("If Not shown Then\n")
    assert svg < other < blank
    svg_branch = body[svg:other]
    assert "svgPics.Exists(LCase$(picPath))" in svg_branch
    assert "Sh_Math_Pic_Scale" not in svg_branch, "the viewBox size is already the true size"
    assert "shown = True" in svg_branch
    # Blank is still counted, so 437 still comes for an .svg with no PNG.
    assert "If Not shown Then Sh_Math_MT_Blank = Sh_Math_MT_Blank + 1" in body


def test_picture_mode_sizes_an_svg_from_its_viewbox(repo_root):
    body = _body(repo_root, "Sh_MathML_Put_Picture")
    svg = body.index("If Sh_Picture_Is_Svg(picPath) Then")
    assert "size = Sh_Svg_Size_Pt(Sh_Read_File_Bytes(picPath))" in body[svg:]
    assert body.index("If Sh_Math_Pic_Scale < 1 Then") > svg


def test_the_scratch_document_is_hidden_and_always_closed_unsaved(repo_root):
    body = _body(repo_root, "Sh_Svg_Png_Chunk")
    assert "Set sc = Documents.Add(Visible:=False)" in body
    assert ("sc.SaveAs2 fileName:=htm, FileFormat:=wdFormatFilteredHTML, "
            "AddToRecentFiles:=False") in body
    # Word's alerts off for the save only, and back however it ends.
    assert body.count("Application.DisplayAlerts = wdAlertsNone") == 1
    assert body.count("Application.DisplayAlerts = alerts") == 2
    # Closed without saving on the way out, and on the way out of an error.
    assert body.count("sc.Close SaveChanges:=wdDoNotSaveChanges") == 2
    failed = body.index("Failed:")
    assert body.index("On Error GoTo -1", failed) < body.rindex("sc.Close SaveChanges:=wdDoNotSaveChanges")
    # A PNG is used only when there is exactly one <img> per picture put in.
    assert "If srcs.Count = k Then" in body
    assert "MsgBox" not in body and "Sh_Say" not in body


def test_the_temp_folder_is_deleted_error_or_not(repo_root):
    body = _body(repo_root, "Sh_Svg_Stand_Ins")
    assert body.index("On Error GoTo Failed") < body.index("MkDir tmp")
    assert body.count("Sh_Delete_Folder tmp") == 2
    failed = body.index("Failed:")
    assert "If made Then Sh_Delete_Folder tmp" in body[failed:]
    assert 'Environ$("TEMP")' in body
    assert '"Making pictures of the equations."' in body
    assert "MsgBox" not in body and "Sh_Say" not in body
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
                 "Sh_Svg_Png_Chunk", "Sh_Svg_Stand_Ins", "Sh_Delete_Folder"):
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
