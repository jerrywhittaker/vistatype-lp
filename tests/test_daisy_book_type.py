"""Convert DAISY/NIMAS to Word works out NIMAS or DAISY itself (Jerry, 12/1/2026).

Until then Convert DAISY or NIMAS .xml to Word (327) asked the transcriber every time, and the
answer chose the $pg pattern in Step 6 and named the type on the bar and in messages 295 and 401.
Now Sh_Detect_Book_Type reads it from the folder - the .opf's dc:Format, else a .ncx or .smil
(DAISY), else a .pdf (NIMAS) - and 327 is asked only when the folder does not say. The rule was
measured on nine real book folders on the build box.

These are checks on the source, plus the dc:Format pattern lifted out and run here. The helper on
real files is tests/vba/TestBookType.bas.
"""
import re

from test_toc_never_deletes_a_line import module_text, procedures

CONVERTER = "Sh_Convert_XML_File_To_Word_Document"
DETECT = "Sh_Detect_Book_Type"
FROM_OPF = "Sh_Book_Type_From_Opf"


def _procs(repo_root):
    return procedures(module_text(repo_root))


def _code(lines):
    return [l for l in lines if not l.lstrip().startswith("'")]


def _index(lines, text):
    hits = [i for i, l in enumerate(lines) if text in l]
    assert len(hits) == 1, f"expected one line holding {text!r}, found {len(hits)}"
    return hits[0]


def test_the_type_is_detected_after_the_folder_and_327_only_asked_when_it_is_not(repo_root):
    lines = _procs(repo_root)[CONVERTER]
    folder = _index(lines, 'folderPath = fldr.SelectedItems(1) & "\\"')
    detect = _index(lines, "bookType = Sh_Detect_Book_Type(folderPath)")
    guard = _index(lines, 'If bookType = "" Then')
    show = _index(lines, "DN_XML_Type_Form.Show")
    answer = _index(lines, "bookType = UCase(Sh_GP_String_1)")
    q325 = _index(lines, "DN_Keep_Or_Omit_Images_Form.Show")
    assert folder < detect < guard < show < answer < q325


def test_every_use_of_the_type_reads_bookType(repo_root):
    lines = _code(_procs(repo_root)[CONVERTER])
    # Sh_GP_String_1 only in the fallback round 327: cleared, then read once.
    uses = [l.strip() for l in lines if "Sh_GP_String_1" in l]
    assert uses == ['Sh_GP_String_1 = ""', "bookType = UCase(Sh_GP_String_1)"]
    _index(lines, 'Sh_Progress_Say 1, "Preparing the " & bookType & " file."')
    _index(lines, 'If bookType = "DAISY" Then')
    _index(lines, 'Sh_Say "Here is the " & bookType & " file in Word format."')
    _index(lines, 'MsgBox "Here is the " & bookType & " file in Word format."')


def test_401_and_295_name_the_type(repo_root):
    lines = _procs(repo_root)[CONVERTER]
    say = _index(lines, 'Sh_Say "Here is the " & bookType')
    end401 = _index(lines, '"VistaType LP (401)"')
    assert say < end401 and all(l.rstrip().endswith("_") for l in lines[say:end401])
    box295 = _index(lines, 'MsgBox "Here is the " & bookType')
    assert '"VistaType LP (295)"' in "".join(lines[box295:box295 + 3])


def test_the_helpers_take_byval_and_never_ask(repo_root):
    procs = _procs(repo_root)
    assert procs[DETECT][0].startswith("Function Sh_Detect_Book_Type(ByVal folderPath As String) As String")
    assert procs[FROM_OPF][0].startswith("Function Sh_Book_Type_From_Opf(ByVal opfText As String) As String")
    for name in (DETECT, FROM_OPF):
        code = _code(procs[name])
        assert not any(re.search(r"MsgBox|Sh_Say|Sh_Ask|\.Show\b", l) for l in code), name


def test_the_order_is_opf_then_ncx_or_smil_then_pdf(repo_root):
    lines = _code(_procs(repo_root)[DETECT])
    opf = _index(lines, 'f = Dir(folder & "*.opf", vbNormal)')
    read = _index(lines, "answer = Sh_Book_Type_From_Opf(stm.ReadText)")
    ncx = _index(lines, 'If Dir(folder & "*.ncx", vbNormal) <> "" Or Dir(folder & "*.smil", vbNormal) <> "" Then')
    daisy = _index(lines, 'answer = "DAISY"')
    pdf = _index(lines, 'ElseIf Dir(folder & "*.pdf", vbNormal) <> "" Then')
    nimas = _index(lines, 'answer = "NIMAS"')
    assert opf < read < ncx < daisy < pdf < nimas
    # every .opf name is gathered before the first is read: Dir keeps one search at a time
    loop_end = _index(lines, "Loop")
    assert opf < loop_end < read
    _index(lines, 'stm.Charset = "utf-8"')


def _opf_pattern(repo_root):
    lines = _procs(repo_root)[FROM_OPF]
    line = lines[_index(lines, "re.Pattern = ")]
    return re.compile(re.search(r're\.Pattern = "(.*)"\s*$', line).group(1), re.IGNORECASE)


def _from_opf(pattern, text):
    # the VBA's own decision, in Python, on the lifted pattern
    for m in pattern.finditer(text):
        v = m.group(1).lower()
        if "nimas" in v:
            return "NIMAS"
        if "z39.86" in v:
            return "DAISY"
    return ""


def test_the_dc_format_pattern(repo_root):
    p = _opf_pattern(repo_root)
    assert _from_opf(p, "<dc:Format>NIMAS 1.1</dc:Format>") == "NIMAS"
    assert _from_opf(p, "<dc:Format>ANSI/NISO Z39.86-2005</dc:Format>") == "DAISY"
    assert _from_opf(p, "<DC:FORMAT>nimas 1.1</DC:FORMAT>") == "NIMAS"
    assert _from_opf(p, '<dc:Format scheme="x">\r\n  ANSI/NISO Z39.86-2005  \r\n</dc:Format >') == "DAISY"
    assert _from_opf(p, "<dc:Title>NIMAS</dc:Title>") == ""
    assert _from_opf(p, "<dc:Formats>NIMAS</dc:Formats>") == ""
    assert _from_opf(p, "<dc:Format>text/xml</dc:Format>") == ""
    assert _from_opf(p, "") == ""


def test_the_vba_test_is_wired_in(repo_root):
    vba = (repo_root / "tests" / "vba" / "TestBookType.bas").read_bytes().decode("latin-1")
    for name in (DETECT, FROM_OPF):
        assert f"'@uses {name}" in vba
    runner = (repo_root / "tests" / "vba" / "VtRunTests.bas").read_bytes().decode("latin-1")
    assert "TestBookType_Suite()" in runner
