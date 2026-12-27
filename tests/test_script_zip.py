"""The script installer (no .exe) carries what its script needs and matches Setup.exe.

Jerry, 12/13/2026: one .cmd a transcriber double-clicks when a computer will not run Setup.exe.
What it does on Windows is tested by tests/installer/Test-ScriptInstall.ps1 on the build box.
"""
import importlib.util
import re


def load(repo_root):
    spec = importlib.util.spec_from_file_location(
        "build_script_zip", repo_root / "tools" / "lib" / "build_script_zip.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def script(repo_root):
    return (repo_root / "installer/scripts/Install-VistaTypeLP.ps1").read_text(encoding="ascii")


def test_only_the_cmd_is_in_the_top_folder(repo_root):
    names = [n for _, n in load(repo_root).layout("9.9.9")]
    top = [n for n in names if n.count("/") == 1]
    assert top == ["VistaType LP 9.9.9 Script Install/Run me to install VistaType LP.cmd"]


def test_every_file_the_script_needs_is_in_the_zip(repo_root):
    shipped = {n.rsplit("/", 1)[1] for _, n in load(repo_root).layout("9.9.9")}
    ps = script(repo_root)
    lists = ps.split("# File name -> the registry", 1)[1].split("$legible ", 1)[0]
    needed = set(re.findall(r"'([\w-]+\.(?:ttf|txt|ps1|officeUI))'", lists))
    needed |= {"LPandBRL.dotm", "LargePrintTemplate.dotx"}
    assert len(needed) == 15
    assert needed <= shipped


def test_it_ships_every_file_setup_exe_does(repo_root):
    iss = (repo_root / "installer/vistatype.iss").read_text(encoding="utf-8-sig")
    iss = iss.replace("{#DotmName}", "LPandBRL.dotm").replace("{#DotxName}", "LargePrintTemplate.dotx")
    wanted = {re.split(r"[\\/]", s)[-1] for s in re.findall(r'^Source: "([^"]+)"', iss, re.M)}
    # Only the programs-list icon and the wizard's own artwork have no use here.
    wanted -= {"vistatype.ico", "welcome-wordmark-*.bmp"}
    assert wanted <= {n.rsplit("/", 1)[1] for _, n in load(repo_root).layout("9.9.9")}


def test_the_toolbar_choices_read_the_same_as_setup_exe(repo_root):
    iss = (repo_root / "installer/vistatype.iss").read_text(encoding="utf-8-sig")
    found = dict(re.findall(r'^Name: "qat(\w+)";[^\n]*\n\s*Description: "([^"]*)"', iss, re.M))
    ps = script(repo_root)
    for name, mode in (("vista", "Vista"), ("mine", "Mine"), ("restore", "Restore"), ("none", "None")):
        assert re.search(r"'%s'\s*= '%s'" % (mode, re.escape(found[name])), ps), name


def test_the_toolbar_page_text_reads_the_same_as_setup_exe(repo_root):
    """Jerry, 12/26/2026. The one difference: this window has an Okay button, not Next."""
    iss = (repo_root / "installer/vistatype.iss").read_text(encoding="utf-8-sig")
    ps = script(repo_root)
    for setting, name in (("WizardSelectTasks", "QatHeading"), ("SelectTasksDesc", "QatChoose"),
                          ("SelectTasksLabel2", "QatIntro")):
        want = re.search(r"^%s=(.*)$" % setting, iss, re.M).group(1).replace("click Next", "click Okay")
        assert re.search(r"^\$%s\s*= '%s'" % (name, re.escape(want)), ps, re.M), name
        assert "$" + name in ps.split("function Show-ToolbarQuestion", 1)[1].split("\n}", 1)[0]
    where = re.search(r'GroupDescription: "([^"]*)"', iss).group(1)
    assert "$QatWhere   = '%s'" % where in ps


def test_cmd_is_crlf_and_the_script_is_ascii(repo_root):
    cmd = (repo_root / "installer/Run me to install VistaType LP.cmd").read_bytes()
    assert cmd.count(b"\n") == cmd.count(b"\r\n") > 0
    cmd.decode("ascii")
    script(repo_root)


def test_cmd_and_script_agree_on_the_started_code(repo_root):
    cmd = (repo_root / "installer/Run me to install VistaType LP.cmd").read_text()
    assert 'if "%ERRORLEVEL%"=="42" exit /b 0' in cmd
    assert "$LAUNCHED = 42" in script(repo_root)
    assert 'if "%ERRORLEVEL%"=="43" goto tooold' in cmd
    assert "$TOO_OLD  = 43" in script(repo_root)


def test_every_installer_build_makes_the_zip(repo_root):
    mk = (repo_root / "Makefile").read_text(encoding="utf-8")
    recipe = mk.split("\ninstaller-build:", 1)[1].split("\n\n", 1)[0]
    assert 'build_script_zip.py "dist/$(SCRIPT_ZIP)" $(APPVER)' in recipe
