#!/usr/bin/env python3
"""Build the script-install zip: VistaType LP's installer without the .exe.

Jerry, 12/13/2026: for computers that will not run Setup.exe. Made at the end of every
`make installer` from the SAME dist/ and installer/ files the Setup.exe is compiled from, so the
two always install the same thing. It replaces five hand-made kits that went out of date.

Contents, in one folder named for the version:
  Run me to install VistaType LP.cmd     the only file in the top folder
  VistaType LP files/                    Install-VistaTypeLP.ps1 and everything it installs

Usage:  python3 tools/lib/build_script_zip.py <out.zip> <version> [--signed]

--signed (make installer-signed) takes the add-in and the scripts from build/signed and refuses
unsigned ones. The .cmd stays as it is: Windows has no way to sign one.
"""
import os
import sys
import zipfile

import signed_files

CMD = 'Run me to install VistaType LP.cmd'
FILES = 'VistaType LP files'
FONT_DIR = 'assets/fonts/vistatypelp-sans'

SOURCES = [
    'installer/scripts/Install-VistaTypeLP.ps1',
    'installer/scripts/Merge-Qat.ps1',
    'installer/scripts/Remove-Qat.ps1',
    'installer/qat-template.officeUI',
    'installer/qat-icons-only.officeUI',
    'installer/ribbon-tabs.officeUI',
    'dist/LPandBRL.dotm',
    'dist/LargePrintTemplate.dotx',
    'dist/LICENSE.txt',
    FONT_DIR + '/VistaTypeLPSans-Regular.ttf',
    FONT_DIR + '/VistaTypeLPSans-Bold.ttf',
    FONT_DIR + '/VistaTypeLPSans-Italic.ttf',
    FONT_DIR + '/VistaTypeLPSans-BoldItalic.ttf',
    FONT_DIR + '/OFL.txt',
    FONT_DIR + '/OFL-NotoSansMath.txt',
    FONT_DIR + '/OFL-NotoSansSymbols.txt',
]


def layout(version):
    """[(file here, name in the zip)] for everything but version.txt."""
    top = 'VistaType LP %s Script Install/' % version
    return [('installer/' + CMD, top + CMD)] + [
        (src, top + FILES + '/' + os.path.basename(src)) for src in SOURCES]


def main():
    signed = '--signed' in sys.argv[3:]
    if len(sys.argv) != (4 if signed else 3):
        print(__doc__)
        return 2
    out, version = sys.argv[1], sys.argv[2]
    files = layout(version)
    missing = [src for src, _ in files if not os.path.isfile(src)]
    if missing:
        print('MISSING: %s' % ', '.join(missing))
        return 1
    if signed:
        files = [(signed_files.signed_copy(src), name) for src, name in files]
    os.makedirs(os.path.dirname(out) or '.', exist_ok=True)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for src, name in files:
            z.write(src, name)
        z.writestr('VistaType LP %s Script Install/%s/version.txt' % (version, FILES), version + '\r\n')
    print('wrote %s (the .cmd, and %d files in "%s")' % (out, len(SOURCES) + 1, FILES))
    return 0


if __name__ == '__main__':
    sys.exit(main())
