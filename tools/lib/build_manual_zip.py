#!/usr/bin/env python3
"""Build the manual-install zip: everything a transcriber needs to install VistaType LP by hand.

Jerry, 12/8/2026: the release carries this beside the Setup.exe, for computers that do not allow
a downloaded .exe to run. It is built from the SAME dist/ files the Setup.exe is compiled from,
at the end of every `make installer`, so the two always hold the same add-in.

Contents, in one folder named for the version:
  LPandBRL.dotm, LargePrintTemplate.dotx      from dist/ (the files the installer ships)
  the four VistaTypeLP Sans .ttf faces        from the font folder
  LICENSE.txt (GPLv3) and the three OFL texts the OFL wants each license beside its font
  READ ME FIRST.txt                           the "Manual installation" section of
                                              docs/Installation-Guide.md, as plain text, so the
                                              steps in the zip and in the guide cannot drift apart

No Word.officeUI goes in, on purpose: copying one replaces the user's whole toolbar and ribbon.

Usage:  python3 tools/lib/build_manual_zip.py <out.zip> <version> [--signed]

--signed (make installer-signed) takes the add-in from build/signed and refuses an unsigned one.
"""
import os
import re
import sys
import textwrap
import zipfile

import signed_files

DIST = 'dist'
FONT_DIR = 'assets/fonts/vistatypelp-sans'
GUIDE = 'docs/Installation-Guide.md'
SECTION = '## Manual installation'
WIDTH = 90                     # no line of READ ME FIRST.txt is longer than this

ADDIN = ['LPandBRL.dotm', 'LargePrintTemplate.dotx', 'LICENSE.txt']
FACES = [
    'VistaTypeLPSans-Regular.ttf',
    'VistaTypeLPSans-Bold.ttf',
    'VistaTypeLPSans-Italic.ttf',
    'VistaTypeLPSans-BoldItalic.ttf',
]
FONT_LICENSES = ['OFL.txt', 'OFL-NotoSansMath.txt', 'OFL-NotoSansSymbols.txt']


LICENSE_NOTE = '''

The other files in this folder
------------------------------

LICENSE.txt is VistaType LP's license (the GNU General Public License, version 3).
OFL.txt, OFL-NotoSansMath.txt and OFL-NotoSansSymbols.txt are the SIL Open Font License
texts for VistaTypeLP Sans, which is built from Google's Noto Sans, Noto Sans Math and Noto
Sans Symbols. Keep them with the files; nothing needs to be done with them.'''


def manual_section(guide_text):
    """The guide's manual-install section, from its heading to the next top-level heading."""
    start = guide_text.index(SECTION)
    nxt = re.search(r'^(## |---\s*$)', guide_text[start + len(SECTION):], re.M)
    end = start + len(SECTION) + nxt.start() if nxt else len(guide_text)
    return guide_text[start:end].strip()


def to_plain_text(md, version):
    """Markdown to something that reads cleanly in Notepad."""
    out = []
    for line in md.splitlines():
        if line.startswith('|'):
            cells = [c.strip() for c in line.strip('|').split('|')]
            if all(set(c) <= set('-: ') for c in cells):
                continue                      # the |---|---| row
            if cells == ['File', 'What it is']:
                continue
            # Wrapped here with a hanging indent: Notepad wraps a long line back to the left
            # margin, which loses the indent (Jerry, 12/21/2026).
            # One file name to a line: a wrapped list of names had its second line at the same
            # indent as a new entry (Jerry, 12/23/2026).
            line = '\n'.join(['  ' + name.strip() for name in cells[0].split(',')] + [
                textwrap.fill(cells[1], WIDTH, initial_indent='      ', subsequent_indent='      ')])
        line = re.sub(r'^> ?', '', line)
        line = line.replace('**', '').replace('`', '')
        if line.startswith('### '):
            title = line[4:]
            line = title + '\n' + '-' * len(title)
        elif line.startswith('## '):
            title = 'VistaType LP %s - %s' % (version, line[3:])
            line = title + '\n' + '=' * len(title)
        out.append(line)
    text = '\n'.join(out)
    text = re.sub(r'(?<![\w*])\*([^*]+?)\*(?![\w*])', r'\1', text)   # *italics*, may span lines
    text = text.replace('’', "'").replace('“', '"').replace('”', '"')
    text = text.replace('→', '>').replace('…', '...')
    return text.strip() + LICENSE_NOTE + '\n\nJerry Whittaker - jerry@vistatypelp.org\n'


def main():
    signed = '--signed' in sys.argv[3:]
    if len(sys.argv) != (4 if signed else 3):
        print(__doc__)
        return 2
    out, version = sys.argv[1], sys.argv[2]

    files = [(os.path.join(DIST, f), f) for f in ADDIN]
    files += [(os.path.join(FONT_DIR, f), f) for f in FACES + FONT_LICENSES]
    missing = [src for src, _ in files if not os.path.isfile(src)]
    if missing:
        print('MISSING: %s' % ', '.join(missing))
        return 1

    if signed:
        files = [(signed_files.signed_copy(src), name) for src, name in files]

    with open(GUIDE, encoding='utf-8') as fh:
        readme = to_plain_text(manual_section(fh.read()), version)

    folder = 'VistaType LP %s Manual Install/' % version
    os.makedirs(os.path.dirname(out) or '.', exist_ok=True)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for src, name in files:
            z.write(src, folder + name)
        # CRLF: it is read on Windows, very likely in Notepad.
        z.writestr(folder + 'READ ME FIRST.txt', readme.replace('\n', '\r\n'))

    print('wrote %s (add-in, template, %d font faces, %d licenses, and the steps)'
          % (out, len(FACES), 1 + len(FONT_LICENSES)))
    return 0


if __name__ == '__main__':
    sys.exit(main())
