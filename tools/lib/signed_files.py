#!/usr/bin/env python3
"""Is a file that is about to reach the public signed? (Jerry, 12/30/2026: everything released to
the public is signed, the zip files included.)

Used by the two zip builders, which refuse to put an unsigned file in a signed zip, and by
`make check-release`, which looks at the three finished downloads:

    python3 tools/lib/signed_files.py <version>

It asks whether OUR signature is there, not whether Windows trusts it: that needs Windows, and
Sign-WithCard.ps1 has already done it on the build box, moments after each file was signed.
"""
import io
import os
import struct
import sys
import zipfile

SIGNER = b"Jerry Whittaker"
SIGNED_DIR = "build/signed"
WORD_PARTS = ("word/vbaProjectSignature.bin", "word/vbaProjectSignatureAgile.bin",
              "word/vbaProjectSignatureV3.bin")


def exe_signed(data):
    """The certificate table a signed .exe carries, holding the signer's name."""
    if data[:2] != b"MZ":
        return False
    pe = struct.unpack_from("<I", data, 0x3C)[0]
    if data[pe:pe + 4] != b"PE\0\0":
        return False
    optional = pe + 24
    plus = struct.unpack_from("<H", data, optional)[0] == 0x20B
    where, size = struct.unpack_from("<II", data, optional + (112 if plus else 96) + 4 * 8)
    return size > 0 and SIGNER in data[where:where + size]


def dotm_signed(data):
    """All three of the signatures Word wants on the macros."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = set(z.namelist())
        return all(p in names and SIGNER in z.read(p) for p in WORD_PARTS)


def script_signed(data):
    """PowerShell keeps its signature in comments at the end of the script."""
    return b"# SIG # Begin signature block" in data and b"# SIG # End signature block" in data


CHECKS = {".exe": exe_signed, ".dotm": dotm_signed, ".ps1": script_signed}


def needs_signature(name):
    return os.path.splitext(name)[1].lower() in CHECKS


def is_signed(name, data):
    return CHECKS[os.path.splitext(name)[1].lower()](data)


def signed_copy(src):
    """Where the signed copy of a file is, for a zip being built signed. Stops if it is not signed."""
    if not needs_signature(src):
        return src
    path = os.path.join(SIGNED_DIR, os.path.basename(src))
    if not os.path.isfile(path):
        sys.exit("ERROR: no signed copy of %s in %s" % (os.path.basename(src), SIGNED_DIR))
    with open(path, "rb") as fh:
        if not is_signed(path, fh.read()):
            sys.exit("ERROR: %s is NOT signed" % path)
    return path


def unsigned_in(path):
    """The names of what is not signed in one download: the .exe itself, or files in a zip."""
    with open(path, "rb") as fh:
        data = fh.read()
    if not path.lower().endswith(".zip"):
        return [] if is_signed(path, data) else [os.path.basename(path)]
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return [n for n in z.namelist() if needs_signature(n) and not is_signed(n, z.read(n))]


def main(argv):
    if len(argv) != 2:
        print(__doc__)
        return 2
    version, bad = argv[1], False
    for name in ("VistaType LP and Braille Macros Setup %s.exe", "VistaType LP %s Manual Install.zip",
                 "VistaType LP %s Script Install.zip"):
        path = os.path.join("dist", name % version)
        if not os.path.isfile(path):
            print("MISSING   %s" % path)
            bad = True
            continue
        unsigned = unsigned_in(path)
        print("%s  %s" % ("UNSIGNED" if unsigned else "signed  ", path))
        for n in unsigned:
            print("            not signed: %s" % n)
        bad = bad or bool(unsigned)
    if bad:
        print("\nSTOP: do not release these. Build them with: make installer-signed")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
