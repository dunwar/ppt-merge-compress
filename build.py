#!/usr/bin/env python3
"""Build ppt-merge-compress-1.0.0.oxt from this directory."""
import os
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(ROOT, "ppt-merge-compress-1.0.0.oxt")
FILES = [
    "description.xml",
    "Addons.xcu",
    "META-INF/manifest.xml",
    "src/PptTools.py",
    "src/pptx_tools.py",
    "package/desc_en.txt",
    "package/license_en.txt",
    "package/icon.png",
]

if __name__ == "__main__":
    with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as zf:
        for rel in FILES:
            zf.write(os.path.join(ROOT, rel), rel)
    print("built", OUT, os.path.getsize(OUT), "bytes")
