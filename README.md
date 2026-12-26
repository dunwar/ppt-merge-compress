# PPT Merge & Compress Tools for Impress

A free LibreOffice Impress extension by Jimmy ([AIPPT.org](https://aippt.org/merge-ppt))
to merge, compress and clean PowerPoint (`.pptx`) files. Everything runs
locally on your computer — no file is uploaded anywhere.

## Features

Adds a **PPT Merge & Compress** menu to Impress with three tools:

- **Merge PPTX files…** — pick two or more `.pptx` files and get one
  presentation with all slides in order, keeping shapes, images, charts and
  speaker notes. Copied slides use the first file's theme/layout and slide
  size.
- **Compress PPTX file…** — downscales oversized images (max 1600 px),
  re-encodes them and removes the package thumbnail. Slide layout is
  untouched. Image recompression uses Pillow when it is available to
  LibreOffice's Python; without it, only thumbnail removal and package
  recompression are applied.
- **Remove hidden slides & speaker notes…** — produces a share-safe copy
  with hidden slides and speaker notes stripped out.

Results are saved next to the first input file with a `_merged`,
`_compressed` or `_clean` suffix. Originals are never modified.

The same tools are available in the browser, also processed locally:
[merge PPT files](https://aippt.org/merge-ppt) ·
[compress PPT files](https://aippt.org/compress-ppt)

## Install

Download `ppt-merge-compress-1.0.0.oxt`, then in LibreOffice choose
**Tools → Extensions → Add…** and select the file. Restart Impress; the
**PPT Merge & Compress** menu appears when a presentation is open.
Requires LibreOffice 7.0 or newer.

## Build & test

```sh
python3 build.py                 # produces ppt-merge-compress-1.0.0.oxt
pip install python-pptx pillow   # test fixtures only
python3 tests/test_pptx_tools.py /tmp/ppt-tools-test
```

The core logic (`src/pptx_tools.py`) is pure standard library and can also be
used without LibreOffice:

```python
import pptx_tools
pptx_tools.merge_pptx(["a.pptx", "b.pptx"], "merged.pptx")
pptx_tools.compress_pptx("big.pptx", "small.pptx")
pptx_tools.clean_pptx("deck.pptx", "share-safe.pptx")
```

## License

MIT — see [LICENSE](LICENSE).
