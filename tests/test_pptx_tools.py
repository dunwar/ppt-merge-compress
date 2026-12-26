"""Offline tests for pptx_tools. Needs python-pptx + Pillow for fixtures.

Run:  PYTHONPATH=/tmp/pylibs:src python3 tests/test_pptx_tools.py [workdir]
"""
import io
import os
import sys
import zipfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
import pptx_tools  # noqa: E402

from PIL import Image  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.util import Inches  # noqa: E402


def make_deck(path, titles, image_bytes=None, notes=None, hidden=()):
    prs = Presentation()
    blank = prs.slide_layouts[6]
    for i, title in enumerate(titles):
        slide = prs.slides.add_slide(blank)
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
        box.text_frame.text = title
        if image_bytes:
            slide.shapes.add_picture(io.BytesIO(image_bytes),
                                     Inches(1), Inches(2), width=Inches(4))
        if notes and notes[i]:
            slide.notes_slide.notes_text_frame.text = notes[i]
        if i in hidden:
            slide._element.set("show", "0")
    prs.save(path)


def slide_titles(path):
    prs = Presentation(path)
    titles = []
    for slide in prs.slides:
        texts = [s.text_frame.text for s in slide.shapes
                 if s.has_text_frame and s.text_frame.text]
        titles.append(texts[0] if texts else "")
    return titles


def big_jpeg():
    img = Image.effect_noise((3200, 2000), 80).convert("RGB")
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=95)
    return buf.getvalue()


def main(workdir):
    os.makedirs(workdir, exist_ok=True)
    a = os.path.join(workdir, "a.pptx")
    b = os.path.join(workdir, "b.pptx")
    make_deck(a, ["Alpha 1", "Alpha 2"], notes=["secret A", None])
    make_deck(b, ["Beta 1", "Beta 2", "Beta 3"], image_bytes=big_jpeg(),
              notes=[None, "secret B", None], hidden=(2,))

    # merge
    merged = os.path.join(workdir, "merged.pptx")
    stats = pptx_tools.merge_pptx([a, b], merged)
    assert stats == {"slides": 5, "files": 2}, stats
    assert slide_titles(merged) == ["Alpha 1", "Alpha 2",
                                    "Beta 1", "Beta 2", "Beta 3"]
    with zipfile.ZipFile(merged) as zf:
        names = zf.namelist()
        assert any(n.startswith("ppt/media/") for n in names), names
        notes_xml = b"".join(zf.read(n) for n in names
                             if n.startswith("ppt/notesSlides/"))
    assert b"secret B" in notes_xml, "notes lost in merge"
    print("merge OK:", stats)

    # compress (b has a 3200px noise jpeg on every slide)
    compressed = os.path.join(workdir, "compressed.pptx")
    stats = pptx_tools.compress_pptx(b, compressed)
    assert stats["after"] < stats["before"] * 0.7, stats
    assert slide_titles(compressed) == ["Beta 1", "Beta 2", "Beta 3"]
    print("compress OK:", stats)

    # clean merged: hidden slide (Beta 3) + all notes removed
    cleaned = os.path.join(workdir, "cleaned.pptx")
    stats = pptx_tools.clean_pptx(merged, cleaned)
    assert stats["removed_hidden_slides"] == 1, stats
    assert stats["removed_notes"] >= 2, stats
    assert slide_titles(cleaned) == ["Alpha 1", "Alpha 2", "Beta 1", "Beta 2"]
    with zipfile.ZipFile(cleaned) as zf:
        blob = b"".join(zf.read(n) for n in zf.namelist()
                        if n.startswith("ppt/notesSlides/"))
    assert b"secret" not in blob
    print("clean OK:", stats)

    # error paths
    for fn in (lambda: pptx_tools.merge_pptx([a], merged),
               lambda: pptx_tools.compress_pptx(__file__, compressed)):
        try:
            fn()
        except Exception:
            pass
        else:
            raise AssertionError("expected failure")
    print("error paths OK")
    print("ALL TESTS PASSED")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "/tmp/ppt-tools-test")
