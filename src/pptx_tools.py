"""Core PPTX tools for the PPT Merge & Compress LibreOffice extension.

Pure standard library (Pillow is used for image recompression when it is
available, and is optional). Everything runs locally on the user's files;
nothing is uploaded anywhere.

Functions:
    merge_pptx(inputs, output)   -- append slides of 2+ .pptx files into one
    compress_pptx(src, output)   -- downscale/re-encode images, drop thumbnail
    clean_pptx(src, output)      -- remove hidden slides and speaker notes
"""

import hashlib
import io
import posixpath
import zipfile
import xml.etree.ElementTree as ET

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
ET.register_namespace("p", NS["p"])
ET.register_namespace("r", NS["r"])
# "rel" and "ct" both need the default namespace; each serializer below
# re-registers its own URI as default right before writing.

REL_SLIDE = NS["r"] + "/slide"
REL_LAYOUT = NS["r"] + "/slideLayout"
REL_NOTES_MASTER = NS["r"] + "/notesMaster"

IMAGE_EXTS = {".jpg", ".jpeg", ".png"}


# --------------------------------------------------------------------------
# package helpers
# --------------------------------------------------------------------------

def _read_package(path):
    with zipfile.ZipFile(path) as zf:
        parts = {name: zf.read(name) for name in zf.namelist()
                 if not name.endswith("/")}
    if "ppt/presentation.xml" not in parts or "[Content_Types].xml" not in parts:
        raise ValueError("%s is not a PowerPoint (.pptx) file" % path)
    return parts


def _write_package(parts, output):
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        # [Content_Types].xml first, by convention
        names = sorted(parts, key=lambda n: (n != "[Content_Types].xml", n))
        for name in names:
            zf.writestr(name, parts[name])


def _rels_name(part):
    folder, base = posixpath.split(part)
    return posixpath.join(folder, "_rels", base + ".rels")


def _parse_rels(parts, part):
    """Return list of dicts {id, type, target, mode} for a part's rels."""
    name = _rels_name(part)
    if name not in parts:
        return []
    root = ET.fromstring(parts[name])
    rels = []
    for el in root.findall("rel:Relationship", NS):
        rels.append({
            "id": el.get("Id"), "type": el.get("Type"),
            "target": el.get("Target"), "mode": el.get("TargetMode"),
        })
    return rels


def _serialize_rels(rels):
    root = ET.Element("{%s}Relationships" % NS["rel"])
    for rel in rels:
        el = ET.SubElement(root, "{%s}Relationship" % NS["rel"])
        el.set("Id", rel["id"])
        el.set("Type", rel["type"])
        el.set("Target", rel["target"])
        if rel.get("mode"):
            el.set("TargetMode", rel["mode"])
    ET.register_namespace("", NS["rel"])
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8")


def _resolve(part, target):
    """Resolve a rel target relative to its source part -> package path."""
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def _relative_target(part, dest):
    """Target string for a rel from `part` to package path `dest`."""
    folder = posixpath.dirname(part)
    if not folder:
        return dest
    return posixpath.relpath(dest, folder)


def _slide_parts(parts):
    """Slide part names in presentation order."""
    pres = ET.fromstring(parts["ppt/presentation.xml"])
    rels = {r["id"]: r for r in _parse_rels(parts, "ppt/presentation.xml")}
    slides = []
    lst = pres.find("p:sldIdLst", NS)
    if lst is None:
        return slides
    for sld in lst.findall("p:sldId", NS):
        rel = rels.get(sld.get("{%s}id" % NS["r"]))
        if rel:
            slides.append(_resolve("ppt/presentation.xml", rel["target"]))
    return slides


class _ContentTypes:
    def __init__(self, parts):
        self.root = ET.fromstring(parts["[Content_Types].xml"])
        self.defaults = {}
        self.overrides = {}
        for el in self.root.findall("ct:Default", NS):
            self.defaults[el.get("Extension").lower()] = el.get("ContentType")
        for el in self.root.findall("ct:Override", NS):
            self.overrides[el.get("PartName").lstrip("/")] = el.get("ContentType")

    def ensure(self, part, content_type=None):
        ext = posixpath.splitext(part)[1].lstrip(".").lower()
        if not content_type or part in self.overrides \
                or self.defaults.get(ext) == content_type:
            return
        if ext and ext not in self.defaults:
            el = ET.SubElement(self.root, "{%s}Default" % NS["ct"])
            el.set("Extension", ext)
            el.set("ContentType", content_type)
            self.defaults[ext] = content_type
        else:
            el = ET.SubElement(self.root, "{%s}Override" % NS["ct"])
            el.set("PartName", "/" + part)
            el.set("ContentType", content_type)
            self.overrides[part] = content_type

    def remove(self, part):
        for el in self.root.findall("ct:Override", NS):
            if el.get("PartName").lstrip("/") == part:
                self.root.remove(el)
                self.overrides.pop(part, None)

    def to_bytes(self):
        ET.register_namespace("", NS["ct"])
        return ET.tostring(self.root, xml_declaration=True, encoding="UTF-8")


def _unique_name(parts, wanted):
    if wanted not in parts:
        return wanted
    folder, base = posixpath.split(wanted)
    stem, ext = posixpath.splitext(base)
    n = 2
    while True:
        cand = posixpath.join(folder, "%s_aippt%d%s" % (stem, n, ext))
        if cand not in parts:
            return cand
        n += 1


# --------------------------------------------------------------------------
# merge
# --------------------------------------------------------------------------

def merge_pptx(inputs, output):
    """Merge 2+ .pptx files into `output`, slides in file order.

    Slides keep their shapes, images, charts and notes. A copied slide is
    attached to the first file's slide layout, so theme/master styling comes
    from the first file; slide size also comes from the first file.
    Returns {"slides": total, "files": n}.
    """
    if len(inputs) < 2:
        raise ValueError("Select at least two .pptx files to merge")
    result = _read_package(inputs[0])
    ct = _ContentTypes(result)
    pres = ET.fromstring(result["ppt/presentation.xml"])
    pres_rels = _parse_rels(result, "ppt/presentation.xml")
    sld_lst = pres.find("p:sldIdLst", NS)
    if sld_lst is None:
        raise ValueError("First file has no slides")

    used_rids = {r["id"] for r in pres_rels}
    rid_counter = [1]

    def new_rid():
        while "rId%d" % rid_counter[0] in used_rids:
            rid_counter[0] += 1
        rid = "rId%d" % rid_counter[0]
        used_rids.add(rid)
        return rid

    next_sld_id = max(
        [int(el.get("id")) for el in sld_lst.findall("p:sldId", NS)] + [255]) + 1

    # Layout that copied slides will use: layout of the first file's 1st slide.
    base_layout = None
    base_slides = _slide_parts(result)
    if base_slides:
        for rel in _parse_rels(result, base_slides[0]):
            if rel["type"] == REL_LAYOUT:
                base_layout = _resolve(base_slides[0], rel["target"])
    if base_layout is None:
        layouts = sorted(n for n in result
                         if n.startswith("ppt/slideLayouts/slideLayout"))
        base_layout = layouts[0] if layouts else None

    # Dedupe identical media already in the result package.
    media_hashes = {}
    for name, data in result.items():
        if name.startswith("ppt/media/"):
            media_hashes.setdefault(hashlib.sha1(data).hexdigest(), name)

    total_slides = len(base_slides)

    for path in inputs[1:]:
        src = _read_package(path)
        src_ct = _ContentTypes(src)
        src_slides = _slide_parts(src)
        if not src_slides:
            raise ValueError("%s has no slides" % path)

        # Pre-assign new names for this deck's slides so internal
        # slide-to-slide hyperlinks can be remapped.
        slide_map = {}
        for slide in src_slides:
            new_name = _unique_name(result, slide)
            # reserve the name immediately
            result[new_name] = b""
            slide_map[slide] = new_name

        copied = {}  # src part -> result part (per deck)

        def copy_part(src_part):
            """Copy a part and, recursively, the parts it references."""
            if src_part in slide_map:
                dest = slide_map[src_part]
                if result.get(dest):
                    return dest
            elif src_part in copied:
                return copied[src_part]
            else:
                data = src[src_part]
                if src_part.startswith("ppt/media/"):
                    digest = hashlib.sha1(data).hexdigest()
                    if digest in media_hashes:
                        copied[src_part] = media_hashes[digest]
                        return copied[src_part]
                dest = _unique_name(result, src_part)
                if src_part.startswith("ppt/media/"):
                    media_hashes[hashlib.sha1(data).hexdigest()] = dest
            copied[src_part] = dest
            result[dest] = src[src_part]
            ext = posixpath.splitext(src_part)[1].lstrip(".").lower()
            ct.ensure(dest, src_ct.overrides.get(src_part)
                      or src_ct.defaults.get(ext))

            new_rels = []
            for rel in _parse_rels(src, src_part):
                rel = dict(rel)
                if rel.get("mode") == "External":
                    new_rels.append(rel)
                    continue
                target = _resolve(src_part, rel["target"])
                if rel["type"] == REL_LAYOUT and base_layout:
                    rel["target"] = _relative_target(dest, base_layout)
                elif target in src:
                    rel["target"] = _relative_target(dest, copy_part(target))
                else:
                    continue  # dangling reference in source; drop it
                new_rels.append(rel)
            if new_rels:
                result[_rels_name(dest)] = _serialize_rels(new_rels)
            return dest

        for slide in src_slides:
            dest = copy_part(slide)
            rid = new_rid()
            pres_rels.append({
                "id": rid, "type": REL_SLIDE,
                "target": _relative_target("ppt/presentation.xml", dest),
                "mode": None,
            })
            el = ET.SubElement(sld_lst, "{%s}sldId" % NS["p"])
            el.set("id", str(next_sld_id))
            next_sld_id += 1
            el.set("{%s}id" % NS["r"], rid)
            total_slides += 1

    result["ppt/presentation.xml"] = ET.tostring(
        pres, xml_declaration=True, encoding="UTF-8")
    result[_rels_name("ppt/presentation.xml")] = _serialize_rels(pres_rels)
    result["[Content_Types].xml"] = ct.to_bytes()
    _write_package(result, output)
    return {"slides": total_slides, "files": len(inputs)}


# --------------------------------------------------------------------------
# compress
# --------------------------------------------------------------------------

def compress_pptx(src_path, output, max_dimension=1600, jpeg_quality=80):
    """Shrink a .pptx: downscale/re-encode images, remove the thumbnail.

    Image format and part names are preserved, so slide layout is untouched.
    Without Pillow, only thumbnail removal + recompression is applied.
    Returns size/image statistics.
    """
    import os
    parts = _read_package(src_path)
    ct = _ContentTypes(parts)
    before = os.path.getsize(src_path)

    try:
        from PIL import Image
    except ImportError:
        Image = None

    images_seen = images_shrunk = 0
    if Image is not None:
        for name in list(parts):
            if not name.startswith("ppt/media/"):
                continue
            ext = posixpath.splitext(name)[1].lower()
            if ext not in IMAGE_EXTS:
                continue
            images_seen += 1
            try:
                img = Image.open(io.BytesIO(parts[name]))
                img.load()
            except Exception:
                continue
            if max(img.size) > max_dimension:
                img.thumbnail((max_dimension, max_dimension), Image.LANCZOS)
            buf = io.BytesIO()
            try:
                if ext in (".jpg", ".jpeg"):
                    img.convert("RGB").save(
                        buf, "JPEG", quality=jpeg_quality, optimize=True)
                else:
                    img.save(buf, "PNG", optimize=True)
            except Exception:
                continue
            data = buf.getvalue()
            if len(data) < len(parts[name]):
                parts[name] = data
                images_shrunk += 1

    # Drop the package thumbnail (regenerated by editors on save).
    for name in [n for n in parts if n.startswith("docProps/thumbnail")]:
        del parts[name]
        ct.remove(name)
    root_rels = [r for r in _parse_rels(parts, "")
                 if "thumbnail" not in r["target"]]
    if root_rels:
        parts["_rels/.rels"] = _serialize_rels(root_rels)

    parts["[Content_Types].xml"] = ct.to_bytes()
    _write_package(parts, output)
    after = os.path.getsize(output)
    return {"before": before, "after": after,
            "images_seen": images_seen, "images_shrunk": images_shrunk,
            "pillow": Image is not None}


# --------------------------------------------------------------------------
# clean
# --------------------------------------------------------------------------

def clean_pptx(src_path, output, remove_hidden=True, remove_notes=True):
    """Remove hidden slides and/or speaker notes (e.g. before sharing)."""
    parts = _read_package(src_path)
    ct = _ContentTypes(parts)
    pres = ET.fromstring(parts["ppt/presentation.xml"])
    pres_rels = _parse_rels(parts, "ppt/presentation.xml")
    rel_by_id = {r["id"]: r for r in pres_rels}
    sld_lst = pres.find("p:sldIdLst", NS)
    if sld_lst is None:
        raise ValueError("File has no slides")

    removed_slides = 0
    if remove_hidden:
        entries = sld_lst.findall("p:sldId", NS)

        def is_hidden(el):
            if el.get("show") == "0":
                return True
            rel = rel_by_id.get(el.get("{%s}id" % NS["r"]))
            if rel:
                slide = _resolve("ppt/presentation.xml", rel["target"])
                if slide in parts:
                    # PowerPoint marks hidden slides on the slide root.
                    return ET.fromstring(parts[slide]).get("show") == "0"
            return False

        hidden = [el for el in entries if is_hidden(el)]
        if hidden and len(hidden) == len(entries):
            raise ValueError("All slides are hidden; nothing would remain")
        for el in hidden:
            rel = rel_by_id.get(el.get("{%s}id" % NS["r"]))
            sld_lst.remove(el)
            if rel:
                slide = _resolve("ppt/presentation.xml", rel["target"])
                pres_rels.remove(rel)
                parts.pop(slide, None)
                parts.pop(_rels_name(slide), None)
                ct.remove(slide)
            removed_slides += 1

    removed_notes = 0
    if remove_notes:
        for slide in _slide_parts_from(pres, pres_rels):
            rels = _parse_rels(parts, slide)
            kept = []
            for rel in rels:
                if rel["type"].endswith("/notesSlide"):
                    notes = _resolve(slide, rel["target"])
                    parts.pop(notes, None)
                    parts.pop(_rels_name(notes), None)
                    ct.remove(notes)
                    removed_notes += 1
                else:
                    kept.append(rel)
            if len(kept) != len(rels):
                parts[_rels_name(slide)] = _serialize_rels(kept)

    parts["ppt/presentation.xml"] = ET.tostring(
        pres, xml_declaration=True, encoding="UTF-8")
    parts[_rels_name("ppt/presentation.xml")] = _serialize_rels(pres_rels)

    _collect_garbage(parts, ct)
    parts["[Content_Types].xml"] = ct.to_bytes()
    _write_package(parts, output)
    return {"removed_hidden_slides": removed_slides,
            "removed_notes": removed_notes}


def _slide_parts_from(pres, pres_rels):
    rel_by_id = {r["id"]: r for r in pres_rels}
    lst = pres.find("p:sldIdLst", NS)
    out = []
    if lst is not None:
        for el in lst.findall("p:sldId", NS):
            rel = rel_by_id.get(el.get("{%s}id" % NS["r"]))
            if rel:
                out.append(_resolve("ppt/presentation.xml", rel["target"]))
    return out


def _collect_garbage(parts, ct):
    """Remove media/notes parts no longer referenced by any .rels."""
    referenced = set()
    for name in list(parts):
        if name.endswith(".rels"):
            owner = name.replace("/_rels/", "/")[:-5] if "/_rels/" in name else ""
            root = ET.fromstring(parts[name])
            for el in root.findall("rel:Relationship", NS):
                if el.get("TargetMode") == "External":
                    continue
                referenced.add(_resolve(owner, el.get("Target")))
    for name in list(parts):
        if (name.startswith("ppt/media/") or name.startswith("ppt/notesSlides/")) \
                and name not in referenced:
            del parts[name]
            parts.pop(_rels_name(name), None)
            ct.remove(name)
