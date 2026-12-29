"""Inspect and fill the shipped 31-page source. Python 3.9+ and lxml."""
import argparse
import json
import posixpath as path
import re
import sys
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as ET

TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "template.pptx"
PRES = "ppt/presentation.xml"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
TOKEN = re.compile(r"(正文内容|大标题|表头|内容|备注内容)\s*\d*")
SLIDE = "ppt/slides/slide{}.xml"


def xml(z, name):
    return ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))


def encode(root):
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def relname(name):
    return path.join(path.dirname(name), "_rels", path.basename(name) + ".rels")


def box(shape):
    xf = shape.find("{*}spPr/{*}xfrm")
    if xf is None:
        xf = shape.find("{*}xfrm")
    if xf is None:
        return "layout"
    def xy(obj, tag, prefix=""):
        node = obj.find("{*}" + tag)
        return [int(node.get(prefix + axis)) for axis in "xy"]
    pos, dim = xy(xf, "off"), xy(xf, "ext", "c")
    for parent in shape.iterancestors("{*}grpSp"):
        group = parent.find("{*}grpSpPr/{*}xfrm")
        if group is None:
            continue
        origin, offset = xy(group, "chOff"), xy(group, "off")
        before, after = xy(group, "chExt", "c"), xy(group, "ext", "c")
        for a, flip in enumerate(("flipH", "flipV")):
            scale = after[a] / before[a] if before[a] else 1
            pos[a] = (pos[a] - origin[a]) * scale
            dim[a] *= scale
            if group.get(flip) in ("1", "true"):
                pos[a] = after[a] - pos[a] - dim[a]
            pos[a] += offset[a]
    return [round(v / 12700, 1) for v in pos + dim]


def slots(root):
    for shape in root.iter("{*}sp", "{*}graphicFrame", "{*}pic"):
        sid = shape.find(".//{*}cNvPr").get("id")
        if shape.tag.endswith("}pic"):
            yield sid, shape, []
        elif shape.tag.endswith("}sp"):
            runs = shape.findall("{*}txBody//{*}t")
            if runs:
                yield sid, shape, runs
        else:
            for r, row in enumerate(shape.findall(".//{*}tbl/{*}tr"), 1):
                for c, cell in enumerate(row.findall("{*}tc"), 1):
                    runs = cell.findall(".//{*}t")
                    if runs:
                        yield f"{sid}.{r}.{c}", shape, runs


def page(z, n):
    if type(n) is not int or not 1 <= n <= 31:
        raise ValueError(f"Invalid source page {n}")
    return xml(z, SLIDE.format(n))


def plan(z, pages):
    result = []
    for n in pages:
        text, objects = {}, {}
        for key, shape, runs in slots(page(z, n)):
            meta = {"pt": box(shape)}
            if runs:
                values = [t.text for t in runs]
                text[key] = values[0] if len(values) == 1 else values
                meta["sizes"] = [float(sz) / 100 if sz else None for sz in
                                 (next(iter(t.getparent().xpath("./*/@sz")), None) for t in runs)]
            else:
                meta["picture"] = shape.find(".//{*}cNvPr").get("name")
            objects[key] = meta
        result.append({"page": n, "text": text, "objects": objects,
                       "remove_pictures": ["4", "11"] if n == 8 else []})
    return result


def fill(z, entry):
    n = entry["page"]
    root = page(z, n)
    fields = dict(entry["text"])
    for key, _, runs in slots(root):
        if not runs:
            continue
        if key not in fields:
            raise ValueError(f"Page {n} missing key {key}")
        values = fields.pop(key)
        if isinstance(values, str):
            values = [values]
        if not isinstance(values, list) or len(values) != len(runs):
            raise ValueError(f"Page {n} key {key} requires {len(runs)} strings")
        for t, value in zip(runs, values):
            if not isinstance(value, str) or TOKEN.fullmatch(value.strip()) or "\n" in value:
                raise ValueError(f"Page {n} key {key} needs a single replacement string per slot")
            t.text = value
    if fields:
        raise ValueError(f"Page {n} unknown keys {list(fields)}")
    remove = set(map(str, entry.get("remove_pictures", [])))
    if remove:
        for key, shape, runs in list(slots(root)):
            if key in remove and shape.tag.endswith("}pic"):
                shape.getparent().remove(shape)
                remove.remove(key)
        if remove:
            raise ValueError(f"Page {n} unknown picture IDs {remove}")
    return root


def build(z, entries, dest):
    if not isinstance(entries, list) or not entries or dest.suffix.lower() != ".pptx":
        raise ValueError("Expected a nonempty list and a new .pptx path")
    pres, rels = xml(z, PRES), xml(z, relname(PRES))
    ids = pres.find("{*}sldIdLst")
    idtag = ids[0].tag
    for child in list(ids):
        ids.remove(child)
    for rel in list(rels):
        if rel.get("Type").endswith("/slide"):
            slide_type = rel.get("Type")
            rels.remove(rel)
    types = xml(z, "[Content_Types].xml")
    override = next(t for t in types if t.get("PartName") == "/" + SLIDE.format(1))
    parts = {}
    for i, entry in enumerate(entries, 1):
        name = SLIDE.format(i)
        root = fill(z, entry)
        parts[name] = encode(root)
        used = {value for el in root.iter() for value in el.attrib.values()}
        links = xml(z, relname(SLIDE.format(entry["page"])))
        for r in list(links):
            if (r.get("Type").endswith("/notesSlide") or
                    (r.get("Type").endswith(("/image", "/hdphoto")) and r.get("Id") not in used)):
                links.remove(r)
        parts[relname(name)] = encode(links)
        rid = f"rIdNew{i}"
        ET.SubElement(ids, idtag, {"id": str(i + 255), RID: rid})
        ET.SubElement(rels, rels[0].tag, Id=rid, Type=slide_type, Target=path.relpath(name, "ppt"))
        if i > 31:
            ET.SubElement(types, override.tag, PartName="/" + name, ContentType=override.get("ContentType"))
    parts[PRES] = encode(pres)
    parts[relname(PRES)] = encode(rels)
    # Traverse dependencies from the presentation only, omitting stale metadata and thumbnails.
    package = xml(z, "_rels/.rels")
    for r in list(package):
        if not r.get("Type").endswith("/officeDocument"):
            package.remove(r)
    parts["_rels/.rels"] = encode(package)
    source_names = set(z.namelist())
    pending, seen = [PRES], set()
    while pending:
        name = pending.pop()
        if name in seen:
            continue
        seen.add(name)
        if name not in parts:
            parts[name] = z.read(name)
        relfile = relname(name)
        if relfile not in parts and relfile in source_names:
            parts[relfile] = z.read(relfile)
        if relfile in parts:
            for r in ET.fromstring(parts[relfile]):
                if r.get("TargetMode") != "External":
                    pending.append(path.normpath(path.join(path.dirname(name), r.get("Target"))).lstrip("/"))
    for t in list(types):
        if t.get("PartName") and t.get("PartName").lstrip("/") not in parts:
            types.remove(t)
    parts["[Content_Types].xml"] = encode(types)
    with ZipFile(dest, "x", ZIP_DEFLATED) as out:
        for name, data in parts.items():
            out.writestr(name, data)
    print(f"{dest} ({len(entries)} pages). Check all images, text fit and notes before delivery.")


def audit(filename):
    issues = 0
    with ZipFile(filename) as z:
        for name in z.namelist():
            if not re.fullmatch(r"ppt/(slides/slide|notesSlides/notesSlide)\d+\.xml", name):
                continue
            root = xml(z, name)
            for paragraph in root.findall(".//{*}p"):
                s = "".join(t.text or "" for t in paragraph.findall(".//{*}t")).strip()
                if TOKEN.fullmatch(s) or "正文内容" in s or "备注内容" in s:
                    print(name, s[:60])
                    issues += 1
    print(f"Possible placeholder paragraphs: {issues}. Images and layout require visual review.")
    return int(issues > 0)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    p = sub.add_parser("plan")
    p.add_argument("pages", nargs="+", type=int)
    p.add_argument("-o", type=Path, required=True)
    b = sub.add_parser("build")
    b.add_argument("plan", type=Path)
    b.add_argument("output", type=Path)
    sub.add_parser("audit").add_argument("deck", type=Path)
    args = parser.parse_args()
    if args.command == "audit":
        return audit(args.deck)
    with ZipFile(TEMPLATE) as z:
        if args.command == "plan":
            entries = plan(z, args.pages)
            with args.o.open("x", encoding="utf-8") as f:
                json.dump(entries, f, ensure_ascii=False, indent=2)
        else:
            build(z, json.loads(args.plan.read_text(encoding="utf-8-sig")), args.output)


if __name__ == "__main__":
    sys.exit(main())


