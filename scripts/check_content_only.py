"""Check a text-only PPTX revision against the native source deck."""

import argparse
import posixpath
from xml.etree import ElementTree as ET
from zipfile import ZipFile

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"p": P}
TEXT = f"{{{A}}}t"
VOLATILE_METADATA = {"docProps/core.xml", "docProps/app.xml"}


def presentation_order(package):
    """Use presentation relations, since slide part names can be out of order."""
    main = ET.fromstring(package.read("ppt/presentation.xml"))
    relation_list = ET.fromstring(package.read("ppt/_rels/presentation.xml.rels"))
    targets = {}
    for relation in relation_list:
        path = relation.get("Target")
        if path.startswith("/"):
            path = path.lstrip("/")
        else:
            path = posixpath.normpath(posixpath.join("ppt", path))
        targets[relation.get("Id")] = path
    return [targets[slide.get(f"{{{R}}}id")] for slide in main.findall("p:sldIdLst/p:sldId", NS)]


def without_text_values(xml_bytes):
    """Keep paragraphs, breaks, text runs and every formatting attribute."""
    root = ET.fromstring(xml_bytes)
    for node in root.iter(TEXT):
        node.text = None
    return ET.canonicalize(ET.tostring(root, encoding="unicode"), rewrite_prefixes=True)


def visible_text(xml_bytes):
    root = ET.fromstring(xml_bytes)
    return [e.text for e in root.iter(TEXT)]


def check(reference, revised):
    issues = []
    changed = []
    with ZipFile(reference) as old, ZipFile(revised) as new:
        old_parts, new_parts = set(old.namelist()), set(new.namelist())
        for part in sorted(old_parts - new_parts):
            issues.append(f"missing part: {part}")
        for part in sorted(new_parts - old_parts):
            issues.append(f"added part: {part}")

        old_order = presentation_order(old)
        new_order = presentation_order(new)
        if old_order != new_order:
            issues.append("slide roster or slide order differs")
        index = {part: page for page, part in enumerate(old_order, 1)}

        for part in sorted((old_parts & new_parts) - VOLATILE_METADATA):
            before, after = old.read(part), new.read(part)
            if before == after:
                continue
            is_notes = part.startswith("ppt/notesSlides/notesSlide") and part.endswith(".xml")
            if part in index or is_notes:
                if without_text_values(before) != without_text_values(after):
                    issues.append(f"native formatting or object structure differs: {part}")
                elif part in index and visible_text(before) != visible_text(after):
                    changed.append(index[part])
            else:
                issues.append(f"unchanged template dependency differs: {part}")

    return len(old_order), sorted(changed), issues


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", help="Editable source PPTX")
    parser.add_argument("revised", help="PPTX saved from the source with only text edits")
    args = parser.parse_args()
    count, changed, differences = check(args.reference, args.revised)
    if differences:
        print("Layout fidelity check failed:")
        for difference in differences:
            print(" - " + difference)
        raise SystemExit(1)
    print(f"Layout fidelity check passed on {count} slides.")
    print("Slides with visible text edits:", ", ".join(map(str, changed)) or "none")
