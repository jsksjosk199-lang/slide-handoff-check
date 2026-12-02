"""Inspect the native contents of a PowerPoint handoff. Requires Python 3.10+."""

import argparse
from collections import Counter
import json
from pathlib import Path, PurePosixPath
import posixpath
import sys
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError


P_NS = {
    "http://schemas.openxmlformats.org/presentationml/2006/main",
    "http://purl.oclc.org/ooxml/presentationml/main",
}
A_NS = {
    "http://schemas.openxmlformats.org/drawingml/2006/main",
    "http://purl.oclc.org/ooxml/drawingml/main",
}
REL_NS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
)
PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
MAX_PART_SIZE = 32 * 1024 * 1024
MAX_XML_TOTAL = 128 * 1024 * 1024
COUNTS = (
    "editable_text_shapes", "other_native_shapes", "pictures", "tables",
    "charts", "diagrams", "other_frames", "groups", "connectors", "embedded_media", "empty_placeholders",
)


def tagged(node, namespaces, name):
    return any(node.tag == f"{{{namespace}}}{name}" for namespace in namespaces)


def child(node, namespaces, name):
    return next((item for item in node if tagged(item, namespaces, name)), None)


def rid(node):
    return next((node.attrib[key] for ns in REL_NS if (key := f"{{{ns}}}id") in node.attrib), None)


def text_under(node):
    return "".join(item.text or "" for item in node.iter() if tagged(item, A_NS, "t"))


class Package:
    def __init__(self, archive):
        self.archive = archive
        self.parts = {item.filename: item for item in archive.infolist()}
        if len(self.parts) != len(archive.infolist()):
            raise ValueError("duplicate entries in Office package")
        self.bytes_read = 0

    def xml(self, part):
        if part not in self.parts:
            raise ValueError(f"missing package part {part}")
        info = self.parts[part]
        self.bytes_read += info.file_size
        if info.file_size > MAX_PART_SIZE or self.bytes_read > MAX_XML_TOTAL:
            raise ValueError(f"XML size limit exceeded at {part}")
        data = self.archive.read(info)
        if b"<!DOCTYPE" in data.replace(b"\x00", b"").upper():
            raise ValueError(f"unsupported XML doctype in {part}")
        return ET.fromstring(data)

    def relationships(self, part=""):
        path = PurePosixPath(part)
        rels = str(path.parent / "_rels" / (path.name + ".rels"))
        if rels not in self.parts:
            return {}
        result = {}
        for rel in self.xml(rels).iter(PKG_REL):
            key, kind = rel.get("Id"), rel.get("Type", "").rsplit("/", 1)[-1]
            if kind not in {"officeDocument", "slide", "notesSlide"}:
                continue
            if not key or key in result:
                raise ValueError(f"missing or duplicate relationship ID in {rels}")
            target = rel.get("Target", "")
            if rel.get("TargetMode", "").lower() == "external":
                result[key] = (kind, None)
                continue
            parsed = urlsplit(target)
            if not parsed.path or parsed.scheme or parsed.netloc or "\\" in unquote(parsed.path):
                raise ValueError(f"invalid internal relationship target in {rels}")
            target_path = unquote(parsed.path)
            source = target_path.lstrip("/") if target_path.startswith("/") else str(path.parent / target_path)
            resolved = posixpath.normpath(source)
            if resolved == ".." or resolved.startswith("../"):
                raise ValueError(f"relationship escapes package in {rels}")
            result[key] = (kind, resolved)
        return result


def only_target(relationships, kind, required=False):
    matches = [target for relation, target in relationships.values() if relation == kind]
    if len(matches) > 1 or (matches and matches[0] is None) or (required and not matches):
        raise ValueError(f"expected one internal {kind} relationship")
    return matches[0] if matches else None


def tree_objects(container):
    """Visit nested groups and choose a single markup compatibility branch."""
    for node in container:
        if tagged(node, P_NS, "grpSp"):
            yield node
            yield from tree_objects(node)
        elif node.tag == MC + "AlternateContent":
            branch = node.find(MC + "Fallback")
            if branch is None:
                branch = node.find(MC + "Choice")
            if branch is not None:
                yield from tree_objects(branch)
        else:
            yield node


def shape_tree(root):
    common = child(root, P_NS, "cSld")
    return child(common, P_NS, "spTree") if common is not None else None


def shape_placeholder(shape):
    props = child(shape, P_NS, "nvSpPr")
    nv_props = child(props, P_NS, "nvPr") if props is not None else None
    return child(nv_props, P_NS, "ph") if nv_props is not None else None


def notes_present(package, path):
    if path is None:
        return False
    root = package.xml(path)
    tree = shape_tree(root)
    if tree is None or not tagged(root, P_NS, "notes"):
        raise ValueError(f"invalid notes slide part {path}")
    for shape in tree_objects(tree):
        placeholder = shape_placeholder(shape)
        body = child(shape, P_NS, "txBody")
        if placeholder is not None and placeholder.get("type") == "body" and body is not None:
            if text_under(body).strip():
                return True
    return False


def classify_object(node):
    if tagged(node, P_NS, "sp"):
        body = child(node, P_NS, "txBody")
        if body is not None and text_under(body).strip():
            return "editable_text_shapes"
        return "empty_placeholders" if shape_placeholder(node) is not None else "other_native_shapes"
    if tagged(node, P_NS, "pic"):
        media = {"audioFile", "videoFile", "wavAudioFile", "quickTimeFile"}
        if any(any(tagged(item, A_NS, kind) for kind in media) for item in node.iter()):
            return "embedded_media"
        return "pictures"
    if tagged(node, P_NS, "graphicFrame"):
        graphic = child(node, A_NS, "graphic")
        data = child(graphic, A_NS, "graphicData") if graphic is not None else None
        uri = data.get("uri", "") if data is not None else ""
        return {"table": "tables", "chart": "charts", "diagram": "diagrams"}.get(
            uri.rsplit("/", 1)[-1], "other_frames"
        )
    if tagged(node, P_NS, "grpSp"):
        return "groups"
    if tagged(node, P_NS, "cxnSp"):
        return "connectors"
    return None


def inspect(path):
    with ZipFile(path) as archive:
        package = Package(archive)
        presentation = only_target(package.relationships(), "officeDocument", required=True)
        root = package.xml(presentation)
        if not tagged(root, P_NS, "presentation"):
            raise ValueError("main package part is not a PowerPoint presentation")
        relationships = package.relationships(presentation)
        slide_list = child(root, P_NS, "sldIdLst")
        seen = set()
        slides = []
        entries = [] if slide_list is None else [node for node in slide_list if tagged(node, P_NS, "sldId")]
        for number, entry in enumerate(entries, 1):
            kind, part = relationships.get(rid(entry), (None, None))
            if kind != "slide" or part is None or part in seen:
                raise ValueError(f"invalid or duplicate slide relationship at slide {number}")
            seen.add(part)
            slide = package.xml(part)
            tree = shape_tree(slide)
            if tree is None or not tagged(slide, P_NS, "sld"):
                raise ValueError(f"invalid slide part {part}")
            counts = Counter(filter(None, map(classify_object, tree_objects(tree))))
            editable = sum(counts[key] for key in ("editable_text_shapes", "tables", "charts", "diagrams"))
            leaf_count = sum(counts.values()) - counts["groups"] - counts["empty_placeholders"]
            notes = only_target(package.relationships(part), "notesSlide")
            slides.append({
                "slide": number, "part": part,
                "hidden": slide.get("show", "1").lower() in {"0", "false", "off"},
                "speaker_notes": notes_present(package, notes),
                "picture_only": leaf_count > 0 and leaf_count == counts["pictures"],
                "editable_content_objects": editable,
                "objects": {key: counts[key] for key in COUNTS},
            })
    return slides


def findings_for(slides, args):
    findings = []
    for slide in slides:
        number = slide["slide"]
        if slide["hidden"]:
            if args.no_hidden:
                findings.append({"slide": number, "check": "hidden-slide"})
            continue
        if args.require_editable and not slide["editable_content_objects"]:
            findings.append({"slide": number, "check": "missing-editable-content"})
        if args.require_notes and not slide["speaker_notes"]:
            findings.append({"slide": number, "check": "missing-speaker-notes"})
    if args.min_slides > len(slides):
        findings.append({"slide": None, "check": "too-few-slides", "minimum": args.min_slides})
    return findings


def markdown(report):
    lines = [
        "# Slide handoff report", "", f"Inspected {len(report['slides'])} slides.", "",
        "| Slide | Hidden | Notes | Picture only | Editable text shapes | Tables | Charts | Diagrams | Pictures |",
        "| --- | --- | --- | --- | ---: | ---: | ---: | ---: | ---: |",
    ]
    for slide in report["slides"]:
        fields = [slide["slide"], *["yes" if slide[key] else "no" for key in ("hidden", "speaker_notes", "picture_only")]]
        fields.extend(slide["objects"][key] for key in ("editable_text_shapes", "tables", "charts", "diagrams", "pictures"))
        lines.append("| " + " | ".join(map(str, fields)) + " |")
    lines.extend(("", "## Requested checks", ""))
    if report["findings"]:
        for item in report["findings"]:
            location = f"Slide {item['slide']}" if item["slide"] is not None else "Deck"
            lines.append(f"- {location} · `{item['check']}`")
    else:
        lines.append("No findings for the requested checks." if report["checks"] else "Inventory only.")
    return "\n".join(lines)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, metavar="DECK.pptx")
    parser.add_argument("--format", choices=("markdown", "json"), default="markdown")
    parser.add_argument("--require-editable", action="store_true", help="require typed text, table, chart or diagram on each visible slide")
    parser.add_argument("--require-notes", action="store_true", help="require stored notes text on each visible slide")
    parser.add_argument("--no-hidden", action="store_true", help="flag slides hidden from the default presentation")
    parser.add_argument("--min-slides", type=int, default=0)
    args = parser.parse_args(argv)
    if args.min_slides < 0:
        parser.error("--min-slides must be nonnegative")
    try:
        slides = inspect(args.input)
    except (OSError, ValueError, ET.ParseError, BadZipFile, RuntimeError, ZlibError) as exc:
        print(f"Slide inspection failed: {exc}", file=sys.stderr)
        return 2
    checks = [name for name in ("require-editable", "require-notes", "no-hidden", "min-slides")
              if getattr(args, name.replace("-", "_"))]
    findings = findings_for(slides, args)
    report = {"schema_version": 1, "checks": checks, "slides": slides, "findings": findings}
    print(json.dumps(report, indent=2) if args.format == "json" else markdown(report))
    return int(bool(findings))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
