#!/usr/bin/env python3
"""Read a DOCX index or audit a pair of DOCX files without changing either file."""

import argparse
import json
import posixpath
import re
import sys
from collections import Counter
from pathlib import Path
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
DC = "{http://purl.org/dc/elements/1.1/}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
COMMENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
STORY = re.compile(r"word/(document|footnotes|endnotes|header[0-9]+|footer[0-9]+)\.xml")
INSERTIONS = {"ins", "moveTo"}
DELETIONS = {"del", "moveFrom"}
PROTECTED = {
    "bookmarkStart", "bookmarkEnd", "drawing", "object", "pict",
    "endnoteReference", "footnoteReference", "fldChar", "fldSimple",
    "hyperlink", "instrText", "oMath", "oMathPara", "sdt", "tbl", "tr", "tc",
}
COMMENT_MARKS = {"commentRangeStart", "commentRangeEnd", "commentReference"}
COMMENT_TAGS = {W + name for name in COMMENT_MARKS}
STRUCTURAL_TAGS = (PROTECTED - {"hyperlink"}) | {"p"}
NOTE = {"footnote", "endnote"}


def local_name(node):
    return node.tag.rsplit("}", 1)[-1]


def payload(node, with_markers):
    name = local_name(node)
    if node.tag in {W + "t", W + "delText"}:
        return node.text or ""
    if node.tag in {W + "tab", W + "ptab"}:
        return "\t"
    if node.tag in {W + "br", W + "cr"}:
        return "\n"
    if node.tag == W + "noBreakHyphen":
        return "\u2011"
    if node.tag == W + "softHyphen":
        return "\u00ad"
    if node.tag.startswith(W) and name in {"footnoteReference", "endnoteReference"}:
        return f"[{name}:{node.get(W + 'id', '')}]" if with_markers else ""
    return ""


def identity(node):
    return local_name(node), node.get(W + "id")


def revision_nodes(root):
    for node in root.iter():
        if not node.tag.startswith(W):
            continue
        name = local_name(node)
        if name in INSERTIONS | DELETIONS or name.endswith("PrChange"):
            yield node
        elif node.get(W + "author") is not None and node.get(W + "id") is not None:
            yield node


def unique(nodes, label):
    result = {}
    for key, node in nodes:
        if key is None or (isinstance(key, tuple) and key[-1] is None) or key in result:
            raise ValueError(f"{label}: missing or duplicate identifier {key!r}")
        result[key] = node
    return result


def signature(node):
    return (
        node.tag, tuple(sorted(node.attrib.items())), node.text or "",
        tuple(signature(child) for child in node),
    )


def is_hidden(node, reverse_new_from):
    if not node.tag.startswith(W):
        return False
    reverse = reverse_new_from is not None and identity(node) not in reverse_new_from
    return local_name(node) in (INSERTIONS if reverse else DELETIONS)


def paragraphs(root, reverse_new_from=None, with_markers=True):
    rows = []
    table_count = 0

    def walk(node, row=None, table=None, note=None):
        nonlocal table_count
        if is_hidden(node, reverse_new_from):
            return
        if node.tag.startswith(W):
            name = local_name(node)
            if name == "tbl":
                table_count += 1
                table = table_count
            if name in NOTE:
                note = node.get(W + "id")
            if name == "p":
                row = {"paragraph": len(rows) + 1, "pieces": []}
                if table is not None:
                    row["table"] = table
                if note is not None:
                    row["note_id"] = note
                style = node.find(f"{W}pPr/{W}pStyle")
                if style is not None:
                    row["style"] = style.get(W + "val")
                rows.append(row)
        if row is not None:
            row["pieces"].append(payload(node, with_markers))
        for child in node:
            walk(child, row, table, note)

    walk(root)
    for row in rows:
        row["text"] = "".join(row.pop("pieces"))
    return rows


def read_comments(archive, names):
    rels_path = "word/_rels/document.xml.rels"
    targets = []
    if rels_path in names:
        rels = ET.fromstring(archive.read(rels_path))
        targets = [
            node for node in rels.findall(REL + "Relationship")
            if node.get("Type", "").endswith("/comments")
        ]
    if not targets:
        if "word/comments.xml" in names:
            raise ValueError("The comments part lacks its document relationship")
        return {}
    if len(targets) != 1 or targets[0].get("TargetMode") == "External":
        raise ValueError("Expected one internal relationship to comments")
    target = unquote(targets[0].get("Target", ""))
    path = posixpath.normpath(target.lstrip("/") if target.startswith("/") else "word/" + target)
    if path not in names or "[Content_Types].xml" not in names:
        raise ValueError("The comments relationship does not resolve in the DOCX")
    types = ET.fromstring(archive.read("[Content_Types].xml"))
    content_types = {node.get("PartName"): node.get("ContentType") for node in types.findall(TYPES + "Override")}
    if content_types.get("/" + path) != COMMENT_TYPE:
        raise ValueError("The comments part has no matching content type")
    root = ET.fromstring(archive.read(path))
    if root.tag != W + "comments":
        raise ValueError("The comments relationship points to an invalid comments part")
    return unique(((node.get(W + "id"), node) for node in root.findall(W + "comment")), "Comments")


def read_docx(path):
    with ZipFile(path) as archive:
        names = archive.namelist()
        if len(set(names)) != len(names):
            raise ValueError(f"{path}: duplicate package parts")
        parts = {name: ET.fromstring(archive.read(name)) for name in sorted(names) if STORY.fullmatch(name)}
        if "word/document.xml" not in parts or parts["word/document.xml"].tag != W + "document":
            raise ValueError(f"{path}: expected a Transitional Word DOCX")
        creator = None
        if "docProps/core.xml" in names:
            creator = ET.fromstring(archive.read("docProps/core.xml")).findtext(DC + "creator")
        return parts, creator, read_comments(archive, names)


def protected(root):
    return Counter(
        (node.tag, tuple(sorted(node.attrib.items())), (node.text or "") if local_name(node) == "instrText" else "")
        for node in root.iter()
        if local_name(node) in PROTECTED
    )


def anchors(parts, reverse_by_part=None):
    result = {}

    for part, root in parts.items():
        reverse = None if reverse_by_part is None else reverse_by_part.get(part)
        paragraph_count = 0
        offsets = {}

        def walk(node, paragraph=None, visible=True):
            nonlocal paragraph_count
            visible = visible and not is_hidden(node, reverse)
            if node.tag == W + "p":
                paragraph_count += 1
                paragraph = paragraph_count
                offsets[paragraph] = 0
            if node.tag in COMMENT_TAGS:
                marks = result.setdefault(node.get(W + "id"), [])
                marks.append((part, paragraph, local_name(node), offsets.get(paragraph)))
            if paragraph is not None and visible:
                offsets[paragraph] += len(payload(node, with_markers=False))
            for child in node:
                walk(child, paragraph, visible)

        walk(root)
    return result


def inline_revision(revision, parents):
    ancestor = parents.get(revision)
    while ancestor is not None and ancestor.tag != W + "p":
        if local_name(ancestor).endswith("Pr"):
            return False
        ancestor = parents.get(ancestor)
    return ancestor is not None and not any(
        local_name(node) in STRUCTURAL_TAGS for node in revision.iter()
    )


def audit(source, reviewed, author):
    before, old_creator, old_comments = read_docx(source)
    after, new_creator, new_comments = read_docx(reviewed)
    issues = []
    baseline_revisions = {}
    new_revision_count = 0
    new_comment_ids = new_comments.keys() - old_comments.keys()

    if old_creator != new_creator:
        issues.append("The document creator changed.")
    if before.keys() != after.keys():
        issues.append("The set of document, note, header or footer parts changed.")

    for part in sorted(before.keys() & after.keys()):
        old_root, new_root = before[part], after[part]
        old = unique(((identity(node), node) for node in revision_nodes(old_root)), part)
        baseline_revisions[part] = old
        new = unique(((identity(node), node) for node in revision_nodes(new_root)), part)
        for key, node in old.items():
            if key not in new or signature(node) != signature(new[key]):
                issues.append(f"{part}: existing revision {key} changed or disappeared.")
        fresh = new.keys() - old.keys()
        new_revision_count += len(fresh)
        parents = {child: parent for parent in new_root.iter() for child in parent}
        for key in sorted(fresh):
            node = new[key]
            if key[0] not in {"ins", "del"} or not inline_revision(node, parents):
                issues.append(f"{part}: new revision {key} needs a manual structural check.")
            if author is not None and node.get(W + "author") != author:
                issues.append(f"{part}: new revision {key} has a different reviewer.")
        current = [row["text"] for row in paragraphs(old_root)]
        reversed_text = [row["text"] for row in paragraphs(new_root, reverse_new_from=old)]
        if len(current) != len(reversed_text):
            issues.append(f"{part}: paragraph count differs when only new revisions are rejected.")
        for index, (expected, actual) in enumerate(zip(current, reversed_text), 1):
            if expected != actual:
                issues.append(f"{part}, paragraph {index}: text differs after rejecting new revisions.")
        if protected(old_root) != protected(new_root):
            issues.append(f"{part}: field, anchor, drawing, note or table inventory changed.")

    old_marks, new_marks = anchors(before), anchors(after, reverse_by_part=baseline_revisions)
    for key, node in old_comments.items():
        if key not in new_comments or signature(node) != signature(new_comments[key]):
            issues.append(f"Existing comment {key} changed or disappeared.")
        if old_marks.get(key, []) != new_marks.get(key, []):
            issues.append(f"Existing comment {key} moved or lost its anchor.")
    for key in sorted(new_comment_ids):
        marks = new_marks.get(key, [])
        counts = Counter(mark[2] for mark in marks)
        if (
            counts["commentReference"] != 1
            or len({mark[0] for mark in marks}) != 1
            or counts["commentRangeStart"] != counts["commentRangeEnd"]
            or counts["commentRangeStart"] > 1
            or any(mark[1] is None for mark in marks)
        ):
            issues.append(f"New comment {key} has inconsistent anchors.")
        if author is not None and new_comments[key].get(W + "author") != author:
            issues.append(f"New comment {key} has a different reviewer.")
    if (new_marks.keys() - old_marks.keys()) - new_comments.keys():
        issues.append("The reviewed file has a new comment anchor without a comment.")
    return {"new_revisions": new_revision_count, "new_comments": len(new_comment_ids), "issues": issues}


def index(path, part, start, end):
    parts, _, _ = read_docx(path)
    if part is not None and part not in parts:
        raise ValueError(f"No story part named {part!r}")
    return {
        name: paragraphs(root)[start - 1:end]
        for name, root in parts.items()
        if part is None or name == part
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    extract = commands.add_parser("index", help="Extract the current text by story and paragraph.")
    extract.add_argument("source", type=Path)
    extract.add_argument("--part")
    extract.add_argument("--start", type=int, default=1)
    extract.add_argument("--end", type=int)
    extract.add_argument("--output", type=Path, help="Write UTF-8 JSON to a file.")
    check = commands.add_parser("audit", help="Audit simple inline redlines against the source.")
    check.add_argument("source", type=Path)
    check.add_argument("reviewed", type=Path)
    check.add_argument("--author", help="Expected reviewer of new revisions and comments.")
    args = parser.parse_args()
    try:
        if args.command == "audit":
            report = audit(args.source, args.reviewed, args.author)
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return int(bool(report["issues"]))
        if args.start < 1 or (args.end is not None and args.end < args.start):
            raise ValueError("Invalid 1-based inclusive paragraph range")
        report = index(args.source, args.part, args.start, args.end)
        rendered = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
        if args.output is None:
            sys.stdout.write(rendered)
        else:
            if args.output.resolve() == args.source.resolve():
                raise ValueError("The index output must differ from the input DOCX")
            with args.output.open("x", encoding="utf-8") as output:
                output.write(rendered)
        return 0
    except (OSError, ValueError, BadZipFile, ET.ParseError) as error:
        print(error, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
