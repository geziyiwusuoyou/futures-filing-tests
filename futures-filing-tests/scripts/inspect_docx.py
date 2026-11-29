#!/usr/bin/env python3
"""Read-only DOCX text, tables, picture counts and comments as JSON.

This is an inventory, not an OCR engine, layout renderer or verdict classifier.
Uses only the Python standard library; never writes to the document.
"""
import argparse
import json
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import BadZipFile, ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REVISION_TAGS = {W + n for n in ("ins", "del", "moveFrom", "moveTo")}


def visible_parts(element):
    """Preserve spaces, tabs and line breaks; do not present deleted text as current."""
    pieces = []
    def walk(node):
        if node.tag in (W + "del", W + "moveFrom"):
            return
        if node.tag == W + "t":
            pieces.append(node.text or "")
        elif node.tag == W + "tab":
            pieces.append("\t")
        elif node.tag in (W + "br", W + "cr"):
            pieces.append("\n")
        else:
            for child in node:
                walk(child)
    walk(element)
    return "".join(pieces)


def paragraph(node):
    comment_ids = sorted({n.get(W + "id") for n in node.iter()
                          if n.tag in (W + "commentRangeStart", W + "commentReference")
                          and n.get(W + "id") is not None})
    return {"type": "paragraph", "text": visible_parts(node),
            "pictures": sum(1 for n in node.iter() if n.tag in (W + "drawing", W + "pict")),
            "comment_ids": comment_ids,
            "has_revision": any(n.tag in REVISION_TAGS for n in node.iter())}


def blocks(node):
    result = []
    for child in node:
        if child.tag == W + "p":
            result.append(paragraph(child))
        elif child.tag == W + "tbl":
            result.append(table(child))
        elif child.tag in (W + "sdt", W + "sdtContent", W + "customXml", W + "ins"):
            result.extend(blocks(child))
    return result


def table(node):
    rows = []
    for row in node.findall(W + "tr"):
        cells = []
        for cell in row.findall(W + "tc"):
            cells.append({"blocks": blocks(cell),
                          "grid_span": (cell.find(W + "tcPr/" + W + "gridSpan").get(W + "val")
                                        if cell.find(W + "tcPr/" + W + "gridSpan") is not None else None),
                          "vertical_merge": (cell.find(W + "tcPr/" + W + "vMerge").get(W + "val", "continue")
                                             if cell.find(W + "tcPr/" + W + "vMerge") is not None else None)})
        rows.append(cells)
    return {"type": "table", "rows": rows}


def inspect(path):
    with ZipFile(path) as archive:
        main = ET.fromstring(archive.read("word/document.xml"))
        body = main.find(W + "body")
        if body is None:
            raise ValueError("missing document body")
        comments = []
        if "word/comments.xml" in archive.namelist():
            root = ET.fromstring(archive.read("word/comments.xml"))
            for comment in root.findall(W + "comment"):
                comments.append({"id": comment.get(W + "id"),
                                 "paragraphs": [visible_parts(p) for p in comment.iter(W + "p")]})
        return {"source": str(path), "blocks": blocks(body), "comments": comments,
                "limitations": ["图片内容、浮动对象、页眉页脚及版式需另外检查",
                                "修订内容、嵌套表格和合并单元格需结合原文核对",
                                "提取结果不代表测试判定，可能包含敏感信息"]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("documents", nargs="+", type=Path, help="DOCX 报告路径")
    args = parser.parse_args()
    output = []
    failed = False
    for path in args.documents:
        try:
            output.append(inspect(path))
        except (OSError, BadZipFile, KeyError, ET.ParseError, ValueError) as exc:
            output.append({"source": str(path), "error": str(exc)})
            failed = True
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps(output, ensure_ascii=False, indent=2))
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
