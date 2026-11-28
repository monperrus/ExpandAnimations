#!/usr/bin/env python3
"""Print the 1-based page number targeted by each internal link annotation of an uncompressed PDF.

Object numbers change between LibreOffice versions, so tests check the page
a link lands on rather than the referenced object number.
"""
from __future__ import annotations

import re
import sys

OBJ = re.compile(rb"(\d+) 0 obj(.*?)endobj", re.S)
REF = re.compile(rb"(\d+) 0 R")


def page_order(objects: dict[int, bytes], node: int) -> list[int]:
    body = objects[node]
    if re.search(rb"/Type\s*/Pages\b", body):
        kids = re.search(rb"/Kids\s*\[(.*?)\]", body, re.S)
        if kids is None:
            sys.exit(f"Pages object {node} has no /Kids")
        return [p for k in REF.findall(kids.group(1)) for p in page_order(objects, int(k))]
    return [node]


def main() -> None:
    data = open(sys.argv[1], "rb").read()
    objects = {int(n): body for n, body in OBJ.findall(data)}
    catalogs = [b for b in objects.values() if re.search(rb"/Type\s*/Catalog\b", b)]
    root = re.search(rb"/Pages\s+(\d+) 0 R", catalogs[0]) if catalogs else None
    if root is None:
        sys.exit("no /Catalog with /Pages found")
    pages = {obj: i + 1 for i, obj in enumerate(page_order(objects, int(root.group(1))))}
    for annot in re.findall(rb"<<[^<>]*/Subtype\s*/Link\b[^<>]*>>", data):
        ref = re.search(rb"/Dest\s*\[\s*(\d+) 0 R", annot)
        if ref:
            print(pages.get(int(ref.group(1)), f"unknown-object-{int(ref.group(1))}"))


if __name__ == "__main__":
    main()
