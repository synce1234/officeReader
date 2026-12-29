#!/usr/bin/env python3
"""Makes preset_shapes.txt, the shapes the library draws by name, from presetShapeDefinitions.xml.

The definitions are those of ECMA-376 (Office Open XML), as in Apache POI:
https://github.com/apache/poi/blob/trunk/poi/src/main/resources/org/apache/poi/sl/draw/geom/presetShapeDefinitions.xml

Usage: preset_shapes.py presetShapeDefinitions.xml officeviewer/src/main/resources/com/officeviewer/preset_shapes.txt

Each line is a shape: its name, its adjust values, its guides, and its paths, with tabs between them. A path is its width,
height, fill and stroke ("-" where it does not say), and its commands: M, L, C, Q with points, A with radii and angles, Z.
"""

import sys
import xml.etree.ElementTree as ET

HEADER = """# Shapes of ECMA-376 (Office Open XML), made by scripts/preset_shapes.py from presetShapeDefinitions.xml of Apache POI.
# Copyright The Apache Software Foundation. Licensed under the Apache License, Version 2.0; see THIRD_PARTY_NOTICES.md. Changed: only
# adjust values, guides and paths are kept, in a shorter form.
"""
POINTS = {"moveTo": "M", "lnTo": "L", "cubicBezTo": "C", "quadBezTo": "Q"}


def local(e):
    return e.tag.split("}")[-1]


def child(e, name):
    return next((c for c in e if local(c) == name), None)


def guides(e):
    out = []
    for g in e if e is not None else ():
        if local(g) == "gd":
            formula = " ".join(g.get("fmla").split())
            out.append(g.get("name") + "=" + formula.removeprefix("val "))
    return ";".join(out)


def path(p):
    out = [" ".join(p.get(a, "-") for a in ("w", "h", "fill", "stroke"))]
    for c in p:
        name = local(c)
        if name in POINTS:
            out.append(" ".join([POINTS[name]] + [v for pt in c for v in (pt.get("x"), pt.get("y"))]))
        elif name == "arcTo":
            out.append(" ".join(["A"] + [c.get(a) for a in ("wR", "hR", "stAng", "swAng")]))
        elif name == "close":
            out.append("Z")
        else:
            raise ValueError(name)
    return ",".join(out)


def main():
    source = open(sys.argv[1], "rb").read()
    if b"<!DOCTYPE" in source or b"<!ENTITY" in source:
        raise ValueError("unexpected DTD")
    lines = []
    for shape in sorted(ET.fromstring(source), key=local):
        paths = "|".join(path(p) for p in child(shape, "pathLst"))
        lines.append("\t".join([local(shape), guides(child(shape, "avLst")), guides(child(shape, "gdLst")), paths]))
    with open(sys.argv[2], "w", encoding="ascii", newline="\n") as out:
        out.write(HEADER + "\n".join(lines) + "\n")


if __name__ == "__main__":
    main()
