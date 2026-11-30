"""Independent ZIP/XML checks of the archived native Word save, without product code."""
import copy
import hashlib
import json
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

ROOT = Path(__file__).resolve().parents[3]
OUT = Path(__file__).resolve().parent
OLD = ROOT / "output/verification/native-heading-merge-carrier-20261129-r4"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def canonical(element):
    return (
        element.tag,
        tuple(sorted(element.attrib.items())),
        element.text or "",
        tuple(canonical(child) for child in element),
    )


def inspect(path):
    data = path.read_bytes()
    with zipfile.ZipFile(path) as package:
        parts = {name: package.read(name) for name in package.namelist()}
    document = ET.fromstring(parts["word/document.xml"])
    body = document.find(W + "body")
    paragraphs = list(body.iter(W + "p"))
    styles = []
    for paragraph in paragraphs:
        style = paragraph.find(W + "pPr/" + W + "pStyle")
        styles.append(style.get(W + "val") if style is not None else None)
    return {
        "path": str(path), "bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
        "packageEntries": len(parts),
        "documentXmlSha256": hashlib.sha256(parts["word/document.xml"]).hexdigest(),
        "paragraphTexts": ["".join(p.itertext()) for p in paragraphs],
        "paragraphStyles": styles,
        "counts": {name: len(list(body.iter(W + name))) for name in
                   ("p", "tbl", "tr", "tc", "sectPr", "bookmarkStart", "bookmarkEnd",
                    "fldChar", "commentRangeStart", "commentRangeEnd", "footnoteReference",
                    "endnoteReference")},
    }, paragraphs, body, parts


before, bp, bb, bz = inspect(OLD / "word-before-apply.docx")
applied, ap, ab, az = inspect(OLD / "word-applied-before-saved-undo.docx")
restored, rp, rb, rz = inspect(OUT / "word-restored-native-save.docx")


def properties_without_style(paragraph):
    properties = paragraph.find(W + "pPr")
    if properties is None:
        return None
    properties = copy.deepcopy(properties)
    for style in list(properties.findall(W + "pStyle")):
        properties.remove(style)
    return canonical(properties)


checks = {
    "savedFileDiffersFromApplied": restored["sha256"] != applied["sha256"],
    "appliedFirstThreeHeadingStyleIds": applied["paragraphStyles"][:3] == ["1", "2", "3"],
    "restoredAllParagraphStylesMatchBefore": restored["paragraphStyles"] == before["paragraphStyles"],
    "restoredParagraphTextsMatchBefore": restored["paragraphTexts"] == before["paragraphTexts"],
    "allTrackedStructureCountsMatchBefore": restored["counts"] == before["counts"],
    "allParagraphPropertiesExceptStylesMatchBefore": all(
        properties_without_style(a) == properties_without_style(b) for a, b in zip(bp, rp)
    ),
    "tablesMatchBeforeExactly": [canonical(x) for x in bb.findall(W + "tbl")] ==
                               [canonical(x) for x in rb.findall(W + "tbl")],
    "sectionPropertiesMatchBeforeExactly": [canonical(x) for x in bb.iter(W + "sectPr")] ==
                                          [canonical(x) for x in rb.iter(W + "sectPr")],
}
part_differences = [name for name in sorted(bz.keys() | rz.keys()) if bz.get(name) != rz.get(name)]
report = {
    "scope": "Independent saved-package checks; native reopen is recorded separately.",
    "method": "Python standard-library zipfile and ElementTree, no product reader or adapter.",
    "files": [before, applied, restored], "checks": checks,
    "passed": all(checks.values()),
    "partsDifferentFromBefore": part_differences,
    "limitation": "Not byte-identical package restoration: save metadata and add-in parts change. Checks cover this fixed 12-paragraph sample only.",
}
(OUT / "word-package-check.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
print(json.dumps({"passed": report["passed"], "checks": checks, "restored": restored}, ensure_ascii=False, indent=2))
