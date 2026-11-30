"""Read-only, independent checks of R8 native saves using the Python standard library."""

import copy
import hashlib
import json
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

OUT = Path(__file__).resolve().parent
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
VOLATILE = {W + name for name in ("rsidR", "rsidRDefault", "rsidP", "rsidRPr", "rsidSect")}


def canonical(element):
    return (
        element.tag,
        tuple(sorted((k, v) for k, v in element.attrib.items() if k not in VOLATILE)),
        element.text or "",
        tuple(canonical(child) for child in element),
    )


def inspect(name):
    path = OUT / name
    data = path.read_bytes()
    with zipfile.ZipFile(path) as package:
        parts = {name: package.read(name) for name in package.namelist()}
    body = ET.fromstring(parts["word/document.xml"]).find(W + "body")
    paragraphs = list(body.iter(W + "p"))
    return {
        "path": name,
        "bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
        "packageEntries": len(parts),
        "paragraphTexts": ["".join(p.itertext()) for p in paragraphs],
        "paragraphStyles": [
            (p.find(W + "pPr/" + W + "pStyle").get(W + "val")
             if p.find(W + "pPr/" + W + "pStyle") is not None else None)
            for p in paragraphs
        ],
        "counts": {
            name: len(list(body.iter(W + name)))
            for name in ("p", "tbl", "tr", "tc", "sectPr", "bookmarkStart", "bookmarkEnd",
                         "fldChar", "commentRangeStart", "commentRangeEnd", "footnoteReference",
                         "endnoteReference", "hyperlink", "drawing")
        },
    }, body, paragraphs, parts


def paragraph_without_style(paragraph):
    result = copy.deepcopy(paragraph)
    properties = result.find(W + "pPr")
    if properties is not None:
        for style in list(properties.findall(W + "pStyle")):
            properties.remove(style)
        if len(properties) == 0 and not properties.attrib and not properties.text:
            result.remove(properties)
    return canonical(result)


before, bb, bp, bz = inspect("word-before-first-confirm.docx")
applied, ab, ap, az = inspect("word-applied-native-save.docx")
restored, rb, rp, rz = inspect("word-restored-native-save.docx")
checks = {
    "fixedTwelveParagraphs": len(bp) == len(ap) == len(rp) == 12,
    "firstThreeAppliedHeadings": applied["paragraphStyles"][:3] == ["1", "2", "3"],
    "otherAppliedStylesPreserved": applied["paragraphStyles"][3:] == before["paragraphStyles"][3:],
    "allAppliedTextsPreserved": applied["paragraphTexts"] == before["paragraphTexts"],
    "appliedNonStyleParagraphContentPreserved": len(bp) == len(ap) and all(
        paragraph_without_style(a) == paragraph_without_style(b) for a, b in zip(bp, ap)
    ),
    "appliedTrackedStructurePreserved": applied["counts"] == before["counts"],
    "appliedTablesPreserved": [canonical(e) for e in bb.findall(W + "tbl")] ==
                              [canonical(e) for e in ab.findall(W + "tbl")],
    "appliedSectionPropertiesPreserved": [canonical(e) for e in bb.iter(W + "sectPr")] ==
                                         [canonical(e) for e in ab.iter(W + "sectPr")],
    "restoredAllStyles": restored["paragraphStyles"] == before["paragraphStyles"],
    "restoredAllTexts": restored["paragraphTexts"] == before["paragraphTexts"],
    "restoredParagraphContent": len(bp) == len(rp) and all(
        paragraph_without_style(a) == paragraph_without_style(b) for a, b in zip(bp, rp)
    ),
    "restoredTrackedStructure": restored["counts"] == before["counts"],
    "restoredTables": [canonical(e) for e in bb.findall(W + "tbl")] ==
                      [canonical(e) for e in rb.findall(W + "tbl")],
    "restoredSectionProperties": [canonical(e) for e in bb.iter(W + "sectPr")] ==
                                 [canonical(e) for e in rb.iter(W + "sectPr")],
    "savedApplyDiffersFromBefore": applied["sha256"] != before["sha256"],
    "savedRestoreDiffersFromApply": restored["sha256"] != applied["sha256"],
}
for part in ("word/comments.xml", "word/footnotes.xml", "word/endnotes.xml"):
    expected = canonical(ET.fromstring(bz[part])) if part in bz else None
    checks[part + ":applied"] = (
        canonical(ET.fromstring(az[part])) if part in az else None
    ) == expected
    checks[part + ":restored"] = (
        canonical(ET.fromstring(rz[part])) if part in rz else None
    ) == expected

report = {
    "method": "Python standard-library zipfile/ElementTree; no product parser or adapter.",
    "files": [before, applied, restored],
    "checks": checks,
    "passed": all(checks.values()),
    "changedPackageParts": {
        "applied": [n for n in sorted(bz.keys() | az.keys()) if bz.get(n) != az.get(n)],
        "restored": [n for n in sorted(bz.keys() | rz.keys()) if bz.get(n) != rz.get(n)],
    },
    "limitations": [
        "Fixed twelve-paragraph sample only; native UI observations and reopen are recorded separately.",
        "Word session rsid attributes are ignored in structural comparisons; other content and values are retained.",
        "ZIP identity, save metadata, styles definitions and add-in package changes are reported, not asserted byte-identical.",
    ],
}
(OUT / "saved-package-check.json").write_text(
    json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
)
print(json.dumps({"passed": report["passed"], "checks": checks}, ensure_ascii=False, indent=2))
raise SystemExit(0 if report["passed"] else 1)
