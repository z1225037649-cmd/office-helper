"""Independent R10 native-save checks; inputs stay unchanged, report is written beside this script."""

import copy
import hashlib
import io
import json
from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

OUT = Path(__file__).resolve().parent
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
VOLATILE = {W + name for name in ("rsidR", "rsidRDefault", "rsidP", "rsidRPr", "rsidSect")}


def parse(data):
    return ET.fromstring(data, parser=ET.XMLParser(target=ET.TreeBuilder(insert_comments=True, insert_pis=True)))


def canonical(element):
    word_owner = isinstance(element.tag, str) and element.tag.startswith(W)
    return (
        element.tag,
        tuple(sorted((k, v) for k, v in element.attrib.items() if not (word_owner and k in VOLATILE))),
        element.text or "",
        tuple(canonical(child) for child in element),
        element.tail or "",
    )


def without_paragraph_styles(element):
    result = copy.deepcopy(element)
    paragraphs = [result] if result.tag == W + "p" else list(result.iter(W + "p"))
    for paragraph in paragraphs:
        property_nodes = paragraph.findall(W + "pPr")
        if len(property_nodes) > 1:
            raise ValueError("Duplicate paragraph properties")
        if not property_nodes:
            continue
        properties = property_nodes[0]
        styles = properties.findall(W + "pStyle")
        if len(styles) > 1:
            raise ValueError("Duplicate paragraph style")
        for style in styles:
            if (
                set(style.attrib) != {W + "val"}
                or not style.get(W + "val")
                or len(style) != 0
                or style.text
                or style.tail
            ):
                raise ValueError("Paragraph style contains content outside its nonempty w:val")
            properties.remove(style)
        if len(properties) == 0 and not properties.attrib and not properties.text:
            if properties.tail:
                raise ValueError("Empty paragraph properties contain a tail")
            paragraph.remove(properties)
    return canonical(result)


def inspect(name):
    path = OUT / name
    data = path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(data)) as package:
        if len(package.namelist()) != len(set(package.namelist())):
            raise ValueError("Duplicate ZIP entry")
        parts = {entry: package.read(entry) for entry in package.namelist()}
    body = parse(parts["word/document.xml"]).find(W + "body")
    if body is None:
        raise ValueError("No Word body")
    paragraphs = list(body.iter(W + "p"))
    return {
        "path": name,
        "bytes": len(data),
        "sha256": hashlib.sha256(data).hexdigest(),
        "packageEntries": len(parts),
        "paragraphTexts": ["".join(t.text or "" for t in p.iter(W + "t")) for p in paragraphs],
        "paragraphStyles": [
            p.find(W + "pPr/" + W + "pStyle").get(W + "val")
            if p.find(W + "pPr/" + W + "pStyle") is not None else None
            for p in paragraphs
        ],
        "counts": {
            local: len(list(body.iter(W + local)))
            for local in ("p", "tbl", "tr", "tc", "sectPr", "bookmarkStart", "bookmarkEnd",
                          "fldChar", "commentRangeStart", "commentRangeEnd", "footnoteReference",
                          "endnoteReference", "hyperlink", "drawing")
        },
    }, body, paragraphs, parts


before, bb, bp, bz = inspect("word-before-first-confirm.docx")
applied, ab, ap, az = inspect("word-applied-native-save.docx")
restored, rb, rp, rz = inspect("word-restored-native-save.docx")
checks = {
    "fixedTwelveParagraphs": len(bp) == len(ap) == len(rp) == 12,
    "firstThreeAppliedHeadings": applied["paragraphStyles"][:3] == ["1", "2", "3"],
    "otherAppliedStylesPreserved": applied["paragraphStyles"][3:] == before["paragraphStyles"][3:],
    "allAppliedTextsPreserved": applied["paragraphTexts"] == before["paragraphTexts"],
    "appliedNonStyleParagraphContentPreserved": len(bp) == len(ap) and all(
        without_paragraph_styles(a) == without_paragraph_styles(b) for a, b in zip(bp, ap)
    ),
    "appliedWholeBodyExceptParagraphStylesPreserved": without_paragraph_styles(bb) == without_paragraph_styles(ab),
    "appliedTrackedStructurePreserved": applied["counts"] == before["counts"],
    "appliedTablesPreserved": [canonical(e) for e in bb.findall(W + "tbl")] ==
                              [canonical(e) for e in ab.findall(W + "tbl")],
    "appliedSectionPropertiesPreserved": [canonical(e) for e in bb.iter(W + "sectPr")] ==
                                         [canonical(e) for e in ab.iter(W + "sectPr")],
    "restoredAllStyles": restored["paragraphStyles"] == before["paragraphStyles"],
    "restoredAllTexts": restored["paragraphTexts"] == before["paragraphTexts"],
    "restoredParagraphContent": len(bp) == len(rp) and all(
        without_paragraph_styles(a) == without_paragraph_styles(b) for a, b in zip(bp, rp)
    ),
    "restoredWholeBodyExceptParagraphStyles": without_paragraph_styles(bb) == without_paragraph_styles(rb),
    "restoredWholeBodyCanonicalOriginPreserved": canonical(bb) == canonical(rb),
    "restoredTrackedStructure": restored["counts"] == before["counts"],
    "restoredTables": [canonical(e) for e in bb.findall(W + "tbl")] ==
                      [canonical(e) for e in rb.findall(W + "tbl")],
    "restoredSectionProperties": [canonical(e) for e in bb.iter(W + "sectPr")] ==
                                 [canonical(e) for e in rb.iter(W + "sectPr")],
    "savedApplyDiffersFromBefore": applied["sha256"] != before["sha256"],
    "savedRestoreDiffersFromApply": restored["sha256"] != applied["sha256"],
}
for part in ("word/comments.xml", "word/footnotes.xml", "word/endnotes.xml"):
    expected = canonical(parse(bz[part])) if part in bz else None
    checks[part + ":applied"] = (canonical(parse(az[part])) if part in az else None) == expected
    checks[part + ":restored"] = (canonical(parse(rz[part])) if part in rz else None) == expected

report = {
    "method": "Python standard-library zipfile/ElementTree; hash and ZIP inspection use one byte snapshot; no product parser, adapter or host reads.",
    "files": [before, applied, restored],
    "checks": checks,
    "passed": all(checks.values()),
    "changedPackageParts": {
        "applied": [n for n in sorted(bz.keys() | az.keys()) if bz.get(n) != az.get(n)],
        "restored": [n for n in sorted(bz.keys() | rz.keys()) if bz.get(n) != rz.get(n)],
    },
    "limitations": [
        "Fixed twelve-paragraph sample only; native UI success and independent reopen are separate observations.",
        "Five known Word rsid attributes are ignored only on Word elements; XML text, tails, comments and PIs remain compared.",
        "Only one direct pPr and one direct pStyle are allowed per paragraph; an omitted pStyle must contain only nonempty w:val, with no text, tail or children. Empty omitted pPr must have no tail.",
        "Restored full body is also compared canonically, retaining original pPr and pStyle presence and content.",
        "ZIP identity, save metadata, styles definitions and add-in package changes are reported, not asserted byte-identical.",
    ],
}
(OUT / "saved-package-check.json").write_text(
    json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
)
print(json.dumps({"passed": report["passed"], "checks": checks}, ensure_ascii=False, indent=2))
raise SystemExit(0 if report["passed"] else 1)
