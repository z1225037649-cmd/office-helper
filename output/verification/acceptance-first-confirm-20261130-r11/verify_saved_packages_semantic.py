"""Supplemental R11 semantic validation, not an original strict-verifier pass.

The seven observed paragraph IDs are Word-save-derived metadata in this fixed,
SHA-bound sample. Only w:p/@w14:paraId at the seven explicit paths below may be
excluded, after cardinality, validity, uniqueness and package-reference checks.
This is not a global paraId/textId exemption. The original strict result remains
16 true / 9 false, exit 1. Original files and product code are never rewritten.
Negative cases mutate XML in memory and exercise the semantic engine without
raw-hash rejection; the three real input packages remain bound to raw SHA256.
"""

import copy
from datetime import datetime, timezone
import hashlib
import io
import json
from pathlib import Path
import re
import time
import xml.etree.ElementTree as ET
import zipfile

OUT = Path(__file__).resolve().parent
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"
PID = W14 + "paraId"
VOLATILE = {W + name for name in ("rsidR", "rsidRDefault", "rsidP", "rsidRPr", "rsidSect")}
STAGES = ("before", "applied", "restored")
INPUTS = {
    "before": ("word-before-first-confirm.docx", "9aa86f808ede08f64accb05dc151b41b2202175bb98e8b8e398b3b3583ac7504"),
    "applied": ("word-applied-native-save.docx", "9ef622e332750ebd844d38ce538c1bc4e53bd767d98bdd9f5f96fd05cc1c7f44"),
    "restored": ("word-restored-native-save.docx", "a45a7753ea9ac332bba0deedf2fb52968feeb66bfc4ea2d62445e6cab5d110c9"),
}
ORIGINAL_EVIDENCE = {
    "verify_saved_packages.py": "b5dd37f775412fbfd56b698067dec0599a2754da9b41ac996a51a404813b262d",
    "saved-package-check.json": "ffcd0be3f307c87788fb96c52ebc505bc9e0a04ec5c2729164eeddc665138a2e",
    "saved-package-command.json": "15f51f96ece54237925afd75ec06329e2ceeeed4ef1a4d466cc41072493c759b",
}
TARGETS = (
    {"key": "body.p1", "part": "word/document.xml", "index": 1,
     "path": "/w:document/w:body/w:p[1]/@w14:paraId", "observed": ("67622C63", "21483847", "5D8B5CA4")},
    {"key": "body.p2", "part": "word/document.xml", "index": 2,
     "path": "/w:document/w:body/w:p[2]/@w14:paraId", "observed": ("3C4DC0EF", "5FBF2CFD", "5395D627")},
    {"key": "body.p3", "part": "word/document.xml", "index": 3,
     "path": "/w:document/w:body/w:p[3]/@w14:paraId", "observed": ("0DEF6B0B", "60807A7E", "66B70597")},
    {"key": "footnotes.separator", "part": "word/footnotes.xml", "note": "footnote", "id": "-1", "type": "separator",
     "path": "/w:footnotes/w:footnote[@w:type='separator'][@w:id='-1']/w:p/@w14:paraId", "observed": ("40CEC956", "26517917", "7743F2D8")},
    {"key": "footnotes.continuation", "part": "word/footnotes.xml", "note": "footnote", "id": "0", "type": "continuationSeparator",
     "path": "/w:footnotes/w:footnote[@w:type='continuationSeparator'][@w:id='0']/w:p/@w14:paraId", "observed": ("4AA2AC78", "5CE5C03C", "1214862F")},
    {"key": "endnotes.separator", "part": "word/endnotes.xml", "note": "endnote", "id": "-1", "type": "separator",
     "path": "/w:endnotes/w:endnote[@w:type='separator'][@w:id='-1']/w:p/@w14:paraId", "observed": ("110B30D5", "7FB79328", "33310786")},
    {"key": "endnotes.continuation", "part": "word/endnotes.xml", "note": "endnote", "id": "0", "type": "continuationSeparator",
     "path": "/w:endnotes/w:endnote[@w:type='continuationSeparator'][@w:id='0']/w:p/@w14:paraId", "observed": ("1148B41E", "40C29425", "754E5DE9")},
)
KNOWN_IDS = {value for target in TARGETS for value in target["observed"]}
MODERN_COMMENTS = ("word/comments.xml", "word/commentsExtended.xml", "word/commentsIds.xml")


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


def digest(data):
    return hashlib.sha256(data).hexdigest()


def raw_signature(element):
    """No volatile exclusions; used to prove that stripping changes only 7 attrs."""
    return (element.tag, tuple(sorted(element.attrib.items())), element.text,
            tuple(raw_signature(child) for child in element), element.tail)


def resolve_target(trees, target):
    root = trees.get(target["part"])
    if root is None:
        return [], "Part missing"
    if "index" in target:
        bodies = root.findall(W + "body") if root.tag == W + "document" else []
        if len(bodies) != 1:
            return [], "Expected exactly one direct document/body"
        paragraphs = bodies[0].findall(W + "p")
        index = target["index"] - 1
        return (paragraphs[index:index + 1], None)
    expected_root = W + ("footnotes" if target["note"] == "footnote" else "endnotes")
    if root.tag != expected_root:
        return [], "Wrong note root"
    owners = [node for node in root.findall(W + target["note"])
              if node.get(W + "id") == target["id"] and node.get(W + "type") == target["type"]]
    if len(owners) != 1:
        return [], "Expected exactly one note owner; found " + str(len(owners))
    return owners[0].findall(W + "p"), None


def inspection(trees, metadata):
    root = trees["word/document.xml"]
    bodies = root.findall(W + "body")
    if root.tag != W + "document" or len(bodies) != 1:
        raise ValueError("Expected exactly one Word document/body")
    body = bodies[0]
    paragraphs = list(body.iter(W + "p"))
    info = dict(metadata)
    info.update({
        "paragraphTexts": ["".join(t.text or "" for t in p.iter(W + "t")) for p in paragraphs],
        "paragraphStyles": [p.find(W + "pPr/" + W + "pStyle").get(W + "val")
                            if p.find(W + "pPr/" + W + "pStyle") is not None else None for p in paragraphs],
        "counts": {local: len(list(body.iter(W + local))) for local in
                   ("p", "tbl", "tr", "tc", "sectPr", "bookmarkStart", "bookmarkEnd", "fldChar",
                    "commentRangeStart", "commentRangeEnd", "footnoteReference", "endnoteReference", "hyperlink", "drawing")},
    })
    return info, body, paragraphs, trees


def twenty_five_checks(trees_by_stage, metadata):
    before, bb, bp, bz = inspection(trees_by_stage["before"], metadata["before"])
    applied, ab, ap, az = inspection(trees_by_stage["applied"], metadata["applied"])
    restored, rb, rp, rz = inspection(trees_by_stage["restored"], metadata["restored"])
    rules = {
        "fixedTwelveParagraphs": lambda: len(bp) == len(ap) == len(rp) == 12,
        "firstThreeAppliedHeadings": lambda: applied["paragraphStyles"][:3] == ["1", "2", "3"],
        "otherAppliedStylesPreserved": lambda: applied["paragraphStyles"][3:] == before["paragraphStyles"][3:],
        "allAppliedTextsPreserved": lambda: applied["paragraphTexts"] == before["paragraphTexts"],
        "appliedNonStyleParagraphContentPreserved": lambda: len(bp) == len(ap) and all(
            without_paragraph_styles(a) == without_paragraph_styles(b) for a, b in zip(bp, ap)),
        "appliedWholeBodyExceptParagraphStylesPreserved": lambda: without_paragraph_styles(bb) == without_paragraph_styles(ab),
        "appliedTrackedStructurePreserved": lambda: applied["counts"] == before["counts"],
        "appliedTablesPreserved": lambda: [canonical(e) for e in bb.findall(W + "tbl")] == [canonical(e) for e in ab.findall(W + "tbl")],
        "appliedSectionPropertiesPreserved": lambda: [canonical(e) for e in bb.iter(W + "sectPr")] == [canonical(e) for e in ab.iter(W + "sectPr")],
        "restoredAllStyles": lambda: restored["paragraphStyles"] == before["paragraphStyles"],
        "restoredAllTexts": lambda: restored["paragraphTexts"] == before["paragraphTexts"],
        "restoredParagraphContent": lambda: len(bp) == len(rp) and all(
            without_paragraph_styles(a) == without_paragraph_styles(b) for a, b in zip(bp, rp)),
        "restoredWholeBodyExceptParagraphStyles": lambda: without_paragraph_styles(bb) == without_paragraph_styles(rb),
        "restoredWholeBodyCanonicalOriginPreserved": lambda: canonical(bb) == canonical(rb),
        "restoredTrackedStructure": lambda: restored["counts"] == before["counts"],
        "restoredTables": lambda: [canonical(e) for e in bb.findall(W + "tbl")] == [canonical(e) for e in rb.findall(W + "tbl")],
        "restoredSectionProperties": lambda: [canonical(e) for e in bb.iter(W + "sectPr")] == [canonical(e) for e in rb.iter(W + "sectPr")],
        "savedApplyDiffersFromBefore": lambda: applied["sha256"] != before["sha256"],
        "savedRestoreDiffersFromApply": lambda: restored["sha256"] != applied["sha256"],
    }
    for part in ("word/comments.xml", "word/footnotes.xml", "word/endnotes.xml"):
        for stage, parts in (("applied", az), ("restored", rz)):
            rules[part + ":" + stage] = lambda part=part, parts=parts: (
                canonical(parts[part]) if part in parts else None) == (canonical(bz[part]) if part in bz else None)
    checks, errors = {}, {}
    for name, rule in rules.items():
        try:
            checks[name] = bool(rule())
        except (ValueError, KeyError, TypeError) as error:
            checks[name] = False
            errors[name] = type(error).__name__ + ": " + str(error)
    return checks, errors, [before, applied, restored]


def display_name(tag):
    if tag is ET.Comment:
        return "#comment"
    if tag is ET.ProcessingInstruction:
        return "#processing-instruction"
    for namespace, prefix in ((W, "w:"), (W14, "w14:")):
        if isinstance(tag, str) and tag.startswith(namespace):
            return prefix + tag[len(namespace):]
    return str(tag)


def walk(element, path=None):
    path = path or "/" + display_name(element.tag)
    yield element, path
    indices = {}
    for child in element:
        indices[child.tag] = indices.get(child.tag, 0) + 1
        yield from walk(child, path + "/" + display_name(child.tag) + "[" + str(indices[child.tag]) + "]")


def evaluate(parts_by_stage, metadata):
    """Shared engine for real snapshots and memory-only mutations; no hash gate."""
    trees = {stage: {part: parse(data) for part, data in parts.items()
                     if part.lower().endswith((".xml", ".rels"))} for stage, parts in parts_by_stage.items()}
    targets, owners, ids = {}, {}, set(KNOWN_IDS)
    guards = {"sevenExactTargetNodesExistOnce": True, "onlyWordParagraphsOwnExcludedAttributes": True,
              "exactTargetParaIdAttributePresent": True, "targetIdsAreEightHexDigits": True,
              "targetIdsUniqueWithinEachPackage": True}
    for stage in STAGES:
        targets[stage], owners[stage] = [], {}
        stage_ids = []
        for target in TARGETS:
            nodes, error = resolve_target(trees[stage], target)
            single = error is None and len(nodes) == 1
            node = nodes[0] if single else None
            value = node.get(PID) if node is not None else None
            guards["sevenExactTargetNodesExistOnce"] &= single
            guards["onlyWordParagraphsOwnExcludedAttributes"] &= node is not None and node.tag == W + "p"
            guards["exactTargetParaIdAttributePresent"] &= value is not None
            valid = isinstance(value, str) and re.fullmatch(r"[0-9A-Fa-f]{8}", value) is not None
            guards["targetIdsAreEightHexDigits"] &= valid
            targets[stage].append({"key": target["key"], "part": target["part"], "xmlPath": target["path"],
                                   "candidateCount": len(nodes), "resolutionError": error, "value": value, "validEightHex": valid})
            if value:
                upper = value.upper()
                ids.add(upper)
                stage_ids.append(upper)
                owners[stage].setdefault(upper, []).append((target["part"], node))
        guards["targetIdsUniqueWithinEachPackage"] &= len(stage_ids) == len(set(stage_ids)) == 7

    reference_audit = {}
    reference_ok = True
    for stage in STAGES:
        found = {value: [] for value in sorted(ids)}
        for part, tree in trees[stage].items():
            for node, path in walk(tree):
                fields = [("@" + display_name(key), key, value) for key, value in node.attrib.items()]
                fields.extend((("text()", None, node.text), ("tail()", None, node.tail)))
                for field, attribute, value in fields:
                    if not value:
                        continue
                    upper = value.upper()
                    for identifier in found:
                        count = upper.count(identifier)
                        if count:
                            owned = attribute == PID and value.upper() == identifier and any(
                                own_part == part and own_node is node for own_part, own_node in owners[stage].get(identifier, []))
                            found[identifier].append({"part": part, "elementPath": path, "field": field,
                                                      "occurrences": count, "ownExactAttribute": owned})
        rows = []
        for identifier, occurrences in found.items():
            expected = len(owners[stage].get(identifier, []))
            observed = sum(hit["occurrences"] for hit in occurrences)
            valid = observed == expected and all(hit["ownExactAttribute"] for hit in occurrences)
            reference_ok &= valid
            rows.append({"id": identifier, "expectedOwnAttributeOccurrences": expected,
                         "observedOccurrences": observed, "onlyOwnAttribute": valid, "occurrences": occurrences})
        reference_audit[stage] = {"scannedXmlRelsParts": len(trees[stage]), "checkedIdentifiers": len(ids), "identifiers": rows}
    guards["allKnownAndCurrentIdsAppearOnlyInOwnExactAttribute"] = reference_ok

    normalized = copy.deepcopy(trees)
    exclusion_audit = {}
    stripping_ok = True
    for stage in STAGES:
        excluded = []
        for target in TARGETS:
            nodes, error = resolve_target(normalized[stage], target)
            if error is None and len(nodes) == 1 and PID in nodes[0].attrib:
                value = nodes[0].attrib.pop(PID)
                excluded.append({"key": target["key"], "part": target["part"], "xmlPath": target["path"], "value": value})
        restored_clone = copy.deepcopy(normalized[stage])
        for record, target in zip(excluded, TARGETS):
            if record["key"] != target["key"]:
                stripping_ok = False
                continue
            nodes, error = resolve_target(restored_clone, target)
            if error is None and len(nodes) == 1:
                nodes[0].set(PID, record["value"])
            else:
                stripping_ok = False
        identical_after_reinsertion = all(raw_signature(trees[stage][part]) == raw_signature(restored_clone[part])
                                         for part in trees[stage])
        stripping_ok &= len(excluded) == 7 and identical_after_reinsertion
        exclusion_audit[stage] = {"excludedAttributeCount": len(excluded), "onlyExactSevenAttributesChanged": identical_after_reinsertion,
                                  "excludedAttributes": excluded}
    guards["normalizationRemovesOnlySevenExactAttributesPerPackage"] = stripping_ok

    checks, errors, files = twenty_five_checks(normalized, metadata)
    raw_paragraphs = {stage: inspection(trees[stage], metadata[stage])[2] for stage in STAGES}
    guards["paragraphs4Through12CanonicalUnchangedWithoutParaIdExclusion"] = all(
        len(raw_paragraphs[stage]) == 12 and [canonical(p) for p in raw_paragraphs[stage][3:]] ==
        [canonical(p) for p in raw_paragraphs["before"][3:]] for stage in ("applied", "restored"))
    modern_comments = {}
    for part in MODERN_COMMENTS:
        present = all(part in parts_by_stage[stage] for stage in STAGES)
        unchanged = present and all(parts_by_stage[stage][part] == parts_by_stage["before"][part] for stage in STAGES)
        guards[part + ":presentAndByteIdenticalAllStages"] = unchanged
        modern_comments[part] = {"presentAllStages": present, "byteIdenticalAllStages": unchanged,
                                 "sha256": {stage: digest(parts_by_stage[stage][part]) if part in parts_by_stage[stage] else None for stage in STAGES}}
    return {"passed": all(checks.values()) and all(guards.values()), "checks": checks, "guards": guards,
            "checkErrors": errors, "files": files, "targetAudit": targets, "exclusionAudit": exclusion_audit,
            "referenceAudit": reference_audit, "modernComments": modern_comments}


def edit_part(packages, stage, part, mutation):
    tree = parse(packages[stage][part])
    mutation(tree)
    packages[stage][part] = ET.tostring(tree, encoding="utf-8", xml_declaration=True)


def negative_cases(parts_by_stage, metadata):
    """Mutations share the exact same engine; raw hashes are deliberately not a gate."""
    doc = "word/document.xml"
    cases = []

    def add(name, mutation, domain, must_keep_all_twenty_five=False):
        packages = {stage: dict(parts) for stage, parts in parts_by_stage.items()}
        mutation(packages)
        result = evaluate(packages, metadata)
        group, key = domain
        expected_failure = result[group][key] is False
        checks_preserved = all(result["checks"].values())
        cases.append({"name": name, "passed": not result["passed"] and expected_failure and
                      (checks_preserved if must_keep_all_twenty_five else True), "semanticEngineAccepted": result["passed"],
                      "expectedFailure": group + "." + key, "expectedFailureObserved": expected_failure,
                      "allTwentyFiveRulesStillPass": checks_preserved,
                      "failedChecks": [key for key, value in result["checks"].items() if not value],
                      "failedGuards": [key for key, value in result["guards"].items() if not value], "checkErrors": result["checkErrors"]})

    def doc_edit(operation):
        return lambda packages: edit_part(packages, "applied", doc, lambda root: operation(root.find(W + "body")))

    def p(body, index=0):
        return body.findall(W + "p")[index]

    body_rule = ("checks", "appliedWholeBodyExceptParagraphStylesPreserved")
    add("extra_paragraph_4_paraId_change", doc_edit(lambda body: p(body, 3).set(PID, "13579BDF")),
        ("guards", "paragraphs4Through12CanonicalUnchangedWithoutParaIdExclusion"))
    add("target_textId_is_not_exempt", doc_edit(lambda body: p(body).set(W14 + "textId", "13579BDF")), body_rule)
    add("business_xml_space_attribute_change", doc_edit(lambda body: next(p(body).iter(W + "t")).set(
        "{http://www.w3.org/XML/1998/namespace}space", "preserve")), body_rule)
    add("business_text_change", doc_edit(lambda body: setattr(next(p(body).iter(W + "t")), "text", "NEGATIVE_CONTENT")), body_rule)
    add("business_tail_change", doc_edit(lambda body: setattr(p(body)[-1], "tail", "NEGATIVE_TAIL")), body_rule)
    add("unlisted_word_rsid_attribute_is_not_exempt", doc_edit(lambda body: p(body).set(W + "rsidDel", "13579BDF")), body_rule)

    def duplicate_target(packages):
        edit_part(packages, "applied", "word/footnotes.xml", lambda root: root.append(copy.deepcopy(root.findall(W + "footnote")[0])))

    add("duplicate_target_note_owner", duplicate_target, ("guards", "sevenExactTargetNodesExistOnce"))

    def new_id_reference(packages, field):
        edit_part(packages, "applied", doc, lambda root: root.find(W + "body").findall(W + "p")[0].set(PID, "13579BDF"))

        def reference(root):
            node = ET.SubElement(root, W + "docVar")
            if field == "attribute":
                node.set(W + "val", "13579bdf")
            elif field == "text":
                node.text = "reference:13579bdf"
            else:
                node.tail = "reference:13579bdf"
        edit_part(packages, "applied", "word/settings.xml", reference)

    for field in ("attribute", "text", "tail"):
        add("new_target_id_referenced_in_other_part_" + field,
            lambda packages, field=field: new_id_reference(packages, field),
            ("guards", "allKnownAndCurrentIdsAppearOnlyInOwnExactAttribute"), True)

    def missing_node(packages):
        edit_part(packages, "applied", "word/footnotes.xml", lambda root: root.remove(root.findall(W + "footnote")[0]))

    add("missing_target_node", missing_node, ("guards", "sevenExactTargetNodesExistOnce"))
    add("missing_target_attribute", doc_edit(lambda body: p(body).attrib.pop(PID)), ("guards", "exactTargetParaIdAttributePresent"))
    add("invalid_target_id", doc_edit(lambda body: p(body).set(PID, "NOT_HEX")), ("guards", "targetIdsAreEightHexDigits"))
    add("duplicate_target_id_within_package", doc_edit(lambda body: p(body, 1).set(PID, p(body).get(PID))),
        ("guards", "targetIdsUniqueWithinEachPackage"))

    def style(body):
        return p(body).find(W + "pPr/" + W + "pStyle")

    add("pStyle_extra_attribute", doc_edit(lambda body: style(body).set(W + "keepNext", "1")), body_rule)
    add("pStyle_extra_text", doc_edit(lambda body: setattr(style(body), "text", "EXTRA")), body_rule)
    add("pStyle_extra_tail", doc_edit(lambda body: setattr(style(body), "tail", "EXTRA")), body_rule)
    add("pStyle_extra_child", doc_edit(lambda body: ET.SubElement(style(body), W + "b")), body_rule)
    add("pStyle_duplicate", doc_edit(lambda body: p(body).find(W + "pPr").append(copy.deepcopy(style(body)))), body_rule)
    add("pPr_duplicate", doc_edit(lambda body: p(body).append(copy.deepcopy(p(body).find(W + "pPr")))), body_rule)
    add("empty_removed_pPr_extra_tail", doc_edit(lambda body: setattr(p(body).find(W + "pPr"), "tail", "EXTRA")), body_rule)
    return cases


def count_checks(checks):
    return {"total": len(checks), "true": sum(value is True for value in checks.values()),
            "false": sum(value is False for value in checks.values())}


def main():
    started = datetime.now(timezone.utc).isoformat()
    timer = time.monotonic()
    report_path = OUT / "semantic-package-check.json"
    if report_path.exists():
        raise FileExistsError("Supplemental result already exists; refusing to overwrite evidence")
    protected = {name: (OUT / name).read_bytes() for name in ORIGINAL_EVIDENCE}
    raw_inputs = {stage: (OUT / filename).read_bytes() for stage, (filename, _) in INPUTS.items()}
    protected.update({INPUTS[stage][0]: data for stage, data in raw_inputs.items()})
    freeze_bytes = (OUT / "semantic-script-freeze.json").read_bytes()
    freeze = json.loads(freeze_bytes)
    script_data = Path(__file__).read_bytes()
    bindings = {name + ":originalEvidenceSha256": digest(protected[name]) == expected
                for name, expected in ORIGINAL_EVIDENCE.items()}
    for stage, (filename, expected) in INPUTS.items():
        bindings[stage + ":rawDocxSha256"] = digest(raw_inputs[stage]) == expected
    bindings["scriptMatchesPreExecutionFreeze"] = digest(script_data) == freeze["sha256"]
    bindings["preExecutionSelfReviewPassed"] = freeze["selfReview"]["passed"] is True
    if not all(bindings.values()):
        raise ValueError("A frozen input/evidence/script binding failed; no semantic evaluation performed")

    metadata, packages = {}, {}
    for stage, data in raw_inputs.items():
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            names = package.namelist()
            if len(names) != len(set(names)):
                raise ValueError("Duplicate ZIP entry")
            packages[stage] = {name: package.read(name) for name in names}
        metadata[stage] = {"path": INPUTS[stage][0], "bytes": len(data), "sha256": digest(data), "packageEntries": len(names)}

    original_report = json.loads(protected["saved-package-check.json"])
    original_command = json.loads(protected["saved-package-command.json"])
    strict_trees = {stage: {part: parse(data) for part, data in parts.items() if part.lower().endswith((".xml", ".rels"))}
                    for stage, parts in packages.items()}
    strict_checks, strict_errors, _ = twenty_five_checks(strict_trees, metadata)
    original_evidence_checks = {
        "originalReportStillFailed": original_report["passed"] is False,
        "originalReportContains25Checks16True9False": count_checks(original_report["checks"]) == {"total": 25, "true": 16, "false": 9},
        "originalRecordedExitIs1": original_command["exitCode"] == 1,
        "independentStrictRulesReproduceAll25OriginalBooleans": strict_checks == original_report["checks"] and not strict_errors,
        "originalReportRawFilesMatchFrozenInputs": all(
            original_report["files"][index]["sha256"] == metadata[stage]["sha256"] for index, stage in enumerate(STAGES)),
    }
    semantic = evaluate(packages, metadata)
    negatives = negative_cases(packages, metadata)
    unchanged = {name: (OUT / name).read_bytes() == data for name, data in protected.items()}
    unchanged["verify_saved_packages_semantic.py"] = Path(__file__).read_bytes() == script_data
    unchanged["semantic-script-freeze.json"] = (OUT / "semantic-script-freeze.json").read_bytes() == freeze_bytes
    passed = (all(bindings.values()) and all(original_evidence_checks.values()) and semantic["passed"]
              and all(case["passed"] for case in negatives) and all(unchanged.values()))
    report = {
        "kind": "supplemental-fixed-sample-semantic-validation",
        "passed": passed,
        "originalStrictVerifierPassed": False,
        "method": "Independent Python standard-library zipfile/ElementTree, one raw snapshot per input; no product parser or host adapter. Exact 7-path paraId exclusion only; five existing w:rsid exclusions remain limited to Word element owners.",
        "startedAtUtc": started, "finishedAtUtc": datetime.now(timezone.utc).isoformat(),
        "durationSeconds": round(time.monotonic() - timer, 6),
        "script": {"path": Path(__file__).name, "sha256": digest(script_data), "preExecutionFreezeSha256": digest(freeze_bytes)},
        "bindings": bindings,
        "originalEvidence": {"files": {name: {"sha256": digest(data), "unchanged": unchanged[name]} for name, data in protected.items() if name in ORIGINAL_EVIDENCE},
                             "checks": original_evidence_checks, "originalCheckCounts": count_checks(original_report["checks"]),
                             "recordedOriginalExitCode": original_command["exitCode"], "independentStrictChecks": strict_checks},
        "semanticCheckCounts": count_checks(semantic["checks"]),
        "guardCounts": count_checks(semantic["guards"]),
        "negativeCaseCounts": {"total": len(negatives), "rejectedWithExpectedGuard": sum(case["passed"] for case in negatives),
                               "unexpectedlyAcceptedOrWrongGuard": sum(not case["passed"] for case in negatives)},
        "semantic": semantic,
        "negativeCases": {"passed": all(case["passed"] for case in negatives),
                          "method": "Deep-copy part-byte dictionaries; mutate and serialize XML only in memory. Run the same semantic engine without input SHA gating. Reference mutations additionally require all 25 content rules to remain true, proving rejection by the reference guard.",
                          "cases": negatives},
        "protectedFilesUnchanged": unchanged,
        "limitations": [
            "Supplemental result only; original saved-package-check.json remains failed (16 true, 9 false, exit 1).",
            "Only these three SHA-bound native saves and seven listed p/@w14:paraId paths are covered. No global paraId or textId exemption or product behavior change.",
            "No XML node, text, tail, comment, PI, other attribute or unlisted paragraph ID is removed by the additional normalization.",
            "Original 25-rule scope is retained: save metadata, general style definitions and add-in graph package changes are reported rather than asserted byte-identical.",
            "Native UI success and independent reopen remain separate evidence; this script does not automate or claim either.",
        ],
    }
    with report_path.open("x", encoding="utf-8", newline="\n") as stream:
        stream.write(json.dumps(report, ensure_ascii=False, indent=2) + "\n")
    print(json.dumps({"passed": passed, "originalStrictVerifierPassed": False,
                      "originalCheckCounts": report["originalEvidence"]["originalCheckCounts"],
                      "semanticCheckCounts": report["semanticCheckCounts"], "guardCounts": report["guardCounts"],
                      "negativeCaseCounts": report["negativeCaseCounts"], "scriptSha256": digest(script_data),
                      "reportSha256": digest(report_path.read_bytes()), "protectedFilesUnchanged": all(unchanged.values())}, indent=2))
    return 0 if passed else 1


if __name__ == "__main__":
    raise SystemExit(main())
