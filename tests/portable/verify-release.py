"""Opt-in artifact verification; never builds, registers hosts, or changes trust.

New releases require explicit --version, --baseline, --prepackage and
--report-directory. Relative paths are resolved from the repository, not cwd.
The legacy no-argument 0.2.2 paths remain available; reports use exclusive creation.
"""

import argparse
import datetime
import hashlib
import io
import json
import pathlib
import posixpath
import re
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET


ROOT = pathlib.Path(__file__).resolve().parents[2]


def arguments():
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument("--version", default="0.2.2")
    parser.add_argument("--baseline", help="Frozen dist list or candidate baseline JSON")
    parser.add_argument("--prepackage", help="Prepackage hashes and preserved releases JSON")
    parser.add_argument("--report-directory", help="Existing directory for a NEW report")
    args = parser.parse_args()
    if not re.fullmatch(r"(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)", args.version) or any(
        int(part) > 65535 for part in args.version.split(".")
    ):
        parser.error("--version must contain three canonical integers from 0 to 65535")
    if args.version != "0.2.2" and not all(
        [args.baseline, args.prepackage, args.report_directory]
    ):
        parser.error("New versions require --baseline, --prepackage and --report-directory")
    if sys.flags.optimize:
        parser.error("Python optimization disables verification assertions; do not use -O")
    return args


def repository_path(value):
    path = pathlib.Path(value)
    return path if path.is_absolute() else ROOT / path


ARGS = arguments()
VERSION = ARGS.version
MANIFEST_VERSION = "1." + VERSION
NAME = f"OfficeHelper-{VERSION}-win-x64"
ARCHIVE = ROOT / "output/portable" / (NAME + ".zip")
MANIFEST = repository_path(ARGS.baseline or "output/verification/five-gaps-022-dist.json")
PRE = repository_path(ARGS.prepackage or "output/verification/portable-022-prepackage.json")
REPORT_DIRECTORY = repository_path(ARGS.report_directory or "output/verification")
REPORT = REPORT_DIRECTORY / (
    f"portable-{VERSION}-artifact.json" if ARGS.report_directory else "portable-022-artifact.json"
)
assert REPORT_DIRECTORY.is_dir(), "Report directory must already exist"
assert not REPORT.exists() and not REPORT.is_symlink(), "Preserve the existing report"
assert len({p.resolve() for p in [MANIFEST, PRE, ARCHIVE, REPORT]}) == 4, "Input/output paths overlap"
OFFICE_ID = "f5202c69-1f59-4e09-b510-829a3748a31b"
NS = {
    "o": "http://schemas.microsoft.com/office/appforoffice/1.1",
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "we": "http://schemas.microsoft.com/office/webextensions/webextension/2010/11",
    "r": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def sha(data):
    return hashlib.sha256(data).hexdigest()


def inventory(folder):
    assert folder.is_dir() and not folder.is_symlink() and not folder.is_junction(), "Missing or linked directory"
    result = {}
    for path in sorted(folder.rglob("*")):
        assert not path.is_symlink() and not path.is_junction(), "Unexpected link"
        if path.is_file():
            result[path.relative_to(folder).as_posix()] = sha(path.read_bytes())
    return result


def hash_map(value, label):
    assert isinstance(value, dict) and value, "Missing hash map: " + label
    result = {}
    for name, digest in value.items():
        assert isinstance(name, str) and name, "Invalid hash-map path: " + label
        name = name.replace("\\", "/")
        path = pathlib.PurePosixPath(name)
        assert not path.is_absolute() and ".." not in path.parts and ":" not in name
        assert "\x00" not in name and all(part not in ("", ".") for part in name.split("/"))
        assert name.casefold() not in {p.casefold() for p in result}, "Duplicate hash-map path"
        assert isinstance(digest, str) and re.fullmatch(r"[a-fA-F0-9]{64}", digest), "Invalid SHA256"
        result[name] = digest.lower()
    return result


def verify_inputs(expected):
    for name, digest in expected.items():
        path = ROOT / name
        assert path.is_file() and not path.is_symlink() and not path.is_junction(), "Missing or linked input"
        assert sha(path.read_bytes()) == digest, "Frozen input changed: " + name


def verify_preserved(records):
    assert isinstance(records, list) and records, "Missing preserved releases"
    seen = set()
    for record in records:
        assert isinstance(record, dict) and isinstance(record.get("path"), str)
        path = repository_path(record["path"])
        assert path.parent.resolve() == ARCHIVE.parent.resolve(), "Preserved release outside output directory"
        assert re.fullmatch(r"OfficeHelper-(?:\d+\.){2}\d+-win-x64(?:\.zip(?:\.sha256)?)?", path.name)
        assert path.name not in {NAME, NAME + ".zip", NAME + ".zip.sha256"}, "Candidate is not a preserved release"
        assert path.name.casefold() not in seen, "Duplicate preserved release"
        seen.add(path.name.casefold())
        if record.get("type") == "directory":
            assert inventory(path) == hash_map(record.get("files"), "preserved files"), "Old directory changed"
        else:
            assert record.get("type") == "file" and path.is_file() and not path.is_symlink() and not path.is_junction()
            assert isinstance(record.get("bytes"), int) and not isinstance(record["bytes"], bool) and record["bytes"] >= 0
            assert isinstance(record.get("sha256"), str) and re.fullmatch(r"[a-fA-F0-9]{64}", record["sha256"])
            data = path.read_bytes()
            assert len(data) == record["bytes"] and sha(data) == record["sha256"].lower(), "Old file changed"
    existing = {
        path.name.casefold() for path in ARCHIVE.parent.iterdir()
        if re.fullmatch(r"OfficeHelper-(?:\d+\.){2}\d+-win-x64(?:\.zip(?:\.sha256)?)?", path.name)
        and path.name not in {NAME, NAME + ".zip", NAME + ".zip.sha256"}
    }
    assert existing <= seen, "Prepackage snapshot omitted an existing older deliverable"


def safe_content(data, label):
    patterns = [
        r"native-check\.html|__native-report|x-helper-test|OFFICE_HELPER_NATIVE_TEST|native-token",
        r"extended-check\.html|__extended-report|OFFICE_HELPER_EXTENDED_TEST|extended-token",
        r"sourceMappingURL\s*=|[?&]token\s*=",
        r"-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----",
        r"(?:^|[^a-f0-9])[a-f0-9]{48}(?![a-f0-9])",
    ]
    for encoding in ["utf-8", "utf-16-le"]:
        text = data.decode(encoding, errors="ignore")
        assert not any(re.search(p, text, re.I) for p in patterns), (
            "Forbidden diagnostic or private material: " + label
        )


def safe_archive(archive, prefix=None):
    names = archive.namelist()
    assert len(names) == len(set(names)), "Duplicate ZIP entry"
    assert len(names) == len({n.casefold() for n in names}), "Case-colliding ZIP entry"
    for entry in archive.infolist():
        name = entry.filename
        path = pathlib.PurePosixPath(name)
        assert "\\" not in name and ":" not in name and "\x00" not in name
        assert not path.is_absolute() and ".." not in path.parts
        assert (entry.external_attr >> 16) & 0o170000 != 0o120000, "ZIP symlink"
        assert not entry.flag_bits & 1, "Encrypted ZIP entry"
        if prefix:
            assert name.startswith(prefix), "Unexpected ZIP root"
    assert archive.testzip() is None, "ZIP CRC32 failed"


def sample(data, extension):
    with zipfile.ZipFile(io.BytesIO(data)) as nested:
        safe_archive(nested)
        contents = {n: nested.read(n) for n in nested.namelist() if not n.endswith("/")}
    for name, value in contents.items():
        safe_content(value, extension + ":" + name)
        if name.endswith((".xml", ".rels")):
            ET.fromstring(value)
        if name.endswith(".rels"):
            for rel in ET.fromstring(value):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target")
                base = posixpath.dirname(posixpath.dirname(name))
                # OPC relationships may start at the package root with '/'.
                resolved = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
                assert not resolved.startswith("../") and resolved in contents, (
                    "Broken sample relationship: " + name
                )
    refs = []
    for name, value in contents.items():
        if name.endswith("/webextension.xml"):
            refs.extend(ET.fromstring(value).findall("we:reference", NS))
    assert len(refs) == 1
    assert refs[0].get("id") == OFFICE_ID and refs[0].get("version") == MANIFEST_VERSION
    if extension == "docx":
        document = ET.fromstring(contents["word/document.xml"])
        paragraphs = document.findall("w:body/w:p", NS)
        assert len(paragraphs) == 2
        for paragraph in paragraphs:
            spacing = paragraph.find("w:pPr/w:spacing", NS)
            indent = paragraph.find("w:pPr/w:ind", NS)
            assert spacing is not None and indent is not None
            assert spacing.get("{" + NS["w"] + "}line") == "240"
            assert spacing.get("{" + NS["w"] + "}lineRule") == "auto"
            assert indent.get("{" + NS["w"] + "}firstLine") == "0"
        return {"crc32": True, "relationships": True, "paragraphs": 2,
                "line": 240, "lineRule": "auto", "firstLine": 0,
                "embeddedManifestVersion": MANIFEST_VERSION}
    worksheets = [n for n in contents if re.fullmatch(r"xl/worksheets/[^/]+\.xml", n)]
    assert len(worksheets) == 1
    sheet = ET.fromstring(contents[worksheets[0]])
    rows = sheet.findall("s:sheetData/s:row", NS)
    cells = sheet.findall("s:sheetData/s:row/s:c", NS)
    expected = [f"{column}{row}" for row in range(1, 6) for column in "AB"]
    assert len(rows) == 5 and [c.get("r") for c in cells] == expected
    values = [float(c.find("s:v", NS).text) for c in cells if c.find("s:v", NS) is not None]
    assert values == [120, 85, 45.5, 200]
    assert sum(values) == 450.5 and sum(values) / len(values) == 112.625
    dimension = sheet.find("s:dimension", NS)
    assert dimension is None or dimension.get("ref") == "A1:B5"
    return {"crc32": True, "relationships": True, "range": "A1:B5", "rows": 5,
            "cells": 10, "values": values, "sum": sum(values), "average": 112.625,
            "dimensionPresent": dimension is not None, "embeddedManifestVersion": MANIFEST_VERSION}


baseline_bytes = MANIFEST.read_bytes()
prepackage_bytes = PRE.read_bytes()
baseline = json.loads(baseline_bytes.decode("utf-8-sig"))
pre = json.loads(prepackage_bytes.decode("utf-8-sig"))
assert isinstance(pre, dict) and sha(baseline_bytes) == pre["distManifestSha256"]
inputs = {}
if isinstance(baseline, list):
    assert VERSION == "0.2.2", "New versions require a candidate baseline with frozen inputs"
    assert all(isinstance(e, dict) and set(e) >= {"path", "sha256"} for e in baseline)
    assert len({e["path"].replace("\\", "/").casefold() for e in baseline}) == len(baseline)
    expected = hash_map({e["path"]: e["sha256"] for e in baseline}, "dist list")
else:
    assert isinstance(baseline, dict) and baseline.get("schema") == 1
    assert baseline.get("kind") == "portable-candidate-file-baseline"
    assert baseline.get("version") == VERSION and baseline.get("packageName") == NAME
    expected = hash_map(baseline.get("dist"), "baseline dist")
    inputs = hash_map(baseline.get("inputs"), "baseline inputs")
    verify_inputs(inputs)
assert inventory(ROOT / "dist") == expected == hash_map(pre.get("dist"), "prepackage dist"), "Frozen dist mismatch"
if VERSION != "0.2.2":
    assert pre.get("schema") == 1 and pre.get("version") == VERSION, "Prepackage version mismatch"
    assert baseline.get("preservedReleases") == pre.get("preservedReleases"), "Preserved snapshots disagree"
    verify_preserved(pre.get("preservedReleases"))
elif "preservedReleases" in pre:
    verify_preserved(pre["preservedReleases"])
else:
    old = ROOT / "output/portable/OfficeHelper-0.2.1-win-x64"
    assert inventory(old) == hash_map(pre["old021"]["folder"], "old021 files"), "Old directory changed"
    assert sha(pathlib.Path(str(old) + ".zip").read_bytes()) == pre["old021"]["zip"]
    assert sha(pathlib.Path(str(old) + ".zip.sha256").read_bytes()) == pre["old021"]["checksumFile"]
payload = ARCHIVE.read_bytes()
checksum_path = pathlib.Path(str(ARCHIVE) + ".sha256")
checksum_bytes = checksum_path.read_bytes()
checksum = checksum_bytes.decode("utf-8-sig").strip()
assert checksum == sha(payload) + "  " + NAME + ".zip"
with zipfile.ZipFile(io.BytesIO(payload)) as archive:
    safe_archive(archive, NAME + "/")
    files = {n[len(NAME) + 1:]: archive.read(n) for n in archive.namelist() if not n.endswith("/")}
    fixed = {
        "build-info.json", "使用说明.txt", "办公小帮手.exe", "办公小帮手.exe.config",
        "app/certificates.ps1", "app/controller.ps1", "app/helper.ico", "app/server.mjs",
        "app/site-policy.mjs", "manifests/office.xml", "runtime/node.exe",
        "samples/OfficeHelper-Sample.docx", "samples/OfficeHelper-Sample.xlsx",
    }
    scripts = ["server.mjs", "site-policy.mjs", "controller.ps1", "certificates.ps1"]
    if tuple(map(int, VERSION.split("."))) >= (0, 2, 5):
        scripts.extend(["local-office.mjs", "local-office.ps1"])
        fixed.update(["app/local-office.mjs", "app/local-office.ps1"])
    for license_name in ["Node", "react", "react-dom", "scheduler", "lucide-react",
                         "office-addin-dev-settings"]:
        fixed.add("licenses/" + license_name + "-LICENSE.txt")
    fixed.add("licenses/THIRD-PARTY.txt")
    assert set(files) == fixed | {"site/" + n for n in expected}, "Unexpected payload file list"
    assert inventory(ROOT / "output/portable" / NAME) == {n: sha(b) for n, b in files.items()}
    info = json.loads(files["build-info.json"])
    assert info["version"] == VERSION and info["platform"] == "win32-x64"
    if isinstance(baseline, dict):
        runtime = baseline["buildRuntime"]
        assert re.fullmatch(r"[a-fA-F0-9]{64}", runtime["sha256"])
        assert sha(files["runtime/node.exe"]) == runtime["sha256"].lower() and info["node"] == runtime["node"]
        for name, digest in hash_map(baseline.get("licenseInputs"), "license inputs").items():
            assert name.startswith("licenses/") and sha(files[name]) == digest, "License mismatch"
    site_hashes = {f["path"]: f["sha256"] for f in info["siteFiles"]}
    assert len(info["siteFiles"]) == len(site_hashes) == len(expected)
    transforms = []
    for name in expected:
        source = (ROOT / "dist" / name).read_bytes()
        expected_bytes = source
        component = name.split("/")[1] if name.startswith("wps/") else ""
        if component in ["writer", "sheet"] and name.endswith("/ribbon.xml"):
            expected_bytes = source.decode("utf-8").replace("OfficeHelper", "OfficeHelperPortable").replace(
                'label="小帮手"', 'label="小帮手（便携版）"', 1).encode("utf-8")
            transforms.append(name)
        elif component in ["writer", "sheet"] and name.endswith("/manifest.xml"):
            host = "OfficeHelperPortable" + ("Writer" if component == "writer" else "Sheet")
            expected_bytes = ('<?xml version="1.0" encoding="UTF-8"?><JsPlugin><ApiVersion>1.0.0</ApiVersion>'
                              f'<Name>{host}</Name><Description>办公小帮手便携版</Description></JsPlugin>').encode("utf-8")
            transforms.append(name)
        assert files["site/" + name] == expected_bytes, "Site mismatch: " + name
        assert sha(expected_bytes) == site_hashes[name], "Build-info mismatch: " + name
    for name in scripts:
        assert files["app/" + name] == (ROOT / "portable" / name).read_bytes()
    assert files["使用说明.txt"] == (ROOT / "portable/使用说明.txt").read_bytes()
    guide = files["使用说明.txt"].decode("utf-8")
    if VERSION == "0.2.2":
        assert "候选试用" in guide
    else:
        assert f"便携版 {VERSION} · 二阶段本机验证包" in guide
    for name, data in files.items():
        if name.endswith((".js", ".mjs", ".ps1", ".html", ".xml", ".txt", ".json", ".config", ".css", ".svg")):
            safe_content(data, name)
    office = ET.fromstring(files["manifests/office.xml"])
    assert office.find("o:Version", NS).text == MANIFEST_VERSION
    assert office.find("o:Id", NS).text == OFFICE_ID
    locations = [e.get("DefaultValue") for e in office.iter() if e.get("DefaultValue", "").startswith("https:")]
    assert locations and all(v.startswith("https://localhost:18766/") for v in locations)
    assert not re.search(rb"localhost:(3443|5173)\b", files["manifests/office.xml"])
    word = sample(files["samples/OfficeHelper-Sample.docx"], "docx")
    excel = sample(files["samples/OfficeHelper-Sample.xlsx"], "xlsx")
    extraction = pathlib.Path(tempfile.mkdtemp(prefix=f"OfficeHelper-{VERSION}-中文 空格-"))
    archive.extractall(extraction)

assert inventory(ROOT / "dist") == expected, "Frozen dist changed during verification"
verify_inputs(inputs)
if "preservedReleases" in pre:
    verify_preserved(pre["preservedReleases"])
else:
    assert inventory(old) == pre["old021"]["folder"]
    assert sha(pathlib.Path(str(old) + ".zip").read_bytes()) == pre["old021"]["zip"]
    assert sha(pathlib.Path(str(old) + ".zip.sha256").read_bytes()) == pre["old021"]["checksumFile"]
assert MANIFEST.read_bytes() == baseline_bytes and PRE.read_bytes() == prepackage_bytes, "Evidence inputs changed"
assert ARCHIVE.read_bytes() == payload and checksum_path.read_bytes() == checksum_bytes, "Archive changed"
file_hashes = {name: sha(data) for name, data in files.items()}
assert inventory(extraction / NAME) == file_hashes, "Extracted files mismatch"

report = {
    "schema": 1, "kind": "portable-artifact-verification", "version": VERSION,
    "checkedAt": datetime.datetime.now(datetime.timezone.utc).isoformat(),
    "archive": str(ARCHIVE), "bytes": len(payload), "sha256": sha(payload),
    "files": len(files), "crc32": True, "checksumMatches": True,
    "zipPathsSafeAndUnique": True, "folderMatchesZip": True,
    "frozenDistManifest": str(MANIFEST), "frozenDistManifestSha256": sha(MANIFEST.read_bytes()),
    "baseline": str(MANIFEST.resolve()), "baselineSha256": sha(baseline_bytes),
    "prepackage": str(PRE.resolve()), "prepackageSha256": sha(prepackage_bytes),
    "fileHashes": file_hashes, "frozenInputsChecked": bool(inputs),
    "frozenDistMatchesBeforeAndAfter": True, "siteFiles": len(expected),
    "matchingAssets": len([n for n in expected if n.startswith("assets/")]),
    "allowedWpsTransforms": sorted(transforms), "buildInfoHashesMatch": True,
    "excludedDevelopmentAndPrivateMaterial": True,
    "old021Preserved": "old021" in pre or {
        "OfficeHelper-0.2.1-win-x64", "OfficeHelper-0.2.1-win-x64.zip", "OfficeHelper-0.2.1-win-x64.zip.sha256"
    } <= {pathlib.Path(record["path"]).name for record in pre.get("preservedReleases", [])},
    "preservedReleasesUnchanged": True,
    "manifest": {"version": MANIFEST_VERSION, "id": OFFICE_ID, "httpsPort": 18766},
    "word": word, "excel": excel, "buildInfo": info,
    "extractedRoot": str(extraction / NAME),
    "scope": "Candidate trial; no host registration, certificate changes or real Office/WPS launches.",
}
with REPORT.open("x", encoding="utf-8") as stream:
    json.dump(report, stream, indent=2, ensure_ascii=False)
print(json.dumps({k: v for k, v in report.items() if k != "buildInfo"}, indent=2, ensure_ascii=False))
