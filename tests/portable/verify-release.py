"""Opt-in static verification for an existing WPS-only portable release.

Requires Python 3.12+ and explicit --version, --baseline, --prepackage and
--report-directory. Relative paths are resolved from the repository, not cwd.
Never builds, registers WPS, or starts the packaged runtime. Reports are new files.
"""

import argparse
import datetime
import hashlib
import io
import json
import pathlib
import re
import struct
import sys
import tempfile
import zipfile


ROOT = pathlib.Path(__file__).resolve().parents[2]


def arguments():
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument("--version", required=True, help="WPS-only version, at least 0.3.0")
    parser.add_argument("--baseline", required=True, help="Frozen candidate baseline JSON")
    parser.add_argument("--prepackage", required=True, help="Prepackage hashes and preserved releases JSON")
    parser.add_argument("--report-directory", required=True, help="Existing directory for a NEW report")
    args = parser.parse_args()
    if not re.fullmatch(r"(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)", args.version) or any(
        int(part) > 65535 for part in args.version.split(".")
    ):
        parser.error("--version must contain three canonical integers from 0 to 65535")
    if tuple(map(int, args.version.split("."))) < (0, 3, 0):
        parser.error("This verifier supports WPS-only releases from 0.3.0 onward")
    if sys.version_info < (3, 12):
        parser.error("Python 3.12 or newer is required for Windows junction checks")
    if sys.flags.optimize:
        parser.error("Python optimization disables verification assertions; do not use -O")
    return args


def repository_path(value):
    path = pathlib.Path(value)
    return path if path.is_absolute() else ROOT / path


ARGS = arguments()
VERSION = ARGS.version
NAME = f"OfficeHelper-{VERSION}-win-x64"
ARCHIVE = ROOT / "output/portable" / (NAME + ".zip")
CHECKSUM = pathlib.Path(str(ARCHIVE) + ".sha256")
CANDIDATE = ARCHIVE.parent / NAME
MANIFEST = repository_path(ARGS.baseline)
PRE = repository_path(ARGS.prepackage)
REPORT_DIRECTORY = repository_path(ARGS.report_directory)
REPORT = REPORT_DIRECTORY / f"portable-{VERSION}-artifact.json"
assert REPORT_DIRECTORY.is_dir() and not REPORT_DIRECTORY.is_symlink() and not REPORT_DIRECTORY.is_junction(), "Missing or linked report directory"
assert not REPORT.exists() and not REPORT.is_symlink(), "Preserve the existing report"
assert len({p.resolve() for p in [MANIFEST, PRE, ARCHIVE, CHECKSUM, REPORT]}) == 5, "Input/output paths overlap"
for path in [MANIFEST, PRE, ARCHIVE, CHECKSUM]:
    assert path.is_file() and not path.is_symlink() and not path.is_junction(), "Missing or linked evidence/archive"

SITE_ENTRIES = {"index.html", "favicon.svg"}
for component in ["", "writer/", "sheet/"]:
    SITE_ENTRIES.update("wps/" + component + name for name in ["index.html", "main.js", "ribbon.xml", "manifest.xml"])
REQUIRED_SITE_FILES = SITE_ENTRIES | {"assets/icon-32.png", "assets/icon-64.png"}
SITE_DIRECTORIES = {"assets", "assets/readers", "wps", "wps/writer", "wps/sheet"}
LICENSE_FILES = {
    "licenses/" + name + "-LICENSE.txt"
    for name in ["Node", "react", "react-dom", "scheduler", "lucide-react"]
} | {"licenses/THIRD-PARTY.txt"}
SCRIPTS = ["server.mjs", "site-policy.mjs", "controller.ps1", "local-office.mjs", "local-office.ps1"]
FIXED_FILES = {
    "build-info.json", "使用说明.txt", "Launcher.exe", "Launcher.exe.config",
    "app/helper.ico", "runtime/node.exe",
} | {"app/" + name for name in SCRIPTS} | LICENSE_FILES
QUICK_START_FILE = "快速上手.png"
QUICK_START_SOURCE = ROOT / "docs/office-helper-quick-start.png"
if tuple(map(int, VERSION.split("."))) >= (0, 3, 2):
    FIXED_FILES.add(QUICK_START_FILE)


def sha(data):
    return hashlib.sha256(data).hexdigest()


def portable_ribbon(source, component):
    source_name = {
        "writer": "OfficeHelperWriter",
        "sheet": "OfficeHelperSheet",
    }[component]
    portable_name = source_name.replace("OfficeHelper", "OfficeHelperPortable", 1)
    return source.decode("utf-8").replace(source_name, portable_name).replace(
        'label="小帮手"', 'label="小帮手（便携版）"', 1).encode("utf-8")


def inventory(folder, allowed_directories=None):
    assert folder.is_dir() and not folder.is_symlink() and not folder.is_junction(), "Missing or linked directory"
    result = {}
    for path in sorted(folder.rglob("*")):
        assert not path.is_symlink() and not path.is_junction(), "Unexpected link"
        name = path.relative_to(folder).as_posix()
        if path.is_file():
            assert name.casefold() not in {entry.casefold() for entry in result}, "Case-colliding file"
            result[name] = sha(path.read_bytes())
        else:
            assert path.is_dir(), "Unexpected non-file entry"
            if allowed_directories is not None:
                assert name in allowed_directories, "Unexpected directory: " + name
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


def is_site_path(name):
    if any(not part or part.startswith(".") for part in name.split("/")):
        return False
    if name in SITE_ENTRIES:
        return True
    if re.fullmatch(
        r"assets/readers/(?:ocr-worker\.js|ocr-core\.js|pdf-worker\.js|(?:chi_sim|eng)\.traineddata\.gz|"
        r"(?:jbig2|openjpeg|qcms_bg)\.wasm|[A-Za-z0-9_-]+\.(?:bcmap|pfb|ttf))", name
    ):
        return True
    return bool(
        re.fullmatch(r"assets/[A-Za-z0-9][A-Za-z0-9_.-]*\.(?:js|css|svg|png|woff2)", name)
        and not re.search(
            r"(?:^|[._/-])(?:native-check|diagnostics?|debug|tests?|tokens?|private|secrets?|certificates?)(?:[._-]|$)",
            name, re.I,
        )
    )


def verify_site(expected):
    assert REQUIRED_SITE_FILES <= set(expected), "Missing required WPS site files"
    assert all(is_site_path(name) for name in expected), "Unexpected public site file"
    assert any(re.fullmatch(r"assets/[^/]+\.js", name) for name in expected), "Missing compiled UI bundle"
    assert inventory(ROOT / "dist", SITE_DIRECTORIES) == expected, "Frozen dist mismatch"


def verify_inputs(expected):
    for name, digest in expected.items():
        path = ROOT / name
        assert path.is_file() and not path.is_symlink() and not path.is_junction(), "Missing or linked input"
        assert sha(path.read_bytes()) == digest, "Frozen input changed: " + name


def verify_preserved(records):
    assert isinstance(records, list), "Missing preserved releases list"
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


def safe_archive(archive, prefix):
    names = archive.namelist()
    assert len(names) == len(set(names)), "Duplicate ZIP entry"
    assert len(names) == len({n.casefold() for n in names}), "Case-colliding ZIP entry"
    for entry in archive.infolist():
        name = entry.filename
        assert "\\" not in name and ":" not in name and "\x00" not in name
        path = name[:-1] if entry.is_dir() else name
        assert path and all(part not in ("", ".", "..") for part in path.split("/")), "Noncanonical ZIP path"
        assert (entry.external_attr >> 16) & 0o170000 != 0o120000, "ZIP symlink"
        assert not entry.flag_bits & 1, "Encrypted ZIP entry"
        assert name.startswith(prefix), "Unexpected ZIP root"
    assert archive.testzip() is None, "ZIP CRC32 failed"


baseline_bytes = MANIFEST.read_bytes()
prepackage_bytes = PRE.read_bytes()
baseline = json.loads(baseline_bytes.decode("utf-8-sig"))
pre = json.loads(prepackage_bytes.decode("utf-8-sig"))
assert isinstance(baseline, dict) and baseline.get("schema") == 1
assert baseline.get("kind") == "portable-candidate-file-baseline"
assert baseline.get("version") == VERSION and baseline.get("packageName") == NAME
assert isinstance(pre, dict) and pre.get("schema") == 1 and pre.get("version") == VERSION, "Prepackage version mismatch"
assert sha(baseline_bytes) == pre.get("distManifestSha256"), "Baseline evidence mismatch"
assert json.loads((ROOT / "package.json").read_bytes())["version"] == VERSION, "Repository version mismatch"
expected = hash_map(baseline.get("dist"), "baseline dist")
inputs = hash_map(baseline.get("inputs"), "baseline inputs")
if QUICK_START_FILE in FIXED_FILES:
    assert QUICK_START_SOURCE.relative_to(ROOT).as_posix() in inputs, "Baseline must freeze quick-start image"
verify_inputs(inputs)
assert expected == hash_map(pre.get("dist"), "prepackage dist"), "Prepackage dist mismatch"
verify_site(expected)
assert baseline.get("preservedReleases") == pre.get("preservedReleases"), "Preserved snapshots disagree"
verify_preserved(pre.get("preservedReleases"))
payload = ARCHIVE.read_bytes()
checksum_bytes = CHECKSUM.read_bytes()
assert checksum_bytes == (sha(payload) + "  " + NAME + ".zip\n").encode("utf-8"), "ZIP checksum mismatch"
with zipfile.ZipFile(io.BytesIO(payload)) as archive:
    safe_archive(archive, NAME + "/")
    files = {n[len(NAME) + 1:]: archive.read(n) for n in archive.namelist() if not n.endswith("/")}
    assert set(files) == FIXED_FILES | {"site/" + n for n in expected}, "Unexpected payload file list"
    allowed_directories = {""} | {
        parent.as_posix() for name in files for parent in pathlib.PurePosixPath(name).parents
        if parent.as_posix() != "."
    }
    assert all(n[len(NAME) + 1:-1] in allowed_directories for n in archive.namelist() if n.endswith("/")), "Unexpected ZIP directory"
    file_hashes = {n: sha(b) for n, b in files.items()}
    assert inventory(CANDIDATE, allowed_directories) == file_hashes, "Candidate folder differs from ZIP"
    info = json.loads(files["build-info.json"])
    assert info["version"] == VERSION and info["platform"] == "win32-x64"
    runtime = baseline["buildRuntime"]
    assert isinstance(runtime, dict) and isinstance(runtime.get("sha256"), str)
    assert re.fullmatch(r"[a-fA-F0-9]{64}", runtime["sha256"])
    assert sha(files["runtime/node.exe"]) == runtime["sha256"].lower() and info["node"] == runtime["node"], "Runtime mismatch"
    licenses = hash_map(baseline.get("licenseInputs"), "license inputs")
    assert set(licenses) == LICENSE_FILES, "Incomplete license baseline"
    for name, digest in licenses.items():
        assert files[name].strip() and sha(files[name]) == digest, "License mismatch: " + name
    assert isinstance(info["siteFiles"], list) and all(isinstance(f, dict) for f in info["siteFiles"])
    site_hashes = hash_map({f["path"]: f["sha256"] for f in info["siteFiles"]}, "build-info site files")
    assert len(info["siteFiles"]) == len(site_hashes) == len(expected) and set(site_hashes) == set(expected)
    transforms = []
    for name in expected:
        source = (ROOT / "dist" / name).read_bytes()
        expected_bytes = source
        component = name.split("/")[1] if name.startswith("wps/") else ""
        if component in ["writer", "sheet"] and name.endswith("/ribbon.xml"):
            expected_bytes = portable_ribbon(source, component)
            transforms.append(name)
        elif component in ["writer", "sheet"] and name.endswith("/manifest.xml"):
            host = "OfficeHelperPortable" + ("Writer" if component == "writer" else "Sheet")
            expected_bytes = (
                '<?xml version="1.0" encoding="UTF-8"?><JsPlugin><ApiVersion>1.0.0</ApiVersion>'
                f'<Name>{host}</Name><Description>办公小帮手便携版</Description></JsPlugin>'
            ).encode("utf-8")
            transforms.append(name)
        assert files["site/" + name] == expected_bytes, "Site mismatch: " + name
        assert sha(expected_bytes) == site_hashes[name], "Build-info mismatch: " + name
    for name in SCRIPTS:
        assert files["app/" + name] == (ROOT / "portable" / name).read_bytes(), "Packaged script mismatch: " + name
    assert files["Launcher.exe.config"] == (ROOT / "portable/Launcher.exe.config").read_bytes(), "Launcher configuration mismatch"
    icon = files["site/assets/icon-64.png"]
    assert files["app/helper.ico"] == struct.pack("<HHHBBBBHHII", 0, 1, 1, 64, 64, 0, 0, 1, 32, len(icon), 22) + icon, "Launcher icon mismatch"
    assert files["使用说明.txt"] == (ROOT / "portable/使用说明.txt").read_bytes(), "Guide mismatch"
    guide = files["使用说明.txt"].decode("utf-8")
    assert f"便携版 {VERSION} · WPS 专用版" in guide
    assert "Launcher.exe" in guide and "http://127.0.0.1:18765" in guide
    if QUICK_START_FILE in FIXED_FILES:
        assert QUICK_START_SOURCE.is_file(), "Missing quick-start image source"
        assert files[QUICK_START_FILE] == QUICK_START_SOURCE.read_bytes(), "Quick-start image mismatch"
    for name, data in files.items():
        if name.endswith((".js", ".mjs", ".ps1", ".html", ".xml", ".txt", ".json", ".config", ".css", ".svg")):
            safe_content(data, name)
    extraction = pathlib.Path(tempfile.mkdtemp(prefix=f"OfficeHelper-{VERSION}-中文 空格-"))
    archive.extractall(extraction)

verify_site(expected)
verify_inputs(inputs)
verify_preserved(pre["preservedReleases"])
assert MANIFEST.read_bytes() == baseline_bytes and PRE.read_bytes() == prepackage_bytes, "Evidence inputs changed"
assert ARCHIVE.read_bytes() == payload and CHECKSUM.read_bytes() == checksum_bytes, "Archive changed"
assert inventory(CANDIDATE, allowed_directories) == file_hashes, "Candidate changed during verification"
assert inventory(extraction / NAME, allowed_directories) == file_hashes, "Extracted files mismatch"

report = {
    "schema": 1, "kind": "portable-artifact-verification", "version": VERSION, "productVariant": "wps-only",
    "checkedAt": datetime.datetime.now(datetime.timezone.utc).isoformat(),
    "archive": str(ARCHIVE), "bytes": len(payload), "sha256": sha(payload),
    "files": len(files), "crc32": True, "checksumMatches": True,
    "zipPathsSafeAndUnique": True, "folderMatchesZip": True,
    "frozenDistManifest": str(MANIFEST), "frozenDistManifestSha256": sha(baseline_bytes),
    "baseline": str(MANIFEST.resolve()), "baselineSha256": sha(baseline_bytes),
    "prepackage": str(PRE.resolve()), "prepackageSha256": sha(prepackage_bytes),
    "fileHashes": file_hashes, "frozenInputsChecked": True,
    "frozenDistMatchesBeforeAndAfter": True, "siteFiles": len(expected),
    "matchingAssets": len([n for n in expected if n.startswith("assets/")]),
    "allowedWpsTransforms": sorted(transforms), "buildInfoHashesMatch": True,
    "launcherConfigurationMatches": True, "launcherIconMatches": True, "licenseHashesMatch": True,
    "excludedDevelopmentAndPrivateMaterial": True,
    "preservedReleasesUnchanged": True, "preservedReleaseCount": len(pre["preservedReleases"]),
    "wps": {"writerPluginName": "OfficeHelperPortableWriter", "sheetPluginName": "OfficeHelperPortableSheet"},
    "expectedService": {"protocol": "http", "host": "127.0.0.1", "port": 18765},
    "buildInfo": info, "extractedRoot": str(extraction / NAME),
    "scope": "Static WPS-only package verification; host registration, server runtime and real WPS acceptance remain separate checks.",
}
with REPORT.open("x", encoding="utf-8") as stream:
    json.dump(report, stream, indent=2, ensure_ascii=False)
print(json.dumps({k: v for k, v in report.items() if k != "buildInfo"}, indent=2, ensure_ascii=False))
