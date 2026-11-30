"""Read-only, parameterized recheck of one archived synthetic cleaning CSV.

Only Python's standard library is used. Inputs are opened for reading; this
script writes no files, never copies the Downloads export, and prints JSON to
stdout. A caller may capture that output into a new evidence directory.
"""

import argparse
import csv
import hashlib
import json
import sys
from datetime import datetime, timezone
from pathlib import Path


EXPECTED_ROWS = 50001
EXPECTED_CHANGES = EXPECTED_ROWS * 2
SOURCE_NAME = "limit-cleaning-log.csv"
SOURCE_HEADER = ["Name", "Note"]
OUTPUT_HEADER = [
    "来源文件", "来源工作表", "来源范围", "原始记录号", "列名", "原值", "新值", "规则"
]
RULE = "去除文本首尾空格"
ARCHIVE_IDENTITY = (
    6778014,
    "d173082b5961729276d3287e77826900930fee50532c819a7f4ab953c80fbbab",
)
FIXTURE_IDENTITY = (
    400018,
    "06dcf387b121e61b847f136839c47bc1580a0b41257df2cfe0e27594bf817779",
)


def identity(path):
    digest = hashlib.sha256()
    prefix = b""
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            if not prefix:
                prefix = block[:3]
            digest.update(block)
    stat = path.stat()
    return {
        "bytes": stat.st_size,
        "sha256": digest.hexdigest(),
        "utf8Bom": prefix == b"\xef\xbb\xbf",
        "mtimeNs": stat.st_mtime_ns,
    }


def matches(value, expected):
    return (value["bytes"], value["sha256"]) == expected


def verify(args):
    started = datetime.now(timezone.utc).isoformat()
    paths = {
        "archive": Path(args.csv),
        "fixture": Path(args.fixture),
        "identities": Path(args.identities),
        "script": Path(__file__),
    }
    before = {name: identity(path) for name, path in paths.items()}
    checks = []

    def check(name, passed, **details):
        checks.append({"id": name, "passed": bool(passed), **details})

    check("archive_original_bytes_and_sha256", matches(before["archive"], ARCHIVE_IDENTITY))
    check("archive_retains_utf8_bom", before["archive"]["utf8Bom"])
    check("fixture_original_bytes_and_sha256", matches(before["fixture"], FIXTURE_IDENTITY))
    manifest = json.loads(paths["identities"].read_text(encoding="utf-8-sig"))
    entries = [entry for entry in manifest["files"] if entry.get("name") == SOURCE_NAME]
    check("fixture_manifest_has_one_named_entry", len(entries) == 1, matches=len(entries))
    entry = entries[0] if len(entries) == 1 else {}
    check(
        "fixture_identity_matches_original_manifest",
        before["fixture"]["bytes"] == entry.get("bytes")
        and before["fixture"]["sha256"] == entry.get("sha256"),
    )

    source_count = 0
    bad_source_count = 0
    with paths["fixture"].open("r", encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream, strict=True)
        source_header = next(reader, None)
        for source_count, row in enumerate(reader, 1):
            if row != [" x ", " y "]:
                bad_source_count += 1
    check("fixture_header_exact", source_header == SOURCE_HEADER)
    check("fixture_data_record_count", source_count == EXPECTED_ROWS, observed=source_count)
    check("fixture_every_record_has_exact_two_original_values", bad_source_count == 0,
          checkedRecords=source_count, mismatches=bad_source_count)

    output_count = 0
    bad_width_count = 0
    bad_output_count = 0
    first_bad_rows = []
    with paths["archive"].open("r", encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream, strict=True)
        output_header = next(reader, None)
        for output_count, row in enumerate(reader, 1):
            record_number = (output_count - 1) // 2 + 1
            column_index = (output_count - 1) % 2
            expected = [
                SOURCE_NAME, "", "", str(record_number), SOURCE_HEADER[column_index],
                (" x ", " y ")[column_index], ("x", "y")[column_index], RULE,
            ]
            if len(row) != len(OUTPUT_HEADER):
                bad_width_count += 1
            if row != expected:
                bad_output_count += 1
                if len(first_bad_rows) < 5:
                    first_bad_rows.append(output_count)
    check("archive_header_exact", output_header == OUTPUT_HEADER)
    check("archive_data_record_count", output_count == EXPECTED_CHANGES, observed=output_count)
    check("archive_every_record_has_eight_columns", bad_width_count == 0,
          checkedRecords=output_count, mismatches=bad_width_count)
    check("archive_every_record_matches_exact_order_and_values", bad_output_count == 0,
          checkedRecords=output_count, mismatches=bad_output_count,
          firstMismatchDataRows=first_bad_rows)

    after = {name: identity(path) for name, path in paths.items()}
    for name in paths:
        check(name + "_unchanged_during_recheck", before[name] == after[name])
    failed = sum(not item["passed"] for item in checks)
    return {
        "passed": failed == 0,
        "startedAtUtc": started,
        "finishedAtUtc": datetime.now(timezone.utc).isoformat(),
        "method": {
            "runtime": sys.version.split()[0],
            "parser": "Python standard-library csv.reader(strict=True)",
            "encoding": "utf-8-sig",
            "coverage": "Every fixture data record and archived CSV data record; no sampling.",
            "productCodeUsed": False,
            "officeUiUsed": False,
            "downloadsFileRead": False,
            "filesWrittenByVerifier": 0,
        },
        "inputArguments": {name: str(path).replace("\\", "/") for name, path in paths.items()},
        "identitiesBefore": before,
        "identitiesAfter": after,
        "observed": {
            "fixtureDataRecords": source_count,
            "archiveDataRecords": output_count,
            "archiveLogicalRecordsIncludingHeader": output_count + (output_header is not None),
        },
        "checks": checks,
        "checkCount": len(checks),
        "failedCheckCount": failed,
        "scope": (
            "New read-only archived-file recheck of the fixed synthetic 50001-record fixture. "
            "Does not rerun or replace the historical Downloads-dependent 34/34 result, "
            "prove native UI behavior, or accept a new release."
        ),
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--csv", required=True, help="Archived cleaning-log CSV to read")
    parser.add_argument("--fixture", required=True, help="Original two-column source CSV to read")
    parser.add_argument("--identities", required=True, help="Original fixture identities JSON to read")
    args = parser.parse_args()
    try:
        report = verify(args)
    except (OSError, ValueError, KeyError, TypeError, csv.Error) as error:
        # Unknown document values and exception messages are never echoed.
        print(json.dumps({"passed": False, "status": "input_unreadable",
                          "errorType": type(error).__name__}, ensure_ascii=False))
        return 2
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
