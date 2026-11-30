"""Independently archive and check the native Excel cleaning-log CSV.

Uses Python's standard library only. No product modules or Office UI are used.
Writes only cleaning-log-100002.csv and cleaning-log-independent-check.json
beside this script. An existing archive is checked, never overwritten.
"""

import csv
import hashlib
import json
import shutil
import sys
from collections import Counter, deque
from datetime import datetime, timezone
from pathlib import Path


EVIDENCE = Path(__file__).resolve().parent
WORKSPACE = EVIDENCE.parents[2]
DOWNLOAD = Path(r"C:\Users\user\Downloads\批量清洗变更记录 (1).csv")
ARCHIVE = EVIDENCE / "cleaning-log-100002.csv"
REPORT = EVIDENCE / "cleaning-log-independent-check.json"
FIXTURE_DIR = WORKSPACE / "output/s1-boundary-r3-limits-20261129"
FIXTURE = FIXTURE_DIR / "limit-cleaning-log.csv"
MANIFEST = FIXTURE_DIR / "identities.json"
EXPECTED_HEADER = [
    "来源文件", "来源工作表", "来源范围", "原始记录号", "列名", "原值", "新值", "规则"
]
EXPECTED_SOURCE_HEADER = ["Name", "Note"]
EXPECTED_RECORDS = 50001
EXPECTED_CHANGES = 100002
EXPECTED_DOWNLOAD_BYTES = 6778014
RULE = "去除文本首尾空格"


def identity(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        prefix = stream.read(3)
        digest.update(prefix)
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    stat = path.stat()
    return {
        "path": str(path.resolve()),
        "bytes": stat.st_size,
        "sha256": digest.hexdigest(),
        "mtimeNs": stat.st_mtime_ns,
        "modifiedAtLocal": datetime.fromtimestamp(stat.st_mtime).astimezone().isoformat(),
        "modifiedAtUtc": datetime.fromtimestamp(stat.st_mtime, timezone.utc).isoformat(),
        "utf8Bom": prefix == b"\xef\xbb\xbf",
    }


def content_equal(left, right):
    return left["bytes"] == right["bytes"] and left["sha256"] == right["sha256"]


checks = []


def check(name, passed, **details):
    checks.append({"id": name, "passed": bool(passed), **details})


started = datetime.now(timezone.utc).isoformat()
download_before = identity(DOWNLOAD)
source_before = identity(FIXTURE)
manifest_before = identity(MANIFEST)
manifest = json.loads(MANIFEST.read_text(encoding="utf-8-sig"))
entries = [entry for entry in manifest["files"] if entry["name"] == FIXTURE.name]
check("fixture_manifest_has_one_entry", len(entries) == 1, matches=len(entries))
expected_fixture = entries[0] if len(entries) == 1 else {}
check(
    "fixture_sha256_matches_manifest",
    source_before["sha256"] == expected_fixture.get("sha256"),
    expected=expected_fixture.get("sha256"), actual=source_before["sha256"],
)
check(
    "fixture_bytes_match_manifest",
    source_before["bytes"] == expected_fixture.get("bytes"),
    expected=expected_fixture.get("bytes"), actual=source_before["bytes"],
)
check(
    "download_has_observed_size",
    download_before["bytes"] == EXPECTED_DOWNLOAD_BYTES,
    expected=EXPECTED_DOWNLOAD_BYTES, actual=download_before["bytes"],
)

archive_created = not ARCHIVE.exists()
if archive_created:
    shutil.copy2(DOWNLOAD, ARCHIVE)
archive_before = identity(ARCHIVE)
check(
    "download_and_archive_sha256_equal",
    download_before["sha256"] == archive_before["sha256"],
    download=download_before["sha256"], archive=archive_before["sha256"],
)
check(
    "download_and_archive_bytes_equal",
    download_before["bytes"] == archive_before["bytes"],
    download=download_before["bytes"], archive=archive_before["bytes"],
)

with FIXTURE.open("r", encoding="utf-8-sig", newline="") as stream:
    reader = csv.reader(stream, strict=True)
    source_header = next(reader, None)
    source_rows = list(reader)
    source_physical_lines = reader.line_num
check("fixture_header_exact", source_header == EXPECTED_SOURCE_HEADER,
      expected=EXPECTED_SOURCE_HEADER, actual=source_header)
check("fixture_has_50001_data_records", len(source_rows) == EXPECTED_RECORDS,
      expected=EXPECTED_RECORDS, actual=len(source_rows))
source_widths = Counter(len(row) for row in source_rows)
check("fixture_every_data_record_has_2_columns", source_widths == {2: EXPECTED_RECORDS},
      columnCountHistogram=dict(source_widths))
bad_source = [index for index, row in enumerate(source_rows, 1) if row != [" x ", " y "]]
check("fixture_every_record_has_expected_values", not bad_source,
      checkedRecords=len(source_rows), mismatchCount=len(bad_source),
      firstMismatchRecords=bad_source[:5])

field_mismatches = Counter()
failure_examples = []
widths = Counter()
record_counts = Counter()
columns = Counter()
source_files = Counter()
worksheets = Counter()
ranges = Counter()
rules = Counter()
first_rows = []
last_rows = deque(maxlen=2)
exact_mismatches = 0
fixture_value_mismatches = 0
data_count = 0
with ARCHIVE.open("r", encoding="utf-8-sig", newline="") as stream:
    reader = csv.reader(stream, strict=True)
    header = next(reader, None)
    for data_count, row in enumerate(reader, 1):
        widths[len(row)] += 1
        record_number = (data_count - 1) // 2 + 1
        column_index = (data_count - 1) % 2
        column_name = EXPECTED_SOURCE_HEADER[column_index]
        original = (" x ", " y ")[column_index]
        cleaned = ("x", "y")[column_index]
        expected = [FIXTURE.name, "", "", str(record_number), column_name,
                    original, cleaned, RULE]
        if len(first_rows) < 2:
            first_rows.append(row)
        last_rows.append(row)
        if row != expected:
            exact_mismatches += 1
            if len(failure_examples) < 5:
                failure_examples.append({"dataRow": data_count, "expected": expected, "actual": row})
        for index, label in enumerate(EXPECTED_HEADER):
            if index >= len(row) or row[index] != expected[index]:
                field_mismatches[label] += 1
        if len(row) == 8:
            source_files[row[0]] += 1
            worksheets[row[1]] += 1
            ranges[row[2]] += 1
            record_counts[row[3]] += 1
            columns[row[4]] += 1
            rules[row[7]] += 1
            if (record_number > len(source_rows)
                    or len(source_rows[record_number - 1]) != 2
                    or row[5] != source_rows[record_number - 1][column_index]):
                fixture_value_mismatches += 1
        else:
            fixture_value_mismatches += 1
    output_physical_lines = reader.line_num

check("output_header_exact", header == EXPECTED_HEADER, expected=EXPECTED_HEADER, actual=header)
check("output_has_100002_data_rows", data_count == EXPECTED_CHANGES,
      expected=EXPECTED_CHANGES, actual=data_count)
check("output_has_100003_logical_rows_including_header", data_count + (header is not None) == 100003,
      expected=100003, actual=data_count + (header is not None))
check("output_every_data_row_has_8_columns", widths == {8: EXPECTED_CHANGES},
      columnCountHistogram=dict(widths))
check("output_every_row_matches_expected_order_and_values", exact_mismatches == 0,
      checkedRows=data_count, mismatchCount=exact_mismatches, firstMismatches=failure_examples)
for label in EXPECTED_HEADER:
    check("output_field_exact_" + label, field_mismatches[label] == 0,
          checkedRows=data_count, mismatchCount=field_mismatches[label])
expected_record_counts = {str(number): 2 for number in range(1, EXPECTED_RECORDS + 1)}
check("output_each_logical_record_1_to_50001_has_exactly_two_changes",
      record_counts == expected_record_counts,
      expectedDistinctRecords=EXPECTED_RECORDS, actualDistinctRecords=len(record_counts),
      minimumChangesPerObservedRecord=min(record_counts.values(), default=0),
      maximumChangesPerObservedRecord=max(record_counts.values(), default=0))
check("output_name_and_note_each_50001_changes",
      columns == {"Name": EXPECTED_RECORDS, "Note": EXPECTED_RECORDS},
      actual=dict(columns))
check("output_original_values_match_source_record_and_column", fixture_value_mismatches == 0,
      checkedRows=data_count, mismatchCount=fixture_value_mismatches)
check("output_only_expected_source_file", source_files == {FIXTURE.name: EXPECTED_CHANGES},
      actual=dict(source_files))
check("output_all_source_worksheets_empty", worksheets == {"": EXPECTED_CHANGES},
      actual=dict(worksheets))
check("output_all_source_ranges_empty", ranges == {"": EXPECTED_CHANGES}, actual=dict(ranges))
check("output_all_rules_are_trim_whitespace", rules == {RULE: EXPECTED_CHANGES}, actual=dict(rules))

download_after = identity(DOWNLOAD)
archive_after = identity(ARCHIVE)
source_after = identity(FIXTURE)
manifest_after = identity(MANIFEST)
for name, before, after in [
    ("download", download_before, download_after),
    ("archive", archive_before, archive_after),
    ("fixture", source_before, source_after),
    ("manifest", manifest_before, manifest_after),
]:
    check(name + "_unchanged_during_verification",
          content_equal(before, after) and before["mtimeNs"] == after["mtimeNs"],
          beforeSha256=before["sha256"], afterSha256=after["sha256"])

passed = all(item["passed"] for item in checks)
result = {
    "passed": passed,
    "startedAtUtc": started,
    "finishedAtUtc": datetime.now(timezone.utc).isoformat(),
    "method": {
        "runtime": sys.version,
        "runtimeExecutable": sys.executable,
        "parser": "Python standard-library csv.reader(strict=True)",
        "encoding": "utf-8-sig",
        "newline": "",
        "coverage": "Every fixture data record and every exported logical CSV data row; no sampling.",
        "productCodeUsed": False,
        "officeUiUsed": False,
        "archiveCreated": archive_created,
    },
    "identities": {
        "download": download_after,
        "archive": archive_after,
        "sourceFixture": source_after,
        "sourceManifest": manifest_after,
        "expectedFixtureManifestEntry": expected_fixture,
        "verificationScript": identity(Path(__file__).resolve()),
    },
    "observed": {
        "sourceHeader": source_header,
        "sourceDataRecords": len(source_rows),
        "sourcePhysicalLines": source_physical_lines,
        "outputHeader": header,
        "outputDataRows": data_count,
        "outputLogicalRowsIncludingHeader": data_count + (header is not None),
        "outputPhysicalLines": output_physical_lines,
        "outputDataColumnCountHistogram": dict(widths),
        "firstTwoDataRows": first_rows,
        "lastTwoDataRows": list(last_rows),
    },
    "checks": checks,
    "checkCount": len(checks),
    "failedCheckCount": sum(not item["passed"] for item in checks),
    "scope": "Independent saved-file acceptance for this fixed 50001-record, two-rule native Excel CSV export. UI behavior is recorded separately by the parent agent.",
}
REPORT.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
print(json.dumps({"passed": passed, "checkCount": len(checks),
                  "failedCheckCount": result["failedCheckCount"],
                  "archiveBytes": archive_after["bytes"],
                  "archiveSha256": archive_after["sha256"],
                  "dataRows": data_count, "report": str(REPORT)}, ensure_ascii=False))
sys.exit(0 if passed else 1)
