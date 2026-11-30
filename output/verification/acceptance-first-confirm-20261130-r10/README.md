# Word first-confirm and restore — R10

**Status: partial; disk-save and independent-reopen acceptance not demonstrated.** This round confirms that the normal Word task pane previewed and applied heading styles, and that its restore action returned the three targeted paragraphs to their starting style state in the visible document. The two archived Ctrl+S attempts are byte-identical to the before file, so they do not establish that either state was saved to disk. This fixed sample is not a full Word or S1 acceptance result.

## Native sample and actions

The run used a fresh native Word copy from the R10 source, normalized before the first task-pane preview. The package contained 12 body paragraphs and one table. The first three paragraphs began without explicit paragraph styles; a later existing heading and a unit-specific style were present, alongside ordinary text, a native list, text in a table, a recovery sentinel, mixed formatting, a table-of-contents field sentinel, and a cross-reference sentinel.

In the normal task pane, one preview listed 12 paragraphs: one Heading 1 candidate, one Heading 2 candidate, one Heading 3 candidate, the already-styled heading, the unit-specific style, and two skipped paragraphs. One confirmation succeeded and the pane reported that all three title paragraphs were unified. Navigation showed the three new headings alongside the existing heading. One restore action then succeeded, and navigation returned to the existing heading only. The full UI and disk observation is recorded in [`first-confirm-observation.json`](first-confirm-observation.json); screenshots were not persisted by the capture workflow. These are observations of the open Word document; they do not prove persistence.

After the apply and restore states, Ctrl+S was attempted from pane focus and each resulting archive was captured. Both attempts did not create a saved applied or restored package. The `word-before-first-confirm.docx`, `word-after-apply-ctrl-s-attempt.docx`, and `word-after-restore-ctrl-s-attempt.docx` files are all 20,628 bytes and have SHA-256 `7fac1827791151f3f29ff77d3ab9b768232051215d241fed3793b985cee3e2e3`. The equal hashes show that neither archived attempt contains a saved change relative to the before file. An independent reopen of a changed R10 package was therefore not available; R11 is the subsequent saved-package run.

## Frozen verifier and scope

`verify_saved_packages.py` was frozen for this round at 7,539 bytes, SHA-256 `1610480c78c15e30f683b6544113cd9f7dd3826f92c22a1dfd0173925d505e1f`. It was **not executed** against these files. Its in-memory helper probes rejected 12 malformed paragraph-style cases; those probes do not amount to a package verification or a pass for R10.

The source snapshot taken before the first native preview is recorded in [`source-freeze.json`](source-freeze.json). The UI, save, and restore outcome is recorded in [`first-confirm-observation.json`](first-confirm-observation.json). The normalized before file and the two save-attempt files are retained without modification. The original R10 source document and normalized sample are also retained in this directory.

## Acceptance consequence

R10 supports only the visible apply-and-restore behavior on this fixed sample. A disk-backed apply save, a disk-backed restore save, and reopening the restored file independently were not demonstrated. The frozen verifier must be run against actual saved apply and restore packages before this round can pass its package checks. R11 provides separate saved-package evidence, but does not retroactively change R10's result. Other Word boundary cases and the remaining phase-one acceptance scope are separate and remain open.
