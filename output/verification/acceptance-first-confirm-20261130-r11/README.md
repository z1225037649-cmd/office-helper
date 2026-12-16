# Word first-confirm and restore — R11

**Status: partial.** Word's task pane preview, apply, restore, Save, and independent reopen were observed for these fixed sample packages. The original frozen verifier remains failed at 16/25 checks (exit code 1). A separate fixed-sample semantic check passed after a narrowly guarded comparison that omits only seven observed `w:p/@w14:paraId` attributes. That supplemental result does not change the original strict result, prove a product-wide rule, or complete Word/S1 acceptance.

## Native sample and actions

The source hash snapshot was rechecked before the first preview; all six relevant source files matched R10. The pane initially showed a network-loading error while the local development server was not listening. After restarting the same frozen development server, the run continued with one preview, one confirmation, and one restore action. The toolbar Save action was used for the applied and restored states.

The sample contained 12 body paragraphs, one table, existing paragraph styles, and tracked-document structures. The applied package contains Heading 1, 2, and 3 on the first three paragraphs. The restored package has the first three paragraphs back in their starting styles. The remaining paragraph styles, texts, tables, section properties, and tracked structure were preserved by the package checks.

Both saved archives were independently opened in new Word windows by their full paths. [`native-reopen-observations.json`](native-reopen-observations.json) records the applied archive in window `467240` and the restored archive in new window `1122432`, distinguished from a pre-existing same-title window. Both titles showed saved status; neither reopen displayed a repair or error dialog. The applied file's navigation showed the three new heading levels plus the existing heading; the restored file's navigation showed only the existing heading. The body, list, table, mixed formatting, comment, table-of-contents sentinel, and cross-reference sentinel were visibly present in both windows. No document content was changed during these observations, and screenshots were not persisted by the capture workflow.

## Original strict result

The unmodified `verify_saved_packages.py` report is [`saved-package-check.json`](saved-package-check.json), with its invocation in [`saved-package-command.json`](saved-package-command.json). It reports **16 true / 9 false of 25 checks**, `passed: false`, and exit code `1`. The failures concern paragraph-content comparisons for the applied/restored documents and `word/footnotes.xml` / `word/endnotes.xml` comparisons. The original strict report and verifier were preserved unchanged.

For identity checks, the original strict verifier SHA-256 is `b5dd37f775412fbfd56b698067dec0599a2754da9b41ac996a51a404813b262d`, the strict report SHA-256 is `ffcd0be3f307c87788fb96c52ebc505bc9e0a04ec5c2729164eeddc665138a2e`, and the strict command record SHA-256 is `15f51f96ece54237925afd75ec06329e2ceeeed4ef1a4d466cc41072493c759b`.

The differences were traced to changed `w14:paraId` values at seven exact paragraph nodes: the first three body paragraphs and the separator and continuation-separator paragraphs in the footnotes and endnotes parts. The supplementary audit confirmed each target exists once, has a valid unique ID, and the current and observed IDs have no external references in the package XML/relationships. The other package differences reported by the strict verifier were not promoted to byte-identity requirements.

## Supplemental semantic result

[`semantic-package-check.json`](semantic-package-check.json) is a second, separate check over the three SHA-bound native packages using Python's standard-library ZIP/XML readers, not the product parser or a host adapter. It removed only `w14:paraId` at the seven explicit paths above for the relevant semantic comparisons; it did not ignore all paragraph IDs, `textId`, arbitrary XML nodes, text, tails, comments, processing instructions, or other attributes. It independently compares paragraphs 4–12 without a paragraph-ID exclusion.

The supplementary run passed **25/25 semantic checks**, **11/11 guards**, and rejected **21/21 in-memory negative cases** at the expected guard. Its script and pre-execution freeze are SHA-256 `0cc3402ff5c4a5490a275c6ec18734ebbc54c9b492f39df0fe83923d8088f602` and `57ba3c99d4dc4b8461f0d9d0f816d18e05224420c6cd1e872c2af9b9652a1382`; the report SHA-256 is `7a2be39b766ee3eb18a0d56d692083c627ba8af86d57123df5470983f034e1a9`, and the recorded command exited `0`. The original strict report still fails.

The supplemental command record SHA-256 is `d923f9b25d46a93e35acb5b25b09c73c71caf8507de2c1a28c512aeb58f9fa5a`; stdout SHA-256 is `8835ed71e81482ab0114df4d6a2d8cd9d15ddfbd6e4ee648a050be4745c6e4c6`, and the empty stderr SHA-256 is `e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855`.

## Independent content-preservation rerun

[`saved-package-content-check.json`](saved-package-content-check.json) is a later, separate rerun of the fixed-sample content comparison. It passed **28/28 checks**, including three executable comparison-rule self-checks: changing `w:p/@w14:paraId` alone is ignored, changing `w:p/@w14:textId` is detected, and changing the same `w14:paraId` attribute on a non-paragraph Word node is detected. The run record and captured output are [`saved-package-content-command.json`](saved-package-content-command.json), [`saved-package-content-stdout.log`](saved-package-content-stdout.log), and [`saved-package-content-stderr.log`](saved-package-content-stderr.log). This result is still limited to the same three fixed packages. It does not replace or alter the historical strict report, which remains **16/25, exit 1**.

The three saved packages are:

| State | File | Bytes | SHA-256 |
| --- | --- | ---: | --- |
| Before | `word-before-first-confirm.docx` | 20,634 | `9aa86f808ede08f64accb05dc151b41b2202175bb98e8b8e398b3b3583ac7504` |
| Applied | `word-applied-native-save.docx` | 21,904 | `9ef622e332750ebd844d38ce538c1bc4e53bd767d98bdd9f5f96fd05cc1c7f44` |
| Restored | `word-restored-native-save.docx` | 21,932 | `a45a7753ea9ac332bba0deedf2fb52968feeb66bfc4ea2d62445e6cab5d110c9` |

## Remaining acceptance

The applied and restored R11 files were independently reopened and the observed visible content matched their intended states. The strict result remains visible as a failed check; the supplemental result and native observations are bounded to these three packages and this fixed sample. Stale selection, unsupported-target rejection, later-edit conflict behavior, other Word boundary cases, WPS, and the remaining phase-one acceptance items are still open.
