# Word Smoke Test and Recovery

Use a closed scratch DOCX with a uniquely identifiable body paragraph. A single fraction with a superscript exercises both the fraction bar and script placement. Keep the source, paragraph marker, and expected equation number together so the result can be compared against all three. Use a representative page layout when testing tab stops for a manuscript.

## Check the host and session

- Run `check-env --probe-com` with the same Python executable that will run insertion. Verify Python 3.10 or newer, `pywin32`, `lxml`, the Word COM result, and `Equation.DSMT4` registration. A Windows machine may have multiple Python installs with different dependencies. Word COM dispatch and OLE registration establish availability. A successful `native-bridge-mtef` adds evidence that MathType can convert that source into native bytes. The current `replace-docx-ole` command receives MathML or LaTeX and runs its own embedded-editor paste path. It does not consume the generated `.mtef`.
- Check for an existing MathType editing session before running automation. `cleanup-leftovers` force-stops `MathType` and `MathTypeLib` by process name. The insertion command's exception handler can invoke that cleanup even with `--no-cleanup-mathtype`. If the user is editing a formula, wait until the edit is saved and closed before running the probe. Keep unrelated Word and WPS documents out of the cleanup scope.

Offline OLE stream inspection still needs a working `pywin32` in the Python process running the audit. In this test, the same valid DOCX reported `ole_not_compound_storage` without `pywin32` and revealed `Equation Native` when rerun with it. Recheck the inspection interpreter before regenerating a formula for this warning.

## Verify placement after the call

Run the smoke test in Word explicitly. In this example the target is the third top-level body paragraph in the scratch file.

```powershell
$cli = Join-Path $SkillDir 'scripts\mathtype_word_wps.py'
python $cli replace-docx-ole --docx scratch.docx --output candidate.docx --paragraph-index 2 --mathml-file probe.mathml --number '(1)' --backend word
python $cli inspect-docx --docx candidate.docx --paragraph-index 2
```

Check that the target paragraph holds both the exact number and one `Equation.DSMT4` object, with the center tab before the object and the right tab before the number. Verify the `Equation Native` stream and the cached WMF/EMF relationship. If the number is present but `ole_objects=0`, run the whole-body audit and read the JSON `summary` to locate the actual OLE paragraph.

```powershell
python $cli audit-docx-formulas --docx candidate.docx --output-json candidate-audit.json --include-details
```

The audit enumerates top-level body paragraphs containing candidate formula objects. Compare its reported paragraph indexes and text against the expected destinations. An empty target can be absent from the report, and `warning_count=0` can coexist with an object in the wrong paragraph. For a formula inside a table or another nested container, inspect that container directly in `word/document.xml`.

In the initial Word test, index 2 received `(1)` and the tab stops, while index 0 received the OLE object. The CLI printed `backend_used=word` and exited successfully. When exactly one newly inserted, valid OLE run is identifiable in the same document part, move the complete run into the verified target in the scratch candidate. Its relationships still resolve through the same document part. For cross-document recovery, use an isolated formula asset and copy its complete OLE and preview parts with remapped relationships and IDs. Inspect both the original and destination paragraphs again after recovery to catch duplicates or lost text.

## Reopen and check the rendered result

1. Reopen the candidate in the selected Office host and confirm it recognizes the embedded object. Export a PDF in the same host and inspect the equation at readable zoom. For Word, use its PDF export if a LibreOffice-based renderer is unavailable. Compare the visible operators, superscripts, fraction structure, alignment, and number with the source. Check tab-stop positions against the writable width of the current section, including paragraph indents.
2. If the task requires proof of editing, use an extra disposable copy. Open the embedded formula in MathType, make a small structural edit, return the result to Word, save, and reopen. Compare the updated formula and rerun the package check. Opening the document or recognizing the ProgID establishes that Word sees the OLE object. The edit-and-save round trip requires its own check.
3. Close the automation document and verify that the final candidate opens for exclusive read/write access. In the initial Word test, the relocated formula rendered correctly and Word recognized the OLE object. The first test covered placement, native stream, and visual output.
