# Office Repair Studio

A Windows desktop prototype for safe, read-only Office diagnostics and controlled synthetic-file experiments. Built with Python and Tkinter; the interface is in Vietnamese. This public-source variant is based on release 0.7.3 R14, but replaces the private native PowerPoint test asset with a small independently authored OOXML fixture.

## What it does

- Inspect a single explicitly selected XLSX, DOCX or PPTX file using a bounded static package/XML parser. It does not open Office or change the file.
- Batch diagnostics and before/after comparison using synthetic inputs; compare ZIP part bytes and selected Excel cell storage, not business correctness or full semantic integrity.
- Analyze synthetic metadata snapshots for Office, Outlook, OneDrive, Microsoft 365 and Windows; classify synthetic recovery logs.
- Read a limited set of local Windows Office version and service-state metadata. No account inspection, Office activation, registry writes, service changes or cloud queries.
- Recompress generated XLSX/DOCX/PPTX fixtures while checking exact part bytes and ZIP metadata; demonstrate a narrowly scoped manifest correction on a generated XLSX fixture. The missing-workbook counterexample is held, not reconstructed.
- Export new JSON reports without overwriting an existing file. Diagnosis is not repair: an observed result does not establish that a document is error-free, repaired or recoverable.

## Run locally

Use Windows with Python 3.14 or 3.15 and Tkinter installed. No third-party Python packages are required. Run `Launch-Office-Studio.cmd` from the root, or:

```powershell
cd Source
py -3.14 -B office_gui.py
```

Use the bundled examples for the initial evaluation. Confirm the scope before running a check. `Synthetic-Lab-Runs/` holds locally generated test artifacts; these are intentionally excluded from Git. Do not share diagnostic output without reviewing it first.

## Test and limitations

```powershell
cd Source
$env:PYTHONUTF8 = '1'
py -3.14 -B -m unittest discover -s tests -q
```

For this exact public-source variant, the Windows regression suite passed 529/529 tests on Python 3.14 and 529/529 on Python 3.15 (no failures or skips; 1,058 total test executions). These are test executions, not distinct implemented features. The suite uses generated fixtures and controlled mocks. No real user documents, mailboxes, tenants, macros or live repair operations are required. The public PPTX repack fixture is produced deterministically in code, contains six XML parts and no native Office theme/master/template assets. Its package bytes and ZIP metadata can be tested; native PowerPoint openability and rendering are **not verified** for this public profile. Results on deliberately uncompressed fixtures do not predict real-document size savings.

The catalog contains 280 diagnostic/advisory records, not 280 automatic fixes (176 advisory, 58 detect, 18 not yet supported, 16 implemented within their diagnostic scopes, 12 unsupported). Native Office recalculation, recovery, user-file repair and general file fidelity are outside this release scope. See `NOTICE.md` for provenance and exclusions.

## Safety

This is a portfolio prototype, not a replacement for Microsoft Office or a production document recovery service. Do not use generated recovery outputs as customer documents. Preserve originals and backups. The repository contains no private user files and performs no automatic upload or external service calls in the diagnostic workflows. Public technical links in the catalog are references for manual consultation.

## License

MIT for the independently authored project source, documentation and generated fixtures. See `LICENSE` and `NOTICE.md`.
