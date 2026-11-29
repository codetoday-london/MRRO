# MRRO

Malta Reprographic Rights Organisation distribution tools.

**The current operating system uses Google Sheets and a workbook-bound Google Apps Script.** The Python calculator and Excel templates remain in this repository for historical reference and separate template work. They are not the entry point for the current annual workflow.

## Start Here

- [Administrator guide](docs/MRRO%20Distribution%20System.md): annual submissions, validation, import, corrections, and payments.
- [Maintainer handover](docs/HANDOVER.md): what the repository contains, what must be supplied privately, known limits, and takeover checks.
- [Apps Script maintenance](apps-script/README.md): the bound script and formula-upgrade procedure.
- [Changelog](CHANGELOG.md): recorded Google Sheets changes and September 2026 checks.

## Current Google Sheets Workflow

The administrator uses an Administrator Master, an administrator template, and separate publisher workbooks. Publishers enter books in their own sheets. The master retains earlier years and calculates publisher and author payments.

1. Set the distributable fund and eligible years in **Settings**. The latest eligible year is the submission year.
2. Register publisher workbook links in **Import status**, with the publisher's Google-account email in column I if the system should manage that person's access.
3. Publishers correct their sheets until **READY TO SUBMIT** and tell the administrator separately. There is no Submit button.
4. Select publisher rows and use **Validate**, then **Import and freeze**. Use **Reopen** followed by **Refresh** for corrections. **Reopen and reset** is a different action that clears the publisher entry area for a new annual cycle.
5. Before using the payment results, check the licence total against the fund and check that publisher and author totals are each half of it.

Deleting an entire book row from **All books** updates the calculations and payment sheets. It does not change the publisher's submission. Refresh can bring a deleted book back unless its source submission is corrected first.

The script is [apps-script/Code.gs](apps-script/Code.gs), bound to the administrator workbook through **Extensions → Apps Script**, not deployed as a web application. Git changes do not automatically update the live workbook. The repository does not contain a complete workbook builder or the private live workbook register. See the handover before attempting restoration or deployment.

## Repository Contents

- `apps-script/`: current administrator automation source and maintenance notes.
- `docs/`: administrator operating guide and maintainer handover.
- `mrro.py`: legacy Excel-to-CSV calculator.
- `spreadsheet template/`: legacy section-based Excel submission format.
- `create_validated_template.py` and `validated_template.py`: separate validated Excel template generator.
- `requirements.txt`: historical Python dependencies, including old pinned versions. These are not needed to use the Google Sheets system.

## Legacy Python Calculator

`mrro.py` reads the old section-based Excel format, prompts for a submission folder and distributable fund, and writes timestamped CSV files for all books, publisher payments, and author payments.

Preserve the original template's publisher-name label, yearly section headings, and column layout. Separate multiple authors with commas. Run only on disposable copies of inputs in a dedicated folder.

This is historical code, not a verified modern installation recipe. It uses older pandas APIs, and its dependency pins have not been validated here on current Python versions or operating systems. The old macOS-only claim is not a verified restriction, and Windows/Linux support is not established either. Review and test compatibility before relying on it. Do not treat its outputs as interchangeable with the current Sheets system without a comparison.

## Separate Validated Excel Template

With XlsxWriter available, generate a workbook with:

```sh
python create_validated_template.py MRRO_submission_template.xlsx
```

This intermediate template validates rows and reports duplicate records and non-empty ISBNs. Its publication-year validation is fixed to **2016–2025**, and it requires positive prices. Those rules are not the current Google Sheets submission rules. `mrro.py` has not been adapted to read this template's explicit year column. Neither file should be presented as a drop-in replacement for the current publisher workbook.

## Access and Private Data

This repository is public, so a new maintainer can read and clone it without an invitation. Repository write access, live Google Drive access, and authority to change publisher permissions are separate decisions. Do not commit live workbook links, publisher emails, payment records, credentials, or private backups here.
