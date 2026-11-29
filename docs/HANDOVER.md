# MRRO Maintainer Handover

Prepared 29 November 2026 for the incoming maintainer. This is a source-based handover, not a fresh audit of the live Google Drive system.

## What You Are Taking Over

MRRO collects book submissions from publishers and calculates distribution payments. The current system is Google Sheets with a bound Google Apps Script. Start with the [administrator guide](MRRO%20Distribution%20System.md), then the [Apps Script notes](../apps-script/README.md) and [changelog](../CHANGELOG.md).

The public repository is sufficient to read the code, but **not sufficient to operate or fully rebuild the live system**. Workbook structure, formulas, validation, formatting, protection, and live sharing also matter. The script expects existing tabs and ranges. There is no complete workbook-creation tool in this repository.

## Arrange These Privately

Ask the outgoing administrator for the verified Administrator Master, administrator template, Publisher Template, relevant publisher workbooks, and a current backup. Confirm which copy is live and which is a disposable test copy. Get the current submission year, eligible years, fund, outstanding submissions, and any manually excluded records.

Arrange approved Google-account access separately. Check the bound Apps Script, its authorisation, workbook ownership, protected ranges, and permission to manage the named publisher's access. A public GitHub link grants none of these. Never transfer credentials or put private workbook links, publisher emails, book/payment data, or backups in this repository. Repository write access is needed only if changes will be pushed directly rather than proposed through a fork.

## Important Behaviour

- **Import and freeze** adds a first current-year submission while retaining earlier years. If a publisher email is recorded in Import status column I, the action changes that person's access to Viewer.
- **Reopen** restores that person's Editor access without clearing submitted or imported books. **Refresh** then replaces that publisher's current-year import and freezes access again.
- **Reopen and reset** restores access and clears the publisher entry area for the annual cycle. It is not the correction workflow.
- A zero-book submission is valid in the Sheets workflow. First-time Refresh is rejected, but Refresh is allowed for a previously imported current-year submission even after its last book row was removed.
- Duplicate ISBNs and titles are checked in **All books**, not on the publisher sheet. Whole-row deletion updates payment formulas. A later Refresh can restore a removed book if it remains in the publisher source.
- Before changing the eligible year range, export both payment lists as the completed year's snapshot. Settings changes immediately affect calculations.

## Evidence and Open Checks

The recorded September 2026 maintenance tests covered varied row deletions and a multi-author add/delete in a disposable full-data copy, with independent publisher and author reconciliation. Source changes were recorded as installed in the master and administrator template. Real publisher reopening was tested in isolation, not with a real publisher. The broader historical acceptance programme remained paused. These records are historical evidence, not proof of the workbook's present contents or permissions.

Check one source/documentation discrepancy before relying on blank or zero retail prices. The administrator guide says they earn no payment. In the repository's `repairCalculations_()` implementation, points are calculated as `(page band + price band) × classification` for eligible years, without an explicit zero-price exclusion. Inspect the installed formulas and confirm the intended rule with the administrator before changing code or issuing results. This handover does not decide the policy or change live calculations.

The Python calculator is historical and uses old dependencies and APIs. The separate Excel template has a fixed 2016–2025 year range and a positive-price rule, and the calculator does not read its new format. Do not merge these three workflows by assumption.

## First Takeover Check

1. Read the operating guide and confirm the actual live workbook identities privately.
2. Compare the installed bound script with the reviewed repository source. Identify workbook-only formulas and protections that are not fully represented in Git.
3. Take a recoverable backup and use a disposable workbook copy with synthetic or appropriately protected test data.
4. Check validation, first import, repeat-import rejection, correction through Reopen and Refresh, zero-book submissions, row deletion, and multi-author splitting. Test reset only on disposable data and sharing only with an explicitly approved test account.
5. Reconcile the licence total to the fund and each payment total to half the fund. Resolve the zero-price discrepancy and inspect manually excluded books before Refresh.
6. Report the checks, remaining limits, and any access needed to the responsible administrator. Agree the operational handover before making live changes.

## Maintenance and Recovery

Edit the reviewed source in Git and update the workbook-bound script separately. A repository merge is not a live deployment. The [Apps Script notes](../apps-script/README.md) describe `upgradePaymentFormulas`, which rewrites calculation and payment tabs. Do not run it merely to inspect the workbook. Confirm the source, back up, test a copy, and verify totals before an authorised live update. Preserve older payment snapshots and unrelated access.

This note does not itself authorise access changes, publisher communications, live imports, resets, deployment, or actual payments. Agree those actions with the responsible administrator.
