---
"excelmcp": minor
---

Export the configured print areas of up to 32 visible worksheets to one PDF in the order you choose. The export reports page counts by sheet and for the complete file.

Saved print audits now flag broken reference tokens and inconsistent shared formulas and distinguish saved results from a live calculation. The audit never executes user-defined functions.

Compare shared and array formulas and page through large package differences while checking the entire allowlist. Cell comparisons count stored formulas with broken references on matched sheets, including hidden sheets. Structural comparisons also count matching ActiveX binaries and media independently of file names.

Large comparisons can scan up to one million records per input while keeping the per-sheet limit with shared strings at 500,000. Creating a sheet in a structure-protected workbook now explains the permission restriction before Excel attempts to add it.

After a save or export, session listing can wait up to five seconds for an idle Excel session to report readiness. Check canClose before closing.

Inspect a live application with include_application to see accessible VBA procedures, form modules, worksheet protection and top-level button bindings. A selected preview can also show explicit cross-sheet formula references.

Check comparisonFingerprint before joining pages of changes. Saved comparisons now include samples of broken-reference addresses on both sides. Protected worksheet operations report permission failures before making structural changes.
