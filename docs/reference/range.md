# Ranges and formatting

Make targeted edits to the intended cells, preserving unrelated data and layout.
Use CLI help or MCP tool descriptions for current command syntax and inputs.
This guide explains choices that affect the workbook, not the command catalogue.

## Bulk text and formulas

For identifiers, date-like strings, or formula results you want to keep as
text, set `literal_text: true` on MCP `range set-values`, use
`--literal-text true` in the CLI, or pass `literalText: true` in batch JSON.
In CSV files, literal mode preserves whitespace around unquoted fields, including
fields made entirely of spaces. Empty fields remain blank.
Nonempty strings keep their leading zeros, apostrophes, and any initial
`=`. Numbers and Booleans keep their types. Empty strings and null write
blank cells. Literal text supports up to 32,766 UTF-16 code units and cannot
contain NUL. For ordinary writes the limits are 32,767 UTF-16 code units for
text and 8,192 for a formula starting with `=`. Check long entries before
submitting a grid. A single overlong entry or NUL stops the entire grid
before Excel writes it. Use `set-formulas` for formulas.

Pass numbers as JSON numbers, including constants beside formulas. Excel
stores double-precision numbers. The server rejects a number if it would
underflow or round to a different decimal input. This also applies to the
expected and replacement values of a patch. For example, send the account
identifier `"9007199254740993"` as a string with literal mode enabled.
An array or object cannot be used as a single cell value.

When sourcing a CSV file, quote fields whose surrounding spaces matter.
Use JSON for unambiguous strings and typed numbers or Booleans.
Save input files in UTF-8, or include a byte order mark for UTF-16 or UTF-32.
Invalid byte sequences stop the import before writing. Convert older Windows
code pages explicitly and verify accented characters in the result.

Check the destination format before sending formulas or ISO dates. Excel can
silently store them as strings in Text cells (`@`). Both `set-values` and
`set-formulas` reject that combination before writing the grid. For a named
range, pass an empty sheet name and the name as the range address. Check the
resolved sheet and rectangle in the read result.

## Formula preflight

`validate-formulas` checks the actual target rectangle and payload dimensions,
quoted text, parentheses, and local worksheet references without applying the
formulas or requesting calculation. Inspect `validationScope` and
`unverifiedChecks`: a valid result is limited to those checks. It does not compile
the formula or resolve function/UDF availability, external references, defined
names, circular references, or overwrite/write eligibility. The later write still
uses its own destination and overwrite checks.

## Conditional cell edits

Use MCP `range` action `patch-cells` with `patch_options`, or CLI
`range patch-cells --patch-options <json>`, to update a short list of exact
addresses on one worksheet. For example:

```json
{"edits":[{"address":"H27","expected":{"formula":"=F27*G27"},"replacement":{"formula":"=ROUND(F27*G27,2)"}}]}
```

Use `value: null` for a blank. A string under `value` stays literal even if
it starts with `=`. Use the stored A1 formula from the read result for
`expected.formula`. The action writes `replacement.formula` as a scalar.
Excel can show an explicit `@` in the stored formula after the write.
The replacement check accepts Excel's ASCII case changes outside quoted
text and bracketed labels. Read the stored spelling before the next patch.
The expectation and final conflict checks use exact formula text.
Tables, merged cells, spills, legacy arrays, and protected locked cells are
excluded.

A conflict in the initial pass returns before any write. Excel events and
other edits can intervene after that pass, so every write has another
comparison. Inspect `writeReturnedAddresses`, `confirmedAddresses`, and any
`unconfirmedAddress` before retrying. A confirmed address held the requested
content at readback and may already have held it before the patch. The action
operates on the open workbook and does not request a save.

## Finding matching cells

For `range_edit_read` action `find`, a native error carries `excelErrorCode`
alongside its label. A literal `#DIV/0!` or a number equal to the error code
has no such field. An explicit space is a valid search term. In
`range_edit` action `replace`, pass `replace_value: ""` to remove matches.
Omitting the replacement is an error. For CLI values starting with a hyphen,
use the joined form, for example `--find-value=-`.

CLI `range get-special-cells` and MCP `range_read` action `get-special-cells`
find errors, formulas, constants, blanks, or visible cells within the requested
range. Error scans distinguish actual Excel errors from ordinary numbers and
text that resemble error values. When Excel cannot select matching cells, the
command verifies their absence with a whole-range check rather than reading
each cell separately. An unexpected selection or verification failure remains
an error, not an empty result. These checks do not edit cells or request a
refresh.

### How much of a range is visible?

Use `range_read` with `action="get-special-cells"` and `cell_kind="visible"`.
The CLI equivalent is `range get-special-cells --cell-kind visible`.
Overlapping areas count each cell once. The result includes blank cells
and excludes cells in hidden columns, hidden rows and filtered-out rows.
Scrolling a cell out of view does not hide it.

For example, if row 4 and columns D through F are hidden in `A1:N8`,
seven rows and eleven columns remain visible. The result includes a
`cellCount` of 77, the matching `areas` and this `visibility` object.

```json
{
  "state": "mixed",
  "totalCellCount": 112,
  "visibleCellCount": 77,
  "hiddenCellCount": 35,
  "visiblePercent": 68.75
}
```

Use `state` to distinguish `fullyVisible`, `mixed` and `fullyHidden` even
when a displayed percentage rounds to 0 or 100. For the individual row
or column flags, use `range_format_read` with `action="get-visibility"`
and `axis="rows"` or `axis="columns"`.

## Read overlapping ranges

For dimensions, call `get-info` separately for `A1:B2` and `D5:E6`.
The `inspect-cells` action also requires one rectangle per call.
For per-cell formatting, protection or spill details, overlapping areas in a
union or named range return each cell once. In `A1:B2,B2:C3`, the shared
cell `B2` contributes one of the seven results.

## Check what Excel displays

Use MCP action `inspect-cells` in `range_read` or CLI `range inspect-cells`
for a small region where the stored value and formatted result may differ.
For example, a numeric ID may have the value 123 and display as 00123, and a
date may have a numeric serial value. The action reads Excel's current cached
values and display text without recalculating. Display text can vary by locale
and available width. Use a screenshot to judge the visual layout.

An inspection returns each address with its value, formula when applicable,
and displayed text. Blank cells have a null value. Check the text truncation
flags before using a returned
field for an exact comparison. The inspection accepts a single rectangle of
up to 64 cells. Use `get-values-page` for larger data reads.

## Reusable cell styles

Use an existing style when it expresses the requested meaning. A custom cell
style can capture a visible source cell's formatting without changing that cell;
apply it separately to the intended destinations.

Changing a shared custom definition can affect every cell that uses it.
Deleting the style removes its name from existing users, with Excel deciding
what formatting remains. Built-in definitions are inspectable but not editable
through the custom-style lifecycle. Hidden source sheets are not made visible
as a workaround.

## Reusable table and dashboard styles

Table, PivotTable, slicer, and timeline styles share workbook definitions.
Clone a suitable definition when a reusable custom style is requested, then
apply it through the owning object's formatting controls.

These definitions support less formatting than ordinary cells. An unset
element is different from an element with explicit formatting, and Excel can
leave native properties unset after a change. Inspect the actual definition
before assuming that every requested property has been stored.

Custom updates can affect all existing users; deletion can remove their
formatting. Neither is a local change to just the selected report. Saving
remains explicit, and a native failure does not promise rollback.

## Cell protection

Locked cells and hidden formulas are enforced through worksheet protection.
Changing those cell flags alone does not protect the sheet. Formula hiding
affects Excel's UI, not tool inspection or file encryption; it is not secret
storage. See [worksheet protection](worksheet.md#protection-permissions).

## Row and column visibility

Visibility changes affect whole intersecting rows or columns, not just the
selected cells. Disjoint gaps remain unchanged. Hiding preserves stored
dimensions, although native size reads can report zero while hidden.

Excel cannot reliably distinguish manual hiding, filtering, zero size, and
collapsed groups. Filter and outline information provides context, not proof
of the cause. Showing rows does not clear filters or groups; those can hide
them again. Protection is not bypassed.

## Protected writes and copies

Content writes reject occupied direct destinations unless intentional replacement
is authorized. Values, whitespace, zero, false, errors, and formulas displaying
empty text are occupied. The same-value replacement is still an overwrite.
Formatting alone does not make a truly empty cell occupied.

After rejection, correct the destination or clarify unresolved intent. Do not
automatically grant overwrite permission, clear conflicting cells, or repeat
a confirmation when replacement was already requested. Failed inspection does
not establish that a destination is empty.

Copy scope can be larger than its starting address: a single-cell destination
expands to the source size, and larger destinations repeat the paste. Check the
full bounds and the effect of transposing. Copies require unmerged rectangular
areas with compatible dimensions.

Choose a content-only copy when formatting must remain unchanged. Formula
paste can also copy constants and blanks. Formats-only copying preserves
content but can transfer protection and conditional rules; validation-only
copying preserves content and visual formatting. Skipping empty source cells
does not skip formulas that merely display empty text.

Value and formula data must match the destination rectangle. Permission to
replace contents does not bypass sheet protection. Checks do not predict
future spills or Table-generated changes outside the direct destination.
Interactive edits remain possible, and a later Excel error can leave partial
changes. Copying uses Excel's clipboard; saving remains explicit.

## Number formats and layout

Display formatting is not data conversion. A percentage format does not turn
45 into 0.45, and a date format does not convert arbitrary text into dates.
Choose units and formats from the column's meaning, not its magnitude.
See [report formatting](report-formatting.md) for practical examples.

Use US number-format codes. Excel translates display separators for the user's
locale; different separators in a screenshot are not necessarily an error.
Read-back codes may change literal escaping while keeping the same meaning.
Explicit currency symbols remain explicit.

Widen columns when values show `#####`, unless a fixed template layout must
be preserved. Wrapped text may also need row auto-fit. Heading styles do not
necessarily include a colored fill; choose formatting that suits the request.

Inspect stored formatting when maintaining a template, and displayed formatting
when conditional rules affect appearance. A mixed-style range has no single
style: a summary fallback is not proof that every cell uses that style. Use
per-cell inspection when the distinction matters.

Validation replacement can remove the old rule before Excel rejects the new
one. Inspect the resulting rule after failure rather than assuming the previous
validation survived.

## Merging cells

MCP `range_format` action `merge-cells` and CLI `rangeformat merge-cells`
merge one rectangle. Excel keeps the contents of its top-left cell. The
default policy rejects any value or formula in the other cells, including a
formula that displays blank. Set `overwrite_policy` to `allow` in MCP or use
`--overwrite-policy allow` in the CLI when discarding those contents is
intentional. Existing merged areas must fit entirely inside the rectangle.

## Data validation

MCP `range_format` action `validate-range` and CLI `rangeformat validate-range`
replace the target's existing validation rule. Invalid validation types,
comparison operators, and error styles are rejected before removing that rule.
Rules that use the first formula reject it above 255 characters. For a longer
dropdown list, reference a worksheet range or defined name.
Excel must accept the new rule on the first target cell before the operation
removes any rules from a multi-cell range. A later application error can leave a
partially applied replacement.

Explicit `show_input_message: false` / `--show-input-message false` and
`show_error_alert: false` / `--show-error-alert false` disable those messages.
Omitting these settings uses the documented defaults: input messages off,
error alerts on. Blank cells are allowed and list dropdowns are shown by default.
Use `get-validation` to inspect the resulting rule and message settings.

## Formulas and merged cells

Formula notation and cell-address notation are separate. Relative row/column
formulas are interpreted from each destination cell; changing their notation
does not change how target addresses are supplied.

Write a single merged value at the merged area's top-left cell. A grid write
intersecting merged cells can fail; unmerge only when that change is requested,
not as an automatic repair to a template.

## Sort direction and column names

For a descending sort, use `ascending: false`. Omitting `ascending` requests
ascending order. A misspelled field such as `ascendig` rejects the request
before sorting.

| MCP action | Example `sort_columns` | How Excel identifies the column |
|---|---|---|
| `range_edit` → `sort` | `[{"columnIndex":2,"ascending":false}]` | Second column of the selected range |
| `table_column` → `sort-multi` | `[{"columnName":"Priority","ascending":false}]` | Table header |

For CLI `rangeedit sort` or `tablecolumn sort-multi`, pass the JSON array to
`--sort-columns`. Use `sortColumns` inside batch `args`. The item keys stay
the same.

## Ordinary-range and advanced filtering

Use the existing Table's filter when data is already a Table. Ordinary-range
filtering applies to an exact header-and-data rectangle and does not silently
replace a different filter elsewhere on the sheet.

Excel can normalize selected values into comparisons or combined criteria.
Read the actual criteria and visible rows rather than comparing the request's
original spelling with readback. Clearing ordinary criteria retains dropdowns.

Advanced filtering uses worksheet criteria and can filter in place or copy
results. Copied-output protection checks can cover more rows than ultimately
match. Excel does not expose the original advanced-filter criteria for faithful
readback. Clearing that state can affect worksheet-wide row filtering, so
authorize it explicitly rather than silently replacing it with an ordinary filter.

## Native data cleanup

Choose duplicate keys and header handling deliberately. Duplicate removal keeps
the first record for those keys, including blank records, and clears removed
rows within the selection rather than shifting cells below it.

For text-to-columns, protect identifiers, leading zeros, and dates from unwanted
conversion. Excel parses source formula text, not calculated formula results.
Check the full output area, including empty fields. Parsing in place can replace
the source; a separate output can overwrite neighboring data and needs permission
where occupied.

Preflight uses a short-lived, unsaved calculation workbook containing the
requested data, not a saved recovery copy. Native failures do not promise
rollback or bypass protection.

## Find and replace in a single cell

To change every occurrence of `cat` in A1, select A1 and set
`replaceAll` to true. To change only the first occurrence, use false.
Use each of `matchCase`, `matchEntireCell` and `replaceAll` at most once
in `replace_options`. Unknown keys are rejected. Replace examines cell
contents, including formula text. To search comments or choose a search
scope, use `find` and inspect the matches first.
For partial matches in a single cell or a first-only replacement, use
literal text in a string or formula. Escape a literal `*` or `?` with
`~`. For a numeric cell or a wildcard pattern, use `matchEntireCell`
and supply the full replacement. Partial text replacements use Excel's
literal entry prefix, leaving 32,766 UTF-16 code units for the result.

Excel accepts up to 255 UTF-16 code units in a search pattern and
in the replacement text for a multi-cell Replace All. Long cells can
cause Excel to stop midway through a replacement. The server checks
for expansion before writing. If a wildcard could overflow a long cell,
narrow the range or use `matchEntireCell` with the full replacement.

## Native fill and series

Include both the source and at least one destination. For example, to
extend A1 down to A5, select A1:A5. Selecting only A1 for a fill or a
series is rejected before Excel can use a neighboring cell.

Copying a source edge and extending a pattern are different tasks. Pattern
extension includes the source and grows in one direction on the same sheet.
Formats-only extension preserves contents.

Trend fitting can change source values, so treat it as an intentional
replacement. Series safety checks can cover the whole possible destination
even if Excel stops early. Inspect the generated values rather than assuming
a successful call establishes the intended pattern.

## Native formula relationships

Native relationship inspection is not a complete workbook dependency graph.
It can omit cross-sheet and external references, miss dynamic references, or
report only an anchor rather than the effective target. An empty relationship
list does not prove that a cell has no dependencies.

Use the reported coverage and unresolved lookups. Inspection does not parse
formulas to invent missing links, recalculate, open external workbooks, select
cells, or create tracing arrows.

Both `trace-precedents` and `trace-dependents` start with a short report:
3 relationship steps, 50 distinct cells including starting cells, and 256
characters per formula or text value. Starting cells have depth 0. Oversized
starting ranges return only the cells that fit, in native area/row/column
order, with omitted starting cells explicitly flagged.

For a larger report, use MCP `range_read` inputs `max_depth`, `max_nodes`,
and `max_preview_characters`, or CLI `range` flags `--max-depth`,
`--max-nodes`, and `--max-preview-characters`. Allowed ranges are 0-20 steps,
1-1,000 cells, and 1-4,096 characters respectively; there is no unlimited
setting. Depth 0 returns only starting cells. Text limits apply separately to
each formula and string value; numbers and booleans keep their original types.

Check `limits`, `truncation.any`, and `boundaries` before using the report.
`truncation` distinguishes depth, cell-count, starting-cell, and text omissions.
Node fields `formulaTruncated` and `valueTruncated` identify shortened previews;
these are not full formulas or values. Edges refer only to included cells.
Cycles describe the returned edges, so a shortened graph can hide other cycles.
Boundary checks may read native relationships at the selected depth, but do
not add cells beyond it. Once a lookup encounters a cell that cannot fit,
its enumeration stops; later relationships in that lookup may also be absent.
The report does not count all omitted cells or edges.

`coverage.nativeTraversalComplete` is false when graph traversal is cut short
or a native lookup remains unresolved. Shortened text alone does not change
that field. `coverage.workbookComplete` remains false even if no configured
limit is reached: native Excel coverage is still limited.

## Calculation and merged cells

Calculate and read back results when the task depends on newly written formulas.
Writes attempt to restore the previous calculation mode, but restoration can
fail without failing the write. See [calculation guidance](calculation.md).

Newer formula support depends on the Excel session. Using a legacy formula API
does not add modern functions to an older Excel installation, and failures are
not repaired by blindly retrying another notation.

Read cell-error details when formulas fail. Excel cannot always identify the
exact broken sub-reference. Spill inspection reflects current calculated state;
a blocked spill has no established intended output extent. Do not infer that
extent from an error or claim fresh results without calculation.

## Clearing ranges

Choose whether to remove contents, formats, or both. Clearing has no tool-level
undo. Discarding unsaved changes can reverse in-memory edits, but also loses
earlier unsaved work; it is not targeted undo.

## Finding matches

Choose text search for matching text and cell-category discovery for formulas,
errors, truly blank cells, or visible cells. Formulas displaying empty text
are not blanks, and visible-cell discovery excludes hidden rows and columns.

Search can return only part of its cell details while still reporting the exact
total. Check truncation before calling a list complete. Limiting returned
details does not limit the work required to count all matches.

## Links, comments, and names

Removing a hyperlink preserves its cell content. Internal links depend on real
sheet names and cell references.

Threaded comments require a supporting desktop Excel version. Local text and
replies are not Microsoft 365 mentions, assignments, reactions, sharing, or
coauthoring state.

Named ranges can refer to cells, constants, or formulas. Create/update references
use English formula syntax, including decimal points, regardless of regional
settings. Define a cell reference before writing through the name.

For a named range that returns a single cell, check `valueType` for
`ExcelError`. For an array, check `cellErrors` on the read result or list
preview. Suppose a name starts at D8. E8 contains `=1/0` and F8 contains
the text `#DIV/0!`. Both values look alike. Only E8 has an error entry,
with `cellAddress` of `$E$8`, `dataRow` of 1 and `dataColumn` of 2. The
coordinates count from the top left of the named range.

Discovery omits internal and hidden names and can omit large value previews.
To create a hidden name, set `visible: false` in MCP `namedrange` with action
`create`, or use `excelcli namedrange create --visible false`. The default is
visible.

Use MCP `namedrange_read` with action `read` and `metadata_only: true`, or
`excelcli namedrange read --metadata-only true`, to inspect a known name, including
a hidden name. Supply the sheet-qualified name for a sheet-scoped name. The
result includes `visible`, the stored `refersTo` formula and
`resolutionStatus`. A local range reports `areaCount`, including disjoint
ranges. An external range has status `ExternalRange`. If Excel cannot return
a range, the status is `Unavailable`; when Excel reports an error, the
response gives its HRESULT and message and preserves the formula. This mode
does not read cell values. Ordinary reads still require a single rectangular
range to return values. Changing a query parameter does not refresh its load.

Creation first adds the requested name with reference `=0`, then assigns the
requested reference. Invalid names are rejected before that first step completes.
Existing names are rejected before mutation, including surrounding spaces,
optional quotes around a sheet scope, and unqualified names that resolve to a
local name on the workbook's active sheet. Names in different explicit scopes
remain distinct.
If assigning the reference fails, the error reports the remaining name and its
reference when readable. The name is not deleted automatically; inspect it before
retrying, and remove it only if that is intended.

## Dates and reference spelling

Excel date serials are not Unix timestamps or Python ordinals. Check the
workbook's date system before external conversion, including the historical
1900 leap-year exception. Prefer display formatting when only readable dates
are needed.

Use actual worksheet names. In an Excel formula reference, a name with spaces
uses `'Sales Data'!A1`, not backticks.
