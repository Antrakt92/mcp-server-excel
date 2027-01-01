using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Attributes;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

/// <summary>
/// Core range operations: get/set values and formulas, copy ranges, clear content, and discover data regions.
/// Use rangeedit for insert/delete/find/sort. Use rangeformat for styling/validation.
/// Use rangelink for hyperlinks and cell protection.
/// Calculation mode and explicit recalculation are handled by calculationmode.
/// Value/formula writes attempt to restore the prior calculation mode; manual mode needs explicit calculation.
/// Restoration can fail without failing the write; use get-settings when subsequent work depends on the mode.
/// Clear actions have no tool-level undo: clear-all removes values, formulas, and formats;
/// clear-contents removes values/formulas; clear-formats removes formats. Check the intended target.
///
/// Content writes and content-writing copies default to reject-nonempty: existing content stops before writing.
/// Use overwritePolicy='allow' only for intentional replacement. A failed inspection stops the write.
/// The check covers direct destinations, not future formula spills or transactional isolation.
/// Use 'clear-contents' (not 'clear-all') to preserve cell formatting when clearing data.
/// set-values preserves existing formatting; use set-number-format after if format change needed.
///
/// DATA FORMAT: values and formulas are 2D JSON arrays representing rows and columns.
/// Example: [[row1col1, row1col2], [row2col1, row2col2]]
/// Single cell returns [[value]] (always 2D).
/// Strict ISO dates such as "2025-01-15" are stored as native Excel dates.
/// Prefix the value with an apostrophe when an ISO-looking value must remain text.
///
/// REQUIRED PARAMETERS:
/// - sheetName + rangeAddress for cell operations (e.g., sheetName='Sheet1', rangeAddress='A1:D10')
/// - For named ranges, use sheetName='' (empty string) and rangeAddress='MyNamedRange'
///
/// COPY OPERATIONS: Specify source and target sheet/range for copy operations.
/// Copy requires an explicit pasteKind. Formats/validation preserve cell content.
/// Transpose is included in destination geometry; skipped blanks are not overwritten.
///
/// NUMBER FORMATS: Use US locale format codes (e.g., '#,##0.00', 'mm/dd/yyyy', '0.00%').
/// Use one rectangular target for a matrix of number formats.
/// </summary>
[ServiceCategory("Range")]
[McpTool("range", Title = "Range Operations", Destructive = true, Category = "data",
    Description = "Write values and formulas, set number formats, copy ranges, and clear content or formatting. " +
        "DATA FORMAT: 2D JSON arrays [[row1col1,row1col2],[row2col1,row2col2]]. In set-values, strings starting with '=' are written as formulas and strict ISO dates such as '2025-01-15' become Excel dates; prefix an apostrophe to keep either as text, or set literal_text=true to preserve nonempty strings as text. Empty strings remain blank. No NUL. set-values and set-formulas reject formulas and ISO dates targeting Excel's Text format (@) before writing. Use literal_text=true for literal strings. Numbers must round-trip through Excel's double precision. For exact long identifiers send strings with literal_text=true. Limits in UTF-16 code units are 32,767 for cell text, 32,766 for literal_text and 8,192 for formulas. set-formulas accepts reference_style='a1' (default) or 'r1c1'; range addresses stay A1, and relative R1C1 references use each destination cell. FILE INPUT: values_file accepts JSON or CSV; formulas_file accepts JSON. Use UTF-8 or BOM-marked UTF-16/32. These files replace inline data. NAMED RANGES: sheet_name='' and range_address=name. " +
        "OVERWRITE POLICY: set-values, set-formulas, and content-writing copy kinds default to overwrite_policy='reject-nonempty'. Values, whitespace, errors, and formulas displaying blank count as occupied. Conflicts or failed inspection stop before writing; errors list at most 10 conflicting addresses. Checks cover direct destinations, not future spills. Use overwrite_policy='allow' when the user's request authorizes replacement, without redundant confirmation. Never automatically retry a rejected write with allow. " +
        "COPY: Required paste_kind (all/values/formulas/formats/validation); transpose and skip_blanks default false. Formats/validation preserve content and need no overwrite permission; formats include number formats, protection, and applicable conditional rules. Copy checks exclude skipped source blanks. Source and destination must be unmerged rectangles; the destination is one anchor cell or a whole multiple of the (transposed) source size. Uses Excel's clipboard. " +
        "MERGED CELLS: Writes that intersect merged cells fail unless the target is only the merged range's top-left cell. " +
        "NUMBER FORMATS: set-number-formats requires one rectangle per request. " +
        "CLEAR ACTIONS HAVE NO TOOL-LEVEL UNDO: clear-all removes values, formulas, and formats; clear-contents keeps formatting; clear-formats keeps content. " +
        "Value/formula writes attempt to restore the prior calculation mode; restoration can fail without failing the write. Verify the mode when later work depends on it; manual mode needs calculation_mode calculate. " +
        "To create an Excel Table use table create, not range. Use range_edit for insert/delete/find/sort/fill, range_format for styling/validation, and range_link for hyperlinks/protection.")]
[McpReadOnlyActions("preview-patch", "get-values", "get-formulas", "get-spill-info", "validate-formulas", "get-number-formats",
    "get-used-range", "get-current-region", "get-info", "get-used-range-info", "get-values-page", "inspect-cells", "get-special-cells", "trace-precedents", "trace-dependents")]
public interface IRangeCommands
{
    /// <summary>
    /// Traverses native direct precedents within the requested depth and cell limits.
    /// Returns bounded formula/value previews, edges, observed cycles, unresolved lookups, and explicit truncation.
    /// Starting cells have depth 0 and count toward maxNodes; excess starting cells are omitted and flagged.
    /// Check truncation.any and boundaries before treating the returned report as unshortened.
    /// Native getters return same-worksheet references only and do not fully resolve dynamic references.
    /// Ambiguous native absence is unresolved, not an empty successful lookup. Workbook coverage is
    /// never claimed complete. Does not activate/select cells, recalculate, or open external workbooks.
    /// coverage.workbookComplete is always false; a native no-range error is unresolved, not fabricated empty coverage.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name; empty for a named range</param>
    /// <param name="rangeAddress">Exact starting cells, rectangle, disjoint areas, or named range</param>
    /// <param name="maxDepth">Maximum relationship steps from included starting cells, 0-20; default 3. Zero returns only starting cells.</param>
    /// <param name="maxNodes">Maximum distinct returned cells including starting cells, 1-1000; default 50.</param>
    /// <param name="maxPreviewCharacters">Maximum characters per formula or text value, 1-4096; default 256. Shortened fields are flagged; numbers and booleans are unchanged.</param>
    [ServiceAction("trace-precedents")]
    RangeFormulaTraceResult TracePrecedents(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, int maxDepth = 3, int maxNodes = 50, int maxPreviewCharacters = 256);

    /// <summary>
    /// Traverses native direct dependents within the requested depth and cell limits.
    /// Returns bounded formula/value previews, edges, observed cycles, unresolved lookups, and explicit truncation.
    /// Starting cells have depth 0 and count toward maxNodes; excess starting cells are omitted and flagged.
    /// Check truncation.any and boundaries before treating the returned report as unshortened.
    /// Coverage is native same-worksheet-only, never a complete workbook dependency graph.
    /// A missing native range is explicitly unresolved. No formula-text parsing, view changes,
    /// recalculation, or external workbook opening is performed.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name; empty for a named range</param>
    /// <param name="rangeAddress">Exact starting cells, rectangle, disjoint areas, or named range</param>
    /// <param name="maxDepth">Maximum relationship steps from included starting cells, 0-20; default 3. Zero returns only starting cells.</param>
    /// <param name="maxNodes">Maximum distinct returned cells including starting cells, 1-1000; default 50.</param>
    /// <param name="maxPreviewCharacters">Maximum characters per formula or text value, 1-4096; default 256. Shortened fields are flagged; numbers and booleans are unchanged.</param>
    [ServiceAction("trace-dependents")]
    RangeFormulaTraceResult TraceDependents(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, int maxDepth = 3, int maxNodes = 50, int maxPreviewCharacters = 256);

    /// <summary>Reads native UsedRange bounds without values or recalculation. Formatting-only cells may enlarge the bounds.</summary>
    /// <param name="batch">Excel session</param>
    /// <param name="sheetName">Worksheet to inspect</param>
    [ServiceAction("get-used-range-info")]
    RangeBoundsResult GetUsedRangeInfo(IExcelBatch batch, [RequiredParameter] string sheetName);

    /// <summary>Reads at most 10,000 cells from an explicit rectangular scope within a conservative 4 MiB response budget; long text may require smaller pages. Continue with returned offsets and the same scope/page sizes. Calls do not form a snapshot; no calculation or silent truncation is performed.</summary>
    /// <param name="batch">Excel session</param>
    /// <param name="sheetName">Worksheet, or empty string for a named range</param>
    /// <param name="rangeAddress">Complete rectangular scope; offsets are relative to this scope</param>
    /// <param name="rowOffset">Zero-based row offset, default zero</param>
    /// <param name="columnOffset">Zero-based column offset, default zero</param>
    /// <param name="pageRows">Requested rows, default 100; product with pageColumns must not exceed 10,000</param>
    /// <param name="pageColumns">Requested columns, default 100; product with pageRows must not exceed 10,000</param>
    [ServiceAction("get-values-page")]
    RangeReadPageResult GetValuesPage(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, int rowOffset = 0, int columnOffset = 0, int pageRows = 100, int pageColumns = 100);

    /// <summary>
    /// Reads typed values, A1 formulas and Excel's native displayed text for at most 64 cells.
    /// Text reflects Excel's formatting, locale, and width (including characters such as ####).
    /// Values of dates and times are Excel serial numbers. Recognized native errors are returned
    /// as canonical Excel error names and codes. Each text field is capped at 512 UTF-16 code
    /// units, with a separate flag for each truncated field. Does not recalculate or change the view.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name, or empty string for a named range</param>
    /// <param name="rangeAddress">One rectangular range with at most 64 cells</param>
    [ServiceAction("inspect-cells")]
    RangeCellInspectionResult InspectCells(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress);

    // === VALUE OPERATIONS ===

    /// <summary>
    /// Reads at most 1,000,000 cells within a conservative 4 MiB response budget, using native tiles of at most 1000 cells. Oversized responses fail without returning partial values. Use get-values-page for larger scopes.
    /// Gets values from a range as a 2D array. Formula errors are returned as canonical Excel
    /// names such as #REF! and are also listed in cellErrors with the affected cell, formula,
    /// raw COM code, and suggested fix.
    /// Single cell "A1" returns [[value]], range "A1:B2" returns [[v1,v2],[v3,v4]].
    /// Named ranges: Use empty sheetName and rangeAddress="NamedRange".
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range - REQUIRED for cell addresses, use empty string for named ranges only</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1', 'A1:D10', 'B:D') or named range name (e.g., 'SalesData')</param>
    [ServiceAction("get-values")]
    RangeValueResult GetValues(IExcelBatch batch, [AllowEmptyString] string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Sets values in a range from 2D array or file.
    /// Attempts to restore the prior calculation mode; restoration can fail without failing the write.
    /// Manual mode needs explicit calculation of dependent formulas.
    /// Provide EITHER values (inline JSON 2D array) OR valuesFile (path to .json or .csv file), not both.
    /// JSON file: must contain a 2D array like [[1,2],[3,4]].
    /// CSV file: rows become array rows, comma-separated values become columns.
    /// Every row must be rectangular and match the target range column count.
    /// A formula or ISO date targeting Excel's Text format (@) is rejected before writing.
    /// Writes that intersect merged cells fail unless the target is only the merged range's top-left cell.
    /// Strict ISO dates such as "2025-01-15" are stored as native Excel dates.
    /// Prefix an ISO-looking value with an apostrophe to preserve it as text.
    /// Strings starting with "=" are written as formulas; all other cells in the same write keep their values.
    /// Prefix with an apostrophe ("'=") to store such a string as text.
    /// Write failures are returned as command errors and cause the CLI to exit nonzero.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range - REQUIRED for cell addresses, use empty string for named ranges only</param>
    /// <param name="rangeAddress">Cell range address matching data dimensions (e.g., 'A1' for [[value]], 'A1:B2' for [[v1,v2],[v3,v4]])</param>
    /// <param name="values">2D array of values to set - rows are outer array, columns are inner array (e.g., [[1,2,3],[4,5,6]] for 2 rows x 3 cols). Strict ISO dates such as "2025-01-15" become native Excel dates. Optional if valuesFile is provided.</param>
    /// <param name="valuesFile">Path to a JSON or CSV file containing the values. JSON: 2D array. CSV: rows/columns. Alternative to inline values parameter.</param>
    /// <param name="overwritePolicy">reject-nonempty (default) checks all direct destinations and rejects existing content, including formulas displaying blank. allow permits intentional replacement, not bypassing Excel protection. Inspection failure stops the operation; no rollback or interactive-edit isolation.</param>
    /// <param name="literalText">Preserve nonempty strings as entered, including formula-like text, dates, leading zeros, and apostrophes. Empty strings and null write blanks. Literal text is limited to 32,766 UTF-16 code units and excludes NUL. Use set-formulas to write formulas.</param>
    [ServiceAction("set-values")]
    OperationResult SetValues(IExcelBatch batch, [AllowEmptyString] string sheetName, [RequiredParameter] string rangeAddress, List<List<object?>>? values = null, [LocalInputFile] string? valuesFile = null, [FromString] OverwritePolicy overwritePolicy = OverwritePolicy.RejectNonempty, bool literalText = false);

    /// <summary>
    /// Check up to 100 patch targets and expected cell contents without writing or reserving them.
    /// Inspect canApply, conflictAddresses and wouldWriteAddresses. A conflict blocks the whole patch.
    /// Apply separately with patch-cells, which repeats validation. Excel may still reject a write.
    /// </summary>
    /// <param name="sheetName">Exact worksheet name.</param>
    /// <param name="patchOptions">The same edits as patch-cells. Each edit has address, expected and replacement. Each state supplies a formula or a literal value including null for a blank.</param>
    [ServiceAction("preview-patch")]
    RangePatchPreviewResult PreviewPatch(IExcelBatch batch, [RequiredParameter] string sheetName,
        [RequiredParameter] RangePatchOptions patchOptions);

    /// <summary>
    /// Apply up to 100 single-cell edits on one worksheet. Compare all expectations before writing
    /// and recheck each cell before its write. Reports conflicts and confirmed addresses. Excel
    /// events and interactive edits can still intervene. Changes are not rolled back or saved.
    /// Tables, merged cells, spills and legacy arrays are excluded. Formulas use scalar A1 entry.
    /// Expected formulas use exact stored spelling. Excel may normalize the case of replacement identifiers.
    /// </summary>
    /// <param name="sheetName">Exact worksheet name.</param>
    /// <param name="patchOptions">Object with edits: [{address, expected, replacement}]. Each state specifies either formula (an A1 formula starting with '=') or value (number, boolean, literal text, or null for blank). Use exact stored text for expected.formula. Excel can recase replacement.formula identifiers. Change Text format (@) before writing a formula.</param>
    [ServiceAction("patch-cells")]
    RangePatchResult PatchCells(IExcelBatch batch, [RequiredParameter] string sheetName,
        [RequiredParameter] RangePatchOptions patchOptions);

    // === FORMULA OPERATIONS ===

    /// <summary>
    /// Reads at most 1,000,000 cells within a conservative 4 MiB response budget in native tiles of at most 1000 cells; use smaller explicit ranges for larger scopes or long text.
    /// Gets formulas from a range as a 2D array (empty string if no formula), together with
    /// calculated values. Formula errors are returned as canonical Excel names such as #REF!
    /// and are also listed in cellErrors with the affected cell, formula, raw COM code, and
    /// suggested fix.
    /// Single cell "A1" returns [["=SUM(B:B)"]], range "A1:B2" returns [[f1,f2],[f3,f4]].
    /// referenceStyle selects native A1 or R1C1 notation; rangeAddress remains A1.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1', 'A1:D10', 'B:D') or named range name</param>
    /// <param name="referenceStyle">a1 (default) or r1c1 native formula notation; range addresses remain A1</param>
    [ServiceAction("get-formulas")]
    RangeFormulaResult GetFormulas(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, [FromString] FormulaReferenceStyle referenceStyle = FormulaReferenceStyle.A1);

    /// <summary>
    /// Inspects every requested cell's native dynamic-array spill relationships.
    /// Returns ordinary/source/result/blocked states, source formulas, and established
    /// result extents without parsing formulas, changing selection, or recalculating.
    /// Blocked formulas have no invented extent. Sources may be outside the requested
    /// scope. Unsupported Excel sessions fail explicitly, not as empty ordinary cells.
    /// No preview limit; current relationships reflect Excel's current calculated state.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name, or empty string for a named range</param>
    /// <param name="rangeAddress">Exact range or named range to inspect completely</param>
    [ServiceAction("get-spill-info")]
    RangeSpillInfoResult GetSpillInfo(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Sets formulas in a range from 2D array or file.
    /// Attempts to restore the prior calculation mode; restoration can fail without failing the write.
    /// Manual mode needs explicit calculation of dependent formulas.
    /// Provide EITHER formulas (inline JSON 2D array) OR formulasFile (path to .json file), not both.
    /// Every row must be rectangular and match the target range column count.
    /// A formula or ISO date targeting Excel's Text format (@) is rejected before writing.
    /// Writes that intersect merged cells fail unless the target is only the merged range's top-left cell.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name, or empty string for a named range</param>
    /// <param name="rangeAddress">Cell range address matching formulas dimensions (e.g., 'A1:B2' for 2x2 formula array)</param>
    /// <param name="formulas">2D array of cells to set. Formulas need the '=' prefix (e.g., [['=A1+B1', '=SUM(A:A)'], ['=C1*2', '=AVERAGE(B:B)']]). Cells may also be text, numbers, true/false, or null (empty cell), so labels and constants can sit beside formulas (e.g., [['Label', 5.86, true, null, '=1+1']]). Optional if formulasFile is provided.</param>
    /// <param name="formulasFile">Path to a JSON file containing the cells as a 2D array, with the same cell kinds as formulas. Alternative to inline formulas parameter.</param>
    /// <param name="overwritePolicy">reject-nonempty (default) rejects existing content before writing, including formulas displaying blank. allow permits authorized replacement. Checks cover direct destinations, not future formula spills; inspection failure stops the write.</param>
    /// <param name="referenceStyle">a1 (default) or r1c1 native formula notation; relative R1C1 references use each destination cell</param>
    [ServiceAction("set-formulas")]
    OperationResult SetFormulas(IExcelBatch batch, [AllowEmptyString] string sheetName, [RequiredParameter] string rangeAddress,
        List<List<object?>>? formulas = null, [LocalInputFile] string? formulasFile = null,
        [FromString] OverwritePolicy overwritePolicy = OverwritePolicy.RejectNonempty,
        [FromString] FormulaReferenceStyle referenceStyle = FormulaReferenceStyle.A1);

    /// <summary>
    /// Resolves the target and checks rectangle/payload geometry, then performs read-only
    /// lexical checks for quoted text and balanced parentheses, plus local
    /// worksheet-name checks including quoted names and 3D endpoints. No formulas are applied,
    /// evaluated, or calculated. A valid result is not Excel compilation or full grammar validation;
    /// function/UDF availability, external references, defined names, and circular references remain unverified.
    /// validationScope and unverifiedChecks explicitly report this boundary.
    /// Accepts the same cells as set-formulas; text, numbers, true/false, and empty cells count as valid constants.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name, or empty string for a named range</param>
    /// <param name="rangeAddress">Cell range address to validate</param>
    /// <param name="formulas">2D array of cells to validate. Formulas need the '=' prefix; text, numbers, true/false, and null are valid constants.</param>
    /// <param name="formulasFile">Path to a JSON file containing the cells to validate. Alternative to inline formulas parameter.</param>
    [ServiceAction("validate-formulas")]
    RangeFormulaValidationResult ValidateFormulas(IExcelBatch batch, [AllowEmptyString] string sheetName, [RequiredParameter] string rangeAddress, List<List<object?>>? formulas = null, [LocalInputFile] string? formulasFile = null);

    // === CLEAR OPERATIONS ===

    /// <summary>
    /// Clears all content (values, formulas, formats) from range.
    /// No tool-level undo. Check the intended target before clearing.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address to clear (e.g., 'A1:D10')</param>
    [ServiceAction("clear-all")]
    OperationResult ClearAll(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Clears only values and formulas (preserves formatting).
    /// No tool-level undo. Check the intended target before clearing.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address to clear (e.g., 'A1:D10')</param>
    [ServiceAction("clear-contents")]
    OperationResult ClearContents(IExcelBatch batch, [AllowEmptyString] string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Clears only formatting (preserves values and formulas).
    /// No tool-level undo. Check the intended target before clearing.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address to clear (e.g., 'A1:D10')</param>
    [ServiceAction("clear-formats")]
    OperationResult ClearFormats(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    // === COPY OPERATIONS ===

    /// <summary>
    /// Copies a native rectangular range with an explicit paste kind.
    /// Formats/validation preserve content; formats also transfer number formats,
    /// protection, and applicable conditional rules. Formula paste includes constants
    /// and blanks. All kinds require unmerged rectangles and validated destination
    /// geometry, including transpose. When the source worksheet is filtered, a source
    /// rectangle containing hidden rows or columns is rejected before writing.
    /// Uses Excel's clipboard and clears the owned application's copy mode on exit.
    /// No rollback; saving remains explicit.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sourceSheet">Source worksheet name for copy operations</param>
    /// <param name="sourceRange">Source range address for copy operations (e.g., 'A1:D10')</param>
    /// <param name="targetSheet">Target worksheet name for copy operations</param>
    /// <param name="targetRange">Target range address - can be single cell for paste destination (e.g., 'A1')</param>
    /// <param name="pasteKind">Required native paste kind: all, values, formulas, formats, or validation</param>
    /// <param name="transpose">Exchange source rows and columns; validation uses transposed destination dimensions</param>
    /// <param name="skipBlanks">Preserve destinations corresponding to native blank source cells; formulas displaying blank are not skipped</param>
    /// <param name="overwritePolicy">reject-nonempty (default) checks every content-writing destination, including expansion/repetition, but excludes skipped source blanks. allow permits intentional replacement. Formats/validation preserve content and need no overwrite permission. Neither policy bypasses sheet protection.</param>
    [ServiceAction("copy")]
    RangeCopyResult Copy(IExcelBatch batch, [RequiredParameter] string sourceSheet,
        [RequiredParameter] string sourceRange, [RequiredParameter] string targetSheet,
        [RequiredParameter] string targetRange, [RequiredParameter, FromString] PasteKind pasteKind,
        bool transpose = false, bool skipBlanks = false,
        [FromString] OverwritePolicy overwritePolicy = OverwritePolicy.RejectNonempty);

    // === NUMBER FORMAT OPERATIONS ===

    /// <summary>
    /// Gets number format codes from one rectangle (2D array matching range dimensions).
    /// Rejects scopes above 10,000 cells before reading formatting and enforces the conservative
    /// 4 MiB response budget. Use get-format-summary for aggregates or smaller explicit rectangles.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1:D10')</param>
    /// <returns>2D array of format codes (e.g., [["$#,##0.00", "0.00%"], ["m/d/yyyy", "General"]])</returns>
    [ServiceAction("get-number-formats")]
    RangeNumberFormatResult GetNumberFormats(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Sets uniform number format for entire range.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1:D10')</param>
    /// <param name="formatCode">Number format code in US locale (e.g., '#,##0.00' for numbers, 'mm/dd/yyyy' for dates, '0.00%' for percentages, 'General' for default, '@' for text)</param>
    [ServiceAction("set-number-format")]
    OperationResult SetNumberFormat(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress, [RequiredParameter] string formatCode);

    /// <summary>
    /// Sets number formats cell-by-cell in one rectangle from a 2D array or file.
    /// Provide EITHER formats (inline JSON 2D array) OR formatsFile (path to .json file), not both.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">One rectangular range matching the format matrix dimensions</param>
    /// <param name="formats">2D array of format codes - same dimensions as target range (e.g., [['#,##0.00', '0.00%'], ['mm/dd/yyyy', 'General']]). Optional if formatsFile is provided.</param>
    /// <param name="formatsFile">Path to a JSON file containing 2D array of format codes. Alternative to inline formats parameter.</param>
    [ServiceAction("set-number-formats")]
    OperationResult SetNumberFormats(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress, List<List<string>>? formats = null, [LocalInputFile] string? formatsFile = null);

    // === DISCOVERY OPERATIONS ===

    /// <summary>
    /// Gets Excel's native UsedRange, including formatting-only cells. These are not semantic content or print bounds.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <remarks>Rejects more than 1,000,000 cells before reading values; tiled response assembly enforces a conservative 4 MiB budget; use get-used-range-info and get-values-page.</remarks>
    [ServiceAction("get-used-range")]
    RangeValueResult GetUsedRange(IExcelBatch batch, string sheetName);

    /// <summary>
    /// Gets the current region (contiguous data block) around a cell.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="cellAddress">Single cell address (e.g., 'B5') - expands to contiguous data region around this cell</param>
    /// <remarks>Rejects more than 1,000,000 cells before reading values; tiled response assembly enforces a conservative 4 MiB budget; page an explicit scope instead.</remarks>
    [ServiceAction("get-current-region")]
    RangeValueResult GetCurrentRegion(IExcelBatch batch, string sheetName, [RequiredParameter] string cellAddress);

    /// <summary>
    /// Gets the address, dimensions and number format of one rectangle. Request each disjoint area separately.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1:D10')</param>
    [ServiceAction("get-info")]
    RangeInfoResult GetInfo(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Finds all formulas, constants, truly blank cells, error cells, or visible cells
    /// in exactly the requested range. Returns complete matching area addresses and
    /// their total cell count without a preview limit. Formula results displaying
    /// empty text are formulas, not blanks. Errors include constants and formulas.
    /// Overlapping areas count each cell once. Visible excludes hidden or filtered
    /// rows and hidden columns and adds a visibility summary with state
    /// (fullyVisible, mixed, fullyHidden), counts and visiblePercent.
    /// A single-cell request never expands to the sheet's used range.
    /// No matches returns an empty successful result; invalid inputs and Excel
    /// failures remain errors. Does not select cells or change workbook content.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name, or empty string for a named range</param>
    /// <param name="rangeAddress">Exact range or named range to inspect; all matching areas are returned</param>
    /// <param name="cellKind">Cell selector: formulas, constants, blanks, errors, or visible. Choose visible for visibility counts and percentage.</param>
    [ServiceAction("get-special-cells")]
    SpecialCellsResult GetSpecialCells(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, [RequiredParameter, FromString] SpecialCellKind cellKind);
}

// === SUPPORTING TYPES (shared by all range interfaces) ===

/// <summary>
/// Direction to shift cells when inserting
/// </summary>
public enum InsertShiftDirection
{
    /// <summary>Shift existing cells down</summary>
    Down,
    /// <summary>Shift existing cells right</summary>
    Right
}

/// <summary>
/// Direction to shift cells when deleting
/// </summary>
public enum DeleteShiftDirection
{
    /// <summary>Shift remaining cells up</summary>
    Up,
    /// <summary>Shift remaining cells left</summary>
    Left
}

/// <summary>
/// Options for find operations
/// </summary>
public class FindOptions
{
    /// <summary>Whether to match case</summary>
    public bool MatchCase { get; set; }

    /// <summary>Whether to match entire cell content</summary>
    public bool MatchEntireCell { get; set; }

    /// <summary>Whether to search in formulas</summary>
    public bool SearchFormulas { get; set; } = true;

    /// <summary>Whether to search in values</summary>
    public bool SearchValues { get; set; } = true;

    /// <summary>Whether to include notes and threaded comments. Set both cell search flags false to search comments only.</summary>
    public bool SearchComments { get; set; }
}

/// <summary>
/// Options for replace operations
/// </summary>
[System.Text.Json.Serialization.JsonUnmappedMemberHandling(System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow)]
public class ReplaceOptions : FindOptions
{
    /// <summary>Replace every occurrence (true) or one occurrence in the first matching cell in row-major order (false).</summary>
    public bool ReplaceAll { get; set; } = true;
}

/// <summary>
/// Sort column definition
/// </summary>
[System.Text.Json.Serialization.JsonUnmappedMemberHandling(System.Text.Json.Serialization.JsonUnmappedMemberHandling.Disallow)]
public class SortColumn
{
    /// <summary>Column index within range (1-based)</summary>
    public int ColumnIndex { get; set; }

    /// <summary>Sort direction (true = ascending, false = descending)</summary>
    public bool Ascending { get; set; } = true;
}
