using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Attributes;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Commands.Range;

/// <summary>
/// Range formatting operations: apply styles, set fonts/colors/borders, add data validation, merge cells, auto-fit dimensions.
/// Use range tool for values/formulas/copy/clear operations.
///
/// set-style: Apply a named Excel style (Heading 1, Good, Bad, Neutral, Normal).
/// Best for semantic status labels (Good/Bad/Neutral have fill colours and are theme-aware) and document hierarchy (Heading 1/2/3).
/// NOTE: Heading styles do NOT apply a fill colour — use format when you need a coloured header row.
///
/// format: Apply one typed formatOptions payload to one or more rangeAddresses.
/// Includes independent borders, theme colors/tints, font settings, and indentation.
/// All target ranges are validated before formatting begins. If any target range is invalid, nothing is formatted.
///
/// COLORS: Hex '#RRGGBB' (e.g., '#FF0000' for red, '#00FF00' for green)
/// FONT: size in points (e.g., 12, 14, 16), alignment: 'left', 'center', 'right' / 'top', 'middle', 'bottom'
///
/// DATA VALIDATION: Restrict cell input with validation rules:
/// - Types: 'list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom'
/// - For list validation, formula1 is the list source (e.g., '=$A$1:$A$10' or '"Option1,Option2,Option3"')
/// - Operators: 'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'
///
/// MERGE: Combines one rectangle into one cell, keeping the top-left content. Other occupied cells require explicit overwrite permission.
/// </summary>
[ServiceCategory("RangeFormat")]
[McpTool("range_format", Title = "Range Format Operations", Destructive = true, Category = "data",
    Description = "Range formatting: styles, visual formatting, data validation, merge, auto-fit, and row/column visibility. " +
        "format: one format_options object for one or more range_addresses: edge/inside/diagonal borders, font, fill, theme colors/tints, indentation, alignment, and number format. Omitted settings keep their current state. All targets and known invalid options are checked before changes; Excel failures are not rolled back. Fixed RGB and theme colors are mutually exclusive per component. Colors use #RRGGBB. " +
        "set-style: named styles; Good/Bad/Neutral include fills, Heading 1/2/3 do NOT include a fill (use format for colored header rows), Normal resets. " +
        "set-visibility: axis rows/columns and hidden true/false; keeps stored sizes, filters, and groups. Disjoint gaps remain unchanged. " +
        "DATA VALIDATION: for list, formula1 is the source (=$A$1:$A$10 or \"A,B,C\"). MERGE: only the top-left content is kept. Other occupied cells require overwrite_policy='allow'. " +
        "Do not format Excel Table cells (use table set-style) or PivotTable cells (refresh overwrites the formatting).")]
[McpReadOnlyActions("get-format-summary", "get-visibility", "get-format", "get-style", "get-validation", "get-merge-info")]
public interface IRangeFormatCommands
{
    /// <summary>
    /// Reads unique whole rows or columns intersecting the exact requested scope in index order.
    /// Scopes above 10,000 dimensions require an explicit page limit. Continue with nextOffset
    /// and the same scope, axis and limit. Pages do not form a snapshot.
    /// Includes Hidden, native current size, outline level, and worksheet AutoFilter context.
    /// Hidden cause is undetermined: COM has no reliable flag separating manual hiding,
    /// filtering, zero size, or collapsed groups. Does not change selection or activation.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name; empty for named ranges</param>
    /// <param name="rangeAddress">Exact scope selecting the dimensions to inspect</param>
    /// <param name="axis">rows or columns</param>
    /// <param name="offset">Zero-based offset among distinct dimensions, default 0. A positive offset requires limit.</param>
    /// <param name="limit">Maximum dimensions in the page, from 1 to 10,000. Required for scopes above 10,000.</param>
    [ServiceAction("get-visibility")]
    RangeVisibilityResult GetVisibility(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, [RequiredParameter][FromString] VisibilityAxis axis,
        int? offset = null, int? limit = null);

    /// <summary>
    /// Sets native Hidden for every whole row or column intersecting the exact scope,
    /// preserving Excel's stored dimensions. Disjoint gaps remain unchanged. Does not
    /// remove filter criteria or outline groups; they can affect visibility again.
    /// Does not bypass protection or promise rollback after a native failure.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name; empty for named ranges</param>
    /// <param name="rangeAddress">Exact scope selecting whole intersecting rows or columns</param>
    /// <param name="axis">rows or columns</param>
    /// <param name="hidden">Required true to hide or false to show; native stored dimensions are retained</param>
    [ServiceAction("set-visibility")]
    OperationResult SetVisibility(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, [RequiredParameter][FromString] VisibilityAxis axis,
        [RequiredParameter] bool hidden);

    /// <summary>
    /// Reads complete per-cell formatting in the exact requested scope.
    /// Stored reads report workbook formatting; displayed reads include conditional
    /// formatting. Both returns the two snapshots without changing cells or selection.
    /// Mixed rich-text properties are identified explicitly, not replaced with defaults.
    /// Rejects scopes above 10,000 cells before inspecting formatting. Use smaller explicit ranges for details or get-format-summary for native aggregate properties.
    /// </summary>
    /// <param name="batch">Excel batch session</param>
    /// <param name="sheetName">Worksheet name, or empty string for a named range</param>
    /// <param name="rangeAddress">Exact range or named range to inspect completely</param>
    /// <param name="view">stored (default), displayed, or both formatting snapshots</param>
    [ServiceAction("get-format")]
    RangeFormatReadResult GetFormat(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, [FromString] FormatView view = FormatView.Stored);

    /// <summary>Reads aggregate native formatting for one rectangle without visiting individual cells. Null properties and mixedFields describe Excel mixed values, not a complete per-cell style inventory. Stored/displayed/both views preserve selection and do not calculate.</summary>
    /// <param name="batch">Excel session</param>
    /// <param name="sheetName">Worksheet, or empty string for a named range</param>
    /// <param name="rangeAddress">Exact rectangular scope</param>
    /// <param name="view">stored (default), displayed, or both</param>
    [ServiceAction("get-format-summary")]
    RangeFormatSummaryResult GetFormatSummary(IExcelBatch batch, [AllowEmptyString] string sheetName,
        [RequiredParameter] string rangeAddress, [FromString] FormatView view = FormatView.Stored);

    // === STYLE OPERATIONS ===

    /// <summary>
    /// Applies an existing built-in or custom Excel cell style to a range.
    /// </summary>
    /// <param name="batch">Excel batch context</param>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1:D10')</param>
    /// <param name="styleName">Built-in or custom style name (e.g., 'Heading 1', 'Good', 'Bad', 'Currency', 'Percent'). Use 'Normal' to reset.</param>
    [ServiceAction("set-style")]
    OperationResult SetStyle(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress, [RequiredParameter] string styleName);

    /// <summary>
    /// Gets the native cell style applied to a range, including built-in/custom status.
    /// When Excel reports no single style for a mixed-style range, returns the
    /// existing Normal fallback without changing individual cell styles. This does
    /// not mean every cell uses Normal; use get-format to inspect each cell's distinct style.
    /// Native style-read failures remain errors, not successful Normal results.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1:D10')</param>
    [ServiceAction("get-style")]
    RangeStyleResult GetStyle(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Applies one typed visual-formatting payload to one or more ranges.
    /// Validates all target addresses, protection, and known invalid settings before
    /// writing. Omitted properties preserve native state. Each selected border is
    /// independent; lineStyle none removes it. Theme colors follow workbook themes;
    /// fixed RGB remains fixed. A native failure does not promise rollback.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddresses">One or more target range addresses; all are validated before writing. CLI: pass each address as a separate --range-addresses value (not JSON text), for example --range-addresses A1 --range-addresses C1. MCP: pass a JSON string array such as ["A1","C1"].</param>
    /// <param name="formatOptions">Typed JSON object: fontName, fontSize, bold, italic, underline (none/single/double/singleAccounting/doubleAccounting), strikethrough, subscript, superscript, themeFont (0 none/1 major/2 minor), fontColor/fontThemeColor/fontTintAndShade, fillColor/fillThemeColor/fillTintAndShade, borders (position, lineStyle, weight, color/themeColor/tintAndShade), horizontalAlignment, verticalAlignment, wrapText, shrinkToFit, indentLevel (0-15), readingOrder (context/leftToRight/rightToLeft), orientation, numberFormat. Theme-color indices 1-12; tints -1 to 1. Border positions Left/Top/Bottom/Right/InsideHorizontal/InsideVertical/DiagonalUp/DiagonalDown. Nested keys remain camelCase.</param>
    [ServiceAction("format")]
    OperationResult Format(
        IExcelBatch batch,
        [AllowEmptyString] string sheetName,
        [RequiredParameter] string[] rangeAddresses,
        [RequiredParameter] CellFormatOptions formatOptions);

    // === VALIDATION OPERATIONS ===

    /// <summary>
    /// Adds data validation rules to range.
    /// Invalid type, comparison operator, error style, missing required formulas, oversized first formulas, and oversized active messages are rejected before replacing an existing rule.
    /// Excel must accept the rule on the first target cell before bulk replacement. Later application errors may leave changes.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address to validate (e.g., 'A1:D10')</param>
    /// <param name="validationType">Data validation type: 'any' (input message only), 'list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom'</param>
    /// <param name="validationOperator">Validation comparison operator: 'between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'</param>
    /// <param name="formula1">First validation formula or value, up to 255 characters. Required for 'list' and 'custom'. Comparison rules need at least one formula. Use a worksheet range or defined name for longer dropdown lists, and a defined name to refer to a table column.</param>
    /// <param name="formula2">Second validation formula or value for 'between' and 'notBetween' comparisons. Ignored for other operators and for list and custom validation.</param>
    /// <param name="showInputMessage">Whether to show input message when cell is selected (default: false)</param>
    /// <param name="inputTitle">Title for the input message popup, up to 32 characters</param>
    /// <param name="inputMessage">Text for the input message popup, up to 254 characters</param>
    /// <param name="showErrorAlert">Whether to show error alert on invalid input (default: true)</param>
    /// <param name="errorStyle">Error alert style: 'stop' (prevents entry), 'warning' (allows override), 'information' (allows entry)</param>
    /// <param name="errorTitle">Title for the error alert popup, up to 32 characters</param>
    /// <param name="errorMessage">Text for the error alert popup, up to 225 characters</param>
    /// <param name="ignoreBlank">Whether to allow blank cells in validation (default: true)</param>
    /// <param name="showDropdown">Whether to show dropdown arrow for list validation (default: true)</param>
    [ServiceAction("validate-range")]
    OperationResult ValidateRange(
        IExcelBatch batch,
        string sheetName,
        [RequiredParameter] string rangeAddress,
        [RequiredParameter] string validationType,
        string? validationOperator,
        string? formula1,
        string? formula2,
        bool? showInputMessage,
        string? inputTitle,
        string? inputMessage,
        bool? showErrorAlert,
        string? errorStyle,
        string? errorTitle,
        string? errorMessage,
        bool? ignoreBlank,
        bool? showDropdown);

    /// <summary>
    /// Gets data validation settings from first cell in range.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1:D10')</param>
    [ServiceAction("get-validation")]
    RangeValidationResult GetValidation(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Removes data validation from range.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet containing the range</param>
    /// <param name="rangeAddress">Cell range address (e.g., 'A1:D10')</param>
    [ServiceAction("remove-validation")]
    OperationResult RemoveValidation(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    // === AUTO-FIT OPERATIONS ===

    /// <summary>
    /// Auto-fits column widths to content.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Column range to auto-fit (e.g., 'A:D' or 'A1:D100')</param>
    [ServiceAction("auto-fit-columns")]
    OperationResult AutoFitColumns(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Auto-fits row heights to content.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Row range to auto-fit (e.g., '1:10' or 'A1:D100')</param>
    [ServiceAction("auto-fit-rows")]
    OperationResult AutoFitRows(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    // === MERGE OPERATIONS ===

    /// <summary>
    /// Merges one rectangle into a single cell, preserving only the top-left content. Existing merges must fit inside the rectangle.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Cell range to merge into a single cell (e.g., 'A1:D1')</param>
    /// <param name="overwritePolicy">Reject nonempty cells outside the top-left position by default. Use allow only when discarding their contents is authorized.</param>
    [ServiceAction("merge-cells")]
    OperationResult MergeCells(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress,
        [FromString] OverwritePolicy overwritePolicy = OverwritePolicy.RejectNonempty);

    /// <summary>
    /// Unmerges previously merged cells.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Cell range to unmerge (e.g., 'A1:D1')</param>
    [ServiceAction("unmerge-cells")]
    OperationResult UnmergeCells(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    /// <summary>
    /// Checks if range contains merged cells and returns distinct merge areas.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Cell range to check for merged cells (e.g., 'A1:D10')</param>
    [ServiceAction("get-merge-info")]
    RangeMergeInfoResult GetMergeInfo(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress);

    // === SIZING OPERATIONS ===

    /// <summary>
    /// Sets the width of columns in a range.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Column range to set width (e.g., 'A:A' or 'A1:D100')</param>
    /// <param name="columnWidth">Width in Excel character-width units. Standard width is approximately 8.43. Range: 0.25-255.</param>
    [ServiceAction("set-column-width")]
    OperationResult SetColumnWidth(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress, [RequiredParameter] double columnWidth);

    /// <summary>
    /// Sets the height of rows in a range.
    /// </summary>
    /// <param name="sheetName">Name of the worksheet</param>
    /// <param name="rangeAddress">Row range to set height (e.g., '1:10' or 'A1:D100')</param>
    /// <param name="rowHeight">Height in points (1 point = 1/72 inch, approx 0.35mm). Default row height ~15 points. Range: 0-409 points.</param>
    [ServiceAction("set-row-height")]
    OperationResult SetRowHeight(IExcelBatch batch, string sheetName, [RequiredParameter] string rangeAddress, [RequiredParameter] double rowHeight);
}
