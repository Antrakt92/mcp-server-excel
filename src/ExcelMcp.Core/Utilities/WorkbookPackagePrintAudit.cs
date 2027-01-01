using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Xml;
using System.Xml.Linq;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

public static partial class WorkbookPackageComparison
{
    /// <summary>Inspect a saved workbook without opening Excel or evaluating any formulas.</summary>
    public static WorkbookPrintAuditResult AuditPrint(
        string filePath, string? sheetName, string? rangeAddress, CancellationToken cancellationToken, bool summaryOnly = false)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (sheetName is not null && string.IsNullOrWhiteSpace(sheetName))
            throw new ArgumentException("Supply a nonblank worksheet name.", nameof(sheetName));
        PrintRectangle? requested = null;
        if (rangeAddress is not null)
        {
            if (sheetName is null || !TryRectangle(rangeAddress, out var area))
                throw new ArgumentException("An explicit range requires a worksheet and one local A1 rectangle.", nameof(rangeAddress));
            requested = area;
        }

        string path = NormalizePackagePath(filePath);
        using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        var inventory = ReadInventory(file, Path.GetExtension(path), cancellationToken,
            includeStructure: true, includeVbaProject: false, printAudit: true);
        var layout = WorkbookPackageStructure.ReadLayout(
            inventory.Metadata, inventory.Hashes.Keys, inventory.CodeNames, cancellationToken, includeParentStyles: false);
        var book = layout.Workbook;
        XNamespace ns = book.Name.Namespace;
        var tabs = book.Element(ns + "sheets")!.Elements(ns + "sheet").ToArray();
        bool Selected(WorkbookPackageSheet sheet) => sheet.SheetType == "worksheet" &&
            (sheetName is null || string.Equals(sheetName, sheet.Name, StringComparison.OrdinalIgnoreCase));
        bool Hidden(int position) => (string?)tabs[position].Attribute("state") is not (null or "visible");
        bool SelectedArea(string name, int? scope) => scope is int position &&
            name.Equals("_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase) &&
            Selected(layout.Sheets[position]) && !Hidden(position);
        var printAreas = requested.HasValue ? null :
            WorkbookPackageStructure.ReadNameRecords(book, layout.Sheets.Count, cancellationToken, SelectedArea)
                .ToDictionary(item => item.Scope!.Value, item => item.Record.HasElements
                    ? throw new InvalidDataException("The selected print area has unsupported formula markup.")
                    : item.Record.Value);
        var reports = new List<WorkbookPrintSheetAudit>();
        int remaining = 1024, arrayBudget = 1_000_000;
        foreach (var sheet in layout.Sheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!Selected(sheet))
                continue;
            bool hidden = Hidden(sheet.Position);
            if (hidden && sheetName is null)
                continue;
            var savedArea = printAreas?.GetValueOrDefault(sheet.Position);
            PrintRectangle[] areas = requested.HasValue ? [requested.Value] : ParsePrintAreas(sheet.Name, savedArea);
            string scope = hidden ? "hiddenSheet" : requested.HasValue ? "range" : savedArea is null ? "noPrintArea"
                : areas.Length == 0 ? "unsupportedPrintArea" : "printArea";
            var report = new WorkbookPrintSheetAudit { SheetName = sheet.Name, Scope = scope };
            reports.Add(report);
            if (hidden || areas.Length == 0)
            {
                report.MarkIncomplete(scope, scanIncomplete: true);
                continue;
            }
            var entry = inventory.Entries[sheet.PartName];
            using var payload = new ZipPayloadStream(file, entry.DataOffset, entry.CompressedLength,
                entry.Method == Deflated, cancellationToken);
            using var inflated = entry.Method == Deflated ? new DeflateStream(payload, CompressionMode.Decompress) : null;
            using var reader = XmlReader.Create(inflated ?? (Stream)payload, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = MaxPartBytes,
                IgnoreComments = true,
                IgnoreProcessingInstructions = true
            });
            try
            {
                InspectWorksheet(reader, areas, report, remaining, summaryOnly, ref arrayBudget, cancellationToken);
            }
            catch (XmlException)
            {
                // A parser message can contain workbook text and must not reach the caller.
                throw new InvalidDataException("A worksheet contains invalid XML.");
            }
            remaining -= report.Cells.Count;
        }
        if (sheetName is not null && reports.Count == 0)
            throw new ArgumentException("The selected worksheet does not exist.", nameof(sheetName));
        var result = new WorkbookPrintAuditResult
        {
            Success = true,
            Complete = reports.Count > 0 && reports.All(sheet => sheet.Complete),
            SummaryOnly = summaryOnly,
            Sheets = reports
        };
        using var output = new StructureOutputLimit(cancellationToken);
        JsonSerializer.Serialize(output, result);
        return result;
    }

    private readonly record struct PrintRectangle(int Left, int Top, int Right, int Bottom)
    {
        internal bool Intersects(PrintRectangle other) =>
            Left <= other.Right && Right >= other.Left && Top <= other.Bottom && Bottom >= other.Top;

        internal bool Contains(int column, int row) => column >= Left && column <= Right && row >= Top && row <= Bottom;
    }

    private static bool TryRectangle(string address, out PrintRectangle rectangle)
    {
        rectangle = default;
        if (address.Length is 0 or > 25 || address.Any(char.IsWhiteSpace))
            return false;
        int split = address.IndexOf(':');
        string first = split < 0 ? address : address[..split];
        string last = split < 0 ? address : address[(split + 1)..];
        if (!RangeHelpers.TryParseCellReference(first, out int left, out int top) ||
            !RangeHelpers.TryParseCellReference(last, out int right, out int bottom) || left > right || top > bottom)
            return false;
        rectangle = new PrintRectangle(left, top, right, bottom);
        return true;
    }

    private static PrintRectangle[] ParsePrintAreas(string sheet, string? formula)
    {
        if (formula is null or { Length: > 8192 })
            return [];
        string quoted = "'" + sheet.Replace("'", "''", StringComparison.Ordinal) + "'!";
        string plain = sheet + "!";
        var areas = new List<PrintRectangle>();
        var rest = formula.AsSpan().Trim();
        if (!rest.IsEmpty && rest[0] == '=')
            rest = rest[1..].TrimStart();
        while (!rest.IsEmpty && areas.Count < 64)
        {
            if (rest.StartsWith(quoted, StringComparison.OrdinalIgnoreCase))
                rest = rest[quoted.Length..];
            else if (rest.StartsWith(plain, StringComparison.OrdinalIgnoreCase))
                rest = rest[plain.Length..];
            int separator = rest.IndexOf(',');
            var address = separator < 0 ? rest : rest[..separator];
            // Relative defined names depend on Excel's evaluation context.
            // A valid absolute A1 cell has two anchors per endpoint.
            if (address.Count('$') != (address.Contains(':') ? 4 : 2) ||
                !TryRectangle(address.Trim().ToString(), out var area))
                return [];
            areas.Add(area);
            if (separator < 0)
                return [.. areas];
            rest = rest[(separator + 1)..].TrimStart();
        }
        return [];
    }

    // Shared masters can follow their members. The reader already verifies unique ordered
    // addresses, so counts and bounds suffice even for a whole-sheet ref or a summary scan.
    private sealed class PrintSharedGroup
    {
        private PrintRectangle _bounds;
        private PrintRectangle _range;
        private int _members;
        private int _declarations;
        private bool _hasMasterFormula;
        private bool _rangeInScope;
        private int _membersInScope;
        private int _followersInScope;
        internal bool Broken { get; private set; }
        private bool? _direct;

        internal void Add(int column, int row, bool inScope, bool hasFormula, string? range, bool? direct, bool broken, PrintRectangle[] areas)
        {
            if (inScope)
                _membersInScope++;
            _bounds = _members++ == 0 ? new PrintRectangle(column, row, column, row) :
                new PrintRectangle(Math.Min(_bounds.Left, column), Math.Min(_bounds.Top, row),
                    Math.Max(_bounds.Right, column), Math.Max(_bounds.Bottom, row));
            // Followers may carry ignored formula text. Only the master supplies a ref.
            if (range is null)
            {
                if (inScope)
                    _followersInScope++;
                return;
            }
            _declarations++;
            _hasMasterFormula = hasFormula;
            if (TryRectangle(range, out var extent))
            {
                _rangeInScope |= areas.Any(extent.Intersects);
                if (hasFormula && extent.Contains(column, row))
                {
                    _range = extent;
                    _direct = direct;
                    Broken = broken;
                }
            }
        }

        internal bool? DirectAt(int column, int row) =>
            _declarations == 1 && _range.Contains(column, row) ? _direct : null;

        internal void Report(WorkbookPrintSheetAudit report)
        {
            if (_membersInScope == 0 && !_rangeInScope)
                return;
            report.SharedFormulaGroups++;
            string? issue = _declarations switch
            {
                > 1 => "sharedFormulaDuplicateMaster",
                _ when !_hasMasterFormula => "sharedFormulaMissingMaster",
                _ when _range == default => "sharedFormulaInvalidRange",
                _ when !_range.Contains(_bounds.Left, _bounds.Top) ||
                    !_range.Contains(_bounds.Right, _bounds.Bottom) => "sharedFormulaOutsideRange",
                _ => null
            };
            if (issue is not null)
                Broken = false;
            if (Broken)
                report.BrokenReferenceCells += _followersInScope;
            if (issue is not null || _membersInScope > 0 && _direct is null)
                report.MarkIncomplete("unresolvedReference");
            if (issue is not null)
                report.MarkIncomplete(issue);
            else if (_members < (long)(_range.Right - _range.Left + 1) * (_range.Bottom - _range.Top + 1))
                report.SparseSharedFormulaGroups++;
        }
    }

    private static void InspectWorksheet(XmlReader reader, PrintRectangle[] areas, WorkbookPrintSheetAudit report,
        int remaining, bool summaryOnly, ref int arrayBudget, CancellationToken token)
    {
        reader.MoveToContent();
        if (reader.LocalName != "worksheet")
            throw new InvalidDataException("A worksheet relationship has an unexpected target.");
        bool UnsupportedProjection(XmlReader node)
        {
            if (!WorkbookPackageStructure.HasProcessContent(node))
                return false;
            report.MarkIncomplete("alternateMarkup", scanIncomplete: true);
            return true;
        }

        if (UnsupportedProjection(reader))
            return;
        string ns = reader.NamespaceURI;
        var hiddenColumns = new bool[16_385];
        var uncertain = new UncertainVisibility();
        int[]? rowsWithoutVisibility = null;
        var scalarBuffer = new char[1024];
        var cells = new List<WorkbookPrintCell>();
        // Keep confirmed details even if a later record stops the scan. Shared
        // references remain unknown until the complete set of masters is available.
        report.Cells = cells;
        var groups = new Dictionary<uint, PrintSharedGroup>();
        var shared = new List<(int Index, uint Group, int Column, int Row)>();
        bool inSheetData = false, inColumns = false, foundData = false, hiddenRow = false, uncertainRow = false;
        int row = 0, lastColumn = 0, lastColumnDefinition = 0;
        var arrays = new PrintArrays(areas, report);
        Action<int, int, PrintArray> missing = (memberRow, column, array) =>
            ReportCell(memberRow, column, null, "array", array.Direct, array.Broken, false, false,
                memberRow == row && hiddenRow, memberRow == row ? uncertainRow : uncertain.DefaultHiddenRows, null);

        void ReportCell(int cellRow, int column, string? address, string? kind, bool? direct, bool literalBroken,
            bool cached, bool error, bool rowHidden, bool rowUncertain, uint? groupId)
        {
            // A confirmed hidden row or column suffices, even if the other axis is uncertain.
            bool hidden = rowHidden || hiddenColumns[column];
            bool visibilityKnown = hidden || !(rowUncertain || uncertain.ContainsColumn(column));
            if (kind is not null)
            {
                report.FormulaCount++;
                if (!cached)
                {
                    report.MissingCaches++;
                    report.MissingVisibleCache |= visibilityKnown && !hidden;
                }
            }
            if (error)
            {
                if (hidden)
                    report.HiddenErrors++;
                else if (!visibilityKnown)
                    report.UnknownVisibilityErrors++;
                else
                    report.VisibleErrors++;
                if (!cached)
                    report.MarkIncomplete("missingErrorCache");
            }
            if (literalBroken)
                report.BrokenReferenceCells++;
            if (kind is not null and not "shared" && direct is null)
                report.MarkIncomplete("unresolvedReference");
            if (summaryOnly)
                return;
            if (cells.Count == remaining)
            {
                report.Truncated = true;
                report.MarkIncomplete("detailsTruncated");
                return;
            }
            if (groupId.HasValue)
                shared.Add((cells.Count, groupId.Value, column, cellRow));
            string formulaKind = kind switch
            {
                null => "none",
                "normal" or "shared" or "array" or "dataTable" => kind,
                _ => "unknown"
            };
            cells.Add(new WorkbookPrintCell(address ?? FormattableString.Invariant($"{RangeHelpers.ColumnLetters(column)}{cellRow}"), formulaKind, error ? "error" : cached ? "present" : "missing",
                kind == "shared" ? null : direct, rowHidden, hiddenColumns[column])
            {
                HasBrokenReferenceToken = literalBroken,
                VisibilityKnown = visibilityKnown
            });
        }

        while (reader.Read())
        {
            token.ThrowIfCancellationRequested();
            if (reader.NodeType != XmlNodeType.Element)
                continue;
            if (UnsupportedProjection(reader))
                return;
            if (reader.NamespaceURI != ns && (reader.Depth == 1 || inSheetData || inColumns) &&
                HasAlternatePrintData(reader, ns, token, foundData ? null : uncertain))
                report.MarkIncomplete("alternateMarkup", scanIncomplete: true);
            if (reader.Depth == 1)
            {
                inSheetData = reader.NamespaceURI == ns && reader.LocalName == "sheetData";
                inColumns = reader.NamespaceURI == ns && reader.LocalName == "cols";
                if (inSheetData && foundData || inColumns && foundData)
                    throw new InvalidDataException("Unexpected worksheet layout order.");
                foundData |= inSheetData;
                if (inSheetData)
                    uncertain.ResolveColumnRanges();
                if (reader.NamespaceURI == ns && reader.LocalName == "sheetFormatPr" && Flag(reader, "zeroHeight"))
                {
                    uncertain.DefaultHiddenRows = true;
                    // Count each rectangle independently so omitted rows and gaps remain unresolved.
                    rowsWithoutVisibility = [.. areas.Select(area => area.Bottom - area.Top + 1)];
                }
                continue;
            }
            if (reader.NamespaceURI != ns)
                continue;
            if (inColumns && reader.Depth == 2 && reader.LocalName == "col")
            {
                int start = Index(reader, "min", 16_384);
                int end = Index(reader, "max", 16_384);
                if (start <= lastColumnDefinition || start > end)
                    throw new InvalidDataException("Invalid or overlapping worksheet columns.");
                lastColumnDefinition = end;
                if (Flag(reader, "hidden"))
                {
                    for (int i = start; i <= end; i++)
                    {
                        hiddenColumns[i] = true;
                        if (areas.Any(area => area.Left <= i && i <= area.Right))
                            report.HiddenColumns++;
                    }
                }
            }
            if (!inSheetData)
                continue;
            if (reader.Depth == 2 && reader.LocalName == "row")
            {
                int next = reader.GetAttribute("r") is null ? row + 1 : Index(reader, "r", 1_048_576);
                if (next <= row || next > 1_048_576)
                    throw new InvalidDataException("Invalid or unordered worksheet row.");
                arrays.Take(next, 0, missing, token);
                row = next;
                lastColumn = 0;
                hiddenRow = Flag(reader, "hidden");
                uncertainRow = uncertain.DefaultHiddenRows && reader.GetAttribute("hidden") is null;
                if (rowsWithoutVisibility is not null && !uncertainRow)
                {
                    for (int i = 0; i < areas.Length; i++)
                    {
                        if (areas[i].Top <= row && row <= areas[i].Bottom)
                            rowsWithoutVisibility[i]--;
                    }
                }
                if (hiddenRow && areas.Any(area => area.Top <= row && row <= area.Bottom))
                    report.HiddenRows++;
            }
            if (reader.Depth != 3 || reader.LocalName != "c")
                continue;
            string? address = reader.GetAttribute("r");
            if (address is null)
            {
                report.MarkIncomplete("missingCellAddress", scanIncomplete: true);
                continue;
            }
            if (address.Length > 10 || address.Contains('$') || address.Any(char.IsWhiteSpace) ||
                !RangeHelpers.TryParseCellReference(address, out int column, out int cellRow) ||
                cellRow != row || column <= lastColumn)
                throw new InvalidDataException("Invalid or unordered worksheet cell.");
            lastColumn = column;
            bool error = reader.GetAttribute("t") == "e";
            bool text = reader.GetAttribute("t") == "str";
            using var subtree = reader.ReadSubtree();
            string? kind = null, formula = null, group = null, sharedRange = null;
            bool cached = false, foundCache = false;
            while (subtree.Read())
            {
                token.ThrowIfCancellationRequested();
                if (UnsupportedProjection(subtree))
                    return;
                if (subtree.Depth != 1 || subtree.NodeType != XmlNodeType.Element)
                    continue;
                if (subtree.NamespaceURI != ns)
                {
                    if (HasAlternatePrintData(subtree, ns, token))
                        report.MarkIncomplete("alternateMarkup", scanIncomplete: true);
                    continue;
                }
                if (subtree.LocalName == "f")
                {
                    if (kind is not null)
                        throw new InvalidDataException("Multiple formulas in the same saved cell.");
                    kind = subtree.GetAttribute("t") ?? "normal";
                    group = subtree.GetAttribute("si");
                    sharedRange = subtree.GetAttribute("ref");
                    formula = ReadScalar(subtree, scalarBuffer, token);
                }
                else if (subtree.LocalName == "v")
                {
                    if (foundCache)
                        throw new InvalidDataException("Multiple cached values in the same saved cell.");
                    foundCache = true;
                    cached = text;
                    if (!subtree.IsEmptyElement)
                    {
                        while (subtree.Read() && subtree.NodeType != XmlNodeType.EndElement)
                        {
                            token.ThrowIfCancellationRequested();
                            if (subtree.NodeType == XmlNodeType.Element)
                                throw new InvalidDataException("A saved cache contains unexpected elements.");
                            if (!cached && subtree.NodeType is XmlNodeType.Text or XmlNodeType.CDATA)
                            {
                                int read;
                                while ((read = subtree.ReadValueChunk(scalarBuffer, 0, scalarBuffer.Length)) > 0)
                                {
                                    token.ThrowIfCancellationRequested();
                                    if (!scalarBuffer.AsSpan(0, read).IsWhiteSpace())
                                    {
                                        cached = true;
                                        break;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            var member = arrays.Take(row, column, missing, token);
            if (kind is null && !error && member is null)
                continue;
            // Only the top-left data table result carries the definition. Its other
            // results may have no cell record, so a disjoint selection needs a proven extent.
            if (kind == "dataTable" && (sharedRange is null || !TryRectangle(sharedRange, out var table) ||
                table.Left != column || table.Top != row || areas.Any(table.Intersects)))
                report.MarkIncomplete("dataTableFormula", scanIncomplete: true);
            bool? direct = null;
            if (kind is "normal" or "shared" or "array" && !string.IsNullOrEmpty(formula))
                direct = DirectReference(formula, report.SheetName);
            bool broken = formula is not null && ContainsBrokenReference(formula);
            if (member is not null)
            {
                if (kind is null)
                {
                    kind = "array";
                    direct = member.Direct;
                    broken = member.Broken;
                }
                else
                    report.MarkIncomplete("arrayFormula", scanIncomplete: true);
            }
            else if (kind == "array")
                arrays.Add(row, column, sharedRange, group is null && !string.IsNullOrWhiteSpace(formula),
                    direct, broken, ref arrayBudget);
            uint groupId = 0;
            bool grouped = kind == "shared" && uint.TryParse(group, NumberStyles.None, CultureInfo.InvariantCulture, out groupId);
            bool inScope = areas.Any(area => area.Contains(column, row));
            if (grouped)
            {
                if (!groups.TryGetValue(groupId, out var state))
                {
                    if (groups.Count < 65_536)
                        groups.Add(groupId, state = new PrintSharedGroup());
                    else
                        report.MarkIncomplete("sharedGroupLimit");
                }
                state?.Add(column, row, inScope, !string.IsNullOrWhiteSpace(formula), sharedRange, direct, broken, areas);
            }
            else if (kind == "shared" && (inScope ||
                sharedRange is not null && TryRectangle(sharedRange, out var extent) && areas.Any(extent.Intersects)))
            {
                report.MarkIncomplete("unresolvedReference");
                report.MarkIncomplete("sharedFormulaInvalidIndex");
            }
            if (!inScope)
            {
                if (error)
                    report.OutsideErrors++;
                continue;
            }
            ReportCell(row, column, address, kind, direct, broken && (kind != "shared" || sharedRange is not null),
                cached, error, hiddenRow, uncertainRow, grouped ? groupId : null);
        }
        arrays.Take(int.MaxValue, 0, missing, token);
        if (rowsWithoutVisibility is not null)
        {
            for (int i = 0; i < areas.Length; i++)
            {
                var area = areas[i];
                // A hidden column establishes visibility even when the row has no override.
                if (rowsWithoutVisibility[i] > 0 && hiddenColumns.AsSpan(area.Left, area.Right - area.Left + 1).Contains(false))
                {
                    report.MarkIncomplete("defaultHiddenRows", scanIncomplete: true);
                    break;
                }
            }
        }
        foreach (var group in groups.Values)
        {
            token.ThrowIfCancellationRequested();
            group.Report(report);
        }
        if (report.BrokenReferenceCells > 0)
            report.MarkIncomplete("brokenReferenceToken");
        foreach (var member in shared)
        {
            var group = groups.GetValueOrDefault(member.Group);
            cells[member.Index] = cells[member.Index] with
            {
                DirectSheetReference = group?.DirectAt(member.Column, member.Row),
                HasBrokenReferenceToken = cells[member.Index].HasBrokenReferenceToken || group?.Broken == true
            };
        }
        if (!foundData)
            report.MarkIncomplete("missingSheetData", scanIncomplete: true);
    }

    private sealed class UncertainVisibility
    {
        private int[]? _columnEnds;
        internal bool DefaultHiddenRows { get; set; }

        internal void Observe(XmlReader reader)
        {
            if (reader.LocalName == "sheetFormatPr")
                DefaultHiddenRows |= Flag(reader, "zeroHeight");
            if (reader.LocalName != "col" || !Flag(reader, "hidden"))
                return;
            int start = Index(reader, "min", 16_384);
            int end = Index(reader, "max", 16_384);
            if (start > end)
                throw new InvalidDataException("Invalid worksheet column range.");
            _columnEnds ??= new int[16_385];
            _columnEnds[start] = Math.Max(_columnEnds[start], end);
        }

        // Merge overlapping ranges from all alternate branches in one bounded pass before sheetData.
        internal void ResolveColumnRanges()
        {
            if (_columnEnds is null)
                return;
            for (int i = 1; i < _columnEnds.Length; i++)
                _columnEnds[i] = Math.Max(_columnEnds[i], _columnEnds[i - 1]);
        }

        internal bool ContainsColumn(int column) => _columnEnds is not null && column <= _columnEnds[column];
    }

    // Do not guess which markup-compatibility branch Excel will use. Drawings and
    // other unrelated alternatives do not affect the saved formula or visibility audit.
    private static bool HasAlternatePrintData(XmlReader reader, string ns, CancellationToken token,
        UncertainVisibility? uncertain = null)
    {
        // Always consume a foreign subtree. Ignorable children must never
        // be read as if they were direct children of the preceding row.
        using var branches = reader.ReadSubtree();
        if (reader.LocalName != "AlternateContent" || reader.NamespaceURI != WorkbookPackageStructure.MarkupCompatibility)
            return false;

        bool relevant = false;
        while (branches.Read())
        {
            token.ThrowIfCancellationRequested();
            if (branches.NodeType == XmlNodeType.Element && branches.NamespaceURI == ns &&
                branches.LocalName is "sheetFormatPr" or "cols" or "col" or "sheetData" or "row" or "c" or "f" or "v")
            {
                relevant = true;
                uncertain?.Observe(branches);
            }
        }
        return relevant;
    }

    private static int Index(XmlReader reader, string name, int maximum) =>
        int.TryParse(reader.GetAttribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out int value) &&
        value >= 1 && value <= maximum ? value : throw new InvalidDataException("Invalid worksheet index.");

    private static bool Flag(XmlReader reader, string name) => reader.GetAttribute(name) switch
    {
        "1" or "true" => true,
        null or "0" or "false" => false,
        _ => throw new InvalidDataException("Invalid worksheet visibility flag.")
    };

    private static string ReadScalar(XmlReader reader, char[] buffer, CancellationToken token)
    {
        if (reader.IsEmptyElement)
            return "";
        var text = new StringBuilder();
        while (reader.Read() && reader.NodeType != XmlNodeType.EndElement)
        {
            token.ThrowIfCancellationRequested();
            if (reader.NodeType == XmlNodeType.Element)
                throw new InvalidDataException("A saved formula contains unexpected elements.");
            int read;
            while ((read = reader.ReadValueChunk(buffer, 0, buffer.Length)) != 0)
            {
                if (read > 32_767 - text.Length)
                    throw new InvalidDataException("Saved formula size limit exceeded.");
                text.Append(buffer, 0, read);
            }
        }
        return text.ToString();
    }

    private static bool ContainsBrokenReference(string formula)
    {
        if (!formula.Contains("#REF!", StringComparison.OrdinalIgnoreCase))
            return false;
        int brackets = 0;
        for (int i = 0; i < formula.Length; i++)
        {
            char c = formula[i];
            if (brackets > 0)
            {
                if (c == '\'')
                    i++;
                else if (c == '[')
                    brackets++;
                else if (c == ']')
                    brackets--;
            }
            else if (c == '[')
                brackets++;
            else if (c is '"' or '\'')
            {
                i = formula.IndexOf(c, i + 1);
                if (i < 0)
                    return false;
            }
            else if (c == '#' && formula.AsSpan(i).StartsWith("#REF!", StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    // Error literals ending in ! can look like sheet qualifiers. Keep #REF! unresolved.
    private static readonly string[] NonReferenceErrorLiterals =
    [
        "#NULL!", "#DIV/0!", "#VALUE!", "#NUM!", "#SPILL!", "#CONNECT!", "#BLOCKED!",
        "#UNKNOWN!", "#FIELD!", "#CALC!", "#BUSY!", "#PYTHON!"
    ];

    // In Data!B6:Data!B8 the colon follows a cell. In First:'Last Sheet'!B8
    // it follows a sheet name, so attributing B8 to the last sheet would be misleading.
    private static bool IsSheetSpan(string formula, int qualifierStart)
    {
        var prefix = formula.AsSpan(0, qualifierStart).TrimEnd();
        if (prefix.IsEmpty || prefix[^1] != ':')
            return false;
        var left = prefix[..^1].TrimEnd();
        int start = left.Length;
        while (start > 0 && (char.IsLetterOrDigit(left[start - 1]) || left[start - 1] is '$' or '_' or '.'))
            start--;
        // A bare Q1 can also be the first sheet in Q1:Data!A1 (or [1]Q1:Data!A1).
        // Only a qualified cell or an absolute marker disambiguates it here.
        var token = left[start..];
        if (start > 0 && left[start - 1] == ']')
            return true;
        return !(start > 0 && left[start - 1] == '!' || token.Contains('$')) ||
            !RangeHelpers.TryParseCellReference(token.ToString(), out _, out _);
    }

    // Only classify explicit sheet-qualified A1 references. Ignore string literals, including escaped quotes.
    internal static bool? DirectReference(string formula, string currentSheet, Action<string, string>? onReference = null)
    {
        bool? result = false;
        for (int i = 0; i < formula.Length; i++)
        {
            char current = formula[i];
            if (current == '"')
            {
                int end = formula.IndexOf('"', i + 1);
                if (end < 0)
                    return null;
                i = end;
                continue;
            }
            if (current == '[')
            {
                // A table heading may itself look like a reference. Ignore nested selectors
                // and escaped bracket characters, preserving uncertainty for embedded '!'.
                int depth = 1;
                while (depth > 0 && ++i < formula.Length)
                {
                    if (formula[i] == '\'' && i + 1 < formula.Length)
                        i++;
                    else if (formula[i] == '[')
                        depth++;
                    else if (formula[i] == ']')
                        depth--;
                    else if (formula[i] == '!')
                        result = null;
                }
                if (depth != 0)
                    return null;
                continue;
            }
            if (current == '#')
            {
                foreach (string literal in NonReferenceErrorLiterals)
                {
                    if (!formula.AsSpan(i).StartsWith(literal, StringComparison.OrdinalIgnoreCase))
                        continue;
                    int end = i + literal.Length;
                    if (i > 0 && !char.IsWhiteSpace(formula[i - 1]) && !"+-*/^&=<>({,;".Contains(formula[i - 1]) ||
                        end < formula.Length && !char.IsWhiteSpace(formula[end]) && !"+-*/^&%=<>),;}".Contains(formula[end]))
                        result = null;
                    i = end - 1;
                    break;
                }
                continue;
            }
            string target;
            int qualifierStart = i;
            if (current == '\'')
            {
                int start = ++i;
                while (i < formula.Length && (formula[i] != '\'' || i + 1 < formula.Length && formula[i + 1] == '\''))
                    i += formula[i] == '\'' ? 2 : 1;
                if (i + 1 >= formula.Length || formula[i + 1] != '!')
                    return null;
                target = formula[start..i].Replace("''", "'", StringComparison.Ordinal);
                i++;
            }
            else if (current == '!')
            {
                int start = i;
                while (start > 0 && (char.IsLetterOrDigit(formula[start - 1]) || formula[start - 1] is '_' or '.'))
                    start--;
                qualifierStart = start;
                if (start == i || start > 0 && formula[start - 1] is ']' or '#')
                {
                    result = null;
                    continue;
                }
                target = formula[start..i];
            }
            else
                continue;
            int endCell = i + 1;
            while (endCell < formula.Length && (char.IsAsciiLetterOrDigit(formula[endCell]) || formula[endCell] == '$'))
                endCell++;
            // Names can start with A1 (for example A1_Total). Require a complete A1 token.
            bool boundary = endCell == formula.Length || char.IsWhiteSpace(formula[endCell]) ||
                "+-*/^&%=<>:,;)#".Contains(formula[endCell]);
            if (!boundary || target.Contains('[') || target.Contains(':') || IsSheetSpan(formula, qualifierStart) ||
                !RangeHelpers.TryParseCellReference(formula[(i + 1)..endCell], out _, out _))
                result = null;
            else if (!target.Equals(currentSheet, StringComparison.OrdinalIgnoreCase))
            {
                if (onReference is null)
                    return true;
                onReference(target, formula[(i + 1)..endCell]);
                if (result.HasValue)
                    result = true;
            }
        }
        return result;
    }
}
