using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

public static partial class WorkbookPackageComparison
{
    // Keep diagnostic labels separate from exception messages and workbook content.
    private sealed class CellReadContext(string side)
    {
        internal string Side { get; set; } = side;
        private string? _part;
        private string _reason = "unsupportedMetadata";

        internal void Enter(string reason, string? part = null)
        {
            _reason = reason;
            _part = part;
        }

        internal InvalidDataException Invalid(string reason)
        {
            _reason = reason;
            return new InvalidDataException();
        }

        internal WorkbookCellChanges Failure(Exception error, CancellationToken token, WorkbookCellChanges? progress = null)
        {
            token.ThrowIfCancellationRequested();
            return new WorkbookCellChanges
            {
                Unsupported = true,
                ReasonCode = error is XmlException || error.InnerException is XmlException ? "xmlReadFailure" : _reason,
                Side = Side,
                Part = _part,
                MatchedSheets = progress?.MatchedSheets,
                ComparedSheets = progress?.ComparedSheets ?? 0
            };
        }
    }

    private static WorkbookCellChanges CompareCells(FileStream beforeFile, PackageInventory before,
        FileStream afterFile, PackageInventory after, CancellationToken token)
    {
        var result = new WorkbookCellChanges();
        var context = new CellReadContext("before");
        try
        {
            var left = new CellBook(beforeFile, before, token, context);
            context.Side = "after";
            var right = new CellBook(afterFile, after, token, context);
            result.MatchedSheets = left.Sheets.Keys.Count(right.Sheets.ContainsKey);
            left.ReadLookups();
            right.ReadLookups();
            foreach (string name in left.Sheets.Keys.Union(right.Sheets.Keys, StringComparer.Ordinal))
            {
                token.ThrowIfCancellationRequested();
                if (!left.Sheets.TryGetValue(name, out var a))
                {
                    result.AddedSheets++;
                    result.Sample("addedSheet", name);
                }
                else if (!right.Sheets.TryGetValue(name, out var b))
                {
                    result.RemovedSheets++;
                    result.Sample("removedSheet", name);
                }
                else
                {
                    CompareSheet(name, left.Read(a, name, result.BrokenReferenceSamplesBefore),
                        right.Read(b, name, result.BrokenReferenceSamplesAfter), result, token);
                    result.ComparedSheets++;
                }
            }
            result.BrokenReferenceFormulasBefore = left.BrokenReferenceFormulas;
            result.BrokenReferenceFormulasAfter = right.BrokenReferenceFormulas;
            return result;
        }
        // Coverage survives, but change counts and samples are valid only after the full scan.
        catch (InvalidDataException error) { return context.Failure(error, token, result); }
        catch (XmlException error) { return context.Failure(error, token, result); }
    }

    private sealed record SavedCell(string? Formula, string? Value, string Style, SharedCellFormula? Group);
    private sealed class CellSheet(string defaultStyle)
    {
        internal readonly Dictionary<int, bool?> Rows = [];
        internal bool ZeroHeight;
        internal readonly Dictionary<string, SavedCell> Cells = new(StringComparer.Ordinal);
        internal readonly string DefaultStyle = defaultStyle;
    }

    private static void CompareSheet(string name, CellSheet left, CellSheet right, WorkbookCellChanges result,
        CancellationToken token)
    {
        if (left.ZeroHeight != right.ZeroHeight)
        {
            result.DefaultRowVisibilityChanges++;
            result.Sample("defaultRowVisibility", name);
        }
        foreach (int row in left.Rows.Keys.Union(right.Rows.Keys))
        {
            token.ThrowIfCancellationRequested();
            if (!left.Rows.TryGetValue(row, out bool? wasHidden))
            {
                result.AddedRows++;
                result.Sample("addedRow", name, row.ToString(CultureInfo.InvariantCulture));
            }
            if (!right.Rows.TryGetValue(row, out bool? hidden))
            {
                result.RemovedRows++;
                result.Sample("removedRow", name, row.ToString(CultureInfo.InvariantCulture));
            }
            // With a hidden default, an explicit false can override the default. Do not
            // multiply a single default change across all the rows that omit the flag.
            if (left.ZeroHeight || right.ZeroHeight ? wasHidden != hidden : wasHidden.GetValueOrDefault() != hidden.GetValueOrDefault())
            {
                result.RowVisibilityChanges++;
                result.Sample("rowVisibility", name, row.ToString(CultureInfo.InvariantCulture));
            }
        }
        foreach (string address in left.Cells.Keys.Union(right.Cells.Keys, StringComparer.Ordinal))
        {
            token.ThrowIfCancellationRequested();
            var a = left.Cells.GetValueOrDefault(address);
            var b = right.Cells.GetValueOrDefault(address);
            if (!SameFormula(a, b, address))
            {
                result.Formulas++;
                result.Sample("formula", name, address);
            }
            if ((a?.Formula is null ? a?.Value : null) != (b?.Formula is null ? b?.Value : null))
            {
                result.Constants++;
                result.Sample("constant", name, address);
            }
            if (a?.Formula is not null && b?.Formula is not null && a.Value != b.Value)
            {
                result.Caches++;
                result.Sample("cache", name, address);
            }
            if ((a?.Style ?? left.DefaultStyle) != (b?.Style ?? right.DefaultStyle))
            {
                result.Styles++;
                result.Sample("style", name, address);
            }
        }
    }

    private sealed partial class CellBook
    {
        private readonly FileStream _file;
        private readonly PackageInventory _inventory;
        private readonly CancellationToken _token;
        private readonly List<string> _strings = [];
        private readonly CellReadContext _context;
        private readonly string _side;
        private readonly string? _relationshipsPart;
        private readonly WorkbookPackageRelationship[] _relationships;
        private string[] _styles = [""];
        // Only one worksheet per side is retained alongside the shared string table.
        private const int MaxResidentRecords = 500_000;
        private const int MaxBookRecords = 1_000_000;
        private int _remainingRecords = MaxBookRecords;
        private int _remainingResidentRecords = MaxResidentRecords;
        private long _remainingBytes = 64 * 1024 * 1024;
        internal int BrokenReferenceFormulas { get; private set; }
        internal Dictionary<string, string> Sheets { get; }

        internal CellBook(FileStream file, PackageInventory inventory, CancellationToken token, CellReadContext context)
        {
            _context = context;
            _side = context.Side;
            _file = file;
            _inventory = inventory;
            _token = token;
            context.Enter("unsupportedLayout");
            var snapshot = WorkbookPackageStructure.ReadLayout(inventory.Metadata, inventory.Hashes.Keys,
                inventory.CodeNames, token, includeParentStyles: false,
                inspectingPart: part => context.Enter("unsupportedLayout", part));
            Sheets = snapshot.Sheets.Where(s => s.SheetType == "worksheet")
                .ToDictionary(s => s.Name, s => s.PartName, StringComparer.Ordinal);
            _relationshipsPart = snapshot.WorkbookRelationshipsPart;
            _relationships = snapshot.Relationships.Where(r => r.OwnerPart == snapshot.WorkbookPart).ToArray();
        }

        private string? Related(string kind)
        {
            _context.Enter("unsupportedRelationship", _relationshipsPart);
            var links = _relationships.Where(r => WorkbookPackageStructure.IsRelationship(r.Type, kind)).ToArray();
            if (links.Length == 0)
                return null;
            if (links.Length != 1 || links[0].External || links[0].TargetExists != true)
                throw new InvalidDataException();
            return links[0].TargetPart;
        }

        internal void ReadLookups()
        {
            _context.Side = _side;
            if (Related("styles") is string styles)
            {
                // The target exists, but only parts with a declared structural content type were captured.
                if (_inventory.Metadata.ContainsKey(styles))
                    _context.Enter("unsupportedStyles", styles);
                else
                    _context.Enter("unsupportedMetadata", ContentTypesEntry);
                _styles = WorkbookPackageStructure.CellStyleHashes(
                    WorkbookPackageStructure.ReadXml(_inventory.Metadata, styles, "styleSheet", _token), _token);
                if (_styles.Length == 0)
                    throw new InvalidDataException();
            }
            if (Related("sharedStrings") is string strings)
            {
                _context.Enter("unsupportedSharedStrings", strings);
                Scan(strings, "sst", (reader, ns) =>
                {
                    if (reader.LocalName == "AlternateContent")
                        throw _context.Invalid("alternateContent");
                    if (reader.Depth == 1 && reader.LocalName == "si" && reader.NamespaceURI == ns.NamespaceName)
                        _strings.Add(Text(Record(reader), ns));
                });
            }
        }

        private void Scan(string part, string root, Action<XmlReader, XNamespace> visit)
        {
            var entry = _inventory.Entries[part];
            if ((_remainingBytes -= entry.Length) < 0)
                throw _context.Invalid("xmlByteLimit");
            using var payload = new ZipPayloadStream(_file, entry.DataOffset, entry.CompressedLength,
                entry.Method == Deflated, _token);
            using var inflated = entry.Method == Deflated ? new DeflateStream(payload, CompressionMode.Decompress) : null;
            using var reader = XmlReader.Create(inflated ?? (Stream)payload, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = MaxPartBytes
            });
            if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != root ||
                reader.NamespaceURI is not ("http://schemas.openxmlformats.org/spreadsheetml/2006/main" or
                    "http://purl.oclc.org/ooxml/spreadsheetml/main"))
                throw new InvalidDataException();
            XNamespace ns = reader.NamespaceURI;
            if (WorkbookPackageStructure.HasProcessContent(reader))
                throw _context.Invalid("alternateContent");
            while (reader.Read())
            {
                _token.ThrowIfCancellationRequested();
                if (WorkbookPackageStructure.HasProcessContent(reader))
                    throw _context.Invalid("alternateContent");
                if (reader.NodeType is XmlNodeType.Element or XmlNodeType.EndElement)
                    visit(reader, ns);
            }
        }

        private void CountRecord()
        {
            if (--_remainingRecords < 0 || --_remainingResidentRecords < 0)
                throw _context.Invalid("recordLimit");
        }

        private XElement Record(XmlReader reader)
        {
            CountRecord();
            using var subtree = reader.ReadSubtree();
            var record = XElement.Load(subtree, LoadOptions.PreserveWhitespace);
            if (record.Descendants().Any(e => e.Name.LocalName == "AlternateContent" ||
                e.Attribute(WorkbookPackageStructure.ProcessContent) is not null))
                throw _context.Invalid("alternateContent");
            return record;
        }

        internal CellSheet Read(string part, string sheetName, List<WorkbookBrokenReferenceLocation> brokenReferences)
        {
            _context.Side = _side;
            _context.Enter("unsupportedWorksheet", part);
            var sheet = new CellSheet(_styles[0]);
            _remainingResidentRecords = MaxResidentRecords - _strings.Count;
            var arrays = new List<ArrayCellFormula>();
            var groups = new Dictionary<uint, SharedCellFormula>();
            bool found = false, inData = false, foundFormat = false;
            int row = 0;
            Scan(part, "worksheet", (reader, ns) =>
            {
                bool opening = reader.NodeType == XmlNodeType.Element;
                if (opening && reader.NamespaceURI == ns.NamespaceName && reader.LocalName is "sheetData" or "sheetFormatPr" && reader.Depth != 1)
                    throw _context.Invalid("unsupportedWorksheet");
                if (opening && reader.Depth == 1 && reader.LocalName == "sheetFormatPr" && reader.NamespaceURI == ns.NamespaceName)
                {
                    if (foundFormat)
                        throw _context.Invalid("duplicateSheetFormat");
                    foundFormat = true;
                    sheet.ZeroHeight = Flag(reader, "zeroHeight");
                }
                else if (reader.Depth == 1 && reader.LocalName == "sheetData" && reader.NamespaceURI == ns.NamespaceName)
                {
                    if (opening && found)
                        throw new InvalidDataException();
                    found = true;
                    inData = opening && !reader.IsEmptyElement;
                }
                else if (inData)
                {
                    if (reader.NamespaceURI != ns.NamespaceName)
                        throw new InvalidDataException();
                    if (reader.Depth == 2 && reader.LocalName == "row")
                    {
                        if (opening)
                        {
                            CountRecord();
                            _context.Enter("invalidRow", part);
                            row = Index(reader, "r", 1048576);
                            bool? hidden = reader.GetAttribute("hidden") is null ? null : Flag(reader, "hidden");
                            if (!sheet.Rows.TryAdd(row, hidden))
                                throw _context.Invalid("duplicateRow");
                            _context.Enter("unsupportedWorksheet", part);
                        }
                    }
                    else if (reader.Depth == 3 && reader.LocalName == "c" && opening)
                    {
                        string address = reader.GetAttribute("r") ?? "";
                        if (address.Length is 0 or > 10 || address.Any(c => !char.IsAsciiLetterUpper(c) && !char.IsAsciiDigit(c)) ||
                            !RangeHelpers.TryParseCellReference(address, out int column, out int cellRow) || cellRow != row ||
                            address.AsSpan().TrimStart("ABCDEFGHIJKLMNOPQRSTUVWXYZ").StartsWith("0", StringComparison.Ordinal))
                            throw _context.Invalid("invalidCellAddress");
                        var cell = Record(reader);
                        // Inspect physical formula text once, before expanding arrays or resolving shared members.
                        if (cell.Element(ns + "f") is { } formula &&
                            ((string?)formula.Attribute("t") != "shared" || formula.Attribute("ref") is not null) &&
                            ContainsBrokenReference(formula.Value))
                        {
                            BrokenReferenceFormulas++;
                            if (brokenReferences.Count < 128)
                                brokenReferences.Add(new(sheetName, address));
                        }
                        if (!sheet.Cells.TryAdd(address, Parse(cell, ns, groups, column, row, arrays)))
                            throw _context.Invalid("duplicateCell");
                    }
                    else
                        throw new InvalidDataException();
                }
            });
            if (!found)
                throw new InvalidDataException();
            foreach (var group in groups.Values)
            {
                _token.ThrowIfCancellationRequested();
                if (!group.Valid)
                    throw _context.Invalid("sharedFormula");
            }
            ApplyArrays(sheet, arrays);
            return sheet;
        }

        private string Text(XElement element, XNamespace ns)
        {
            // Resolve once, keeping comparisons bounded even for frequently reused long strings.
            string text = string.Concat(element.Elements().Select(e => e.Name == ns + "t" ? e.Value :
                e.Name == ns + "r" ? e.Element(ns + "t")?.Value : null));
            if (text.Length > 65534)
                throw _context.Invalid("textLimit");
            return "s:" + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));
        }

        private string Lookup(IReadOnlyList<string> values, string? raw, string reason) =>
            int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index < values.Count
                ? values[index] : throw _context.Invalid(reason);

        private SavedCell Parse(XElement cell, XNamespace ns, Dictionary<uint, SharedCellFormula> groups, int column, int row,
            List<ArrayCellFormula> arrays)
        {
            var f = cell.Element(ns + "f");
            SharedCellFormula? group = null;
            if ((string?)f?.Attribute("t") == "shared")
            {
                if (!uint.TryParse((string?)f.Attribute("si"), NumberStyles.None, CultureInfo.InvariantCulture, out uint id))
                    throw _context.Invalid("sharedFormula");
                if (!groups.TryGetValue(id, out group))
                    groups.Add(id, group = new SharedCellFormula());
                if (!group.Add(column, row, (string?)f.Attribute("ref"), f.Value))
                    throw _context.Invalid("sharedFormula");
            }
            else if ((string?)f?.Attribute("t") == "array")
                arrays.Add(ReadArray(f, column, row));
            else if ((string?)f?.Attribute("t") is { } kind and not "normal")
                throw _context.Invalid(kind switch
                {
                    "dataTable" => "dataTableFormula",
                    _ => "unsupportedFormula"
                });
            if ((group is null && f?.Value.Length == 0) || cell.Elements(ns + "f").Skip(1).Any() ||
                cell.Elements(ns + "v").Skip(1).Any() || cell.Elements(ns + "is").Skip(1).Any())
                throw _context.Invalid("invalidCell");
            string? raw = cell.Element(ns + "v")?.Value;
            string type = (string?)cell.Attribute("t") ?? "n";
            var inline = cell.Element(ns + "is");
            string? value = type switch
            {
                "inlineStr" when inline is not null && raw is null => Text(inline, ns),
                _ when inline is not null => throw _context.Invalid("invalidCell"),
                "s" => Lookup(_strings, raw, "invalidSharedStringIndex"),
                "n" when raw == "" => null,
                "str" or "n" or "b" or "d" or "e" => raw is null ? null : type + ":" + raw,
                _ => throw _context.Invalid("unsupportedCellType")
            };
            return new SavedCell(f?.Value, value, Lookup(_styles, (string?)cell.Attribute("s") ?? "0", "invalidStyleIndex"), group);
        }
    }
}
