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
    private static WorkbookCellChanges CompareCells(FileStream beforeFile, PackageInventory before,
        FileStream afterFile, PackageInventory after, CancellationToken token)
    {
        try
        {
            var left = new CellBook(beforeFile, before, token);
            var right = new CellBook(afterFile, after, token);
            var result = new WorkbookCellChanges();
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
                    CompareSheet(name, left.Read(a), right.Read(b), result, token);
                }
            }
            return result;
        }
        catch (InvalidDataException) { return Unsupported(); }
        catch (XmlException) { return Unsupported(); }

        WorkbookCellChanges Unsupported()
        {
            // Discard partial counts and parser messages (they can contain workbook data).
            token.ThrowIfCancellationRequested();
            return new WorkbookCellChanges { Unsupported = true };
        }
    }

    private sealed record SavedCell(string? Formula, string? Value, string Style);
    private sealed class CellSheet(string defaultStyle)
    {
        internal readonly HashSet<int> Rows = [];
        internal readonly Dictionary<string, SavedCell> Cells = new(StringComparer.Ordinal);
        internal readonly string DefaultStyle = defaultStyle;
    }

    private static void CompareSheet(string name, CellSheet left, CellSheet right, WorkbookCellChanges result,
        CancellationToken token)
    {
        foreach (int row in left.Rows.Except(right.Rows))
        {
            result.RemovedRows++;
            result.Sample("removedRow", name, row.ToString(CultureInfo.InvariantCulture));
        }
        foreach (int row in right.Rows.Except(left.Rows))
        {
            result.AddedRows++;
            result.Sample("addedRow", name, row.ToString(CultureInfo.InvariantCulture));
        }
        foreach (string address in left.Cells.Keys.Union(right.Cells.Keys, StringComparer.Ordinal))
        {
            token.ThrowIfCancellationRequested();
            var a = left.Cells.GetValueOrDefault(address);
            var b = right.Cells.GetValueOrDefault(address);
            if (a?.Formula != b?.Formula)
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

    private sealed class CellBook
    {
        private readonly FileStream _file;
        private readonly PackageInventory _inventory;
        private readonly CancellationToken _token;
        private readonly List<string> _strings = [];
        private readonly string[] _styles;
        private int _remainingRecords = 500_000;
        private long _remainingBytes = 64 * 1024 * 1024;
        internal Dictionary<string, string> Sheets { get; }

        internal CellBook(FileStream file, PackageInventory inventory, CancellationToken token)
        {
            _file = file;
            _inventory = inventory;
            _token = token;
            var snapshot = WorkbookPackageStructure.ReadSnapshot(inventory.Metadata, inventory.Hashes.Keys,
                inventory.CodeNames, token, requireExplicitTabs: true);
            Sheets = snapshot.Sheets.Where(s => s.SheetType == "worksheet")
                .ToDictionary(s => s.Name, s => s.PartName, StringComparer.Ordinal);
            string? Related(string kind)
            {
                var links = snapshot.Relationships.Where(r => r.OwnerPart == snapshot.WorkbookPart &&
                    WorkbookPackageStructure.IsRelationship(r.Type, kind)).ToArray();
                if (links.Length == 0)
                    return null;
                if (links.Length != 1 || links[0].TargetExists != true)
                    throw new InvalidDataException();
                return links[0].TargetPart;
            }

            _styles = Related("styles") is string styles ? WorkbookPackageStructure.CellStyleHashes(
                WorkbookPackageStructure.ReadXml(inventory.Metadata, styles, "styleSheet", token), token) : [""];
            if (_styles.Length == 0)
                throw new InvalidDataException();
            if (Related("sharedStrings") is string strings)
                Scan(strings, "sst", (reader, ns) =>
                {
                    if (reader.LocalName == "AlternateContent")
                        throw new InvalidDataException();
                    if (reader.Depth == 1 && reader.LocalName == "si" && reader.NamespaceURI == ns.NamespaceName)
                        _strings.Add(Text(Record(reader), ns));
                });
        }

        private void Scan(string part, string root, Action<XmlReader, XNamespace> visit)
        {
            var entry = _inventory.Entries[part];
            if ((_remainingBytes -= entry.Length) < 0)
                throw new InvalidDataException();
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
            while (reader.Read())
            {
                _token.ThrowIfCancellationRequested();
                if (reader.NodeType is XmlNodeType.Element or XmlNodeType.EndElement)
                    visit(reader, ns);
            }
        }

        private XElement Record(XmlReader reader)
        {
            if (--_remainingRecords < 0)
                throw new InvalidDataException();
            using var subtree = reader.ReadSubtree();
            var record = XElement.Load(subtree, LoadOptions.PreserveWhitespace);
            if (record.Descendants().Any(e => e.Name.LocalName == "AlternateContent"))
                throw new InvalidDataException();
            return record;
        }

        internal CellSheet Read(string part)
        {
            var sheet = new CellSheet(_styles[0]);
            bool found = false, inData = false;
            int row = 0;
            Scan(part, "worksheet", (reader, ns) =>
            {
                bool opening = reader.NodeType == XmlNodeType.Element;
                if (reader.Depth == 1 && reader.LocalName == "sheetData" && reader.NamespaceURI == ns.NamespaceName)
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
                            row = Index(reader, "r", 1048576);
                            if (--_remainingRecords < 0 || !sheet.Rows.Add(row))
                                throw new InvalidDataException();
                        }
                    }
                    else if (reader.Depth == 3 && reader.LocalName == "c" && opening)
                    {
                        string address = reader.GetAttribute("r") ?? "";
                        if (address.Length is 0 or > 10 || address.Any(c => !char.IsAsciiLetterUpper(c) && !char.IsAsciiDigit(c)) ||
                            !RangeHelpers.TryParseCellReference(address, out _, out int cellRow) || cellRow != row ||
                            address.AsSpan().TrimStart("ABCDEFGHIJKLMNOPQRSTUVWXYZ").StartsWith("0", StringComparison.Ordinal) ||
                            !sheet.Cells.TryAdd(address, Parse(Record(reader), ns)))
                            throw new InvalidDataException();
                    }
                    else
                        throw new InvalidDataException();
                }
            });
            if (!found)
                throw new InvalidDataException();
            return sheet;
        }

        private static string Text(XElement element, XNamespace ns)
        {
            // Resolve once, keeping comparisons bounded even for frequently reused long strings.
            string text = string.Concat(element.Elements().Select(e => e.Name == ns + "t" ? e.Value :
                e.Name == ns + "r" ? e.Element(ns + "t")?.Value : null));
            if (text.Length > 65534)
                throw new InvalidDataException();
            return "s:" + Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));
        }

        private static string Lookup(IReadOnlyList<string> values, string? raw) =>
            int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index < values.Count
                ? values[index] : throw new InvalidDataException();

        private SavedCell Parse(XElement cell, XNamespace ns)
        {
            var f = cell.Element(ns + "f");
            if (f is not null && ((string?)f.Attribute("t") is not (null or "normal") || f.Value.Length == 0) ||
                cell.Elements(ns + "f").Skip(1).Any() || cell.Elements(ns + "v").Skip(1).Any() ||
                cell.Elements(ns + "is").Skip(1).Any())
                throw new InvalidDataException();
            string? raw = cell.Element(ns + "v")?.Value;
            string type = (string?)cell.Attribute("t") ?? "n";
            var inline = cell.Element(ns + "is");
            string? value = type switch
            {
                "inlineStr" when inline is not null && raw is null => Text(inline, ns),
                _ when inline is not null => throw new InvalidDataException(),
                "s" => Lookup(_strings, raw),
                "n" when raw == "" => null,
                "str" or "n" or "b" or "d" or "e" => raw is null ? null : type + ":" + raw,
                _ => throw new InvalidDataException()
            };
            return new SavedCell(f?.Value, value, Lookup(_styles, (string?)cell.Attribute("s") ?? "0"));
        }
    }
}
