using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Sbroenne.ExcelMcp.Core.Models;

namespace Sbroenne.ExcelMcp.Core.Utilities;

/// <summary>Reads selected, bounded metadata from already verified saved workbook packages.</summary>
internal static class WorkbookPackageStructure
{
    private const int MaxRecords = 4096;
    private const int MaxMetadataBytes = 2 * 1024 * 1024;
    private const int MaxMetadataTotalBytes = 16 * 1024 * 1024;
    private const int MaxTextLength = 2048;
    private static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace TransitionalSpreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace StrictSpreadsheet = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    internal const string MarkupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private static readonly XName AlternateContent = XName.Get("AlternateContent", MarkupCompatibility);
    internal static readonly XName ProcessContent = XName.Get("ProcessContent", MarkupCompatibility);

    // mc:ProcessContent can promote a wrapper's children into indexed collections.
    internal static bool HasProcessContent(XmlReader reader) =>
        reader.NodeType == XmlNodeType.Element && reader.GetAttribute(ProcessContent.LocalName, MarkupCompatibility) is not null;
    private const string TransitionalRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string StrictRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships/";

    internal static WorkbookPackageStructureReport Compare(
        IReadOnlyDictionary<string, byte[]> beforeMetadata, IReadOnlyCollection<string> beforePartNames,
        IReadOnlyDictionary<string, string?> beforeCodeNames,
        IReadOnlyDictionary<string, byte[]> afterMetadata, IReadOnlyCollection<string> afterPartNames,
        IReadOnlyDictionary<string, string?> afterCodeNames, CancellationToken cancellationToken)
    {
        var before = ReadSnapshot(beforeMetadata, beforePartNames, beforeCodeNames, cancellationToken);
        var after = ReadSnapshot(afterMetadata, afterPartNames, afterCodeNames, cancellationToken);
        return new WorkbookPackageStructureReport
        {
            Before = before,
            After = after,
            ParentStyleMappings = MapParentStyles(before.ParentStyles, after.ParentStyles, cancellationToken)
        };
    }

    internal sealed record WorkbookLayout(string WorkbookPart, XElement Workbook, List<WorkbookPackageSheet> Sheets,
        List<WorkbookPackageRelationship> Relationships, List<WorkbookPackageParentStyle> ParentStyles,
        string? WorkbookRelationshipsPart);

    internal static WorkbookLayout ReadLayout(
        IReadOnlyDictionary<string, byte[]> metadata, IReadOnlyCollection<string> partNames,
        IReadOnlyDictionary<string, string?> codeNames, CancellationToken cancellationToken, bool includeParentStyles,
        Action<string>? inspectingPart = null)
    {
        long total = 0;
        foreach (var bytes in metadata.Values)
        {
            cancellationToken.ThrowIfCancellationRequested();
            total += bytes.Length;
            if (bytes.Length > MaxMetadataBytes || total > MaxMetadataTotalBytes)
                throw new InvalidDataException("The package structure metadata exceeds its size limit.");
        }

        // OPC references compare part names without ASCII case. Report the exact ZIP entry spelling.
        var parts = partNames.ToDictionary(name => name, StringComparer.OrdinalIgnoreCase);
        var relationships = ReadRelationships(metadata, parts, cancellationToken, inspectingPart);
        inspectingPart?.Invoke("_rels/.rels");
        var roots = relationships.Where(item => item.OwnerPart.Length == 0 && !item.External &&
            IsRelationship(item.Type, "officeDocument")).ToArray();
        if (roots.Length != 1 || roots[0].TargetExists != true)
            throw new InvalidDataException("The structure report requires one existing internal root workbook relationship.");
        string workbookPart = roots[0].TargetPart!;
        inspectingPart?.Invoke(workbookPart);
        var workbook = ReadXml(metadata, workbookPart, "workbook", cancellationToken);
        var sheetNamespace = workbook.Name.Namespace;
        RequireSpreadsheetNamespace(sheetNamespace);
        var workbookRelationships = relationships.Where(item => item.OwnerPart == workbookPart)
            .ToDictionary(item => item.Id, StringComparer.Ordinal);
        // Skipping a tab can silently assign localSheetId to a different sheet.
        if (HasAlternateCollection(workbook, sheetNamespace + "sheets") ||
            workbook.Elements(sheetNamespace + "sheets").Elements().Any(item => item.Name != sheetNamespace + "sheet"))
            throw new InvalidDataException("Unsupported worksheet collection markup.");
        string? relationshipPart = parts.GetValueOrDefault(RelationshipPart(workbookPart));
        var sheets = ReadSheets(workbook, workbookRelationships, codeNames, cancellationToken, inspectingPart, relationshipPart);
        var styles = includeParentStyles ? ReadParentStyles(metadata, workbookRelationships.Values, cancellationToken) : [];
        return new WorkbookLayout(workbookPart, workbook, sheets, relationships, styles, relationshipPart);
    }

    private static WorkbookPackageStructureSnapshot ReadSnapshot(
        IReadOnlyDictionary<string, byte[]> metadata, IReadOnlyCollection<string> partNames,
        IReadOnlyDictionary<string, string?> codeNames, CancellationToken cancellationToken)
    {
        var layout = ReadLayout(metadata, partNames, codeNames, cancellationToken, includeParentStyles: true);
        var names = ReadDefinedNames(layout.Workbook, layout.Sheets, cancellationToken);
        var reachable = ReachableParts(layout.Relationships, cancellationToken);
        var unreachable = partNames.Where(name => name != WorkbookPackageComparison.ContentTypesEntry &&
                GetRelationshipOwner(name) is null && !reachable.Contains(name))
            .Order(StringComparer.Ordinal).ToArray();
        RequireRecordCount(unreachable.Length);

        return new WorkbookPackageStructureSnapshot
        {
            WorkbookPart = layout.WorkbookPart,
            Sheets = layout.Sheets,
            Relationships = layout.Relationships,
            DefinedNames = names,
            ParentStyles = layout.ParentStyles,
            UnreachableParts = unreachable
        };
    }

    private static List<WorkbookPackageRelationship> ReadRelationships(
        IReadOnlyDictionary<string, byte[]> metadata, Dictionary<string, string> parts, CancellationToken cancellationToken,
        Action<string>? inspectingPart)
    {
        var result = new List<WorkbookPackageRelationship>();
        foreach (string part in metadata.Keys.Order(StringComparer.Ordinal))
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? ownerPath = GetRelationshipOwner(part);
            if (ownerPath is null)
                continue;
            inspectingPart?.Invoke(part);
            string? existingOwner = parts.GetValueOrDefault(ownerPath);
            string owner = existingOwner ?? ownerPath;
            var root = ReadXml(metadata, part, "Relationships", cancellationToken);
            if (root.Name.Namespace != PackageRelationships)
                throw new InvalidDataException("The package relationship metadata has an unsupported namespace.");
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (var relationship in root.Elements())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (relationship.Name != PackageRelationships + "Relationship")
                    throw new InvalidDataException("The package relationship metadata contains an unexpected element.");
                string id = RequiredText(relationship, "Id");
                string type = RequiredText(relationship, "Type");
                if (!ids.Add(id))
                    throw new InvalidDataException("The package relationship metadata contains duplicate IDs.");
                string? mode = (string?)relationship.Attribute("TargetMode");
                if (mode is not (null or "Internal" or "External"))
                    throw new InvalidDataException("The package relationship metadata contains an invalid target mode.");
                bool external = mode == "External";
                string target = RequiredText(relationship, "Target");
                // A fragment-only hyperlink identifies a location, not a ZIP part. Never expose or follow it.
                bool localAnchor = !external && IsRelationship(type, "hyperlink") &&
                    target.StartsWith('#') && !target.AsSpan(1).IsWhiteSpace();
                string? resolved = external || localAnchor ? null : ResolveTarget(owner, target);
                string? existingTarget = resolved is null ? null : parts.GetValueOrDefault(resolved);
                result.Add(new WorkbookPackageRelationship
                {
                    OwnerPart = owner,
                    OwnerExists = owner.Length == 0 || existingOwner is not null,
                    Id = id,
                    Type = type,
                    External = external,
                    TargetPart = existingTarget ?? resolved,
                    LocalAnchor = localAnchor,
                    TargetExists = resolved is null ? null : existingTarget is not null
                });
                RequireRecordCount(result.Count);
            }
        }
        return result;
    }

    private static List<WorkbookPackageSheet> ReadSheets(XElement workbook,
        Dictionary<string, WorkbookPackageRelationship> relationships,
        IReadOnlyDictionary<string, string?> codeNames, CancellationToken cancellationToken,
        Action<string>? inspectingPart, string? relationshipPart)
    {
        XNamespace ns = workbook.Name.Namespace;
        if (workbook.Elements(ns + "sheets").Take(2).Count() != 1)
            throw new InvalidDataException("The workbook must have one saved sheets collection.");
        var result = new List<WorkbookPackageSheet>();
        var ids = new HashSet<uint>();
        var sheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var relationshipIds = new HashSet<string>(StringComparer.Ordinal);
        var targets = new HashSet<string>(StringComparer.Ordinal);
        foreach (var sheet in workbook.Elements(ns + "sheets").Elements(ns + "sheet"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            string name = RequiredText(sheet, "name");
            uint sheetId = ReadUnsigned(RequiredText(sheet, "sheetId"));
            string? relationshipId = (string?)sheet.Attribute(XName.Get("id", TransitionalRelationships.TrimEnd('/'))) ??
                (string?)sheet.Attribute(XName.Get("id", StrictRelationships.TrimEnd('/')));
            if (sheetId == 0 || !ids.Add(sheetId) || !sheetNames.Add(name) ||
                string.IsNullOrEmpty(relationshipId) || !relationshipIds.Add(relationshipId))
                throw new InvalidDataException("The workbook contains an invalid or ambiguous sheet identity or relationship.");
            if (!relationships.TryGetValue(relationshipId, out var relationship) || relationship.External ||
                relationship.TargetExists != true ||
                !(IsRelationship(relationship.Type, "worksheet") || IsRelationship(relationship.Type, "chartsheet") ||
                  IsRelationship(relationship.Type, "dialogsheet") ||
                  relationship.Type is "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" or
                      "http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet") ||
                !targets.Add(relationship.TargetPart!))
            {
                if (relationshipPart is not null)
                    inspectingPart?.Invoke(relationshipPart);
                throw new InvalidDataException("The workbook contains an invalid or ambiguous sheet identity or relationship.");
            }
            if (!codeNames.TryGetValue(relationship.TargetPart!, out string? codeName))
            {
                inspectingPart?.Invoke(WorkbookPackageComparison.ContentTypesEntry);
                throw new InvalidDataException("The sheet structural metadata was not captured from its declared content type.");
            }
            if (codeName?.Length > MaxTextLength)
                throw new InvalidDataException("A saved sheet codeName exceeds the structure text limit.");
            result.Add(new WorkbookPackageSheet
            {
                Position = result.Count,
                Name = name,
                SheetId = sheetId,
                RelationshipId = relationshipId,
                PartName = relationship.TargetPart!,
                SheetType = relationship.Type[(relationship.Type.LastIndexOf('/') + 1)..],
                CodeName = codeName
            });
            RequireRecordCount(result.Count);
        }
        return result;
    }

    private static List<WorkbookPackageDefinedName> ReadDefinedNames(XElement workbook,
        List<WorkbookPackageSheet> sheets, CancellationToken cancellationToken)
    {
        var result = new List<WorkbookPackageDefinedName>();
        foreach (var (identifier, localSheetId, _) in ReadNameRecords(workbook, sheets.Count, cancellationToken))
        {
            var sheet = localSheetId.HasValue ? sheets[localSheetId.Value] : null;
            result.Add(new WorkbookPackageDefinedName
            {
                Name = identifier,
                LocalSheetId = localSheetId,
                SheetId = sheet?.SheetId,
                SheetPart = sheet?.PartName
            });
        }
        return result;
    }

    internal static IEnumerable<(string Name, int? Scope, XElement Record)> ReadNameRecords(
        XElement workbook, int sheetCount, CancellationToken cancellationToken, Func<string, int?, bool>? selected = null)
    {
        XNamespace ns = workbook.Name.Namespace;
        var collections = workbook.Elements(ns + "definedNames");
        if (selected is null && collections.DescendantsAndSelf().Any(element => element.Attribute(ProcessContent) is not null))
            throw new InvalidDataException("Unsupported defined-name collection markup.");
        if (collections.Take(2).Count() > 1)
            throw new InvalidDataException("The workbook contains duplicate defined-name collections.");

        (string Name, int? Scope) Identity(XElement record)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int? scope = record.Attribute("localSheetId") is { } raw ? ReadIndex(raw.Value) : null;
            if (scope >= sheetCount)
                throw new InvalidDataException("The workbook contains an invalid or ambiguous defined-name scope.");
            return (RequiredText(record, "name"), scope);
        }

        if (selected is null)
            RejectAlternateRecords(workbook, ns + "definedNames");
        var identities = new HashSet<(string Name, int? Scope)>();
        foreach (var record in workbook.Descendants(ns + "definedName"))
        {
            // Compatibility markup can promote either the record or its entire collection.
            // A print projection depends only on the selected sheets' print areas.
            if (record.Parent?.Name != ns + "definedNames" || record.Parent.Parent != workbook)
            {
                if (!HasCompatibilityAncestor(record))
                    continue;
                var identity = Identity(record);
                if (selected is null || selected(identity.Name, identity.Scope))
                    throw new InvalidDataException("The selected defined name has unsupported alternate records.");
                continue;
            }

            var (name, scope) = Identity(record);
            if (!identities.Add((name.ToUpperInvariant(), scope)))
                throw new InvalidDataException("The workbook contains an invalid or ambiguous defined-name scope.");
            RequireRecordCount(identities.Count);
            if (selected is null || selected(name, scope))
                yield return (name, scope, record);
        }
    }

    private static List<WorkbookPackageParentStyle> ReadParentStyles(IReadOnlyDictionary<string, byte[]> metadata,
        IEnumerable<WorkbookPackageRelationship> relationships, CancellationToken cancellationToken)
    {
        var styles = relationships.Where(item => IsRelationship(item.Type, "styles")).ToArray();
        if (styles.Length == 0)
            return [];
        if (styles.Length != 1 || styles[0].External || styles[0].TargetExists != true)
            throw new InvalidDataException("The workbook styles relationship is invalid or ambiguous.");
        var root = ReadXml(metadata, styles[0].TargetPart!, "styleSheet", cancellationToken);
        RequireSpreadsheetNamespace(root.Name.Namespace);
        return ReadParentStyles(root, StyleHasher(root, cancellationToken, out _), cancellationToken);
    }

    private static List<WorkbookPackageParentStyle> ReadParentStyles(XElement root, Func<int, string> parentHash,
        CancellationToken cancellationToken)
    {
        var result = new List<WorkbookPackageParentStyle>();
        foreach (var style in ReadStyleRecords(root, "cellStyles", "cellStyle"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            string name = RequiredText(style, "name");
            int xfId = ReadIndex(RequiredText(style, "xfId"));
            string hash = parentHash(xfId);
            result.Add(new WorkbookPackageParentStyle { Name = name, XfId = xfId, DefinitionSha256 = hash });
        }
        return result;
    }

    // Use the same resolved dependencies for cell formatting and the parent-style report.
    internal static string[] CellStyleHashes(XElement root, CancellationToken cancellationToken)
    {
        // Differential formats are not referenced by a cell's style index. Only allow
        // top-level choices limited to dxfs, never an alternate inside a style definition.
        foreach (var choice in root.Descendants().Where(e => e.Name.LocalName == "AlternateContent"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (choice.Name != AlternateContent || choice.Parent != root ||
                choice.Elements().Any(branch => branch.Name.NamespaceName != MarkupCompatibility ||
                    branch.Name.LocalName is not ("Choice" or "Fallback") ||
                    branch.Elements().Any(element => element.Name != root.Name.Namespace + "dxfs")))
                throw new InvalidDataException("Alternate style records are unsupported for cell comparison.");
        }
        RequireSpreadsheetNamespace(root.Name.Namespace);
        var parentHash = StyleHasher(root, cancellationToken, out var hashCell);
        // Keep the same parent validation even when cell comparison defers lookup reads until after sheet matching.
        _ = ReadParentStyles(root, parentHash, cancellationToken);
        return ReadStyleRecords(root, "cellXfs", "xf").Select(xf =>
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? parent = (string?)xf.Attribute("xfId");
            return hashCell(xf) + (parent is null ? "" : parentHash(ReadIndex(parent)));
        }).ToArray();
    }

    private static Func<int, string> StyleHasher(XElement root, CancellationToken cancellationToken,
        out Func<XElement, string> hashCell)
    {
        var parents = ReadStyleRecords(root, "cellStyleXfs", "xf");
        var fonts = ReadStyleRecords(root, "fonts", "font");
        var fills = ReadStyleRecords(root, "fills", "fill");
        var borders = ReadStyleRecords(root, "borders", "border");
        var formats = new Dictionary<int, XElement>();
        foreach (var format in ReadStyleRecords(root, "numFmts", "numFmt"))
        {
            int id = ReadIndex(RequiredText(format, "numFmtId"));
            if (!formats.TryAdd(id, format))
                throw new InvalidDataException("The styles part contains duplicate number-format IDs.");
        }

        var hashes = new Dictionary<int, string>();
        var dependencyHashes = new Dictionary<(string Kind, int Index), string>();
        hashCell = xf => Hash(xf, true);
        return Parent;

        string Parent(int xfId)
        {
            if (xfId >= parents.Count)
                throw new InvalidDataException("A cell style refers to a missing parent definition.");
            if (!hashes.TryGetValue(xfId, out var hash))
                hashes.Add(xfId, hash = Hash(parents[xfId], false));
            return hash;
        }

        string Hash(XElement xf, bool cell)
        {
            using var buffer = new CanonicalBuffer();
            using var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true);
            WriteCanonical(writer, xf, cell ? ["fontId", "fillId", "borderId", "numFmtId", "xfId"] : ["fontId", "fillId", "borderId", "numFmtId"], cancellationToken);
            WriteStyleReference(writer, xf, "fontId", fonts, dependencyHashes, cancellationToken);
            WriteStyleReference(writer, xf, "fillId", fills, dependencyHashes, cancellationToken);
            WriteStyleReference(writer, xf, "borderId", borders, dependencyHashes, cancellationToken);
            string? formatId = (string?)xf.Attribute("numFmtId");
            writer.Write("numFmtId");
            writer.Write(formatId is not null);
            if (formatId is not null)
            {
                int id = ReadIndex(formatId);
                if (formats.TryGetValue(id, out var definition))
                {
                    writer.Write("custom");
                    if (!dependencyHashes.TryGetValue(("numFmtId", id), out string? formatHash))
                    {
                        formatHash = CanonicalHash(definition, ["numFmtId"], cancellationToken);
                        dependencyHashes.Add(("numFmtId", id), formatHash);
                    }
                    writer.Write(formatHash);
                }
                else if (id < 164)
                {
                    writer.Write("builtin");
                    writer.Write(id);
                }
                else
                    throw new InvalidDataException("A parent style refers to a missing custom number format.");
            }
            writer.Flush();
            return Convert.ToHexStringLower(SHA256.HashData(buffer.GetBuffer().AsSpan(0, (int)buffer.Length)));
        }
    }

    // Alternate records can change an index or hide a definition. Ignore unrelated
    // extensions outside the collection being inspected.
    private static bool HasCompatibilityAncestor(XElement record) =>
        record.Ancestors().Any(parent => parent.Name == AlternateContent || parent.Attribute(ProcessContent) is not null);

    private static bool HasAlternateCollection(XElement root, XName collection) =>
        root.Descendants(collection).Any(element => element.Parent == root
            ? element.Attribute(ProcessContent) is not null
            : HasCompatibilityAncestor(element));

    private static void RejectAlternateRecords(XElement root, XName collection)
    {
        if (root.Elements(collection).Elements(AlternateContent).Any() || HasAlternateCollection(root, collection))
            throw new InvalidDataException("The package structure contains unsupported alternate records.");
    }

    private static List<XElement> ReadStyleRecords(XElement root, string collection, string record)
    {
        XNamespace ns = root.Name.Namespace;
        RejectAlternateRecords(root, ns + collection);
        var containers = root.Elements(ns + collection).Take(2).ToArray();
        if (containers.Length > 1)
            throw new InvalidDataException("The styles part contains duplicate record collections.");
        if (containers.Length == 0)
            return [];
        var records = containers[0].Elements(ns + record).ToList();
        RequireRecordCount(records.Count);
        return records;
    }

    private static void WriteStyleReference(BinaryWriter writer, XElement xf, string attribute,
        List<XElement> records, Dictionary<(string Kind, int Index), string> hashes, CancellationToken cancellationToken)
    {
        string? reference = (string?)xf.Attribute(attribute);
        writer.Write(attribute);
        writer.Write(reference is not null);
        if (reference is null)
            return;
        int index = ReadIndex(reference);
        if (index >= records.Count)
            throw new InvalidDataException("A parent style refers to a missing font, fill or border definition.");
        if (!hashes.TryGetValue((attribute, index), out string? hash))
        {
            hash = CanonicalHash(records[index], [], cancellationToken);
            hashes.Add((attribute, index), hash);
        }
        writer.Write(hash);
    }

    private static List<WorkbookPackageParentStyleMapping> MapParentStyles(
        IReadOnlyList<WorkbookPackageParentStyle> before, IReadOnlyList<WorkbookPackageParentStyle> after,
        CancellationToken cancellationToken)
    {
        var result = new List<WorkbookPackageParentStyleMapping>();
        var afterByDefinition = after.ToLookup(style => (style.Name, style.DefinitionSha256));
        var afterNames = after.Select(style => style.Name).ToHashSet(StringComparer.Ordinal);
        var beforeByDefinition = before.ToLookup(style => (style.Name, style.DefinitionSha256));
        int candidateCount = 0;
        foreach (var style in before)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var definition = (style.Name, style.DefinitionSha256);
            var matches = afterByDefinition[definition];
            int matchCount = matches.Count();
            candidateCount += matchCount;
            if (candidateCount > MaxRecords)
                throw new InvalidDataException("The package parent-style candidates exceed the report record limit.");
            bool ambiguous = matchCount > 1 || beforeByDefinition[definition].Count() > 1;
            int singleAfterId = matchCount == 1 ? matches.First().XfId : default;
            int[] candidateAfterIds = matchCount switch
            {
                0 => [],
                1 => [singleAfterId],
                _ => matches.Select(candidate => candidate.XfId).Distinct().Order().ToArray()
            };
            result.Add(new WorkbookPackageParentStyleMapping
            {
                Name = style.Name,
                BeforeXfId = style.XfId,
                AfterXfId = !ambiguous && matchCount == 1 ? singleAfterId : null,
                Status = ambiguous ? "ambiguous" : matchCount == 1 ? "matched" : afterNames.Contains(style.Name) ? "definition-changed" : "removed",
                CandidateAfterXfIds = candidateAfterIds
            });
        }
        var beforeNames = before.Select(style => style.Name).ToHashSet(StringComparer.Ordinal);
        foreach (var style in after.Where(style => !beforeNames.Contains(style.Name)))
        {
            cancellationToken.ThrowIfCancellationRequested();
            result.Add(new WorkbookPackageParentStyleMapping
            {
                Name = style.Name,
                BeforeXfId = null,
                AfterXfId = style.XfId,
                Status = "added",
                CandidateAfterXfIds = [style.XfId]
            });
        }
        RequireRecordCount(result.Count);
        return result;
    }

    private static HashSet<string> ReachableParts(IReadOnlyList<WorkbookPackageRelationship> relationships,
        CancellationToken cancellationToken)
    {
        var byOwner = relationships.Where(item => !item.External && item.TargetExists == true)
            .ToLookup(item => item.OwnerPart, StringComparer.Ordinal);
        var reachable = new HashSet<string>(StringComparer.Ordinal);
        var pending = new Queue<string>();
        pending.Enqueue("");
        while (pending.TryDequeue(out string? owner))
        {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var relationship in byOwner[owner])
            {
                if (reachable.Add(relationship.TargetPart!))
                    pending.Enqueue(relationship.TargetPart!);
            }
        }
        return reachable;
    }

    internal static XElement ReadXml(IReadOnlyDictionary<string, byte[]> metadata, string part,
        string expectedRoot, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (!metadata.TryGetValue(part, out byte[]? bytes))
            throw new InvalidDataException("Required structural metadata was not captured from the package.");
        try
        {
            using var stream = new MemoryStream(bytes, writable: false);
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = MaxMetadataBytes,
                IgnoreWhitespace = true
            };
            // Check depth before constructing an XElement tree used by recursive fingerprinting.
            using (var boundedReader = XmlReader.Create(stream, settings))
            {
                while (boundedReader.Read())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    // Workbook projections inspect sheets and defined names independently.
                    if (expectedRoot != "workbook" && HasProcessContent(boundedReader))
                        throw new InvalidDataException("Unsupported structural markup compatibility instructions.");
                    if (boundedReader.Depth > 64)
                        throw new InvalidDataException("The package structural metadata exceeds the XML depth limit.");
                }
            }
            stream.Position = 0;
            using var reader = XmlReader.Create(stream, settings);
            var root = XDocument.Load(reader).Root;
            if (root is null || root.Name.LocalName != expectedRoot)
                throw new InvalidDataException("The package structural metadata has an unexpected root element.");
            cancellationToken.ThrowIfCancellationRequested();
            return root;
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException("The package structural metadata XML is invalid.", exception);
        }
    }

    // Expanded XML names can repeat long namespace URIs far beyond the source XML size.
    private sealed class CanonicalBuffer : MemoryStream
    {
        private const int MaxCanonicalBytes = 8 * 1024 * 1024;

        public override void Write(byte[] buffer, int offset, int count)
        {
            EnsureWriteWithinLimit(count);
            base.Write(buffer, offset, count);
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            EnsureWriteWithinLimit(buffer.Length);
            base.Write(buffer);
        }

        public override void WriteByte(byte value)
        {
            EnsureWriteWithinLimit(1);
            base.WriteByte(value);
        }

        private void EnsureWriteWithinLimit(int count)
        {
            if (count > MaxCanonicalBytes - Position)
                throw new InvalidDataException("The canonical style definition exceeds the fingerprint size limit.");
        }
    }

    private static string CanonicalHash(XElement element, IReadOnlyCollection<string> excludedRootAttributes,
        CancellationToken cancellationToken)
    {
        using var buffer = new CanonicalBuffer();
        using var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true);
        WriteCanonical(writer, element, excludedRootAttributes, cancellationToken);
        writer.Flush();
        return Convert.ToHexStringLower(SHA256.HashData(buffer.GetBuffer().AsSpan(0, (int)buffer.Length)));
    }

    private static void WriteCanonical(BinaryWriter writer, XElement element, IReadOnlyCollection<string> excludedRootAttributes,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        writer.Write(element.Name.ToString());
        var attributes = element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration &&
            !(attribute.Name.Namespace == XNamespace.None && excludedRootAttributes.Contains(attribute.Name.LocalName)))
            .OrderBy(attribute => attribute.Name.ToString(), StringComparer.Ordinal).ToArray();
        writer.Write(attributes.Length);
        foreach (var attribute in attributes)
        {
            writer.Write(attribute.Name.ToString());
            writer.Write(attribute.Value);
        }
        var nodes = element.Nodes().Where(node => node is XElement || node is XText text && !string.IsNullOrWhiteSpace(text.Value)).ToArray();
        writer.Write(nodes.Length);
        foreach (var node in nodes)
        {
            writer.Write(node is XElement);
            if (node is XElement child)
                WriteCanonical(writer, child, [], cancellationToken);
            else
                writer.Write(((XText)node).Value);
        }
    }

    internal static string RelationshipPart(string owner)
    {
        int start = owner.LastIndexOf('/') + 1;
        return owner[..start] + "_rels/" + owner[start..] + ".rels";
    }

    internal static string? GetRelationshipOwner(string part)
    {
        if (part.Equals("_rels/.rels", StringComparison.OrdinalIgnoreCase))
            return "";
        if (!part.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            return null;
        int fileStart = part.LastIndexOf('/') + 1;
        if (fileStart == 0)
            return null;
        int directoryStart = part.AsSpan(0, fileStart - 1).LastIndexOf('/') + 1;
        if (!part.AsSpan(directoryStart, fileStart - directoryStart - 1).Equals("_rels", StringComparison.OrdinalIgnoreCase))
            return null;
        string owner = part[..directoryStart] + part[fileStart..^5];
        if (owner.Length == 0 || owner.EndsWith('/') || GetRelationshipOwner(owner) is not null)
            throw new InvalidDataException("The package relationships part has an invalid source owner.");
        return owner;
    }

    internal static string ResolveTarget(string owner, string target)
    {
        // RFC 3986 forbids ':' in the first segment of a relative reference, where it would introduce a scheme.
        int separator = target.IndexOf('/');
        var firstSegment = separator < 0 ? target.AsSpan() : target.AsSpan(0, separator);
        if (target.Length > 512 || target.Contains('\\') || target.Contains('?') || target.Contains('#') ||
            firstSegment.Contains(':') || target.StartsWith("//", StringComparison.Ordinal) || target.Any(char.IsControl))
            throw new InvalidDataException("A package relationship contains an unsupported internal target.");
        string baseDirectory = owner.Contains('/') ? owner[..(owner.LastIndexOf('/') + 1)] : "";
        string combined = target.StartsWith('/') ? target[1..] : baseDirectory + target;
        var segments = new List<string>();
        foreach (string segment in combined.Split('/'))
        {
            if (segment == ".")
                continue;
            if (segment == "..")
            {
                if (segments.Count == 0)
                    throw new InvalidDataException("A package relationship escapes the package root.");
                segments.RemoveAt(segments.Count - 1);
                continue;
            }
            if (segment.Length == 0 || segment.EndsWith('.'))
                throw new InvalidDataException("A package relationship contains an ambiguous internal target.");
            for (int index = 0; index < segment.Length; index++)
            {
                char value = segment[index];
                if (char.IsAsciiLetterOrDigit(value) || "-._~!$&'()*+,;=:@".Contains(value))
                    continue;
                if (value != '%' || index + 2 >= segment.Length ||
                    !byte.TryParse(segment.AsSpan(index + 1, 2), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out byte decoded) ||
                    decoded is < 32 or 127 or (byte)'/' or (byte)'\\' || char.IsAsciiLetterOrDigit((char)decoded) || "-._~".Contains((char)decoded))
                    throw new InvalidDataException("A package relationship contains an ambiguous encoded internal target.");
                index += 2;
            }
            segments.Add(segment);
        }
        string resolved = string.Join('/', segments);
        if (resolved.Length is 0 or > 512 ||
            resolved.Equals(WorkbookPackageComparison.ContentTypesEntry, StringComparison.OrdinalIgnoreCase) ||
            GetRelationshipOwner(resolved) is not null)
            throw new InvalidDataException("A package relationship contains an invalid target part.");
        return resolved;
    }

    private static string RequiredText(XElement element, string attribute)
    {
        string? value = (string?)element.Attribute(attribute);
        if (string.IsNullOrEmpty(value) || value.Length > MaxTextLength || value.Any(char.IsControl))
            throw new InvalidDataException("The package structure contains a missing or invalid identity attribute.");
        return value;
    }

    private static uint ReadUnsigned(string value)
    {
        if (!uint.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out uint parsed))
            throw new InvalidDataException("The package structure contains an invalid unsigned identity.");
        return parsed;
    }

    private static int ReadIndex(string value)
    {
        uint parsed = ReadUnsigned(value);
        if (parsed > int.MaxValue)
            throw new InvalidDataException("The package structure contains an invalid record index.");
        return (int)parsed;
    }

    internal static bool IsRelationship(string type, string suffix) =>
        type == TransitionalRelationships + suffix || type == StrictRelationships + suffix;

    private static void RequireSpreadsheetNamespace(XNamespace ns)
    {
        if (ns != TransitionalSpreadsheet && ns != StrictSpreadsheet)
            throw new InvalidDataException("The package structure uses an unsupported spreadsheet namespace.");
    }

    private static void RequireRecordCount(int count)
    {
        if (count > MaxRecords)
            throw new InvalidDataException("The package structure exceeds the metadata record limit.");
    }
}
