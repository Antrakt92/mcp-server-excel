using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "WorkbookPackageComparison")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed partial class WorkbookPackageStructureTests : IDisposable
{
    private const string SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string StrictSpreadsheetNamespace = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    private const string DocumentRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string StrictDocumentRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private readonly List<string> _fixtures = [];

    [Fact]
    public void CompareStructure_MovedSheetsRetainIdentityAcrossPartRenumberingAndScopedNameChanges()
    {
        SheetFixture[] beforeSheets =
        [
            new("Data", 17, "xl/worksheets/sheet1.xml", "SheetData"),
            new("Chart", 23, "xl/chartsheets/sheet1.xml", "ChartData", "chartsheet")
        ];
        SheetFixture[] afterSheets =
        [
            new("Chart", 23, "xl/chartsheets/sheet7.xml", "ChartData", "chartsheet"),
            new("Data", 17, "xl/worksheets/sheet2.xml", "SheetData")
        ];
        string before = Workbook(beforeSheets,
            names: "<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\">Data!$A$1:$B$4</definedName>",
            extraParts:
            [
                ("xl/worksheets/_rels/sheet1.xml.rels", Relationships(
                    Relationship("comments", "comments", "../comments1.xml") +
                    Relationship("vml", "vmlDrawing", "../drawings/vmlDrawing1.vml"))),
                ("xl/comments1.xml", "<comments/>"),
                ("xl/drawings/vmlDrawing1.vml", "<xml/>"),
                ("xl/vbaProject.bin", "synthetic-vba-marker")
            ], macro: true);
        string after = Workbook(afterSheets,
            names: "<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"1\">Data!$A$1:$B$4</definedName>",
            extraParts:
            [
                ("xl/worksheets/_rels/sheet2.xml.rels", Relationships(
                    Relationship("comments", "comments", "../comments4.xml") +
                    Relationship("vml", "vmlDrawing", "../drawings/vmlDrawing4.vml"))),
                ("xl/comments4.xml", "<comments/>"),
                ("xl/drawings/vmlDrawing4.vml", "<xml/>"),
                ("xl/vbaProject.bin", "synthetic-vba-marker")
            ], macro: true);
        byte[] beforeBytes = File.ReadAllBytes(before);
        byte[] afterBytes = File.ReadAllBytes(after);

        var result = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true);
        var structure = Assert.IsType<WorkbookPackageStructureReport>(result.Structure);

        Assert.True(result.Success);
        Assert.False(result.MatchesAllowlist);
        Assert.Equal("xl/workbook.xml", structure.Before.WorkbookPart);
        Assert.Equal("xl/workbook.xml", structure.After.WorkbookPart);
        Assert.Collection(structure.Before.Sheets,
            sheet => AssertSheet(sheet, 0, "Data", 17, "sheet1", "xl/worksheets/sheet1.xml", "SheetData"),
            sheet => AssertSheet(sheet, 1, "Chart", 23, "sheet2", "xl/chartsheets/sheet1.xml", "ChartData"));
        Assert.Collection(structure.After.Sheets,
            sheet => AssertSheet(sheet, 0, "Chart", 23, "sheet1", "xl/chartsheets/sheet7.xml", "ChartData"),
            sheet => AssertSheet(sheet, 1, "Data", 17, "sheet2", "xl/worksheets/sheet2.xml", "SheetData"));
        var beforeFilter = Assert.Single(structure.Before.DefinedNames);
        Assert.Equal("_xlnm._FilterDatabase", beforeFilter.Name);
        Assert.Equal(0, beforeFilter.LocalSheetId);
        Assert.Equal(17u, beforeFilter.SheetId);
        Assert.Equal("xl/worksheets/sheet1.xml", beforeFilter.SheetPart);
        var afterFilter = Assert.Single(structure.After.DefinedNames);
        Assert.Equal(1, afterFilter.LocalSheetId);
        Assert.Equal(17u, afterFilter.SheetId);
        Assert.Equal("xl/worksheets/sheet2.xml", afterFilter.SheetPart);
        var comment = Assert.Single(structure.After.Relationships, relationship => relationship.Id == "comments");
        Assert.Equal("xl/worksheets/sheet2.xml", comment.OwnerPart);
        Assert.Equal(DocumentRelationships + "comments", comment.Type);
        Assert.Equal("xl/comments4.xml", comment.TargetPart);
        Assert.True(comment.OwnerExists);
        Assert.True(comment.TargetExists);
        Assert.False(comment.External);
        var vml = Assert.Single(structure.After.Relationships, relationship => relationship.Id == "vml");
        Assert.Equal("xl/drawings/vmlDrawing4.vml", vml.TargetPart);
        Assert.DoesNotContain(vml.TargetPart!, structure.After.UnreachableParts);
        Assert.DoesNotContain(comment.TargetPart!, structure.After.UnreachableParts);
        Assert.Contains(result.Changes, change => change.PartName == "xl/worksheets/sheet1.xml" && change.ChangeKind == "removed");
        Assert.Contains(result.Changes, change => change.PartName == "xl/worksheets/sheet2.xml" && change.ChangeKind == "added");
        Assert.Empty(structure.ParentStyleMappings);
        Assert.Equal(beforeBytes, File.ReadAllBytes(before));
        Assert.Equal(afterBytes, File.ReadAllBytes(after));
    }

    [Fact]
    public void CompareStructure_RemovedHyperlinkStyleDoesNotShiftRemainingNamedStyleIdentity()
    {
        string before = Workbook(styles: Styles(
            "<xf numFmtId=\"0\"/><xf numFmtId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" applyAlignment=\"1\"/>",
            "<cellStyle name=\"Normal\" xfId=\"0\"/><cellStyle name=\"Hyperlink\" xfId=\"1\"/><cellStyle name=\"Alert\" xfId=\"2\"/>"));
        string after = Workbook(styles: Styles(
            "<xf numFmtId=\"0\"/><xf numFmtId=\"0\" applyAlignment=\"1\"/>",
            "<cellStyle name=\"Normal\" xfId=\"0\"/><cellStyle name=\"Alert\" xfId=\"1\"/>"));

        var result = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true);
        var structure = Assert.IsType<WorkbookPackageStructureReport>(result.Structure);

        Assert.Equal(3, structure.Before.ParentStyles.Count);
        Assert.Equal(2, structure.After.ParentStyles.Count);
        Assert.Collection(structure.ParentStyleMappings,
            mapping => AssertMapping(mapping, "Normal", 0, 0, "matched", [0]),
            mapping => AssertMapping(mapping, "Hyperlink", 1, null, "removed", []),
            mapping => AssertMapping(mapping, "Alert", 2, 1, "matched", [1]));
        var beforeAlert = Assert.Single(structure.Before.ParentStyles, style => style.Name == "Alert");
        var afterAlert = Assert.Single(structure.After.ParentStyles, style => style.Name == "Alert");
        Assert.Equal(2, beforeAlert.XfId);
        Assert.Equal(1, afterAlert.XfId);
        Assert.Equal(beforeAlert.DefinitionSha256, afterAlert.DefinitionSha256);
        Assert.Matches("^[0-9a-f]{64}$", beforeAlert.DefinitionSha256);
        Assert.False(result.MatchesAllowlist);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CompareStructure_DuplicateStyleMatchesAreExplicitlyAmbiguous(bool duplicateBefore)
    {
        const string uniqueNames = "<cellStyle name=\"Normal\" xfId=\"0\"/>";
        const string duplicateNames = "<cellStyle name=\"Normal\" xfId=\"0\"/><cellStyle name=\"Normal\" xfId=\"1\"/>";
        string before = Workbook(styles: Styles("<xf/><xf/>", duplicateBefore ? duplicateNames : uniqueNames));
        string after = Workbook(styles: Styles("<xf/><xf/>", duplicateBefore ? uniqueNames : duplicateNames));

        var structure = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true).Structure!;

        Assert.Equal(duplicateBefore ? 2 : 1, structure.ParentStyleMappings.Count);
        int[] expectedCandidates = duplicateBefore ? [0] : [0, 1];
        Assert.All(structure.ParentStyleMappings, mapping =>
        {
            Assert.Equal("Normal", mapping.Name);
            Assert.Equal("ambiguous", mapping.Status);
            Assert.Null(mapping.AfterXfId);
            Assert.Equal(expectedCandidates, mapping.CandidateAfterXfIds);
        });
    }

    [Fact]
    public void CompareStructure_SameNameWithDifferentDefinitionsMatchesOnlyTheExactDefinition()
    {
        const string matching = "<xf applyAlignment=\"1\"/>";
        const string changed = "<xf applyFont=\"1\"/>";
        const string other = "<xf applyBorder=\"1\"/>";
        const string names = "<cellStyle name=\"Repeated\" xfId=\"0\"/><cellStyle name=\"Repeated\" xfId=\"1\"/>";
        string before = Workbook(styles: Styles(matching + changed, names));
        string after = Workbook(styles: Styles(other + matching, names));

        var structure = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true).Structure!;

        Assert.Collection(structure.ParentStyleMappings,
            mapping => AssertMapping(mapping, "Repeated", 0, 1, "matched", [1]),
            mapping => AssertMapping(mapping, "Repeated", 1, null, "definition-changed", []));
    }

    [Fact]
    public void CompareStructure_ReferencedFontContentChangesInvalidateOtherwiseIdenticalParentStyle()
    {
        const string parents = "<xf fontId=\"0\"/>";
        const string names = "<cellStyle name=\"Normal\" xfId=\"0\"/>";
        string before = Workbook(styles: Styles(parents, names, "<font><name val=\"Calibri\"/></font>"));
        string after = Workbook(styles: Styles(parents, names, "<font><name val=\"Arial\"/></font>"));

        var structure = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true).Structure!;

        Assert.NotEqual(Assert.Single(structure.Before.ParentStyles).DefinitionSha256,
            Assert.Single(structure.After.ParentStyles).DefinitionSha256);
        AssertMapping(Assert.Single(structure.ParentStyleMappings), "Normal", 0, null, "definition-changed", []);
    }

    [Fact]
    public void CompareStructure_RenumberedFontReferencesMatchByResolvedDefinition()
    {
        const string names = "<cellStyle name=\"Normal\" xfId=\"0\"/>";
        string before = Workbook(styles: Styles("<xf fontId=\"0\"/>", names,
            "<font><name val=\"Calibri\"/></font><font><name val=\"Arial\"/></font>"));
        string after = Workbook(styles: Styles("<xf fontId=\"1\"/>", names,
            "<font><name val=\"Arial\"/></font><font><name val=\"Calibri\"/></font>"));

        var structure = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true).Structure!;

        Assert.Equal(Assert.Single(structure.Before.ParentStyles).DefinitionSha256,
            Assert.Single(structure.After.ParentStyles).DefinitionSha256);
        AssertMapping(Assert.Single(structure.ParentStyleMappings), "Normal", 0, 0, "matched", [0]);
    }

    [Fact]
    public void CompareStructure_AddedStyleHasNoInventedBeforeIndex()
    {
        string before = Workbook();
        string after = Workbook(styles: Styles("<xf/>", "<cellStyle name=\"NewStyle\" xfId=\"0\"/>"));

        var structure = WorkbookPackageComparison.Compare(before, after, null, default, includeStructure: true).Structure!;

        Assert.Empty(structure.Before.ParentStyles);
        AssertMapping(Assert.Single(structure.ParentStyleMappings), "NewStyle", null, 0, "added", [0]);
    }

    [Fact]
    public void CompareStructure_StrictNamespaceAndWorkbookScopedNamesAreSupportedWithoutReturningValues()
    {
        string workbook = Workbook(strict: true,
            names: "<definedName name=\"GlobalScope\">SYNTHETIC_FORMULA_MARKER</definedName>");

        var result = WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true);
        var structure = Assert.IsType<WorkbookPackageStructureReport>(result.Structure);

        Assert.True(result.MatchesAllowlist);
        Assert.Empty(result.Changes);
        AssertSheet(Assert.Single(structure.Before.Sheets), 0, "Data", 9, "sheet1", "xl/worksheets/sheet1.xml", "SheetData");
        var name = Assert.Single(structure.Before.DefinedNames);
        Assert.Equal("GlobalScope", name.Name);
        Assert.Null(name.LocalSheetId);
        Assert.Null(name.SheetId);
        Assert.Null(name.SheetPart);
        Assert.Contains(structure.Before.Relationships, relationship => relationship.Type == StrictDocumentRelationships + "worksheet");
        string json = JsonSerializer.Serialize(result);
        Assert.DoesNotContain("SYNTHETIC_FORMULA_MARKER", json, StringComparison.Ordinal);
        Assert.DoesNotContain("SYNTHETIC_CELL_MARKER", json, StringComparison.Ordinal);
    }

    [Fact]
    public void CompareStructure_GraphCyclesMissingOwnersAndExternalLinksRemainBoundedAndObservable()
    {
        string workbook = Workbook(additionalRelationships:
            Relationship("cycle", "customXml", "cycle.xml") +
            "<Relationship Id=\"external\" Type=\"urn:synthetic:external\" TargetMode=\"External\" Target=\"https://invalid.example/?token=SYNTHETIC_EXTERNAL_MARKER\"/>",
            extraParts:
            [
                ("xl/cycle.xml", "<cycle/>"),
                ("xl/_rels/cycle.xml.rels", Relationships(Relationship("back", "customXml", "workbook.xml"))),
                ("xl/_rels/missing.xml.rels", Relationships(Relationship("orphan", "customXml", "unreachable.xml"))),
                ("xl/unreachable.xml", "<unreachable/>"),
                ("xl/unreferenced.bin", "synthetic-unreferenced")
            ]);

        var result = WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true);
        var snapshot = result.Structure!.Before;

        string[] expectedUnreachable = ["xl/unreachable.xml", "xl/unreferenced.bin"];
        Assert.Equal(expectedUnreachable, snapshot.UnreachableParts);
        var external = Assert.Single(snapshot.Relationships, relationship => relationship.Id == "external");
        Assert.Equal("xl/workbook.xml", external.OwnerPart);
        Assert.True(external.OwnerExists);
        Assert.True(external.External);
        Assert.Null(external.TargetPart);
        Assert.Null(external.TargetExists);
        var orphan = Assert.Single(snapshot.Relationships, relationship => relationship.Id == "orphan");
        Assert.Equal("xl/missing.xml", orphan.OwnerPart);
        Assert.False(orphan.OwnerExists);
        Assert.True(orphan.TargetExists);
        Assert.Equal("xl/unreachable.xml", orphan.TargetPart);
        var root = Assert.Single(snapshot.Relationships, relationship => relationship.OwnerPart.Length == 0);
        Assert.True(root.OwnerExists);
        Assert.Equal("xl/workbook.xml", root.TargetPart);
        Assert.DoesNotContain("SYNTHETIC_EXTERNAL_MARKER", JsonSerializer.Serialize(result), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("Sample", "Sample", false, false)]
    [InlineData("Sample", "Sample", false, true)]
    [InlineData("Demo", "'Demo'", false, false)]
    [InlineData("Demo (West)", "'Demo (West)'", false, false)]
    [InlineData("Demo (West)", "'Demo (West)'", true, false)]
    public void CompareStructure_ClassifiesLocalHyperlinksWithoutExposingOrResolvingAnchors(
        string name, string anchorSheet, bool strict, bool explicitInternal)
    {
        const string part = "xl/worksheets/_rels/sheet1.xml.rels";
        string Fixture(string address) => Workbook([new(name, 1, "xl/worksheets/sheet1.xml", null)], strict: strict,
            extraParts: [
                ("xl/worksheets/sheet1.xml", $"<worksheet xmlns=\"{(strict ? StrictSpreadsheetNamespace : SpreadsheetNamespace)}\" xmlns:r=\"{(strict ? StrictDocumentRelationships : DocumentRelationships).TrimEnd('/')}\"><sheetData/><hyperlinks><hyperlink ref=\"A1\" r:id=\"rId1\"/></hyperlinks></worksheet>"),
                (part, Relationships(Relationship("rId1", "hyperlink", $"#{anchorSheet}!{address}", strict, explicitInternal)))
            ]);
        string workbook = Fixture("A2");
        var result = WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true);
        Assert.True(result.MatchesAllowlist);
        var link = Assert.Single(result.Structure!.Before.Relationships, item => item.Id == "rId1");
        Assert.False(link.External);
        Assert.Null(link.TargetPart);
        Assert.Null(link.TargetExists);
        Assert.True(JsonSerializer.SerializeToElement(link).GetProperty("LocalAnchor").GetBoolean());
        Assert.DoesNotContain("!A2", JsonSerializer.Serialize(result));

        string edited = Fixture("A3");
        var changed = WorkbookPackageComparison.Compare(workbook, edited, null, default, includeStructure: true);
        Assert.False(changed.MatchesAllowlist);
        Assert.Equal(part, Assert.Single(changed.Changes).PartName);
        Assert.DoesNotContain("!A3", JsonSerializer.Serialize(changed));

        var allowed = WorkbookPackageComparison.Compare(workbook, edited, [part], default, includeStructure: true);
        Assert.True(allowed.MatchesAllowlist);
        Assert.Equal(part, Assert.Single(allowed.Changes).PartName);
    }

    [Theory]
    [InlineData("hyperlink", "../../outside.xml#A1")]
    [InlineData("hyperlink", "sheet1.xml#A1")]
    [InlineData("hyperlink", "#")]
    [InlineData("customXml", "#A1")]
    public void CompareStructure_RejectsInvalidOrNonHyperlinkFragments(string kind, string target)
    {
        string workbook = Workbook(additionalRelationships: Relationship("bad", kind, target));
        Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));
    }

    [Theory]
    [InlineData("../../outside.xml")]
    [InlineData("worksheets/%2e%2e/outside.xml")]
    [InlineData("worksheets/a%2fb.xml")]
    [InlineData("https://invalid.example/outside.xml")]
    [InlineData("scheme:part.xml")]
    [InlineData("//invalid.example/outside.xml")]
    [InlineData("worksheets/sheet1.xml#fragment")]
    public void CompareStructure_RejectsAmbiguousOrEscapingInternalTargets(string target)
    {
        string workbook = Workbook(additionalRelationships: Relationship("bad", "customXml", target));

        Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Theory]
    [InlineData("assets/notes:1.xml")]
    [InlineData("/xl/assets/notes:1.xml")]
    public void CompareStructure_ResolvesLiteralColonInInternalPartName(string target)
    {
        const string part = "xl/assets/notes:1.xml";
        string workbook = Workbook(additionalRelationships: Relationship("notes", "customXml", target),
            extraParts: [(part, "<notes/>")]);

        var snapshot = WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true).Structure!.Before;
        var relationship = Assert.Single(snapshot.Relationships, item => item.Id == "notes");
        Assert.False(relationship.External);
        Assert.True(relationship.TargetExists);
        Assert.Equal(part, relationship.TargetPart);
        Assert.DoesNotContain(part, snapshot.UnreachableParts);
    }

    [Fact]
    public void CompareStructure_RejectsDuplicateRelationshipIdsBeforeCreatingDictionary()
    {
        string workbook = Workbook(additionalRelationships: Relationship("sheet1", "customXml", "other.xml"));

        var exception = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));

        Assert.Contains("duplicate", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void CompareStructure_ResolvesRelationshipsForWorkbookLocatedAtPackageRoot()
    {
        string workbook = Workbook(extraParts:
        [
            ("[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Override PartName="/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/sheets/data.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """),
            ("_rels/.rels", Relationships(Relationship("office", "officeDocument", "workbook.xml"))),
            ("workbook.xml", $"<workbook xmlns=\"{SpreadsheetNamespace}\" xmlns:r=\"{DocumentRelationships.TrimEnd('/')}\"><sheets><sheet name=\"RootData\" sheetId=\"31\" r:id=\"rootSheet\"/></sheets></workbook>"),
            ("_rels/workbook.xml.rels", Relationships(Relationship("rootSheet", "worksheet", "sheets/data.xml"))),
            ("sheets/data.xml", $"<worksheet xmlns=\"{SpreadsheetNamespace}\"><sheetPr codeName=\"RootDataCode\"/><sheetData/></worksheet>")
        ]);

        var snapshot = WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true).Structure!.Before;

        Assert.Equal("workbook.xml", snapshot.WorkbookPart);
        AssertSheet(Assert.Single(snapshot.Sheets), 0, "RootData", 31, "rootSheet", "sheets/data.xml", "RootDataCode");
        var relationship = Assert.Single(snapshot.Relationships, item => item.Id == "rootSheet");
        Assert.Equal("workbook.xml", relationship.OwnerPart);
        Assert.True(relationship.OwnerExists);
        Assert.Equal("sheets/data.xml", relationship.TargetPart);
        Assert.True(relationship.TargetExists);
        Assert.DoesNotContain("_rels/workbook.xml.rels", snapshot.UnreachableParts);
    }

    [Theory]
    [InlineData("2")]
    [InlineData("-1")]
    public void CompareStructure_RejectsDefinedNameScopesOutsideWorkbookTabPositions(string scope)
    {
        string workbook = Workbook(names: $"<definedName name=\"Scoped\" localSheetId=\"{scope}\">Data!$A$1</definedName>");

        Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));
    }

    [Fact]
    public void CompareStructure_DefaultModeLeavesPreviouslyAcceptedOpaqueWorkbookXmlUnparsed()
    {
        string workbook = Workbook(extraParts: [("xl/workbook.xml", "<opaque-workbook/>")]);

        var result = WorkbookPackageComparison.Compare(workbook, workbook, null, default);

        Assert.True(result.Success);
        Assert.True(result.MatchesAllowlist);
        Assert.Null(result.Structure);
        Assert.DoesNotContain("Structure", JsonSerializer.Serialize(result), StringComparison.Ordinal);
        Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));
    }

    [Fact]
    public void CompareStructure_RejectsOversizedMetadataWithoutWeakeningDefaultComparison()
    {
        string workbook = Workbook(names: "<definedName name=\"Large\">" + new string('x', 2 * 1024 * 1024) + "</definedName>");

        var exception = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));

        Assert.Contains("limit", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Fact]
    public void CompareStructure_ProhibitsDtdInCapturedWorkbookMetadata()
    {
        string workbook = Workbook(extraParts:
        [
            ("xl/workbook.xml", $"<!DOCTYPE workbook [<!ENTITY example 'SYNTHETIC_ENTITY_MARKER'>]><workbook xmlns=\"{SpreadsheetNamespace}\"><definedNames><definedName name=\"Entity\">&example;</definedName></definedNames></workbook>")
        ]);

        Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Fact]
    public void CompareStructure_RejectsDeepMetadataBeforeRecursiveFingerprinting()
    {
        string nested = string.Concat(Enumerable.Repeat("<extension>", 70)) +
            string.Concat(Enumerable.Repeat("</extension>", 70));
        string workbook = Workbook(styles: Styles($"<xf>{nested}</xf>", "<cellStyle name=\"Deep\" xfId=\"0\"/>"));

        var exception = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));

        Assert.Contains("depth", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Fact]
    public void CompareStructure_BoundsCanonicalStyleSizeWhenNamespaceExpansionExceedsSourceSize()
    {
        string namespaceUri = "urn:synthetic:" + new string('n', 16 * 1024);
        string children = string.Concat(Enumerable.Repeat("<p:node/>", 520));
        string parent = $"<xf xmlns:p=\"{namespaceUri}\">{children}</xf>";
        string workbook = Workbook(styles: Styles(parent, "<cellStyle name=\"Expanded\" xfId=\"0\"/>"));

        var exception = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));

        Assert.Contains("fingerprint size limit", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Theory]
    [InlineData("<x:metadata/>")]
    [InlineData("<mc:AlternateContent><mc:Choice Requires=\"x\"><sheetPr codeName=\"ChoiceCode\"/></mc:Choice><mc:Fallback/></mc:AlternateContent>")]
    public void CompareStructure_RejectsUnsupportedLeadingSheetMetadataInsteadOfReportingAbsentCodeName(string leadingMetadata)
    {
        string sheet = $"<worksheet xmlns=\"{SpreadsheetNamespace}\" xmlns:x=\"urn:synthetic:extension\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x\">{leadingMetadata}<sheetPr codeName=\"SavedCodeName\"/><sheetData/></worksheet>";
        string workbook = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);

        var exception = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));

        Assert.Contains("unsupported", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Fact]
    public void CompareStructure_BoundsCumulativeParentStyleCandidatesBeforeSerializingReport()
    {
        const int styleCount = 65;
        string parents = string.Concat(Enumerable.Repeat("<xf/>", styleCount));
        string names = string.Concat(Enumerable.Range(0, styleCount)
            .Select(index => $"<cellStyle name=\"Repeated\" xfId=\"{index}\"/>"));
        string workbook = Workbook(styles: Styles(parents, names));

        var exception = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));

        Assert.Contains("limit", exception.Message, StringComparison.OrdinalIgnoreCase);
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Fact]
    public void CompareStructure_CancelledCallPreservesBothSavedInputs()
    {
        string before = Workbook();
        string after = Workbook(names: "<definedName name=\"Global\">42</definedName>");
        byte[] beforeBytes = File.ReadAllBytes(before);
        byte[] afterBytes = File.ReadAllBytes(after);
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        Assert.Throws<OperationCanceledException>(() =>
            WorkbookPackageComparison.Compare(before, after, null, cancellation.Token, includeStructure: true));

        Assert.Equal(beforeBytes, File.ReadAllBytes(before));
        Assert.Equal(afterBytes, File.ReadAllBytes(after));
    }

    [Theory]
    [InlineData("en-US")]
    [InlineData("de-DE")]
    public void AuditPrint_ResolvesSharedMasterOutsideDisjointAreasAndSeparatesErrorsWithoutExposingValues(string culture)
    {
        const string names = """<definedName name="_xlnm.Print_Area" localSheetId="0">'Report, 1'!$A$2:$C$3,'Report, 1'!$F$4</definedName>""";
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}">
              <cols><col min="2" max="2" hidden="1"/></cols>
              <sheetData>
                <row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">'Other tab'!$C1</f><v>789654</v></c></row>
                <row r="2">
                  <c r="A2" t="e"><f t="shared" si="0"/><v>#N/A</v></c>
                  <c r="B2" t="e"><v>#REF!</v></c>
                  <c r="C2"><f>"PRIVATE!A1"</f></c>
                  <c r="D2" t="e"><v>#VALUE!</v></c>
                </row>
                <row r="3" hidden="true"><c r="A3" t="e"><v>#DIV/0!</v></c></row>
                <row r="4"><c r="F4"><f>SUM(1,2)</f><v>789654</v></c></row>
              </sheetData>
            </worksheet>
            """;
        string path = Workbook([new("Report, 1", 27, "xl/worksheets/r.xml", null),
            new("Other tab", 6, "xl/worksheets/b.xml", null)], names,
            extraParts: [("xl/worksheets/r.xml", sheet)], macro: true);
        byte[] before = File.ReadAllBytes(path);
        var originalCulture = CultureInfo.CurrentCulture;
        WorkbookPrintAuditResult result;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
            result = WorkbookPackageComparison.AuditPrint(path, "Report, 1", null, default);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
        Assert.True(result.Success);
        Assert.True(result.Complete);
        var report = Assert.Single(result.Sheets);
        Assert.Equal("Report, 1", report.SheetName);
        Assert.Equal("printArea", report.Scope);
        Assert.Equal(1, report.VisibleErrors);
        Assert.Equal(2, report.HiddenErrors);
        Assert.Equal(1, report.OutsideErrors);
        Assert.Equal(1, report.MissingCaches);
        Assert.Equal(3, report.FormulaCount);
        Assert.Equal(1, report.HiddenRows);
        Assert.Equal(1, report.HiddenColumns);
        Assert.Equal(["A2", "B2", "C2", "A3", "F4"], report.Cells.Select(c => c.Address));
        Assert.Equal("shared", report.Cells[0].FormulaKind);
        Assert.Equal("error", report.Cells[0].CacheState);
        Assert.True(report.Cells[0].DirectSheetReference);
        Assert.True(report.Cells[1].HiddenColumn);
        Assert.False(report.Cells[2].DirectSheetReference);
        Assert.Equal("missing", report.Cells[2].CacheState);
        Assert.True(report.Cells[3].HiddenRow);
        Assert.Equal("present", report.Cells[4].CacheState);
        string json = JsonSerializer.Serialize(result);
        foreach (string marker in new[] { "PRIVATE", "789654", "Other tab", "#REF!", "SUM(" })
            Assert.DoesNotContain(marker, json);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Theory]
    [InlineData("", 0, 0, 0, "noVisibleErrors")]
    [InlineData("hidden", 0, 1, 0, "noVisibleErrors")]
    [InlineData("visible", 1, 0, 0, "visibleErrors")]
    [InlineData("missing", 0, 0, 1, "unknown")]
    [InlineData("hiddenMissing", 0, 0, 1, "noVisibleErrors")]
    [InlineData("emptyString", 0, 0, 0, "noVisibleErrors")]
    [InlineData("zeroCdata", 0, 0, 0, "noVisibleErrors")]
    [InlineData("longPrefix", 0, 0, 0, "noVisibleErrors")]
    [InlineData("blankCdata", 0, 0, 1, "unknown")]
    [InlineData("emptyCdata", 0, 0, 1, "unknown")]
    public void AuditPrint_SeparatesSavedVisibleErrorsFromScanAndOutsideErrors(
        string scenario, int visible, int hidden, int missing, string expectedStatus)
    {
        const string names = """<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$5</definedName>""";
        string row = scenario switch
        {
            "hidden" => """<row r="2" hidden="1"><c r="B2" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>""",
            "visible" => """<row r="2"><c r="B2" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>""",
            "emptyCdata" => """<row r="2"><c r="B2"><f>0</f><v><![CDATA[]]></v></c></row>""",
            "blankCdata" => """<row r="2"><c r="B2"><f>0</f><v><![CDATA[  ]]></v></c></row>""",
            "longPrefix" => $"""<row r="2"><c r="B2"><f>0</f><v><![CDATA[{new string(' ', 2048)}0]]></v></c></row>""",
            "zeroCdata" => """<row r="2"><c r="B2"><f>0</f><v><![CDATA[0]]></v></c></row>""",
            "emptyString" => """<row r="2"><c r="B2" t="str"><f>0</f><v><![CDATA[]]></v></c></row>""",
            "hiddenMissing" => """<row r="2" hidden="1"><c r="B2"><f>1+1</f></c></row>""",
            "missing" => """<row r="2"><c r="B2"><f>1+1</f></c></row>""",
            _ => ""
        };
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              {row}
              <row r="100"><c r="Z100" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>
            </sheetData></worksheet>
            """;
        string path = Workbook(names: names, extraParts: [("xl/worksheets/sheet1.xml", sheet)], macro: true);
        foreach (bool summaryOnly in new[] { false, true })
        {
            var result = WorkbookPackageComparison.AuditPrint(path, "Data", null, default, summaryOnly: summaryOnly);
            Assert.True(result.Complete);
            Assert.True(result.ScanComplete);
            Assert.Empty(result.ReasonCodes);
            Assert.Equal(summaryOnly, result.SummaryOnly);
            Assert.Equal(expectedStatus, result.PrintAreaStatus);
            var report = Assert.Single(result.Sheets);
            Assert.True(report.ScanComplete);
            Assert.Empty(report.ReasonCodes);
            Assert.Equal(expectedStatus, report.PrintAreaStatus);
            Assert.Equal(1, report.OutsideErrors);
            Assert.Equal(visible, report.VisibleErrors);
            Assert.Equal(hidden, report.HiddenErrors);
            Assert.Equal(0, report.UnknownVisibilityErrors);
            Assert.Equal(missing, report.MissingCaches);
            Assert.False(report.Truncated);
            if (summaryOnly || scenario.Length == 0)
                Assert.Empty(report.Cells);
            else
                Assert.Equal("B2", Assert.Single(report.Cells).Address);
        }
    }

    [Theory]
    [InlineData("e", "#N/A", "visibleErrors", "visibleErrors")]
    [InlineData("n", "42", "noVisibleErrors", "unknown")]
    public void AuditPrint_SummaryAggregatesUnresolvedSharedReferenceAndUnavailableSheet(
        string type, string cache, string sheetStatus, string overallStatus)
    {
        const string names = """<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1</definedName>""";
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1"><c r="A1" t="{type}"><f t="shared" si="9"/><v>{cache}</v></c></row>
            </sheetData></worksheet>
            """;
        string path = Workbook([new("Data", 1, "xl/worksheets/r.xml", null),
            new("Other", 2, "xl/worksheets/b.xml", null)], names,
            extraParts: [("xl/worksheets/r.xml", sheet)]);
        var summary = WorkbookPackageComparison.AuditPrint(path, null, null, default, summaryOnly: true);
        Assert.False(summary.ScanComplete);
        Assert.Equal(overallStatus, summary.PrintAreaStatus);
        Assert.Contains("noPrintArea", summary.ReasonCodes);
        Assert.Contains("unresolvedReference", summary.ReasonCodes);
        var selected = WorkbookPackageComparison.AuditPrint(path, "Data", null, default, summaryOnly: true);
        Assert.True(selected.ScanComplete);
        Assert.False(selected.Complete);
        Assert.Equal(sheetStatus, selected.PrintAreaStatus);
        Assert.Equal(["unresolvedReference", "sharedFormulaMissingMaster"], selected.ReasonCodes);
    }

    [Theory]
    [InlineData("<f>2</f>", "<f t='shared' si='1'/>", "sharedFormulaMissingMaster")]
    [InlineData("<f t='shared' si='1' ref='A1:B1'/>", "<f t='shared' si='1'/>", "sharedFormulaMissingMaster")]
    [InlineData("<f t='shared' si='1' ref='A1:B1'>1</f>", "<f t='shared' si='1' ref='B1'/>", "sharedFormulaDuplicateMaster")]
    [InlineData("<f t='shared' si='1' ref='A1:B1'>1</f>", "<f t='shared' si='1' ref='B1'>2</f>", "sharedFormulaDuplicateMaster")]
    [InlineData("<f t='shared' si='1' ref='B1'>1</f>", "<f t='shared' si='1'/>", "sharedFormulaInvalidRange")]
    [InlineData("<f t='shared' si='1' ref='A1'>1</f>", "<f t='shared' si='1'/>", "sharedFormulaOutsideRange")]
    [InlineData("<f>2</f>", "<f t='shared' si='bad'/>", "sharedFormulaInvalidIndex")]
    [InlineData("<f t='shared' si='bad' ref='A1:B1'>1</f>", "<f>42</f>", "sharedFormulaInvalidIndex")]
    [InlineData("<f t='shared' ref='A1:B1'>1</f>", "", "sharedFormulaInvalidIndex")]
    public void AuditPrint_SharedFormulaFailuresAreDistinctAcrossScopeBoundary(string first, string second, string reason)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1"><c r="A1">{first}<v>1</v></c><c r="B1">{second}<v>2</v></c></row>
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        foreach (bool summary in new[] { false, true })
        {
            var result = WorkbookPackageComparison.AuditPrint(path, "Data", "B1", default, summary);
            Assert.False(result.Complete);
            Assert.True(result.ScanComplete);
            Assert.Equal(["unresolvedReference", reason], result.ReasonCodes);
            Assert.Equal("noVisibleErrors", result.PrintAreaStatus);
        }
    }

    [Fact]
    public void AuditPrint_InvalidFollowerPreservesEvidenceOnlyOnTheBrokenMaster()
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1">
                <c r="A1"><f t="shared" si="7" ref="A1">IF(FALSE,#REF!,1)</f><v>1</v></c>
                <c r="B1"><f t="shared" si="7"/><v>1</v></c>
              </row>
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:B1", default);
        Assert.Contains("sharedFormulaOutsideRange", result.ReasonCodes);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(1, report.BrokenReferenceCells);
        Assert.Equal("A1", Assert.Single(report.Cells, x => x.HasBrokenReferenceToken).Address);
    }

    [Fact]
    public void AuditPrint_ReportsBrokenReferenceTokensEvenWhenTheCacheLooksValid()
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1" hidden="1">
                <c r="A1"><f t="shared" si="7" ref="A1:B1">IF(FALSE,#REF!,1)</f><v>1</v></c>
                <c r="B1"><f t="shared" si="7"/></c>
                <c r="C1"><f>IF(FALSE,"#REF!",1)</f><v>1</v></c>
                <c r="D1"><f>Other!A1+#REF!+#REF!</f><v>1</v></c>
                <c r="E1"><f>'Tab #REF!'!A1</f><v>1</v></c>
              </row>
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        foreach (bool summary in new[] { false, true })
        {
            var result = WorkbookPackageComparison.AuditPrint(path, "Data", "B1:E1", default, summary);
            Assert.Contains("brokenReferenceToken", result.ReasonCodes);
            var report = Assert.Single(result.Sheets);
            Assert.Equal(0, report.HiddenErrors);
            Assert.Equal(0, report.VisibleErrors);
            if (!summary)
                Assert.Equal(["B1", "D1"], report.Cells.Where(x => x.HasBrokenReferenceToken).Select(x => x.Address));
            Assert.Equal(2, report.BrokenReferenceCells);
        }
    }

    [Theory]
    [InlineData("A1:C1", "<f t='shared' si='7'/>", 0)]
    [InlineData("A1:C1", "<f t='shared' si='7'>42</f>", 0)]
    [InlineData("A1:C1", "<f>42</f>", 1)]
    [InlineData("A1:C1", "", 1)]
    [InlineData("A1:XFD1048576", "", 1)]
    public void AuditPrint_SharedFormulaDensityAllowsOverridesAndLateMasters(string range, string middle, int sparse)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1">
                <c r="A1"><f t="shared" si="7"/><v>789654</v></c>
                <c r="B1">{middle}<v>789654</v></c>
                <c r="C1"><f t="shared" si="7" ref="{range}">PrivateUdf(Other!B1)</f><v>789654</v></c>
                <c r="D1"><f t="shared" si="8"/><v>789654</v></c>
              </row>
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        foreach (bool summary in new[] { false, true })
        {
            var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default, summary);
            Assert.True(result.Complete);
            var report = Assert.Single(result.Sheets);
            Assert.Equal(1, report.FormulaCount);
            if (!summary)
                Assert.True(Assert.Single(report.Cells).DirectSheetReference);
            var json = JsonSerializer.SerializeToElement(result, JsonSerializerOptions.Web);
            Assert.Equal("savedOnly", json.GetProperty("cacheEvidence").GetString());
            Assert.Equal("notPerformed", json.GetProperty("udfVerification").GetString());
            var saved = json.GetProperty("sheets")[0];
            Assert.Equal(1, saved.GetProperty("sharedFormulaGroups").GetInt32());
            Assert.Equal(sparse, saved.GetProperty("sparseSharedFormulaGroups").GetInt32());
            Assert.DoesNotContain("PrivateUdf", json.GetRawText());
            Assert.DoesNotContain("789654", json.GetRawText());
        }
        var inside = WorkbookPackageComparison.AuditPrint(path, "Data", "B1", default);
        Assert.True(inside.Complete);
        var selected = Assert.Single(inside.Sheets);
        Assert.Equal(1, selected.SharedFormulaGroups);
        Assert.Equal(sparse, selected.SparseSharedFormulaGroups);
        if (middle.Length == 0)
            Assert.Empty(selected.Cells);
        else
            Assert.Equal(sparse == 0, Assert.Single(selected.Cells).DirectSheetReference);
    }

    [Theory]
    [InlineData("", "noPrintArea")]
    [InlineData("OFFSET(Data!$A$1,0,0,5,5)", "unsupportedPrintArea")]
    [InlineData("Other!$A$1", "unsupportedPrintArea")]
    [InlineData("Data!A1:B2", "unsupportedPrintArea")]
    [InlineData("Data!$A$1:$B2", "unsupportedPrintArea")]
    public void AuditPrint_IncompleteScopeDoesNotSilentlyExpandToWholeSheet(string formula, string scope)
    {
        string path = Workbook(names: formula.Length == 0 ? "" :
            $"""<definedName name="_xlnm.Print_Area" localSheetId="0">{formula}</definedName>""");
        var result = WorkbookPackageComparison.AuditPrint(path, null, null, default);
        Assert.False(result.Complete);
        Assert.False(result.ScanComplete);
        Assert.Equal("unknown", result.PrintAreaStatus);
        Assert.Contains(scope, result.ReasonCodes);
        Assert.Equal(scope, Assert.Single(result.Sheets).Scope);
        Assert.Contains(scope, result.Sheets[0].ReasonCodes);
        Assert.Equal(0, result.Sheets[0].UnknownVisibilityErrors);
        Assert.Empty(result.Sheets[0].Cells);
        var explicitRange = WorkbookPackageComparison.AuditPrint(path, "Data", "$A$1:$B$3", default);
        Assert.True(explicitRange.Complete);
        Assert.Equal("range", Assert.Single(explicitRange.Sheets).Scope);
        Assert.Throws<ArgumentException>(() => WorkbookPackageComparison.AuditPrint(path, null, "A1", default));
        Assert.Throws<ArgumentException>(() => WorkbookPackageComparison.AuditPrint(path, "Data", "XFE1", default));
        Assert.Throws<ArgumentException>(() => WorkbookPackageComparison.AuditPrint(path, "Other", null, default));
        Assert.Throws<OperationCanceledException>(() =>
            WorkbookPackageComparison.AuditPrint(path, null, null, new CancellationToken(true)));
    }

    [Fact]
    public void AuditPrint_MissingSharedMasterAndExternalReferencesRemainUnknown()
    {
        string sheet = $"""
            <worksheet xmlns="{StrictSpreadsheetNamespace}"><sheetData>
              <row r="7">
                <c r="A7"><f t="shared" si="9"/><v>0</v></c>
                <c r="B7" t="str"><f>""</f><v/></c>
                <c r="C7"><f>'[external.xlsx]Sheet1'!A1</f><v>0</v></c>
                <c r="D7"><f>Data!$B$5</f><v/></c>
              </row>
            </sheetData></worksheet>
            """;
        string path = Workbook(strict: true, extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "data", "A7:D7", default);
        Assert.True(result.Success);
        Assert.False(result.Complete);
        var report = Assert.Single(result.Sheets);
        Assert.False(report.Complete);
        Assert.False(report.Truncated);
        Assert.True(result.ScanComplete);
        Assert.True(report.ScanComplete);
        Assert.Contains("unresolvedReference", report.ReasonCodes);
        Assert.Equal("unknown", report.PrintAreaStatus);
        var summary = WorkbookPackageComparison.AuditPrint(path, "data", "A7:D7", default, summaryOnly: true);
        Assert.False(summary.Complete);
        Assert.True(summary.ScanComplete);
        Assert.Contains("unresolvedReference", summary.ReasonCodes);
        Assert.Empty(Assert.Single(summary.Sheets).Cells);
        Assert.Equal(4, report.FormulaCount);
        Assert.Equal(1, report.MissingCaches);
        Assert.Equal("present", report.Cells[1].CacheState);
        Assert.Equal("missing", report.Cells[3].CacheState);
        Assert.Null(report.Cells[0].DirectSheetReference);
        Assert.Null(report.Cells[2].DirectSheetReference);
        Assert.False(report.Cells[3].DirectSheetReference);
        Assert.DoesNotContain("external.xlsx", JsonSerializer.Serialize(result));
    }

    [Fact]
    public void AuditPrint_TruncatedDetailsStillCountLateErrorsAcrossOverlappingPrintAreasOnce()
    {
        const string names = """<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$A$1025,Data!$A$1025</definedName>""";
        string rows = string.Concat(Enumerable.Range(1, 1024).Select(row =>
            $"""<row r="{row}"><c r="A{row}"><f>1</f><v>1</v></c></row>"""));
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              {rows}
              <row r="1025"><c r="A1025" t="e"><f>1/0</f><v>#DIV/0!</v></c></row>
            </sheetData></worksheet>
            """;
        string path = Workbook(names: names, extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, null, null, default);
        Assert.False(result.Complete);
        var report = Assert.Single(result.Sheets);
        Assert.True(report.Truncated);
        Assert.Equal(1024, report.Cells.Count);
        Assert.Equal(1025, report.FormulaCount);
        Assert.Equal(1, report.VisibleErrors);
        Assert.True(report.ScanComplete);
        Assert.Equal("visibleErrors", report.PrintAreaStatus);
        Assert.Equal("detailsTruncated", Assert.Single(report.ReasonCodes));

        var summary = WorkbookPackageComparison.AuditPrint(path, null, null, default, summaryOnly: true);
        Assert.True(summary.Complete);
        Assert.True(summary.ScanComplete);
        Assert.Empty(summary.ReasonCodes);
        Assert.Equal("visibleErrors", summary.PrintAreaStatus);
        var compact = Assert.Single(summary.Sheets);
        Assert.Empty(compact.Cells);
        Assert.False(compact.Truncated);
        Assert.Equal(report.FormulaCount, compact.FormulaCount);
        Assert.Equal(report.VisibleErrors, compact.VisibleErrors);
    }

    [Theory]
    [InlineData("<v>42</v><v/>")]
    [InlineData("<v/><v>42</v>")]
    public void AuditPrint_RejectsAmbiguousCachesInEitherOrder(string caches)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1"><c r="A1"><f>6*7</f>{caches}</c></row>
            </sheetData></worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);

        var error = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default));
        Assert.Contains("Multiple cached values", error.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("formula", false)]
    [InlineData("cache", false)]
    [InlineData("columns", false)]
    [InlineData("drawing", true)]
    public void AuditPrint_OnlyRelevantAlternateContentPreventsCompletion(string scope, bool complete)
    {
        static string Alternate(string choice, string fallback) =>
            $"""<mc:AlternateContent><mc:Choice Requires="x14">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>""";

        string columns = scope == "columns" ? Alternate("""<cols><col min="1" max="1" hidden="1"/></cols>""", "") : "";
        string formula = scope == "formula" ? Alternate("<f>Other!A1</f>", "<f>1</f>") : "<f>1</f>";
        string cache = scope == "cache" ? Alternate("<v>1</v>", "<v/>") : "<v>1</v>";
        string drawing = scope == "drawing" ? Alternate("<drawing/>", "<legacyDrawing/>") : "";
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                       xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
              <sheetPr/>
              {columns}
              <sheetData><row r="1"><c r="A1">{formula}{cache}</c></row></sheetData>
              {drawing}
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);

        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default);
        Assert.True(result.Success);
        Assert.Equal(complete, result.Complete);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(complete, report.Complete);
        if (complete)
            Assert.Equal("present", Assert.Single(report.Cells).CacheState);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void AuditPrint_ProcessContentCannotHideErrorsOrCertifyVisibility(bool wrapColumns, bool summaryOnly)
    {
        const string error = """<c r="A1" t="e"><v>#N/A</v></c>""";
        string columns = wrapColumns ? """<x:wrap><cols><col min="1" max="1" hidden="1"/></cols></x:wrap>""" : "";
        string cell = wrapColumns ? error : $"<x:wrap>{error}</x:wrap>";
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:x="urn:unknown"
                       xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                       mc:Ignorable="x" mc:ProcessContent="x:wrap">
              {(summaryOnly ? "" : "<sheetPr/>")}
              {columns}
              <sheetData><row r="1">{cell}</row></sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);

        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default, summaryOnly);

        Assert.True(result.Success);
        Assert.False(result.Complete);
        Assert.False(result.ScanComplete);
        Assert.Contains("alternateMarkup", result.ReasonCodes);
        Assert.Equal("unknown", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.False(report.ScanComplete);
        Assert.Equal("unknown", report.PrintAreaStatus);
        Assert.Equal(0, report.VisibleErrors);
        if (summaryOnly)
            Assert.Empty(report.Cells);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ProcessContentCoverage_IgnoredCellsCannotReuseThePreviousRow(bool summaryOnly)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:x="urn:unknown"
                       xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x">
              <sheetData>
                <row r="1"/>
                <x:ignored><c r="A1" t="e"><v>#N/A</v></c></x:ignored>
                <row r="2"><c r="A2" t="e"><v>#REF!</v></c></row>
              </sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);

        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default, summaryOnly);

        Assert.True(result.Success);
        Assert.True(result.Complete);
        Assert.True(result.ScanComplete);
        Assert.Equal("noVisibleErrors", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(0, report.VisibleErrors);
        Assert.Equal(1, report.OutsideErrors);
        Assert.Empty(report.Cells);
    }

    [Fact]
    public void ProcessContentCoverage_LateWrapperPreservesEarlierDetailsAndUnresolvedReferences()
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:x="urn:unknown"
                       xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x">
              <sheetData>
                <row r="1">
                  <c r="A1" t="e"><v>#N/A</v></c>
                  <c r="B1"><f t="shared" si="7"/><v>42</v></c>
                  <c r="C1"><f t="shared" si="8" ref="D1:D2">Other!A1</f><v>42</v></c>
                </row>
                <row r="2" mc:ProcessContent="x:wrap">
                  <x:wrap><c r="B2"><f t="shared" si="7" ref="B1:B2">Data!A2</f><v>42</v></c></x:wrap>
                </row>
              </sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);

        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:C2", default);

        Assert.True(result.Success);
        Assert.False(result.Complete);
        Assert.False(result.ScanComplete);
        Assert.Contains("alternateMarkup", result.ReasonCodes);
        Assert.Equal("visibleErrors", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.False(report.Truncated);
        Assert.Equal(1, report.VisibleErrors);
        Assert.Equal(2, report.FormulaCount);
        Assert.Equal(["A1", "B1", "C1"], report.Cells.Select(cell => cell.Address));
        Assert.Equal("error", report.Cells[0].CacheState);
        Assert.Equal("shared", report.Cells[1].FormulaKind);
        Assert.Null(report.Cells[1].DirectSheetReference);
        Assert.Null(report.Cells[2].DirectSheetReference);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuditPrint_AlternateColumnsCannotCertifyVisibleErrors(bool summaryOnly)
    {
        const string columns = """<cols><col min="1" max="1" hidden="1"/></cols>""";
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                       xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
              <sheetPr/>
              <mc:AlternateContent>
                <mc:Choice Requires="x14">{columns}</mc:Choice>
                <mc:Fallback>{columns}</mc:Fallback>
              </mc:AlternateContent>
              <sheetData>
                <row r="1"><c r="A1" t="e"><v>#N/A</v></c><c r="B1" t="e"><v>#DIV/0!</v></c></row>
                <row r="2" hidden="1"><c r="A2" t="e"><v>#REF!</v></c></row>
              </sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:A2", default, summaryOnly);
        Assert.True(result.Success);
        Assert.False(result.Complete);
        Assert.False(result.ScanComplete);
        Assert.Equal("alternateMarkup", Assert.Single(result.ReasonCodes));
        Assert.Equal("unknown", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.Equal("unknown", report.PrintAreaStatus);
        Assert.Equal(0, report.VisibleErrors);
        Assert.Equal(1, report.HiddenErrors);
        Assert.Equal(1, report.OutsideErrors);
        Assert.Equal(1, report.UnknownVisibilityErrors);
        if (summaryOnly)
            Assert.Empty(report.Cells);
        else
        {
            Assert.Equal(["A1", "A2"], report.Cells.Select(cell => cell.Address));
            Assert.False(report.Cells[0].VisibilityKnown);
            Assert.True(report.Cells[1].VisibilityKnown);
        }

        var wider = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:B2", default, summaryOnly);
        Assert.Equal("visibleErrors", wider.PrintAreaStatus);
        var widerSheet = Assert.Single(wider.Sheets);
        Assert.Equal(1, widerSheet.VisibleErrors);
        Assert.Equal(1, widerSheet.HiddenErrors);
        Assert.Equal(1, widerSheet.UnknownVisibilityErrors);
        Assert.Equal(0, widerSheet.OutsideErrors);
    }

    [Fact]
    public void AuditPrint_OverlappingAlternateColumnRangesLeaveNeighborsVisible()
    {
        string row = string.Concat("ABCDEFG".Select(column => $"<c r='{column}1' t='e'><v>#N/A</v></c>"));
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                       xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
              <cols>
                <mc:AlternateContent>
                  <mc:Choice Requires="x14"><col min="2" max="4" hidden="1"/></mc:Choice>
                  <mc:Fallback><col min="4" max="6" hidden="true"/></mc:Fallback>
                </mc:AlternateContent>
              </cols>
              <sheetData><row r="1">{row}</row></sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:G1", default);
        Assert.False(result.ScanComplete);
        Assert.Equal("visibleErrors", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(2, report.VisibleErrors);
        Assert.Equal(5, report.UnknownVisibilityErrors);
        Assert.Equal(0, report.HiddenErrors);
        Assert.Equal(["A1", "G1"], report.Cells.Where(cell => cell.VisibilityKnown).Select(cell => cell.Address));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuditPrint_IgnoredExtensionCannotSetDefaultRowVisibility(bool summaryOnly)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}" xmlns:x="urn:other"
                       xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x">
              <sheetPr/>
              <x:sheetFormatPr zeroHeight="1"/>
              <sheetData><row r="1"><c r="A1" t="e"><v>#N/A</v></c></row></sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default, summaryOnly);
        Assert.True(result.ScanComplete);
        Assert.Equal("visibleErrors", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(1, report.VisibleErrors);
        Assert.Equal(0, report.UnknownVisibilityErrors);
        if (!summaryOnly)
            Assert.True(Assert.Single(report.Cells).VisibilityKnown);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuditPrint_DefaultHiddenRowsRequireVisibleOverride(bool summaryOnly)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}">
              <sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>
              <sheetData>
                <row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>
                <row r="2" hidden="1"><c r="A2" t="e"><v>#REF!</v></c></row>
                <row r="3" hidden="0" ht="15" customHeight="1"><c r="A3" t="e"><v>#DIV/0!</v></c></row>
              </sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:A2", default, summaryOnly);
        Assert.False(result.ScanComplete);
        Assert.Equal("defaultHiddenRows", Assert.Single(result.ReasonCodes));
        Assert.Equal("unknown", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(0, report.VisibleErrors);
        Assert.Equal(1, report.HiddenErrors);
        Assert.Equal(1, report.OutsideErrors);

        var wider = WorkbookPackageComparison.AuditPrint(path, "Data", "A1:A3", default, summaryOnly);
        Assert.Equal("visibleErrors", wider.PrintAreaStatus);
        var widerSheet = Assert.Single(wider.Sheets);
        Assert.Equal(1, widerSheet.VisibleErrors);
        Assert.Equal(1, widerSheet.HiddenErrors);
        Assert.Equal(1, widerSheet.UnknownVisibilityErrors);
        Assert.Equal(0, widerSheet.OutsideErrors);
        if (!summaryOnly)
            Assert.Equal([false, true, true], widerSheet.Cells.Select(cell => cell.VisibilityKnown));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuditPrint_DefaultHiddenRowsOnlyAffectUnresolvedVisibilityInScope(bool summaryOnly)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}">
              <sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>
              <sheetData>
                <row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>
                <row r="2" hidden="1"><c r="A2" t="e"><v>#REF!</v></c></row>
                <row r="3" hidden="0" ht="15" customHeight="1"><c r="A3"><f>6*7</f><v>42</v></c></row>
              </sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);

        var unknown = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default, summaryOnly);
        Assert.False(unknown.Complete);
        Assert.False(unknown.ScanComplete);
        Assert.Equal("defaultHiddenRows", Assert.Single(unknown.ReasonCodes));
        Assert.Equal("unknown", unknown.PrintAreaStatus);
        var unresolved = Assert.Single(unknown.Sheets);
        Assert.Equal(1, unresolved.UnknownVisibilityErrors);
        if (!summaryOnly)
            Assert.False(Assert.Single(unresolved.Cells).VisibilityKnown);

        var visible = WorkbookPackageComparison.AuditPrint(path, "Data", "A3", default, summaryOnly);
        Assert.True(visible.Success);
        Assert.True(visible.ScanComplete);
        Assert.True(visible.Complete);
        Assert.Empty(visible.ReasonCodes);
        Assert.Equal("noVisibleErrors", visible.PrintAreaStatus);
        var report = Assert.Single(visible.Sheets);
        Assert.Equal("noVisibleErrors", report.PrintAreaStatus);
        Assert.Equal(1, report.FormulaCount);
        Assert.Equal(0, report.MissingCaches);
        Assert.Equal(2, report.OutsideErrors);
        if (summaryOnly)
            Assert.Empty(report.Cells);
        else
        {
            var cell = Assert.Single(report.Cells);
            Assert.Equal("A3", cell.Address);
            Assert.True(cell.VisibilityKnown);
            Assert.False(cell.HiddenRow);
        }

        var hidden = WorkbookPackageComparison.AuditPrint(path, "Data", "A2", default, summaryOnly);
        Assert.True(hidden.ScanComplete);
        Assert.True(hidden.Complete);
        Assert.Equal("noVisibleErrors", hidden.PrintAreaStatus);
        Assert.Equal(1, Assert.Single(hidden.Sheets).HiddenErrors);
    }

    [Theory]
    [InlineData("")]
    [InlineData("ref='B2:C0'")]
    [InlineData("ref='B2:A1'")]
    [InlineData("ref='C2:C3'")]
    [InlineData("ref='A2:B3'")]
    public void AuditPrint_UnknownDataTableExtentCannotCertifyAnotherRange(string reference)
    {
        string sheet = SheetXml($"""
            <row r="2"><c r="B2"><f t="dataTable" {reference} r1="D1"/><v>2</v></c></row>
            <row r="4"><c r="D4"><f>2+2</f><v>4</v></c></row>
            """);
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        foreach (bool summary in new[] { false, true })
        {
            var result = WorkbookPackageComparison.AuditPrint(path, "Data", "D4", default, summary);
            Assert.False(result.ScanComplete);
            Assert.Equal("unknown", result.PrintAreaStatus);
            Assert.Equal("dataTableFormula", Assert.Single(result.ReasonCodes));
            Assert.Equal(1, Assert.Single(result.Sheets).FormulaCount);
        }
    }

    [Theory]
    [InlineData("IFERROR(#DIV/0!,0)", false)]
    [InlineData("IFERROR(#VALUE!,#NULL!)", false)]
    [InlineData("IFERROR(#num!,#CALC!)", false)]
    [InlineData("IFERROR(#SPILL!,#FIELD!)", false)]
    [InlineData("IFERROR(#CONNECT!,#BLOCKED!)", false)]
    [InlineData("IFERROR(#BUSY!,#PYTHON!)", false)]
    [InlineData("#UNKNOWN!", false)]
    [InlineData("IFERROR(#REF!,0)", null)]
    [InlineData("IFERROR(#VALUE!,Other!A1)", true)]
    [InlineData("IFERROR(#DIV/0!,Other!A1_Total)", null)]
    [InlineData("IFERROR(#NULL!,#REF!)", null)]
    [InlineData("IFERROR(#VALUE!,\"Other!A1\")", false)]
    [InlineData("'#VALUE!'!A1", true)]
    [InlineData("SUM(Table1[#VALUE!])", null)]
    [InlineData("A1#VALUE!", null)]
    [InlineData("#DIV/0!A1", null)]
    [InlineData("#VALUE!_name", null)]
    [InlineData("#UNRECOGNIZED!", null)]
    [InlineData("Other!A1_Total", null)]
    [InlineData("Other!A1.Total", null)]
    [InlineData("'Other'!A1Δ", null)]
    [InlineData("SUM(Table1[Other!A1])", null)]
    [InlineData("SUM(Table1[[#Data],[Other!A1]])", null)]
    [InlineData("SUM(Table1[Qty])+Other!A1", true)]
    [InlineData("SUM(Other!$A$1:B3)", true)]
    [InlineData("SUM(Other:'Data'!A1)", null)]
    [InlineData("SUM(Data : 'Other'!A1)", null)]
    [InlineData("SUM(Data : Other!A1)", null)]
    [InlineData("SUM('Other:Data'!A1)", null)]
    [InlineData("SUM(Data!$B$6:Data!$B$8)", false)]
    [InlineData("SUM('Data'!B6 : 'Other'!B8)", true)]
    [InlineData("SUM($B$6 : Other!$B$8)", true)]
    [InlineData("SUM(Table1[Qty])", false)]
    public void AuditPrint_DirectReferencesRespectFormulaTokenBoundaries(string formula, bool? direct)
    {
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetData>
              <row r="1"><c r="A1"><f>{formula}</f><v>42</v></c></row>
            </sheetData></worksheet>
            """;
        string path = Workbook([new("Data", 3, "xl/worksheets/r.xml", null),
            new("Other", 5, "xl/worksheets/b.xml", null)], extraParts: [("xl/worksheets/r.xml", sheet)]);
        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default);
        Assert.True(result.Success);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(direct, Assert.Single(report.Cells).DirectSheetReference);
        Assert.Equal(direct.HasValue, report.Complete);
        Assert.Equal(direct.HasValue, result.Complete);
    }

    [Theory]
    [InlineData("en-US")]
    [InlineData("de-DE")]
    public void CompareCells_ResolvesSharedStringsAndStylesWithoutChangingAllowlist(string culture)
    {
        var original = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
            string Create(bool reorder, bool change)
            {
                string shared = "<si><t>PrivateMarker</t></si>", other = "<si><t>OtherMarker</t></si>";
                string plain = "<xf/>", wrapped = "<xf><alignment wrapText=\"1\"/></xf>";
                string styles = $"<styleSheet xmlns=\"{SpreadsheetNamespace}\"><cellXfs>{plain}{(reorder ? plain + wrapped : wrapped + plain)}</cellXfs></styleSheet>";
                string data = $"""
                    <row r="1">
                      <c r="A1" t="s" s="{(reorder ? 2 : 1)}"><v>{(reorder ? 1 : 0)}</v></c>
                      <c r="B1"><v>{(change ? "123.45" : "1")}</v></c>
                      <c r="C1"><f>{(change ? "2+2" : "1+3")}</f><v>4</v></c>
                      <c r="D1"><f>PrivateFormula()</f><v>{(change ? 4 : 3)}</v></c>
                      <c r="E1" s="{(change ? 2 : 0)}"/>
                    </row>
                    """;
                return Workbook(styles: styles, additionalRelationships: Relationship("sst", "sharedStrings", "strings.xml"),
                    extraParts: [
                        ("xl/strings.xml", $"<sst xmlns=\"{SpreadsheetNamespace}\">{(reorder ? other + shared : shared + other)}</sst>"),
                        ("xl/worksheets/sheet1.xml", SheetXml(data))]);
            }

            var before = Create(false, false);
            var reordered = Create(true, false);
            Assert.Null(WorkbookPackageComparison.Compare(before, reordered, null, default).CellChanges);
            var report = WorkbookPackageComparison.Compare(before, reordered, null, default, includeCellChanges: true);
            Assert.False(report.MatchesAllowlist);
            Assert.True(report.CellChanges!.Complete);
            Assert.Empty(report.CellChanges.Samples);
            var changed = WorkbookPackageComparison.Compare(before, Create(true, true), null, default,
                includeStructure: true, includeCellChanges: true);
            var cells = changed.CellChanges!;
            Assert.True(cells.Complete);
            Assert.Equal((1, 1, 1, 1), (cells.Constants, cells.Formulas, cells.Caches, cells.Styles));
            Assert.Equal(["B1", "C1", "D1", "E1"], cells.Samples.Select(item => item.Address));
            string json = JsonSerializer.Serialize(changed);
            Assert.DoesNotContain("Private", json);
            Assert.DoesNotContain("123.45", json);
        }
        finally
        {
            CultureInfo.CurrentCulture = original;
        }
    }

    private static string SheetXml(string data) =>
        $"<worksheet xmlns=\"{SpreadsheetNamespace}\"><sheetData>{data}</sheetData></worksheet>";

    [Theory]
    [InlineData("", " hidden='1'", 1)]
    [InlineData(" hidden='true'", " hidden='0'", 1)]
    [InlineData("", " hidden='false'", 0)]
    [InlineData(" hidden='1'", " hidden='true'", 0)]
    public void CompareCells_SeparatesRowVisibilityFromData(string before, string after, int changes)
    {
        const string part = "xl/worksheets/sheet1.xml";
        string Create(string attr) => Workbook(macro: true, extraParts:
            [(part, SheetXml($"<row r='7'{attr}><c r='A7'><v>123456789</v></c></row>"))]);

        var result = WorkbookPackageComparison.Compare(Create(before), Create(after), [part], default,
            includeVbaProject: true, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        Assert.Equal(part, Assert.Single(result.Changes).PartName);
        var cells = result.CellChanges!;
        Assert.True(cells.Complete);
        Assert.Equal((0, 0, 0, 0, 0, 0), (cells.Constants, cells.Formulas, cells.Caches, cells.Styles, cells.AddedRows, cells.RemovedRows));
        var json = JsonSerializer.SerializeToElement(cells, JsonSerializerOptions.Web);
        Assert.Equal(changes, json.GetProperty("rowVisibilityChanges").GetInt32());
        Assert.Equal(1, json.GetProperty("matchedSheets").GetInt32());
        Assert.Equal(1, json.GetProperty("comparedSheets").GetInt32());
        if (changes == 1)
            Assert.Equal(new WorkbookCellChangeSample("rowVisibility", "Data", "7"), Assert.Single(cells.Samples));
        else
            Assert.Empty(cells.Samples);
        Assert.DoesNotContain("123456789", json.GetRawText());
    }

    [Theory]
    [InlineData("en-US")]
    [InlineData("de-DE")]
    public void CompareCells_ResolvesSharedMembersRegardlessOfOrderIndexOrSparseOverrides(string culture)
    {
        var old = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
            const string part = "xl/worksheets/sheet1.xml";
            string Create(int index, string first, string last, string cache) => Workbook(extraParts:
                [(part, SheetXml($"""
                    <row r='1'><c r='A1'>{first}<v>{cache}</v></c></row>
                    <row r='2'><c r='A2'><v>2</v></c></row>
                    <row r='4'><c r='B4'><f t='shared' si='{index}' ref='A1:B4'>{last}</f><v>4</v></c></row>
                    """))]);
            const string formula = """LOG10('A1 data'!D4+$B4+C$4+$D$4)+LEN("A1")+A1_Total""";
            string before = Create(1, "<f t='shared' si='1'/>", formula, "1");
            string renumbered = Create(4, "<f t='shared' si='4'/>", formula, "1");
            var same = WorkbookPackageComparison.Compare(before, renumbered, null, default, includeCellChanges: true);
            Assert.False(same.MatchesAllowlist);
            Assert.True(same.CellChanges!.Complete);
            Assert.Empty(same.CellChanges.Samples);
            string explicitCell = Create(4, """<f>LOG10('A1 data'!C1+$B1+B$4+$D$4)+LEN("A1")+A1_Total</f>""", formula, "7");
            var cacheOnly = WorkbookPackageComparison.Compare(before, explicitCell, [part], default, includeCellChanges: true);
            Assert.True(cacheOnly.MatchesAllowlist);
            Assert.True(cacheOnly.CellChanges!.Complete);
            Assert.Equal(new WorkbookCellChangeSample("cache", "Data", "A1"), Assert.Single(cacheOnly.CellChanges.Samples));
            string changed = Create(1, "<f t='shared' si='1'/>", formula + "+1", "1");
            var cells = WorkbookPackageComparison.Compare(before, changed, null, default, includeCellChanges: true).CellChanges!;
            Assert.True(cells.Complete);
            Assert.Equal((2, 0, 0), (cells.Formulas, cells.Constants, cells.Caches));
            Assert.Equal(["A1", "B4"], cells.Samples.Select(s => s.Address));
            Assert.DoesNotContain("LOG10", JsonSerializer.Serialize(cells));
        }
        finally
        {
            CultureInfo.CurrentCulture = old;
        }
    }

    [Theory]
    [InlineData("SUM(B1:C1)", "SUM(B2:C2)", 0)]
    [InlineData("SUM(B1:C1)", "SUM(B1:C1)", 2)]
    [InlineData("B1+$C$1", "B2+$C$2", 2)]
    [InlineData("B1+LEN(\"B1\")", "B2+LEN(\"B2\")", 2)]
    [InlineData("SUM(1:1)", "SUM(1:1)", 2)]
    [InlineData("SUM(A1:Z1!B1)", "SUM(A2:Z1!B2)", 2)]
    [InlineData("SUM(Q1:'Other Sheet'!B1)", "SUM(Q2:'Other Sheet'!B2)", 2)]
    [InlineData("SUM(Q1: Data!B1)", "SUM(Q2: Data!B2)", 2)]
    [InlineData("SUM(Data!B1:Data!C1)", "SUM(Data!B2:Data!C2)", 0)]
    [InlineData("SUM(Data!B1:'Data'!C1)", "SUM(Data!B2:'Data'!C2)", 0)]
    public void CompareCells_MovingSharedMasterRequiresEquivalentReferences(string first, string last, int formulas)
    {
        string Create(string a, string b) => Workbook(extraParts: [("xl/worksheets/sheet1.xml", SheetXml(
            $"<row r='1'><c r='A1'>{a}</c></row><row r='2'><c r='A2'>{b}</c></row>"))]);
        const string follower = "<f t='shared' si='0'/>";
        static string Master(string formula) => $"<f t='shared' si='0' ref='A1:XFD1048576'>{formula}</f>";
        var result = WorkbookPackageComparison.Compare(Create(Master(first), follower), Create(follower, Master(last)),
            null, default, includeCellChanges: true);
        Assert.True(result.CellChanges!.Complete);
        Assert.Equal(formulas, result.CellChanges.Formulas);
        Assert.Equal(formulas, result.CellChanges.Samples.Count);
    }

    [Fact]
    public void CompareCells_SharedFormulaExpansionCannotHideChangedFirstSheetOfSpan()
    {
        const string part = "xl/worksheets/sheet1.xml";
        const string first = "SUM(Q1:'Other Sheet'!A1)";
        string Create(string master, string follower) => Workbook(
            [new("Data", 1, part, null), new("Q1", 2, "xl/q1.xml", null),
             new("Q2", 3, "xl/q2.xml", null), new("Other Sheet", 4, "xl/other.xml", null)],
            extraParts: [(part, SheetXml($"""
                <row r="1"><c r="B1">{master}<v>0</v></c></row>
                <row r="2"><c r="B2">{follower}<v>0</v></c></row>
                """))]);

        string before = Create($"<f t='shared' si='1' ref='B1:B2'>{first}</f>", "<f t='shared' si='1'/>");
        string after = Create($"<f>{first}</f>", "<f>SUM(Q2:'Other Sheet'!A2)</f>");
        var result = WorkbookPackageComparison.Compare(before, after, [part], default, includeCellChanges: true);

        Assert.True(result.MatchesAllowlist);
        Assert.Equal(part, Assert.Single(result.Changes).PartName);
        var cells = result.CellChanges!;
        Assert.True(cells.Complete);
        Assert.Equal((1, 0, 0), (cells.Formulas, cells.Caches, cells.Constants));
        Assert.Equal(new WorkbookCellChangeSample("formula", "Data", "B2"), Assert.Single(cells.Samples));
    }

    [Theory]
    [InlineData("<f t='shared' si='2' ref='B1'>1</f>")]
    [InlineData("<f t='shared' si='1' ref='B1:A1'>1</f>")]
    [InlineData("<f t='shared' si='1' ref='B1'>1</f>")]
    [InlineData("<f t='shared' si='1' ref='A1:B1'/>")]
    [InlineData("<f t='shared' si='bad' ref='A1:B1'>1</f>")]
    public void CompareCells_RejectsMalformedSharedGroups(string second)
    {
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", SheetXml(
            $"<row r='1'><c r='A1'><f t='shared' si='1'/></c><c r='B1'>{second}</c></row>"))]);
        var result = WorkbookPackageComparison.Compare(path, path, null, default, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        Assert.True(result.CellChanges!.Unsupported);
        Assert.Equal("sharedFormula", result.CellChanges.ReasonCode);
    }

    [Fact]
    public void CompareCells_RecordBudgetSpansSheetsButStillBoundsTheWorkbook()
    {
        var rows = new StringBuilder();
        for (int i = 1; i <= 250001; i++)
            rows.Append(CultureInfo.InvariantCulture, $"<row r='{i}'/>");
        string xml = SheetXml(rows.ToString());
        string Create(int count) => Workbook(
            Enumerable.Range(1, count).Select(i => new SheetFixture($"S{i}", (uint)i, $"xl/worksheets/s{i}.xml", null)).ToArray(),
            extraParts: Enumerable.Range(1, count).Select(i => ($"xl/worksheets/s{i}.xml", xml)).ToArray());

        string two = Create(2);
        var result = WorkbookPackageComparison.Compare(two, two, null, default, includeCellChanges: true);
        Assert.True(result.CellChanges!.Complete);
        Assert.Equal(2, result.CellChanges.ComparedSheets);
        string four = Create(4);
        var limited = WorkbookPackageComparison.Compare(four, four, null, default, includeCellChanges: true);
        Assert.Equal("recordLimit", limited.CellChanges!.ReasonCode);
        Assert.Equal(3, limited.CellChanges.ComparedSheets);
    }

    [Theory]
    [InlineData(true, "shared", "sharedFormula")]
    [InlineData(false, "array", "arrayFormula")]
    [InlineData(false, "dataTable", "dataTableFormula")]
    [InlineData(false, "PrivateType", "unsupportedFormula")]
    public void CompareCells_FailureExplainsCoverageWithoutPartialChangesOrContent(bool left, string kind, string reason)
    {
        const string first = "xl/worksheets/a.xml", last = "xl/worksheets/b.xml";
        string Create(bool unsupported) => Workbook(
            [new("One", 1, first, null), new("Two", 2, last, null)],
            extraParts: [(first, SheetXml($"<row r='1' hidden='{(unsupported ? 1 : 0)}'><c r='A1'><v>{(unsupported ? 123456789 : 4)}</v></c></row>")),
                (last, SheetXml(unsupported ? $"<row r='2'><c r='A2'><f t='{kind}'>PrivateFormula()</f></c></row>" : ""))],
            macro: true);
        var result = WorkbookPackageComparison.Compare(Create(left), Create(!left), [first, last], default,
            includeVbaProject: true, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        Assert.Equal(2, result.Changes.Count);
        var cells = result.CellChanges!;
        Assert.False(cells.Complete);
        Assert.True(cells.Unsupported);
        Assert.Empty(cells.Samples);
        Assert.Equal(0, cells.Constants);
        var json = JsonSerializer.SerializeToElement(cells, JsonSerializerOptions.Web);
        Assert.Equal(reason, json.GetProperty("reasonCode").GetString());
        Assert.Equal(left ? "before" : "after", json.GetProperty("side").GetString());
        Assert.Equal(last, json.GetProperty("part").GetString());
        Assert.Equal(2, json.GetProperty("matchedSheets").GetInt32());
        Assert.Equal(1, json.GetProperty("comparedSheets").GetInt32());
        Assert.Equal(0, json.GetProperty("rowVisibilityChanges").GetInt32());
        Assert.DoesNotContain("Private", json.GetRawText());
        Assert.DoesNotContain("123456789", json.GetRawText());
    }

    [Fact]
    public void CompareCells_SeparatesDefaultHiddenRowsFromIndividualOverrides()
    {
        string Create(int zeroHeight, string flag) => Workbook(extraParts: [("xl/worksheets/sheet1.xml", $"""
            <worksheet xmlns="{SpreadsheetNamespace}"><sheetFormatPr zeroHeight="{zeroHeight}"/>
            <sheetData><row r="7"{flag}/><row r="8"/></sheetData></worksheet>
            """)]);
        var hidden = Create(1, "");
        var defaults = WorkbookPackageComparison.Compare(Create(0, ""), hidden, null, default, includeCellChanges: true).CellChanges!;
        Assert.True(defaults.Complete);
        Assert.Equal(1, defaults.DefaultRowVisibilityChanges);
        Assert.Equal(0, defaults.RowVisibilityChanges);
        Assert.Equal(new WorkbookCellChangeSample("defaultRowVisibility", "Data", null), Assert.Single(defaults.Samples));

        var shown = WorkbookPackageComparison.Compare(hidden, Create(1, " hidden='false'"), null, default, includeCellChanges: true).CellChanges!;
        Assert.True(shown.Complete);
        Assert.Equal(0, shown.DefaultRowVisibilityChanges);
        Assert.Equal(1, shown.RowVisibilityChanges);
        Assert.Equal(new WorkbookCellChangeSample("rowVisibility", "Data", "7"), Assert.Single(shown.Samples));
    }

    [Theory]
    [InlineData("xl/workbook.xml")]
    [InlineData("xl/_rels/workbook.xml.rels")]
    [InlineData("xl/worksheets/sheet1.xml")]
    public void CompareCells_FailedMetadataReadIdentifiesOnlyThePart(string part)
    {
        var before = Workbook(extraParts: [(part, "<PrivateMarker attr='unfinished")]);
        var result = WorkbookPackageComparison.Compare(before, Workbook(), [part], default, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        var cells = result.CellChanges!;
        Assert.False(cells.Complete);
        Assert.Equal("xmlReadFailure", cells.ReasonCode);
        Assert.Equal("before", cells.Side);
        Assert.Equal(part, cells.Part);
        Assert.Null(cells.MatchedSheets);
        Assert.Equal(0, cells.ComparedSheets);
        Assert.DoesNotContain("PrivateMarker", JsonSerializer.Serialize(result));
    }

    [Theory]
    [InlineData("sharedStrings")]
    [InlineData("styles")]
    public void CompareCells_LocatesBrokenLookupRelationshipsAfterMatchingSheets(string kind)
    {
        const string part = "xl/_rels/workbook.xml.rels";
        var after = Workbook(additionalRelationships: Relationship("bad", kind, "missing.xml"));
        var result = WorkbookPackageComparison.Compare(Workbook(), after, [part], default, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        var cells = result.CellChanges!;
        Assert.True(cells.Unsupported);
        Assert.Equal(part, cells.Part);
        Assert.Equal("after", cells.Side);
        Assert.Equal("unsupportedRelationship", cells.ReasonCode);
        Assert.Equal(1, cells.MatchedSheets);
        Assert.Equal(0, cells.ComparedSheets);
    }

    [Theory]
    [InlineData(true, "xl/workbook.xml")]
    [InlineData(false, "xl/_rels/workbook.xml.rels")]
    public void CompareCells_DistinguishesReusedSheetIdsFromDuplicateTargets(bool reuseId, string expectedPart)
    {
        const string workbook = "xl/workbook.xml", links = "xl/_rels/workbook.xml.rels";
        var first = new SheetFixture("Data", 9, "xl/worksheets/report.xml", null);
        var second = new SheetFixture("Other", 10, "xl/worksheets/other.xml", null);
        var before = Workbook([first, second]);
        var after = Workbook([first, second], extraParts: reuseId
            ? [(workbook, $"""
                <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{DocumentRelationships.TrimEnd('/')}">
                  <sheets><sheet name="Data" sheetId="9" r:id="sheet1"/><sheet name="Other" sheetId="10" r:id="sheet1"/></sheets>
                </workbook>
                """)]
            : [(links, Relationships(Relationship("sheet1", "worksheet", "/xl/worksheets/report.xml")
                + Relationship("sheet2", "worksheet", "/xl/worksheets/report.xml")))]);
        var result = WorkbookPackageComparison.Compare(before, after, [expectedPart], default, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        Assert.Equal(expectedPart, Assert.Single(result.Changes).PartName);
        Assert.True(result.CellChanges!.Unsupported);
        Assert.Equal(expectedPart, result.CellChanges.Part);
        Assert.Equal("after", result.CellChanges.Side);
        Assert.Null(result.CellChanges.MatchedSheets);
    }

    [Fact]
    public void CompareCells_ReportsMissingSheetContentType()
    {
        const string types = "[Content_Types].xml";
        var before = Workbook(extraParts: [(types, """
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
            </Types>
            """)]);
        var result = WorkbookPackageComparison.Compare(before, Workbook(), [types], default, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        Assert.True(result.CellChanges!.Unsupported);
        Assert.Equal(types, result.CellChanges.Part);
    }

    [Fact]
    public void CompareCells_ReportsMissingStylesContentType()
    {
        const string types = "[Content_Types].xml";
        const string styles = $"<styleSheet xmlns='{SpreadsheetNamespace}'><cellXfs><xf/></cellXfs></styleSheet>";
        var before = Workbook(styles: styles);
        var after = Workbook(styles: styles, extraParts: [(types, """
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
              <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            </Types>
            """)]);
        var result = WorkbookPackageComparison.Compare(before, after, [types], default, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        Assert.Equal(types, Assert.Single(result.Changes).PartName);
        var cells = result.CellChanges!;
        Assert.True(cells.Unsupported);
        Assert.Equal(types, cells.Part);
        Assert.Equal("after", cells.Side);
        Assert.Equal("unsupportedMetadata", cells.ReasonCode);
        Assert.Equal(1, cells.MatchedSheets);
        Assert.Equal(0, cells.ComparedSheets);
        Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.Compare(before, after, [types], default,
            includeCellChanges: true, includeStructure: true));
    }

    [Fact]
    public void CompareCells_OversizeSheetPrefixDoesNotImplyMalformedXml()
    {
        const string part = "xl/worksheets/sheet1.xml";
        var after = Workbook(extraParts: [(part,
            $"<worksheet xmlns='{SpreadsheetNamespace}'>{new string(' ', 2 * 1024 * 1024)}<sheetData/></worksheet>")]);
        var result = WorkbookPackageComparison.Compare(Workbook(), after, [part], default, includeCellChanges: true);
        Assert.True(result.CellChanges!.Unsupported);
        Assert.Equal("xmlReadFailure", result.CellChanges.ReasonCode);
        Assert.Equal(part, result.CellChanges.Part);
    }

    [Fact]
    public void CompareCells_BoundsSamplesAndCountsPhysicalRowsAndSheets()
    {
        string Create(string extra, string data) => Workbook(
            [new("Data", 1, "xl/worksheets/a.xml", null), new(extra, 2, "xl/worksheets/b.xml", null)],
            extraParts: [("xl/worksheets/a.xml", SheetXml(data))]);
        var rows = string.Concat(Enumerable.Range(2, 150).Select(i => $"<row r=\"{i}\"><c r=\"A{i}\"><v>1</v></c></row>"));
        var result = WorkbookPackageComparison.Compare(Create("Old", "<row r=\"1\"/>"), Create("New", rows),
            null, default, includeCellChanges: true).CellChanges!;
        Assert.True(result.Complete);
        Assert.True(result.Truncated);
        Assert.Equal(128, result.Samples.Count);
        Assert.Equal((150, 150, 1, 1, 1), (result.Constants, result.AddedRows, result.RemovedRows, result.AddedSheets, result.RemovedSheets));
    }

    [Theory]
    [InlineData("<c r='A1' t='s'><v>999</v></c>", "invalidSharedStringIndex")]
    [InlineData("<c r='A1' s='999'/>", "invalidStyleIndex")]
    [InlineData("<c r='A1'><f t='shared' si='1'/></c>", "sharedFormula")]
    [InlineData("<c r='A1'/><c r='A1'/>", "duplicateCell")]
    [InlineData("<c r='A2'/>", "invalidCellAddress")]
    [InlineData("<c r='A1'><mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'/></c>", "alternateContent")]
    [InlineData("<c r='A01'/>", "invalidCellAddress")]
    public void CompareCells_UnsupportedDataKeepsStrictPackageResult(string cell, string reason)
    {
        var after = Workbook(extraParts: [("xl/worksheets/sheet1.xml", SheetXml($"<row r='1'>{cell}</row>"))]);
        var result = WorkbookPackageComparison.Compare(Workbook(), after, null, default, includeCellChanges: true);
        Assert.False(result.MatchesAllowlist);
        Assert.False(result.CellChanges!.Complete);
        Assert.True(result.CellChanges.Unsupported);
        Assert.Equal(reason, result.CellChanges.ReasonCode);
        Assert.Equal("after", result.CellChanges.Side);
        Assert.Equal("xl/worksheets/sheet1.xml", result.CellChanges.Part);
        Assert.Empty(result.CellChanges.Samples);
    }

    [Fact]
    public void CompareCells_OversizeOptionalMetadataDoesNotHidePackageResult()
    {
        var before = Workbook();
        var after = Workbook(styles: Styles("", "", new string(' ', 2 * 1024 * 1024)));
        var result = WorkbookPackageComparison.Compare(before, after, null, default, includeCellChanges: true);
        Assert.False(result.MatchesAllowlist);
        Assert.True(result.CellChanges!.Unsupported);
        var json = JsonSerializer.SerializeToElement(result.CellChanges, JsonSerializerOptions.Web);
        Assert.Equal("metadataLimit", json.GetProperty("reasonCode").GetString());
        Assert.Equal("after", json.GetProperty("side").GetString());
        Assert.Equal("xl/styles.xml", json.GetProperty("part").GetString());
        Assert.Equal(0, json.GetProperty("comparedSheets").GetInt32());
        Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.Compare(before, after, null, default,
            includeStructure: true, includeCellChanges: true));
    }

    [Fact]
    public void CompareCells_EmptyNumericCacheMeansMissing()
    {
        string Create(string cache) => Workbook(extraParts: [("xl/worksheets/sheet1.xml",
            SheetXml($"<row r='1'><c r='A1'><f>1</f>{cache}</c></row>"))]);
        var result = WorkbookPackageComparison.Compare(Create(""), Create("<v/>"), null, default, includeCellChanges: true);
        Assert.True(result.CellChanges!.Complete);
        Assert.Empty(result.CellChanges.Samples);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void CompareCells_AlternateLookupRecordsCannotShiftIndexes(bool strings)
    {
        const string alternate = "<mc:AlternateContent xmlns:mc='http://schemas.openxmlformats.org/markup-compatibility/2006'><mc:Fallback>";
        const string end = "</mc:Fallback></mc:AlternateContent>";
        string Create(string marker)
        {
            string item = $"<si><t>{marker}</t></si>";
            string table = $"<sst xmlns='{SpreadsheetNamespace}'>{(strings ? alternate + item + end : "")}<si><t>same</t></si></sst>";
            string format = $"<xf><alignment horizontal='{marker}'/></xf>";
            string styles = $"<styleSheet xmlns='{SpreadsheetNamespace}'><cellXfs>{(strings ? "" : alternate + format + end)}<xf/></cellXfs></styleSheet>";
            return Workbook(styles: styles, additionalRelationships: Relationship("sst", "sharedStrings", "strings.xml"),
                extraParts: [("xl/strings.xml", table),
                    ("xl/worksheets/sheet1.xml", SheetXml("<row r='1'><c r='A1' t='s'><v>0</v></c></row>"))]);
        }
        var result = WorkbookPackageComparison.Compare(Create("left"), Create("right"), null, default, includeCellChanges: true);
        Assert.False(result.MatchesAllowlist);
        Assert.True(result.CellChanges!.Unsupported);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CompareCells_ProcessContentCannotShiftSharedStringIndexes(bool allowChange)
    {
        const string part = "xl/strings.xml";
        string Create(string marker)
        {
            // Ignoring the wrapper's children would make both inputs resolve index 0 to "same".
            string table = $"""
                <sst xmlns="{SpreadsheetNamespace}" xmlns:x="urn:unknown"
                     xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                     mc:Ignorable="x" mc:ProcessContent="x:wrap">
                  <x:wrap><si><t>{marker}</t></si></x:wrap>
                  <si><t>same</t></si>
                </sst>
                """;
            return Workbook(additionalRelationships: Relationship("sst", "sharedStrings", "strings.xml"),
                extraParts: [(part, table),
                    ("xl/worksheets/sheet1.xml", SheetXml("<row r='1'><c r='A1' t='s'><v>0</v></c></row>"))]);
        }

        var result = WorkbookPackageComparison.Compare(Create("PrivateBefore"), Create("PrivateAfter"),
            allowChange ? [part] : null, default, includeCellChanges: true);

        Assert.True(result.Success);
        Assert.Equal(allowChange, result.MatchesAllowlist);
        var change = Assert.Single(result.Changes);
        Assert.Equal((part, "changed", allowChange), (change.PartName, change.ChangeKind, change.Allowed));
        var cells = result.CellChanges!;
        Assert.False(cells.Complete);
        Assert.True(cells.Unsupported);
        Assert.Equal(part, cells.Part);
        Assert.Equal(0, cells.Constants);
        Assert.Empty(cells.Samples);
        Assert.DoesNotContain("Private", JsonSerializer.Serialize(result));
    }

    private static string AlternateRecords(string entry) => $"""
        <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                             xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
          <mc:Choice Requires="x14">{entry}</mc:Choice>
          <mc:Fallback>{entry}</mc:Fallback>
        </mc:AlternateContent>
        """;

    [Theory]
    [InlineData("styles", false)]
    [InlineData("styles", true)]
    [InlineData("name", false)]
    [InlineData("name", true)]
    [InlineData("printArea", true)]
    [InlineData("otherSheet", false)]
    public void AuditPrint_ProjectionDoesNotDependOnUnrelatedMetadata(string alternate, bool explicitRange)
    {
        const string area = """<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1</definedName>""";
        string names = alternate switch
        {
            "printArea" => AlternateRecords(area),
            "name" => area + AlternateRecords("""<definedName name="Total">Data!$B$1</definedName>"""),
            "otherSheet" => area + AlternateRecords("""<definedName name="_xlnm.Print_Area" localSheetId="1">Other!$B$1</definedName>"""),
            _ => area
        };
        string? styles = alternate == "styles" ? Styles("<xf/>", """<cellStyle name="Normal" xfId="0"/>""",
            AlternateRecords("<font><b/></font>") + "<font/>") : null;
        string data = SheetXml("""<row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>""");
        string path = Workbook([new("Data", 4, "xl/one.xml", null), new("Other", 6, "xl/two.xml", null)],
            names, styles, extraParts: [("xl/one.xml", data)]);

        var result = WorkbookPackageComparison.AuditPrint(path, "Data", explicitRange ? "A1" : null, default);
        Assert.True(result.Complete);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(explicitRange ? "range" : "printArea", report.Scope);
        Assert.Equal(1, report.VisibleErrors);
        Assert.Equal("A1", Assert.Single(report.Cells).Address);
        if (alternate is "printArea" or "otherSheet")
            Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.AuditPrint(path, null, null, default));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuditPrint_OversizedStylesDoNotBlockInspectionOrRelaxStructureLimit(bool summaryOnly)
    {
        string styles = Styles("<xf/>", """<cellStyle name="Normal" xfId="0"/>""", "<font/>" + new string(' ', 2 * 1024 * 1024));
        string data = SheetXml("""<row r="1"><c r="A1" t="e"><v>#N/A</v></c></row>""");
        string path = Workbook(styles: styles, extraParts: [("xl/worksheets/sheet1.xml", data)]);

        var error = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(path, path, null, default, includeStructure: true));
        Assert.Contains("metadata size limit", error.Message, StringComparison.OrdinalIgnoreCase);

        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default, summaryOnly);
        Assert.True(result.Success);
        Assert.True(result.Complete);
        Assert.True(result.ScanComplete);
        Assert.Empty(result.ReasonCodes);
        Assert.Equal("visibleErrors", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.Equal("range", report.Scope);
        Assert.Equal(1, report.VisibleErrors);
        if (summaryOnly)
            Assert.Empty(report.Cells);
        else
            Assert.Equal("A1", Assert.Single(report.Cells).Address);
    }

    [Fact]
    public void CompareCells_ProjectionDoesNotDependOnDefinedNames()
    {
        string names = AlternateRecords("""<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1</definedName>""");
        string Create(int value) => Workbook(names: names, extraParts:
            [("xl/worksheets/sheet1.xml", SheetXml($"<row r='1'><c r='A1'><v>{value}</v></c></row>"))]);
        var result = WorkbookPackageComparison.Compare(Create(1), Create(2), null, default, includeCellChanges: true);
        Assert.False(result.MatchesAllowlist);
        Assert.True(result.CellChanges!.Complete);
        Assert.Equal(1, result.CellChanges.Constants);
        Assert.Equal("A1", Assert.Single(result.CellChanges.Samples).Address);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void ProcessContentCoverage_UnrelatedDefinedNamesDoNotBlockCellComparison(bool allowChange, bool inherited)
    {
        const string part = "xl/worksheets/sheet1.xml";
        var result = WorkbookPackageComparison.Compare(WorkbookWithWrappedName(1, inherited), WorkbookWithWrappedName(2, inherited),
            allowChange ? [part] : null, default, includeCellChanges: true);

        Assert.True(result.Success);
        Assert.Equal(allowChange, result.MatchesAllowlist);
        Assert.Equal(part, Assert.Single(result.Changes).PartName);
        var cells = result.CellChanges!;
        Assert.True(cells.Complete);
        Assert.Equal(1, cells.Constants);
        Assert.Equal(new WorkbookCellChangeSample("constant", "Data", "A1"), Assert.Single(cells.Samples));
    }

    [Theory]
    [InlineData(false, "B1")]
    [InlineData(true, "B1")]
    [InlineData(false, null)]
    [InlineData(true, null)]
    public void ProcessContentCoverage_UnrelatedDefinedNamesDoNotBlockPrintAudit(bool inherited, string? range)
    {
        var result = WorkbookPackageComparison.AuditPrint(WorkbookWithWrappedName(1, inherited), "Data", range, default);

        Assert.True(result.Success);
        Assert.True(result.Complete);
        Assert.True(result.ScanComplete);
        Assert.Equal("visibleErrors", result.PrintAreaStatus);
        var report = Assert.Single(result.Sheets);
        Assert.Equal(range is null ? "printArea" : "range", report.Scope);
        Assert.Equal(1, report.VisibleErrors);
        Assert.Equal("B1", Assert.Single(report.Cells).Address);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ProcessContentCoverage_DoesNotIgnoreWrappedPrintAreas(bool inherited)
    {
        string path = WorkbookWithWrappedName(1, inherited, wrappedArea: true);
        Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.AuditPrint(path, "Data", null, default));
        Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.Compare(path, path, null, default, includeStructure: true));
    }

    private string WorkbookWithWrappedName(int value, bool inherited, bool wrappedArea = false)
    {
        const string process = """mc:Ignorable="x" mc:ProcessContent="x:wrap" """;
        const string area = """<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$B$1</definedName>""";
        const string total = """<definedName name="Total">Data!$B$1</definedName>""";
        string workbook = $"""
            <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{DocumentRelationships.TrimEnd('/')}"
                      xmlns:x="urn:unknown" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" {(inherited ? process : "")}>
              <sheets><sheet name="Data" sheetId="9" r:id="sheet1"/></sheets>
              <definedNames {(inherited ? "" : process)}>
                {(wrappedArea ? total : area)}
                <x:wrap>{(wrappedArea ? area : total)}</x:wrap>
              </definedNames>
            </workbook>
            """;
        string sheet = SheetXml($"""<row r="1"><c r="A1"><v>{value}</v></c><c r="B1" t="e"><v>#N/A</v></c></row>""");
        return Workbook(extraParts: [("xl/workbook.xml", workbook), ("xl/worksheets/sheet1.xml", sheet)]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuditPrint_ProjectionHandlesLeadingAlternateColumnsWithoutClaimingACodeName(bool summaryOnly)
    {
        string columns = AlternateRecords("""<cols><col min="1" max="1" hidden="1"/></cols>""");
        string sheet = $"""
            <worksheet xmlns="{SpreadsheetNamespace}">{columns}
              <sheetData><row r="1"><c r="A1" t="e"><v>#N/A</v></c></row></sheetData>
            </worksheet>
            """;
        string path = Workbook(extraParts: [("xl/worksheets/sheet1.xml", sheet)]);
        Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(path, path, null, default, includeStructure: true));

        var result = WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default, summaryOnly);
        Assert.Equal("unknown", result.PrintAreaStatus);
        Assert.Equal("alternateMarkup", Assert.Single(result.ReasonCodes));
        var report = Assert.Single(result.Sheets);
        Assert.Equal(1, report.UnknownVisibilityErrors);
        if (summaryOnly)
            Assert.Empty(report.Cells);
        else
            Assert.False(Assert.Single(report.Cells).VisibilityKnown);
    }

    [Fact]
    public void AuditPrint_ProjectionStillRejectsInvalidSheetIdentitiesAndAmbiguousAreas()
    {
        string invalidNamespace = Workbook(extraParts: [("xl/worksheets/sheet1.xml",
            "<worksheet xmlns='urn:unknown'><sheetData/></worksheet>")]);
        string longName = Workbook([new("Data", 1, "xl/one.xml", new string('A', 513))]);
        string properties = AlternateRecords("""<sheetPr codeName="Choice"/>""");
        string alternateName = Workbook(extraParts: [("xl/worksheets/sheet1.xml",
            $"<worksheet xmlns='{SpreadsheetNamespace}'>{properties}<sheetData/></worksheet>")]);
        const string area = """<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1</definedName>""";
        string duplicate = Workbook(names: area + area);
        string alternate = Workbook(names: AlternateRecords(area));
        string collection = AlternateRecords($"<definedNames>{area}</definedNames>");
        string alternateCollection = Workbook(extraParts: [("xl/workbook.xml", $"""
            <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{DocumentRelationships.TrimEnd('/')}">
              <sheets><sheet name="Data" sheetId="9" r:id="sheet1"/></sheets>{collection}
            </workbook>
            """)]);
        foreach (string path in new[] { invalidNamespace, longName, alternateName })
            Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default));
        foreach (string path in new[] { duplicate, alternate, alternateCollection })
            Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.AuditPrint(path, "Data", null, default));
        var explicitRange = WorkbookPackageComparison.AuditPrint(alternateCollection, "Data", "B2", default);
        Assert.True(explicitRange.Complete);
        Assert.Equal("range", Assert.Single(explicitRange.Sheets).Scope);
    }

    [Theory]
    [InlineData("alternateOnly")]
    [InlineData("alternateAlongside")]
    [InlineData("duplicate")]
    public void PackageReads_RejectAmbiguousTabCollections(string scenario)
    {
        const string first = """<sheets><sheet name="Data" sheetId="4" r:id="sheet1"/></sheets>""";
        const string second = """<sheets><sheet name="Other" sheetId="6" r:id="sheet2"/></sheets>""";
        string collections = scenario switch
        {
            "alternateOnly" => AlternateRecords(first),
            "alternateAlongside" => first + AlternateRecords(second),
            _ => first + second
        };
        string workbook = $"""
            <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{DocumentRelationships.TrimEnd('/')}">
              {collections}
            </workbook>
            """;
        string path = Workbook([new("Data", 4, "xl/one.xml", null), new("Other", 6, "xl/two.xml", null)],
            extraParts: [("xl/workbook.xml", workbook)]);
        var cells = WorkbookPackageComparison.Compare(path, path, null, default, includeCellChanges: true);
        Assert.True(cells.MatchesAllowlist);
        Assert.True(cells.CellChanges!.Unsupported);
        Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(path, path, null, default, includeStructure: true));
        Assert.Throws<InvalidDataException>(() => WorkbookPackageComparison.AuditPrint(path, "Data", "A1", default));
    }

    [Theory]
    [InlineData("definedNames")]
    [InlineData("fonts")]
    [InlineData("cellStyleXfs")]
    public void CompareStructure_AlternateDefinitionsCannotDisappearOrShiftIndexes(string collection)
    {
        string names = collection == "definedNames" ? AlternateRecords("""<definedName name="Total">Data!$A$1</definedName>""") : "";
        string fonts = collection == "fonts" ? AlternateRecords("<font><b/></font>") : "";
        string parents = collection == "cellStyleXfs" ? AlternateRecords("""<xf fontId="0" applyFont="1"/>""") : "";
        string styles = Styles(parents + """<xf fontId="0"/>""", """<cellStyle name="Normal" xfId="0"/>""", fonts + "<font/>");
        string path = Workbook(names: names, styles: styles);

        Assert.True(WorkbookPackageComparison.Compare(path, path, null, default).MatchesAllowlist);
        var error = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(path, path, null, default, includeStructure: true));
        Assert.Contains("unsupported", error.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void CompareCells_ProcessContentCannotShiftStyleIndexes()
    {
        string Create(string horizontal)
        {
            string styles = $"""
                <styleSheet xmlns="{SpreadsheetNamespace}" xmlns:x="urn:unknown"
                            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                            mc:Ignorable="x" mc:ProcessContent="x:wrap">
                  <cellXfs><x:wrap><xf><alignment horizontal="{horizontal}"/></xf></x:wrap><xf/></cellXfs>
                </styleSheet>
                """;
            return Workbook(styles: styles, extraParts: [("xl/worksheets/sheet1.xml",
                SheetXml("<row r='1'><c r='A1' s='0'><v>1</v></c></row>"))]);
        }
        var result = WorkbookPackageComparison.Compare(Create("left"), Create("right"), null, default, includeCellChanges: true);
        Assert.False(result.MatchesAllowlist);
        Assert.False(result.CellChanges!.Complete);
        Assert.True(result.CellChanges.Unsupported);
        Assert.Equal("unsupportedStyles", result.CellChanges.ReasonCode);
        Assert.Empty(result.CellChanges.Samples);
    }

    [Theory]
    [InlineData("dxfs", true)]
    [InlineData("fonts", false)]
    [InlineData("cellXfs", false)]
    [InlineData("alignment", false)]
    public void CompareCells_AlternateStylesAreScopedToCellDependencies(string collection, bool supported)
    {
        string alternate = AlternateRecords($"<{collection}/>");
        string alignment = collection == "alignment" ? alternate : "";
        string styles = $"""
            <styleSheet xmlns="{SpreadsheetNamespace}">
              <cellStyleXfs><xf/></cellStyleXfs>
              <cellXfs><xf xfId="0">{alignment}</xf></cellXfs>
              <cellStyles><cellStyle name="Normal" xfId="0"/></cellStyles>
              {(alignment == "" ? alternate : "")}
            </styleSheet>
            """;
        string Create(int value) => Workbook(styles: styles, extraParts: [("xl/worksheets/sheet1.xml",
            SheetXml($"<row r='1'><c r='A1' s='0'><v>{value}</v></c></row>"))]);
        var result = WorkbookPackageComparison.Compare(Create(1), Create(2), null, default, includeCellChanges: true);
        Assert.False(result.MatchesAllowlist);
        var cells = result.CellChanges!;
        Assert.Equal(supported, cells.Complete);
        Assert.Equal(!supported, cells.Unsupported);
        Assert.Equal(supported ? 1 : 0, cells.Constants);
        if (supported)
            Assert.Equal("A1", Assert.Single(cells.Samples).Address);
        else
            Assert.Empty(cells.Samples);
    }

    [Fact]
    public void CompareStructure_UnrelatedAlternateStylesLeaveParentMappingsAvailable()
    {
        string styles = $"""
            <styleSheet xmlns="{SpreadsheetNamespace}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                        xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
              <cellStyleXfs><xf/></cellStyleXfs>
              <cellStyles><cellStyle name="Normal" xfId="0"/></cellStyles>
              <mc:AlternateContent>
                <mc:Choice Requires="x14"><dxfs count="1"><dxf/></dxfs></mc:Choice>
                <mc:Fallback><dxfs count="0"/></mc:Fallback>
              </mc:AlternateContent>
            </styleSheet>
            """;
        string path = Workbook(styles: styles);
        var result = WorkbookPackageComparison.Compare(path, path, null, default, includeStructure: true);
        Assert.True(result.MatchesAllowlist);
        AssertMapping(Assert.Single(result.Structure!.ParentStyleMappings), "Normal", 0, 0, "matched", [0]);
    }

    private string WorkbookWithAlternateTab(string value) =>
        Workbook([new("One", 1, "xl/one.xml", null), new("Two", 2, "xl/two.xml", null)],
            extraParts: [("xl/workbook.xml", $"""
                <workbook xmlns="{SpreadsheetNamespace}" xmlns:r="{DocumentRelationships.TrimEnd('/')}"
                  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
                  <sheets>
                    <sheet name="One" sheetId="1" r:id="sheet1"/>
                    <mc:AlternateContent>
                      <mc:Choice Requires="r"><sheet name="Two" sheetId="2" r:id="sheet2"/></mc:Choice>
                      <mc:Fallback><sheet name="Two" sheetId="2" r:id="sheet2"/></mc:Fallback>
                    </mc:AlternateContent>
                  </sheets>
                  <definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">One!$A$1</definedName></definedNames>
                </workbook>
                """), ("xl/two.xml", SheetXml($"<row r='1'><c r='A1'><v>{value}</v></c></row>"))]);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AuditPrint_AlternateTabsCannotHideUnscannedWorksheets(bool summaryOnly)
    {
        // Only One has a print area. Omitting Two would incorrectly certify the entire workbook.
        string path = WorkbookWithAlternateTab("1");
        var error = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.AuditPrint(path, null, null, default, summaryOnly));
        Assert.Contains("worksheet collection", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CompareStructure_AlternateTabsCannotSilentlyChangeTabPositions()
    {
        string before = WorkbookWithAlternateTab("1");
        string after = WorkbookWithAlternateTab("2");
        var bytes = WorkbookPackageComparison.Compare(before, after, null, default);
        Assert.False(bytes.MatchesAllowlist);
        Assert.Equal("xl/two.xml", Assert.Single(bytes.Changes).PartName);
        Assert.True(WorkbookPackageComparison.Compare(before, after, ["xl/two.xml"], default).MatchesAllowlist);

        var error = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(before, after, ["xl/two.xml"], default, includeStructure: true));
        Assert.Contains("worksheet collection", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void CompareCells_AlternateTabsCannotHideChangedWorksheets()
    {
        var result = WorkbookPackageComparison.Compare(WorkbookWithAlternateTab("1"), WorkbookWithAlternateTab("2"),
            null, default, includeCellChanges: true);
        Assert.False(result.MatchesAllowlist);
        Assert.True(result.CellChanges!.Unsupported);
    }

    private sealed record SheetFixture(string Name, uint SheetId, string PartName, string? CodeName,
        string Kind = "worksheet");

    [Fact]
    public void CompareStructure_RejectsReportWhoseEscapedJsonExceedsOutputLimit()
    {
        // The XML stays below the metadata limit. JSON escapes each plus sign as six bytes.
        string type = "urn:bounded:" + new string('+', 1024);
        string relationships = string.Concat(Enumerable.Range(0, 400).Select(index =>
            $"<Relationship Id=\"external{index}\" Type=\"{type}\" TargetMode=\"External\" Target=\"https://invalid.example\"/>"));
        string workbook = Workbook(additionalRelationships: relationships);

        var error = Assert.Throws<InvalidDataException>(() =>
            WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true));
        Assert.Contains("4 MiB output limit", error.Message, StringComparison.Ordinal);
        Assert.True(WorkbookPackageComparison.Compare(workbook, workbook, null, default).MatchesAllowlist);
    }

    [Fact]
    public void CompareStructure_ResolvesEquivalentPartNamesAndKeepsPhysicalSpelling()
    {
        string workbook = Workbook(extraParts:
        [
            ("[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Override PartName="/XL/WORKBOOK.XML" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/XL/WORKSHEETS/SHEET1.XML" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                  <Default Extension="RELS" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                </Types>
                """),
            ("_rels/.rels", Relationships(Relationship("office", "officeDocument", "XL/WORKBOOK.XML"))),
            ("xl/_rels/workbook.xml.rels", Relationships(Relationship("sheet1", "worksheet", "/XL/WorkSheets/Sheet1.xml"))),
            ("XL/WORKSHEETS/_RELS/SHEET1.XML.RELS", Relationships(Relationship("notes", "comments", "../COMMENTS1.XML"))),
            ("xl/Comments1.xml", "<comments/>")
        ]);

        var result = WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true);
        var snapshot = result.Structure!.Before;
        Assert.True(result.MatchesAllowlist);
        Assert.Empty(result.Changes);
        Assert.Equal("xl/workbook.xml", snapshot.WorkbookPart);
        AssertSheet(Assert.Single(snapshot.Sheets), 0, "Data", 9, "sheet1", "xl/worksheets/sheet1.xml", "SheetData");
        var notes = Assert.Single(snapshot.Relationships, relationship => relationship.Id == "notes");
        Assert.Equal("xl/worksheets/sheet1.xml", notes.OwnerPart);
        Assert.True(notes.OwnerExists);
        Assert.Equal("xl/Comments1.xml", notes.TargetPart);
        Assert.True(notes.TargetExists);
        Assert.Empty(snapshot.UnreachableParts);
    }

    [Fact]
    public void CompareStructure_DoesNotTreatNestedRelsFolderFilesAsRelationships()
    {
        const string opaquePart = "xl/_rels/custom/notes.xml.rels";
        string workbook = Workbook(extraParts:
        [
            ("xl/custom/notes.xml", "<notes/>"),
            (opaquePart, Relationships(Relationship("phantom", "comments", "fake.xml")))
        ]);

        var snapshot = WorkbookPackageComparison.Compare(workbook, workbook, null, default, includeStructure: true).Structure!.Before;
        Assert.DoesNotContain(snapshot.Relationships, relationship => relationship.Id == "phantom");
        Assert.Contains(opaquePart, snapshot.UnreachableParts);
    }

    private string Workbook(SheetFixture[]? sheets = null, string? names = null, string? styles = null,
        string additionalRelationships = "", bool strict = false,
        (string Part, string Content)[]? extraParts = null, bool macro = false)
    {
        sheets ??= [new("Data", 9, "xl/worksheets/sheet1.xml", "SheetData")];
        string spreadsheet = strict ? StrictSpreadsheetNamespace : SpreadsheetNamespace;
        string relationshipTypes = strict ? StrictDocumentRelationships : DocumentRelationships;
        string sheetElements = string.Concat(sheets.Select((sheet, index) =>
            $"<sheet name=\"{sheet.Name}\" sheetId=\"{sheet.SheetId}\" r:id=\"sheet{index + 1}\"/>"));
        string sheetRelationships = string.Concat(sheets.Select((sheet, index) =>
            Relationship($"sheet{index + 1}", sheet.Kind, "/" + sheet.PartName, strict)));
        if (styles is not null)
            sheetRelationships += Relationship("styles", "styles", "styles.xml", strict);
        string workbookXml = $"<workbook xmlns=\"{spreadsheet}\" xmlns:r=\"{relationshipTypes.TrimEnd('/')}\"><sheets>{sheetElements}</sheets><definedNames>{names}</definedNames></workbook>";
        string mainType = macro
            ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
            : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        string overrides = $"<Override PartName=\"/xl/workbook.xml\" ContentType=\"{mainType}\"/>";
        overrides += string.Concat(sheets.Select(sheet =>
            $"<Override PartName=\"/{sheet.PartName}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.{sheet.Kind}+xml\"/>"));
        if (styles is not null)
            overrides += "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>";

        var parts = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["[Content_Types].xml"] = $"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">{overrides}</Types>",
            ["_rels/.rels"] = Relationships(Relationship("office", "officeDocument", "xl/workbook.xml", strict)),
            ["xl/workbook.xml"] = workbookXml,
            ["xl/_rels/workbook.xml.rels"] = Relationships(sheetRelationships + additionalRelationships)
        };
        foreach (var sheet in sheets)
        {
            string properties = sheet.CodeName is null ? "" : $"<sheetPr codeName=\"{sheet.CodeName}\"/>";
            string cells = sheet.Kind == "worksheet"
                ? "<sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>SYNTHETIC_CELL_MARKER</t></is></c></row></sheetData>"
                : "";
            parts.Add(sheet.PartName, $"<{sheet.Kind} xmlns=\"{spreadsheet}\">{properties}{cells}</{sheet.Kind}>");
        }
        if (styles is not null)
            parts.Add("xl/styles.xml", styles);
        foreach (var (part, content) in extraParts ?? [])
            parts[part] = content;

        string path = Path.Combine(Path.GetTempPath(), $"ExcelMcp_Structure_{Guid.NewGuid():N}{(macro ? ".xlsm" : ".xlsx")}");
        _fixtures.Add(path);
        using var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Create);
        foreach (var part in parts)
        {
            using var output = archive.CreateEntry(part.Key, CompressionLevel.Optimal).Open();
            output.Write(Encoding.UTF8.GetBytes(part.Value));
        }
        return path;
    }

    private static string Relationships(string entries) =>
        $"<Relationships xmlns=\"{PackageRelationships}\">{entries}</Relationships>";

    private static string Relationship(string id, string kind, string target, bool strict = false, bool explicitInternal = false) =>
        $"<Relationship Id=\"{id}\" Type=\"{(strict ? StrictDocumentRelationships : DocumentRelationships)}{kind}\" Target=\"{target}\"{(explicitInternal ? " TargetMode=\"Internal\"" : "")}/>";

    private static string Styles(string parents, string names, string fonts = "") =>
        $"<styleSheet xmlns=\"{SpreadsheetNamespace}\"><fonts>{fonts}</fonts><cellStyleXfs>{parents}</cellStyleXfs><cellStyles>{names}</cellStyles></styleSheet>";

    private static void AssertSheet(WorkbookPackageSheet sheet, int position, string name, uint id,
        string relationship, string part, string codeName)
    {
        Assert.Equal(position, sheet.Position);
        Assert.Equal(name, sheet.Name);
        Assert.Equal(id, sheet.SheetId);
        Assert.Equal(relationship, sheet.RelationshipId);
        Assert.Equal(part, sheet.PartName);
        Assert.Equal(codeName, sheet.CodeName);
    }

    private static void AssertMapping(WorkbookPackageParentStyleMapping mapping, string name, int? before,
        int? after, string status, int[] candidates)
    {
        Assert.Equal(name, mapping.Name);
        Assert.Equal(before, mapping.BeforeXfId);
        Assert.Equal(after, mapping.AfterXfId);
        Assert.Equal(status, mapping.Status);
        Assert.Equal(candidates, mapping.CandidateAfterXfIds);
    }

    public void Dispose()
    {
        foreach (string fixture in _fixtures)
            File.Delete(fixture);
    }
}
