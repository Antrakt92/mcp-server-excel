using System.Buffers.Binary;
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
public sealed class WorkbookPackageVbaComparisonTests : IDisposable
{
    private const string ProjectPart = "xl/macros/fixture.bin";
    private const uint End = 0xFFFFFFFE;
    private const uint Free = 0xFFFFFFFF;
    private const int SectorSize = 512;
    private readonly List<string> _fixtures = [];

    [Theory]
    [InlineData("source", "module-source", "FixtureForm")]
    [InlineData("designer", "designer-stream", "FixtureForm/f")]
    [InlineData("object", "designer-stream", "FixtureForm/o")]
    [InlineData("module-cache", "module-cache", "FixtureForm")]
    [InlineData("project-cache", "performance-cache", "VBA/_VBA_PROJECT")]
    public void CompareVbaProject_SeparatesEachKindAndKeepsTheExactZipAllowlist(string scenario, string category, string name)
    {
        var beforeBytes = Project();
        var afterBytes = Project(
            source: scenario == "source" ? "changed-source" : "fixture-source",
            form: scenario == "designer" ? "changed-form" : "fixture-form",
            obj: scenario == "object" ? "changed-object" : "fixture-object",
            moduleCache: scenario == "module-cache" ? "larger-cache" : "cache",
            projectCache: scenario == "project-cache" ? (byte)2 : (byte)1);
        string before = Workbook(beforeBytes);
        string after = Workbook(afterBytes);

        Assert.Null(WorkbookPackageComparison.Compare(before, after, [ProjectPart], default).VbaProject);
        var result = WorkbookPackageComparison.Compare(before, after, [ProjectPart], default, includeVbaProject: true);
        Assert.True(result.MatchesAllowlist);
        Assert.Equal(ProjectPart, Assert.Single(result.Changes).PartName);
        var vba = Assert.IsType<WorkbookVbaProjectComparison>(result.VbaProject);
        Assert.Equal("compared", vba.Status);
        Assert.Equal((ProjectPart, ProjectPart), (vba.BeforePart, vba.AfterPart));
        Assert.Equal(("unchanged", "unchanged", 0), (vba.References, vba.ProtectionMetadata, vba.OtherChangedStreams));
        Assert.Equal(new WorkbookVbaProjectItemChange(category, name, "changed"), Assert.Single(vba.Changes));
        if (category != "module-source")
            Assert.Empty(vba.SourceDifferences);
        string json = JsonSerializer.Serialize(vba);
        Assert.DoesNotContain("changed-source", json);
        Assert.DoesNotContain("changed-form", json);
        Assert.Equal(beforeBytes, ReadVbaPart(before));
        Assert.Equal(afterBytes, ReadVbaPart(after));
    }

    [Theory]
    [InlineData("PrivateValue = 1", "privateValue = 1", "identifierCaseOnly")]
    [InlineData("x = &HABCD", "x = &Habcd", "changed")]
    [InlineData("Button1_Click", "button1_click", "identifierCaseOnly")]
    [InlineData("x = 1E3", "x = 1e3", "changed")]
    [InlineData("x = 1 ' note _\r\nHello", "x = 1 ' note _\r\nhello", "changed")]
    [InlineData("PrivateValue = 1", "PrivateValue = 2", "changed")]
    [InlineData("Dim PrivateValue As Long", "Dim PrivateValue As Double", "changed")]
    [InlineData("PrivateValue = 1\r\nx = 2", "PrivateValue = 1\nx = 2", "changed")]
    [InlineData("PrivateValue = 1\rx = 2", "privateValue = 1\rx = 2", "identifierCaseOnly")]
    [InlineData("Debug.Print [PrivateName]", "Debug.Print [privateName]", "changed")]
    [InlineData("Debug.Print \"PrivateText\"", "Debug.Print \"privateText\"", "changed")]
    [InlineData("Debug.Print \"x\"\"PrivateText\"", "Debug.Print \"x\"\"privateText\"", "changed")]
    [InlineData("x = 1 ' PrivateNote", "x = 1 ' privateNote", "changed")]
    [InlineData("x = 1: Rem PrivateNote", "x = 1: Rem privateNote", "changed")]
    public void CompareVbaProject_ClassifiesSourceWithoutRelaxingTheAllowlist(string original, string edited, string expected)
    {
        string Fixture(string statement) => Workbook(Project(
            source: $"Private Sub Action_Click()\r\n    {statement}\r\nEnd Sub\r\n", streamName: "FormStorage"));

        var result = WorkbookPackageComparison.Compare(Fixture(original), Fixture(edited), null, default, includeVbaProject: true);
        Assert.False(result.MatchesAllowlist);
        Assert.Equal(ProjectPart, Assert.Single(result.Changes).PartName);
        var vba = Assert.IsType<WorkbookVbaProjectComparison>(result.VbaProject);
        Assert.Equal(new WorkbookVbaProjectItemChange("module-source", "FixtureForm", "changed"), Assert.Single(vba.Changes));
        var difference = Assert.Single(vba.SourceDifferences);
        Assert.Equal("FixtureForm", difference.Name);
        Assert.Equal(expected, difference.TextChange);
        Assert.False(difference.AttributesChanged);
        Assert.Empty(difference.ChangedAttributes);
        Assert.DoesNotContain("Private", JsonSerializer.Serialize(vba), StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("PrivateButton", "Click", "unchanged")]
    [InlineData("PrivateButton", "click", "identifierCaseOnly")]
    [InlineData("PrivateButton", "Enter", "changed")]
    [InlineData("PrivateRenamed", "Click", "changed")]
    public void CompareVbaProject_ReportsFormAttributesIndependentlyOfEventChanges(string control, string eventName, string expected)
    {
        string Fixture(string button, string handler, int index, string guid) => Workbook(Project(
            source: "Attribute VB_Name = \"FixtureForm\"\r\n" +
                $"Attribute VB_Base = \"0{{{guid}}}\"\r\n" +
                $"Attribute VB_Control = \"{button}, {index}, 0, MSForms, CommandButton\"\r\n" +
                "Attribute VB_Control = \"PrivateLabel, 3, 0, MSForms, Label\"\r\n" +
                $"Private Sub {button}_{handler}()\r\nEnd Sub\r\n"));

        string before = Fixture("PrivateButton", "Click", 1, "11111111-1111-1111-1111-111111111111");
        string after = Fixture(control, eventName, 2, "22222222-2222-2222-2222-222222222222");
        var result = WorkbookPackageComparison.Compare(before, after, [ProjectPart], default, includeVbaProject: true);
        Assert.True(result.MatchesAllowlist);
        var vba = Assert.IsType<WorkbookVbaProjectComparison>(result.VbaProject);
        Assert.Equal(new WorkbookVbaProjectItemChange("module-source", "FixtureForm", "changed"), Assert.Single(vba.Changes));
        var difference = Assert.Single(vba.SourceDifferences);
        Assert.Equal("FixtureForm", difference.Name);
        Assert.Equal(expected, difference.TextChange);
        Assert.True(difference.AttributesChanged);
        Assert.Equal(["VB_Base", "VB_Control"], difference.ChangedAttributes);
        Assert.Equal(control == "PrivateButton" ? "secondFieldOnly" : "changed", difference.ControlChange);
        Assert.Equal("guidOnly", SourceLabel(difference, "baseChange"));
        Assert.Null(SourceLabel(difference, "controlOrderChange"));
        string json = JsonSerializer.Serialize(vba);
        Assert.DoesNotContain("Private", json, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("11111111", json);
        Assert.DoesNotContain("22222222", json);
    }

    private static string? SourceLabel(WorkbookVbaSourceDifference difference, string key) =>
        JsonSerializer.SerializeToElement(difference, JsonSerializerOptions.Web).TryGetProperty(key, out var value)
            ? value.GetString() : null;

    [Theory]
    [InlineData("1{22222222-2222-2222-2222-222222222222}")]
    [InlineData("0{22222222-2222-2222-2222-22222222222Z}")]
    [InlineData("0{0x222222-2222-2222-2222-222222222222}")]
    [InlineData("0{22222222-2222-2222-2222-222222222222}PrivateSuffix")]
    [InlineData("0{aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa}")]
    public void CompareVbaProject_RequiresAnIsolatedGuidChangeInTheBaseAttribute(string edited)
    {
        string Fixture(string value) => Workbook(Project(source: $"Attribute VB_Base = \"{value}\"\r\nOption Explicit\r\n"));
        var result = WorkbookPackageComparison.Compare(Fixture("0{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}"),
            Fixture(edited), null, default, includeVbaProject: true);
        var difference = Assert.Single(result.VbaProject!.SourceDifferences);
        Assert.Equal("unchanged", difference.TextChange);
        Assert.Equal("VB_Base", Assert.Single(difference.ChangedAttributes));
        Assert.Equal("changed", SourceLabel(difference, "baseChange"));
        Assert.DoesNotContain(edited, JsonSerializer.Serialize(difference));
    }

    private const string Button = "PrivateButton, 1, 0, MSForms, CommandButton";
    private const string Label = "PrivateLabel, 2, 0, MSForms, Label";
    private const string Duplicate = "PrivateButton, 2, 0, MSForms, Label";
    private const string DuplicateCase = "privatebutton, 2, 0, MSForms, Label";
    private const string Malformed = "PrivateLabel, x, 0, MSForms, Label";

    [Theory]
    [InlineData(Button, Label, Label, Button, "orderOnly")]
    [InlineData(Button, Label, "PrivateLabel, 1, 0, MSForms, Label", "PrivateButton, 2, 0, MSForms, CommandButton", "orderAndSecondField")]
    [InlineData(Button, Label, Label, "PrivateRenamed, 1, 0, MSForms, CommandButton", null)]
    [InlineData(Button, Label, Label, "privateButton, 1, 0, MSForms, CommandButton", null)]
    [InlineData(Button, Label, Label, "PrivateButton, 1, 0, MSForms, TextBox", null)]
    [InlineData(Button, Label, Label, "PrivateButton, 1, 1, MSForms, CommandButton", null)]
    [InlineData(Button, Label, Label, Label, null)]
    [InlineData(Button, Duplicate, Duplicate, Button, null)]
    [InlineData(Button, DuplicateCase, DuplicateCase, Button, null)]
    [InlineData(Button, Malformed, Malformed, Button, null)]
    public void CompareVbaProject_OnlyLabelsVerifiedControlPermutations(
        string first, string second, string newFirst, string newSecond, string? expected)
    {
        string Fixture(string a, string b) => Workbook(Project(source:
            $"Attribute VB_Control = \"{a}\"\r\nAttribute VB_Control = \"{b}\"\r\nOption Explicit\r\n"));

        var result = WorkbookPackageComparison.Compare(Fixture(first, second), Fixture(newFirst, newSecond),
            null, default, includeVbaProject: true);
        Assert.False(result.MatchesAllowlist);
        Assert.Equal(ProjectPart, Assert.Single(result.Changes).PartName);
        var vba = Assert.IsType<WorkbookVbaProjectComparison>(result.VbaProject);
        Assert.Equal(new WorkbookVbaProjectItemChange("module-source", "FixtureForm", "changed"), Assert.Single(vba.Changes));
        var difference = Assert.Single(vba.SourceDifferences);
        Assert.Equal("unchanged", difference.TextChange);
        Assert.Equal("VB_Control", Assert.Single(difference.ChangedAttributes));
        Assert.Equal("changed", difference.ControlChange);
        Assert.Null(SourceLabel(difference, "baseChange"));
        Assert.Equal(expected, SourceLabel(difference, "controlOrderChange"));
        Assert.DoesNotContain("Private", JsonSerializer.Serialize(vba), StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("Attribute VB_Control = \"PrivateThird, 3, 0, MSForms, Label\"\r\n", "unchanged")]
    [InlineData("Attribute VB_Control = \"PrivateThird, 3, 0, MSForms, Label\" ' PrivateNote\r\n", "changed")]
    public void CompareVbaProject_MissingOrCommentedRecordsPreventAnOrderOnlyLabel(string extra, string textChange)
    {
        const string first = "Attribute VB_Control = \"" + Button + "\"\r\n";
        const string second = "Attribute VB_Control = \"" + Label + "\"\r\n";
        var result = WorkbookPackageComparison.Compare(Workbook(Project(source: first + second + extra)),
            Workbook(Project(source: second + first)), null, default, includeVbaProject: true);
        var difference = Assert.Single(result.VbaProject!.SourceDifferences);
        Assert.Equal(textChange, difference.TextChange);
        Assert.Equal("changed", difference.ControlChange);
        Assert.Null(SourceLabel(difference, "controlOrderChange"));
        Assert.DoesNotContain("Private", JsonSerializer.Serialize(difference), StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(false, " ")]
    [InlineData(true, " ")]
    [InlineData(false, "\t")]
    public void CompareVbaProject_ContinuedCommentsAreTextEvenWhenTheyLookLikeAttributes(bool controls, string space)
    {
        string Fixture(bool edited)
        {
            string note = $"' note{space}_\r\n";
            string guid = edited ? "22222222-2222-2222-2222-222222222222" : "11111111-1111-1111-1111-111111111111";
            string text = controls
                ? $"{note}Attribute VB_Control = \"{(edited ? Label : Button)}\"\r\n{note}Attribute VB_Control = \"{(edited ? Button : Label)}\""
                : $"{note}Attribute VB_Base = \"0{{{guid}}}\"";
            return Workbook(Project(source: $"Private Sub Demo()\r\n{text}\r\nEnd Sub\r\n"));
        }

        var result = WorkbookPackageComparison.Compare(Fixture(false), Fixture(true), null, default, includeVbaProject: true);
        var difference = Assert.Single(result.VbaProject!.SourceDifferences);
        Assert.Equal("changed", difference.TextChange);
        Assert.Empty(difference.ChangedAttributes);
        Assert.Null(difference.BaseChange);
        Assert.Null(difference.ControlOrderChange);
    }

    [Theory]
    [InlineData("VB_Control", "VB_Control")]
    [InlineData("Caf\u00E9.VB_Description", "other")]
    [InlineData("PrivateHandler.VB_Description", "other")]
    public void CompareVbaProject_ExposesOnlyKnownAttributeKeys(string attribute, string key)
    {
        string Fixture(string value) => Workbook(Project(
            source: attribute == "VB_Control"
                ? $"Attribute VB_Control = \"{value}, 1, 0, MSForms, CommandButton\"\r\nOption Explicit\r\n"
                : $"Private Sub PrivateHandler()\r\nAttribute {attribute} = \"{value}\"\r\nEnd Sub\r\n"));

        var result = WorkbookPackageComparison.Compare(Fixture("PrivateOld"), Fixture("PrivateNew"), null, default, includeVbaProject: true);
        Assert.False(result.MatchesAllowlist);
        var vba = Assert.IsType<WorkbookVbaProjectComparison>(result.VbaProject);
        var difference = Assert.Single(vba.SourceDifferences);
        Assert.Equal("unchanged", difference.TextChange);
        Assert.Equal("FixtureForm", difference.Name);
        Assert.True(difference.AttributesChanged);
        Assert.Equal(key, Assert.Single(difference.ChangedAttributes));
        Assert.Equal(key == "VB_Control" ? "changed" : null, difference.ControlChange);
        Assert.DoesNotContain("Private", JsonSerializer.Serialize(vba), StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("1, 0, MSForms, TextBox")]
    [InlineData("2, 0, MSForms, TextBox")]
    [InlineData("2, 1, MSForms, CommandButton")]
    [InlineData("x, 0, MSForms, CommandButton")]
    public void CompareVbaProject_ControlTypeAndOtherFieldsAreNeverIndexOnly(string fields)
    {
        string Fixture(string values) => Workbook(Project(
            source: $"Attribute VB_Control = \"PrivateButton, {values}\"\r\nOption Explicit\r\n"));
        var result = WorkbookPackageComparison.Compare(Fixture("1, 0, MSForms, CommandButton"),
            Fixture(fields), null, default, includeVbaProject: true);
        var difference = Assert.Single(result.VbaProject!.SourceDifferences);
        Assert.Equal("changed", difference.ControlChange);
        Assert.Equal("VB_Control", Assert.Single(difference.ChangedAttributes));
    }

    [Theory]
    [InlineData("foo", "identifierCaseOnly")]
    [InlineData("Bar", "changed")]
    public void CompareVbaProject_PreservesAttributeOrderEvidenceDuringCodeEdits(string replacement, string expected)
    {
        const string first = "Attribute VB_Base = \"A\"\r\n";
        const string second = "Attribute VB_Control = \"B\"\r\n";
        var before = Workbook(Project(source: first + second + "Foo = 1"));
        var after = Workbook(Project(source: second + first + replacement + " = 1"));
        var comparison = WorkbookPackageComparison.Compare(before, after, null, default, includeVbaProject: true);
        var difference = Assert.Single(comparison.VbaProject!.SourceDifferences);
        Assert.Equal(expected, difference.TextChange);
        Assert.Equal(["other"], difference.ChangedAttributes);
    }

    [Fact]
    public void CompareVbaProject_KeepsReferenceAndProtectionValuesOutOfTheReport()
    {
        string before = Workbook(Project());
        string after = Workbook(Project(reference: "different-reference-target", protection: "1234"));
        var vba = WorkbookPackageComparison.Compare(before, after, null, default, includeVbaProject: true).VbaProject!;

        Assert.Equal("compared", vba.Status);
        Assert.Equal("changed", vba.References);
        Assert.Equal(1, vba.BeforeReferenceCount);
        Assert.Equal(1, vba.AfterReferenceCount);
        Assert.Equal("changed", vba.ProtectionMetadata);
        Assert.Empty(vba.Changes);
        string json = JsonSerializer.Serialize(vba);
        Assert.Equal("serializedOnly", JsonSerializer.SerializeToElement(vba).GetProperty("ProtectionMetadataScope").GetString());
        Assert.DoesNotContain("different-reference-target", json);
        Assert.DoesNotContain("1234", json);
    }

    [Fact]
    public void CompareVbaProject_ReportsIdenticalAbsentAddedRemovedAndUnavailable()
    {
        string before = Workbook(Project());
        string missing = Workbook(null);
        string unsupported = Workbook([1, 2, 3]);
        string unresolved = Workbook(Project(), external: true);
        string unlinked = Workbook(Project(), relationship: false);

        WorkbookVbaProjectComparison Compare(string left, string right) =>
            WorkbookPackageComparison.Compare(left, right, [ProjectPart], default, includeVbaProject: true).VbaProject!;

        Assert.Equal("identical-bytes", Compare(before, before).Status);
        Assert.Equal("absent", Compare(missing, missing).Status);
        Assert.Equal("absent", Compare(unlinked, unlinked).Status);
        var added = Compare(missing, before);
        Assert.Equal("compared", added.Status);
        Assert.Null(added.BeforePart);
        Assert.Equal(ProjectPart, added.AfterPart);
        Assert.Contains(new WorkbookVbaProjectItemChange("module-source", "FixtureForm", "added"), added.Changes);
        Assert.Empty(added.SourceDifferences);
        var removed = Compare(before, missing);
        Assert.Contains(new WorkbookVbaProjectItemChange("module-source", "FixtureForm", "removed"), removed.Changes);
        Assert.Empty(removed.SourceDifferences);
        var parseFailure = WorkbookPackageComparison.Compare(before, unsupported, [ProjectPart], default, includeVbaProject: true);
        Assert.True(parseFailure.MatchesAllowlist);
        Assert.Equal("unavailable", parseFailure.VbaProject!.Status);
        Assert.Equal("vba-project-truncated", parseFailure.VbaProject.Reason);
        Assert.Equal("unconfirmed-vba-project-relationship", Compare(before, unresolved).Reason);
    }

    [Fact]
    public void Decompress_ExpandsRepeatedBytesAndChecksTheLimitAndCancellation()
    {
        byte[] compressed = [1, 3, 0xB0, 2, (byte)'A', 1, 0];
        Assert.Equal("AAAAA"u8.ToArray(), VbaProjectDirectory.Decompress(compressed, 5, default));
        Assert.Throws<InvalidDataException>(() => VbaProjectDirectory.Decompress(compressed, 4, default));
        Assert.Throws<OperationCanceledException>(() => VbaProjectDirectory.Decompress(compressed, 5, new(true)));
    }

    [Fact]
    public void Decompress_AcceptsExcelFinalFlagsWithoutMoreTokens()
    {
        byte[] compressed = [1, 9, 0xB0, 0, .. "ABCDEFGH"u8, 0];
        Assert.Equal("ABCDEFGH"u8.ToArray(), VbaProjectDirectory.Decompress(compressed, 8, default));
    }

    [Fact]
    public void CompareVbaProject_UsesLogicalFormNameAndDecodesSourceCodePage()
    {
        const string streamName = "FormStorage";
        string before = Workbook(Project(source: "'é", streamName: streamName, includeConstants: false));
        string reencoded = Workbook(Project(source: "'é", streamName: streamName, codePage: 65001));
        string changed = Workbook(Project(source: "'й", streamName: streamName, codePage: 1251, form: "changed-form"));
        WorkbookVbaProjectComparison Compare(string candidate) =>
            WorkbookPackageComparison.Compare(before, candidate, null, default, includeVbaProject: true).VbaProject!;

        var sameText = Compare(reencoded);
        Assert.Equal("compared", sameText.Status);
        Assert.Contains(sameText.Changes, change => change.Category == "project-metadata");
        Assert.DoesNotContain(sameText.Changes, change => change.Category == "module-source");
        Assert.Empty(sameText.SourceDifferences);
        var differentText = Compare(changed);
        Assert.Equal("compared", differentText.Status);
        Assert.Contains(new WorkbookVbaProjectItemChange("module-source", "FixtureForm", "changed"), differentText.Changes);
        Assert.Contains(new WorkbookVbaProjectItemChange("designer-stream", "FixtureForm/f", "changed"), differentText.Changes);
    }

    private static byte[] Project(string source = "fixture-source", string form = "fixture-form", string obj = "fixture-object",
        string moduleCache = "cache", byte projectCache = 1, string reference = "fixture-reference", string protection = "0000",
        string streamName = "FixtureForm", ushort codePage = 1252, bool includeConstants = true)
    {
        byte[] cache = Encoding.ASCII.GetBytes(moduleCache);
        byte[] properties = Encoding.ASCII.GetBytes($"Name=\"FixtureProject\"\r\nBaseClass=FixtureForm\r\nCMG=\"{protection}\"\r\nDPB=\"2468\"\r\nGC=\"8642\"\r\n");
        byte[] dir = DirectoryRecords(cache.Length, reference, streamName, codePage, includeConstants);
        var encoding = codePage == 65001 ? Encoding.UTF8 : CodePagesEncodingProvider.Instance.GetEncoding(codePage)!;
        byte[] module = [.. cache, .. Compressed(encoding.GetBytes(source))];

        // A test-only CFB with one FAT sector, three directory sectors and a mini-stream for all streams.
        byte[][] streams =
        [
            properties, dir, module, [0xCC, 0x61, 0, 0, 0, 0, 0, projectCache],
            Encoding.ASCII.GetBytes(form), Encoding.ASCII.GetBytes(obj), [1]
        ];
        int[] miniStarts = new int[streams.Length];
        int miniCount = 0;
        for (int i = 0; i < streams.Length; i++)
        {
            miniStarts[i] = miniCount;
            miniCount += (streams[i].Length + 63) / 64;
        }
        int rootBytes = miniCount * 64;
        int rootSectors = (rootBytes + SectorSize - 1) / SectorSize;
        byte[] bytes = new byte[(6 + rootSectors) * SectorSize];
        byte[] signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
        signature.CopyTo(bytes, 0);
        void Header16(int offset, ushort value) => BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(offset), value);
        void Header32(int offset, uint value) => BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(offset), value);
        Header16(24, 0x003E);
        Header16(26, 3);
        Header16(28, 0xFFFE);
        Header16(30, 9);
        Header16(32, 6);
        Header32(44, 1);
        Header32(48, 1);
        Header32(56, 4096);
        Header32(60, 4);
        Header32(64, 1);
        Header32(68, End);
        bytes.AsSpan(76, SectorSize - 76).Fill(0xFF);
        Header32(76, 0);
        bytes.AsSpan(SectorSize, SectorSize).Fill(0xFF);
        void Fat(int index, uint value) => Header32(SectorSize + 4 * index, value);
        Fat(0, 0xFFFFFFFD);
        Fat(1, 2);
        Fat(2, 3);
        Fat(3, End);
        Fat(4, End);
        for (int index = 0; index < rootSectors; index++)
            Fat(5 + index, index == rootSectors - 1 ? End : (uint)(6 + index));

        Span<byte> entries = bytes.AsSpan(2 * SectorSize, 3 * SectorSize);
        WriteEntry(entries, 0, "Root Entry", 5, child: 1, start: 5, length: rootBytes);
        WriteEntry(entries, 1, "PROJECT", 2, left: 2, right: 6, start: (uint)miniStarts[0], length: streams[0].Length);
        WriteEntry(entries, 2, "VBA", 1, child: 4);
        WriteEntry(entries, 3, "dir", 2, start: (uint)miniStarts[1], length: streams[1].Length);
        WriteEntry(entries, 4, streamName, 2, left: 3, right: 5, start: (uint)miniStarts[2], length: streams[2].Length);
        WriteEntry(entries, 5, "_VBA_PROJECT", 2, start: (uint)miniStarts[3], length: streams[3].Length);
        WriteEntry(entries, 6, streamName, 1, child: 7);
        WriteEntry(entries, 7, "f", 2, left: 9, right: 8, start: (uint)miniStarts[4], length: streams[4].Length);
        WriteEntry(entries, 8, "o", 2, start: (uint)miniStarts[5], length: streams[5].Length);
        WriteEntry(entries, 9, "\u0003VBFrame", 2, start: (uint)miniStarts[6], length: streams[6].Length);
        bytes.AsSpan(5 * SectorSize, SectorSize).Fill(0xFF);
        for (int i = 0; i < streams.Length; i++)
        {
            int start = miniStarts[i];
            int end = i + 1 == streams.Length ? miniCount : miniStarts[i + 1];
            for (int mini = start; mini < end; mini++)
                Header32(5 * SectorSize + 4 * mini, mini == end - 1 ? End : (uint)(mini + 1));
            streams[i].CopyTo(bytes, 6 * SectorSize + 64 * start);
        }
        return bytes;
    }

    private static void WriteEntry(Span<byte> directory, int index, string name, byte type,
        int left = -1, int right = -1, int child = -1, uint start = Free, int length = 0)
    {
        Span<byte> entry = directory.Slice(128 * index, 128);
        int nameLength = Encoding.Unicode.GetBytes(name, entry) + 2;
        BinaryPrimitives.WriteUInt16LittleEndian(entry[64..], (ushort)nameLength);
        entry[66] = type;
        entry[67] = 1;
        BinaryPrimitives.WriteInt32LittleEndian(entry[68..], left);
        BinaryPrimitives.WriteInt32LittleEndian(entry[72..], right);
        BinaryPrimitives.WriteInt32LittleEndian(entry[76..], child);
        BinaryPrimitives.WriteUInt32LittleEndian(entry[116..], start);
        BinaryPrimitives.WriteInt32LittleEndian(entry[120..], length);
    }

    private static byte[] DirectoryRecords(int sourceOffset, string reference, string streamName, ushort codePage, bool includeConstants)
    {
        using var content = new MemoryStream();
        using var writer = new BinaryWriter(content);
        void Write(ushort id, byte[] value)
        {
            writer.Write(id);
            writer.Write(value.Length);
            writer.Write(value);
        }
        Write(0x0001, [3, 0, 0, 0]);
        Write(0x0002, [9, 4, 0, 0]);
        Write(0x0014, [9, 4, 0, 0]);
        Write(0x0003, BitConverter.GetBytes(codePage));
        Write(0x0004, "FixtureProject"u8.ToArray());
        Write(0x0005, []);
        Write(0x0040, []);
        Write(0x0006, []);
        Write(0x003D, []);
        Write(0x0007, [0, 0, 0, 0]);
        Write(0x0008, [0, 0, 0, 0]);
        Write(0x0009, [0, 0, 0, 0]);
        writer.Write((ushort)1);
        if (includeConstants)
        {
            Write(0x000C, []);
            Write(0x003C, []);
        }
        byte[] referenceBytes = Encoding.ASCII.GetBytes(reference);
        writer.Write((ushort)0x000D);
        writer.Write(referenceBytes.Length + 10);
        writer.Write(referenceBytes.Length);
        writer.Write(referenceBytes);
        writer.Write(new byte[6]);
        Write(0x000F, [1, 0]);
        Write(0x0013, [0, 0]);
        Write(0x0019, "FixtureForm"u8.ToArray());
        Write(0x0047, Encoding.Unicode.GetBytes("FixtureForm"));
        Write(0x001A, Encoding.ASCII.GetBytes(streamName));
        Write(0x0032, Encoding.Unicode.GetBytes(streamName));
        Write(0x001C, []);
        Write(0x0048, []);
        Write(0x0031, BitConverter.GetBytes(sourceOffset));
        Write(0x001E, [0, 0, 0, 0]);
        Write(0x002C, [0, 0]);
        Write(0x0022, []);
        Write(0x002B, []);
        Write(0x0010, []);
        return Compressed(content.ToArray());
    }

    private static byte[] Compressed(byte[] expanded)
    {
        using var content = new MemoryStream();
        using var writer = new BinaryWriter(content);
        writer.Write((byte)1);
        int payloadLength = expanded.Length + (expanded.Length + 7) / 8;
        writer.Write((ushort)(0xB000 | (payloadLength - 1)));
        for (int position = 0; position < expanded.Length; position += 8)
        {
            writer.Write((byte)0);
            writer.Write(expanded, position, Math.Min(8, expanded.Length - position));
        }
        return content.ToArray();
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void ComparePackages_SeparatesRowVisibilityFromDrawingVbaAndConstantEdits(bool moveAndEdit, bool editCell)
    {
        const string sheet = "xl/worksheets/report.xml", drawing = "xl/drawings/drawing1.xml";
        string before = Workbook(Project(source: "Private Sub Button_Click()\r\nEnd Sub\r\n"), report: (false, 42, 1));
        string after = Workbook(Project(source: moveAndEdit
            ? "Private Sub Button_Click()\r\nPrivateAction\r\nEnd Sub\r\n"
            : "Private Sub Button_Click()\r\nEnd Sub\r\n"), report: (true, editCell ? 123456789 : 42, moveAndEdit ? 2 : 1));

        string[] allowed = moveAndEdit ? [sheet, drawing, ProjectPart] : [sheet];
        var result = WorkbookPackageComparison.Compare(before, after, allowed, default,
            includeStructure: true, includeVbaProject: true, includeCellChanges: true);
        Assert.True(result.MatchesAllowlist);
        Assert.Equal(allowed.Order(StringComparer.Ordinal), result.Changes.Select(item => item.PartName));
        var cells = result.CellChanges!;
        Assert.True(cells.Complete);
        Assert.Equal(1, cells.RowVisibilityChanges);
        Assert.Equal(editCell ? 1 : 0, cells.Constants);
        Assert.Equal(new WorkbookCellChangeSample("rowVisibility", "Report", "7"), cells.Samples[0]);
        if (editCell)
            Assert.Equal(new WorkbookCellChangeSample("constant", "Report", "A7"), cells.Samples[1]);
        var vba = result.VbaProject!;
        if (moveAndEdit)
        {
            Assert.Equal("module-source", Assert.Single(vba.Changes).Category);
            Assert.Equal("changed", Assert.Single(vba.SourceDifferences).TextChange);
            var rejected = WorkbookPackageComparison.Compare(before, after, [sheet, ProjectPart], default,
                includeVbaProject: true, includeCellChanges: true);
            Assert.False(rejected.MatchesAllowlist);
            Assert.Equal(drawing, Assert.Single(rejected.Changes, item => !item.Allowed).PartName);
        }
        else
            Assert.Empty(vba.Changes);
        string json = JsonSerializer.Serialize(result);
        Assert.DoesNotContain("PrivateAction", json);
        Assert.DoesNotContain("123456789", json);
    }

    private string Workbook(byte[]? project, bool external = false, bool relationship = true,
        (bool Hidden, int Value, int Anchor)? report = null)
    {
        string path = Path.Combine(Path.GetTempPath(), $"ExcelMcp_VbaPackage_{Guid.NewGuid():N}.xlsm");
        _fixtures.Add(path);
        using var file = new FileStream(path, FileMode.CreateNew);
        using var archive = new ZipArchive(file, ZipArchiveMode.Create);
        void Add(string part, string payload)
        {
            using var entry = archive.CreateEntry(part).Open();
            entry.Write(Encoding.UTF8.GetBytes(payload));
        }

        Add("[Content_Types].xml", $"""
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
              <Override PartName="/{ProjectPart}" ContentType="application/vnd.ms-office.vbaProject"/>
              {(report is null ? "" : """<Override PartName="/xl/worksheets/report.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>""")}
              {(report is null ? "" : """<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>""")}
            </Types>
            """);
        Add("_rels/.rels", """
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>
            """);
        const string ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        if (report is { } data)
        {
            Add("xl/workbook.xml", $"""
                <workbook xmlns="{ns}" xmlns:r="{rel}"><sheets><sheet name="Report" sheetId="1" r:id="report"/></sheets></workbook>
                """);
            Add("xl/worksheets/report.xml", $"""
                <worksheet xmlns="{ns}" xmlns:r="{rel}"><sheetData>
                <row r="7" hidden="{(data.Hidden ? 1 : 0)}"><c r="A7"><v>{data.Value}</v></c></row>
                </sheetData><drawing r:id="draw"/></worksheet>
                """);
            Add("xl/worksheets/_rels/report.xml.rels", $"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="draw" Type="{rel}/drawing" Target="../drawings/drawing1.xml"/>
                </Relationships>
                """);
            Add("xl/drawings/drawing1.xml", $"""
                <wsDr xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
                  <oneCellAnchor><from><col>0</col><colOff>0</colOff><row>{data.Anchor}</row><rowOff>0</rowOff></from></oneCellAnchor>
                </wsDr>
                """);
        }
        else
            Add("xl/workbook.xml", "<workbook/>");
        if (project is not null)
        {
            if (relationship)
                Add("xl/_rels/workbook.xml.rels", $"""
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="vba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject"
                        Target="macros/fixture.bin" TargetMode="{(external ? "External" : "Internal")}"/>
                      {(report is null ? "" : $"""<Relationship Id="report" Type="{rel}/worksheet" Target="worksheets/report.xml"/>""")}
                    </Relationships>
                    """);
            using var entry = archive.CreateEntry(ProjectPart).Open();
            entry.Write(project);
        }
        return path;
    }

    private static byte[] ReadVbaPart(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        using var stream = archive.GetEntry(ProjectPart)!.Open();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    public void Dispose()
    {
        foreach (string fixture in _fixtures)
            File.Delete(fixture);
    }
}
