using Sbroenne.ExcelMcp.Core.Commands;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "VBA")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class VbaProcedureSourceTests
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ParseSingleProcedure_RejectsUnsupportedPhysicalSourceBeforeMutation(bool nul)
    {
        string body = nul ? "Debug.Print \"bad\0value\"" : "'" + new string('x', 1023);
        Assert.Throws<ArgumentException>(() => VbaProcedureSource.ParseSingleProcedure("Sub F()\n" + body + "\nEnd Sub"));
    }

    [Theory]
    [InlineData("10 Rem harmless: End Sub: Public Sub Extra()")]
    [InlineData("If True Then Rem harmless: End Sub: Public Sub Extra()")]
    [InlineData("If True Then x = 1 Else Rem harmless: End Sub: Public Sub Extra()")]
    public void ParseSingleProcedure_NumberedOrConditionalRemIsComment(string comment)
    {
        var result = VbaProcedureSource.ParseSingleProcedure("Public Sub KeepMe()\n" + comment + "\nEnd Sub");
        Assert.Equal("KeepMe", result.Name);
    }

    [Fact]
    public void ParseSingleProcedure_MultilineFunctionSignature_ReturnsNameAndKind()
    {
        const string source = """
            Public Function BuildLabel( _
                ByVal firstName As String, _
                ByVal lastName As String) As String
                BuildLabel = firstName & " " & lastName
            End Function
            """;

        var result = VbaProcedureSource.ParseSingleProcedure(source);

        Assert.Equal("BuildLabel", result.Name);
        Assert.Equal("Function", result.Kind);
    }

    [Theory]
    [InlineData("Property Get", "Property Get")]
    [InlineData("Property Let", "Property Let")]
    [InlineData("Property Set", "Property Set")]
    public void ParseSingleProcedure_PropertyAccessor_ReturnsAccessorKind(
        string declaration,
        string expectedKind)
    {
        string source = $"{declaration} Value() As Variant{Environment.NewLine}End Property";

        var result = VbaProcedureSource.ParseSingleProcedure(source);

        Assert.Equal("Value", result.Name);
        Assert.Equal(expectedKind, result.Kind);
    }

    [Theory]
    [InlineData("Sub First()\nEnd Sub\nSub Second()\nEnd Sub")]
    [InlineData("Sub First()\nEnd Function")]
    [InlineData("Option Explicit\nSub First()\nEnd Sub")]
    [InlineData("Public Sub KeepMe()\nEnd Sub: Public Sub Extra()\nEnd Sub")]
    [InlineData("Public Sub KeepMe(): End Sub: Public Sub Extra()\nEnd Sub")]
    [InlineData("Public Sub KeepMe()\nDebug.Print \"text\": End Sub: Public Sub Extra()\nEnd Sub")]
    [InlineData("Public Sub KeepMe()\nDebug.Print ['A\"B'!A1]: End Sub: Public Sub Extra()\nEnd Sub")]
    public void ParseSingleProcedure_AnythingBeyondOneProcedure_Throws(
        string source)
    {
        Assert.Throws<ArgumentException>(
            () => VbaProcedureSource.ParseSingleProcedure(source));
    }

    [Fact]
    public void ParseSingleProcedure_ColonsInStatementsStringsAndComments_AcceptsOneProcedure()
    {
        const string source = """
            Public Sub KeepMe()
                Debug.Print "End Sub: Public Sub Extra()": Debug.Print "quoted "" : "" text"
                ' End Sub: Public Sub Extra()
                Debug.Print "ok": Rem End Sub: Public Sub Extra()
            End Sub
            """;

        var result = VbaProcedureSource.ParseSingleProcedure(source);
        Assert.Equal("KeepMe", result.Name);
        Assert.Equal("Sub", result.Kind);
    }

    [Theory]
    [InlineData("' note _")]
    [InlineData("Debug.Print 1 ' note _")]
    [InlineData("10 Rem note _")]
    [InlineData("If True Then Rem note _")]
    public void ParseSingleProcedure_ContinuedCommentCanContainFakeDeclarationsAndEndStatements(string comment)
    {
        string source = $"Public Sub KeepMe()\n{comment}\nPublic Sub Fake() _\nEnd Sub\nDebug.Print 2\nEnd Sub";

        var result = VbaProcedureSource.ParseSingleProcedure(source);

        Assert.Equal("KeepMe", result.Name);
        Assert.Equal("Sub", result.Kind);
        Assert.Throws<ArgumentException>(() => VbaProcedureSource.ParseSingleProcedure(source + "\nSub Extra()\nEnd Sub"));
    }

    [Theory]
    [InlineData("Public Sub F()", "Sub", "End Sub")]
    [InlineData("Public Function F() As Long", "Function", "End Function")]
    [InlineData("Property Get F() As Long", "Property Get", "End Property")]
    public void GetBodyLineCount_ContinuedCommentCannotShortenTheEditSpan(string declaration, string kind, string end)
    {
        string source = $"{declaration}\r\n' note _\r\n{end}\r\nDebug.Print 1\r\n{end}\r\n' trailing note";

        Assert.Equal(5, VbaProcedureSource.GetBodyLineCount(source, kind));
    }

    [Theory]
    [InlineData("' note _\nEnd Sub")]
    [InlineData("Rem note _\ncontinued _\nEnd Sub")]
    public void ContinuedComment_CannotSupplyTheOnlyProcedureTerminator(string body)
    {
        string source = $"Public Sub F()\n{body}";

        Assert.Throws<ArgumentException>(() => VbaProcedureSource.GetBodyLineCount(source, "Sub"));
        Assert.Throws<ArgumentException>(() => VbaProcedureSource.ParseSingleProcedure(source));
    }

    [Fact]
    public void Replace_ContinuedCommentOnNewTerminatorCannotSwallowTheNextProcedure()
    {
        const string replacement = "Sub F()\nEnd Sub ' note _";
        const string original = "Sub F()\nEnd Sub\nPrivate Sub Neighbor()\nEnd Sub";
        int writes = 0;

        Assert.Throws<ArgumentException>(() => VbaProcedureSource.Replace("M", replacement,
            () => writes++, _ => writes++, () => replacement, () => original));

        Assert.Equal(0, writes);
    }

    [Theory]
    [InlineData("Sub F()", "Sub", "End Sub")]
    [InlineData("Function F() As Long", "Function", "End Function")]
    [InlineData("Property Get F() As Long", "Property Get", "End Property")]
    public void GetBodyLineCount_ContinuedCommentOnExistingTerminatorCannotExposeItsTail(
        string declaration, string kind, string end)
    {
        string source = $"{declaration}\r\n{end} ' note _\r\nDebug.Print 17";

        Assert.Throws<ArgumentException>(() => VbaProcedureSource.GetBodyLineCount(source, kind));
    }

    [Fact]
    public void GetBodyLineCount_ExcludesTrailingCommentsAndBlankLines()
    {
        Assert.Equal(3, VbaProcedureSource.GetBodyLineCount(
            "Public Sub Target()\n    Debug.Print \"End Sub\"\nEnd Sub ' closing comment\n\n' trailing note\n",
            "Sub"));
        Assert.Throws<ArgumentException>(() => VbaProcedureSource.GetBodyLineCount(
            "Public Sub Target()\nEnd Function", "Sub"));
    }

    [Fact]
    public void ComputeHash_DifferentLineEndings_ProducesSameFingerprint()
    {
        const string source = "Sub First()\r\nEnd Sub";

        Assert.Equal(
            VbaProcedureSource.ComputeHash(source),
            VbaProcedureSource.ComputeHash(source.Replace("\r\n", "\n", StringComparison.Ordinal)));
    }
}
