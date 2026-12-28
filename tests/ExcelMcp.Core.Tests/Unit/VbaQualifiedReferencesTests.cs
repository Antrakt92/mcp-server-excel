using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "VBA")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class VbaQualifiedReferencesTests
{
    [Theory]
    [InlineData("")]
    [InlineData(".Run")]
    [InlineData("Jobs.")]
    [InlineData("Jobs .Run")]
    [InlineData("Jobs.Run()")]
    [InlineData("Jobs.1")]
    [InlineData("Project.Jobs.Run")]
    public void Parse_RejectsAnythingExceptBareComponentOrMember(string target)
    {
        Assert.Null(VbaQualifiedReferences.Parse(target, false));
    }

    [Fact]
    public void Collect_SkipsStringsCommentsAndNestedNamesAcrossChunks()
    {
        var target = VbaQualifiedReferences.Parse("Jobs.Run", false)!;
        var result = new VbaSearchResult();
        var comments = new VbaModuleSource.CommentScanner();
        const string source = """
            Application.Run "Jobs.Run"
            Debug.Print "x "" Jobs.Run "" x", [Jobs.Run]
            10 Rem Jobs.Run
            start: Rem Jobs.Run
            If x Then Rem Jobs.Run
            Project.Jobs.Run: .Jobs.Run: obj!Jobs.Run
            Jobs.Runner: MoreJobs.Run: pre_Jobs.Run
            ' Jobs.Run _
            """;
        target.Collect(source, "Caller", 1, 8, ref comments, result, 2);
        Assert.Empty(result.Matches);
        target.Collect("Jobs.Run\r\nCall jobs . RUN ' Jobs.Run\r\nJobs.Run", "Caller", 9, 3,
            ref comments, result, 2);
        Assert.False(result.HasMore);
        Assert.Equal([(10, 6), (11, 1)], result.Matches.Select(match => (match.Line, match.Column)));
        Assert.All(result.Matches, match =>
        {
            Assert.Equal("Caller", match.ModuleName);
            Assert.Empty(match.Excerpt);
        });
        target.Collect("Jobs.Run", "Next", 1, 1, ref comments, result, 2);
        Assert.True(result.HasMore);
        Assert.Equal(2, result.Matches.Count);
    }

    [Fact]
    public void Collect_ComponentOnlyHonorsCaseAndMultipleMembersOnOneLine()
    {
        var result = new VbaSearchResult();
        var comments = new VbaModuleSource.CommentScanner();
        VbaQualifiedReferences.Parse("Jobs", true)!.Collect(
            "jobs.Run: Jobs.Run: Jobs.Stop", "Caller", 4, 1, ref comments, result, 10);
        Assert.Equal([11, 21], result.Matches.Select(match => match.Column));
    }
}
