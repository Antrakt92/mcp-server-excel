using System.Text.Json;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Layer", "Service")]
[Trait("Category", "Integration")]
[Trait("RequiresExcel", "true")]
[Trait("Feature", "VBA")]
public sealed class PersistentServiceVbaQualifiedReferencesTests(PersistentServiceVbaFixture fixture) :
    PersistentServiceVbaTestBase(fixture), IClassFixture<PersistentServiceVbaFixture>
{
    [Fact]
    public void Search_QualifiedReferencesReturnLocationsWithoutSourceAndRespectModuleScope()
    {
        var batch = _fixture.BatchToken;
        Import(batch, "JobTasks", "Public Sub RunTask()\nEnd Sub");
        Import(batch, "CallerOne",
            "Public Sub LaunchOne()\n    JobTasks.RunTask ' privateMarker\n    Debug.Print \"JobTasks.RunTask\"\nEnd Sub");
        Import(batch, "CallerTwo", "Public Sub LaunchTwo()\n    Call JobTasks.RunTask\nEnd Sub");
        var before = RequireSuccess(_scriptCommands.View(batch, "CallerOne")).Code;
        var response = _fixture.Send("vba.search", new { searchText = "JobTasks.RunTask", qualifiedReferencesOnly = true });
        Assert.DoesNotContain("privateMarker", response.Result!);
        using var mapped = JsonDocument.Parse(response.Result!);
        Assert.False(mapped.RootElement.TryGetProperty("filePath", out _));
        Assert.Contains("lexicalCandidatesOnly", mapped.RootElement.GetProperty("qualifiedReferenceLimitations")
            .EnumerateArray().Select(value => value.GetString()));
        var matches = mapped.RootElement.GetProperty("matches").EnumerateArray().ToArray();
        Assert.Equal(["CallerOne", "CallerTwo"], matches.Select(m => m.GetProperty("moduleName").GetString()).Order(StringComparer.Ordinal));
        Assert.All(matches, match => Assert.Equal(2, match.GetProperty("line").GetInt32()));

        response = _fixture.Send("vba.search", new { searchText = "JobTasks", qualifiedReferencesOnly = true, moduleName = "CallerTwo" });
        using var scoped = JsonDocument.Parse(response.Result!);
        var location = Assert.Single(scoped.RootElement.GetProperty("matches").EnumerateArray());
        Assert.Equal("CallerTwo", location.GetProperty("moduleName").GetString());
        Assert.Equal(before, RequireSuccess(_scriptCommands.View(batch, "CallerOne")).Code);
    }
}
