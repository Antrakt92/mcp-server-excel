using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed partial class PersistentServiceRangeSearchTests
{
    [Theory]
    [InlineData(true, "cat", "bird")]
    [InlineData(false, "cat cat", "bird cat")]
    public void Replace_FirstOccurrence_LeavesRemainingMatchesUnchanged(bool matchEntireCell, string text, string expected)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:B2",
            [[text, text], [text, "outside"]]).Success);

        var replaced = _commands.Replace(batch, sheet, "A1:B2", "cat", "bird", new ReplaceOptions
        {
            MatchEntireCell = matchEntireCell,
            ReplaceAll = false
        });

        Assert.True(replaced.Success, replaced.ErrorMessage);
        var read = _commands.GetValues(batch, sheet, "A1:B2");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Collection(read.Values,
            row => Assert.Equal([expected, text], row),
            row => Assert.Equal([text, "outside"], row));
    }

    [Theory]
    [InlineData("""{"searchValues":false}""")]
    [InlineData("""{"searchFormulas":false,"replaceAll":false}""")]
    [InlineData("""{"searchComments":true}""")]
    [InlineData("""{"searchValues":false,"searchFormulas":false,"searchComments":true,"replaceAll":false}""")]
    [InlineData("""{"replaceAl":false}""")]
    [InlineData("""{"match_case":true}""")]
    [InlineData("""{"replace_all":false}""")]
    public async Task Replace_RejectsUnsupportedOptionsWithoutChangingCells(string options)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheetName, "A1:B1", [["cat", "cat"]]).Success);
        Assert.True(_commands.SetFormulas(batch, sheetName, "C1", [["=\"cat\""]]).Success);

        using var json = JsonDocument.Parse(options);
        var response = await _fixture.SendForFailureAsync("rangeedit.replace", new
        {
            sheetName,
            rangeAddress = "A1:C1",
            findValue = "cat",
            replaceValue = "bird",
            replaceOptions = json.RootElement
        });

        Assert.Equal("InvalidInput", response.ErrorCategory);
        var read = _commands.GetFormulas(batch, sheetName, "A1:C1");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Equal(["cat", "cat", "cat"], Assert.Single(read.Values));
        Assert.Equal("=\"cat\"", Assert.Single(read.Formulas)[2]);
    }

    [Fact]
    public void Replace_PreservesExplicitSearchDefaults()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheetName, "A1:D1", [["CAT", "catapult", "cat", "cat"]]).Success);

        var response = _fixture.Send("rangeedit.replace", new
        {
            sheetName,
            rangeAddress = "A1:D1",
            findValue = "cat",
            replaceValue = "bird",
            replaceOptions = new
            {
                matchCase = true,
                matchEntireCell = true,
                replaceAll = false,
                searchValues = true,
                searchFormulas = true,
                searchComments = false
            }
        });

        using var result = JsonDocument.Parse(response.Result!);
        Assert.True(result.RootElement.GetProperty("success").GetBoolean(), response.Result);
        var read = _commands.GetValues(batch, sheetName, "A1:D1");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Equal(["CAT", "catapult", "bird", "cat"], Assert.Single(read.Values));
    }

    [Fact]
    public void Replace_FirstOccurrence_PreservesTheRestOfTheFormula()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetFormulas(batch, sheet, "A1:A2",
            [[@"=""cat""&""cat"""], [@"=""cat"""]]).Success);

        var replaced = _commands.Replace(batch, sheet, "A1:A2", "cat", "bird", new ReplaceOptions
        {
            ReplaceAll = false
        });

        Assert.True(replaced.Success, replaced.ErrorMessage);
        var read = _commands.GetFormulas(batch, sheet, "A1:A2");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Equal([@"=""bird""&""cat""", @"=""cat"""], read.Formulas.Select(row => Assert.Single(row)));
        Assert.Equal(["birdcat", "cat"], read.Values.Select(row => Assert.Single(row)));
    }

    [Fact]
    public void Replace_FirstOccurrence_UsesRowOrderAndMatchCaseAcrossAreas()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:B2",
            [["CAT", "cat"], ["cat", "cat"]]).Success);

        var replaced = _commands.Replace(batch, sheet, "A2:B2,A1:B1", "cat", "bird", new ReplaceOptions
        {
            MatchCase = true,
            ReplaceAll = false
        });

        Assert.True(replaced.Success, replaced.ErrorMessage);
        var read = _commands.GetValues(batch, sheet, "A1:B2");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Collection(read.Values,
            row => Assert.Equal(["CAT", "bird"], row),
            row => Assert.Equal(["cat", "cat"], row));
    }

    [Theory]
    [InlineData("123", "567")]
    [InlineData("12?", "567")]
    public void Replace_FirstOccurrence_WholeCellMatchesNumericValues(string pattern, string replacement)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:A2", [[123], [123]]).Success);

        var replaced = _commands.Replace(batch, sheet, "A1:A2", pattern, replacement, new ReplaceOptions
        {
            MatchEntireCell = true,
            ReplaceAll = false
        });

        Assert.True(replaced.Success, replaced.ErrorMessage);
        var read = _commands.GetValues(batch, sheet, "A1:A2");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Equal([567, 123], read.Values.Select(row => Assert.IsType<int>(Assert.Single(row))));
    }

    [Fact]
    public void Replace_FirstOccurrence_ResolvesEscapedWildcardAndPreservesLiteralText()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:A2", [["'=x*x*"], ["*"]]).Success);

        var replaced = _commands.Replace(batch, sheet, "A1:A2", "~*", "+", new ReplaceOptions
        {
            ReplaceAll = false
        });

        Assert.True(replaced.Success, replaced.ErrorMessage);
        var read = _commands.GetValues(batch, sheet, "A1:A2");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Equal(["=x+x*", "*"], read.Values.Select(row => Assert.Single(row)));
    }

    [Fact]
    public void Replace_FirstOccurrence_NoMatchLeavesCellsUnchanged()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1", [["CAT"]]).Success);

        var replaced = _commands.Replace(batch, sheet, "A1", "cat", "bird", new ReplaceOptions
        {
            MatchCase = true,
            ReplaceAll = false
        });

        Assert.True(replaced.Success, replaced.ErrorMessage);
        Assert.Equal("CAT", _commands.GetValues(batch, sheet, "A1").Values[0][0]);
    }

    [Theory]
    [InlineData("cat", "c?t", "literal")]
    [InlineData("dog", "c?t", "literal")]
    [InlineData(123, "12", "matchEntireCell")]
    public void Replace_FirstOccurrence_RejectsUnsupportedPartialMatchBeforeWriting(
        object value, string pattern, string expectedError)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:A2", [[value], [value]]).Success);

        var error = Assert.Throws<ArgumentException>(() =>
            _commands.Replace(batch, sheet, "A1:A2", pattern, "bird", new ReplaceOptions { ReplaceAll = false }));

        Assert.Contains(expectedError, error.Message, StringComparison.OrdinalIgnoreCase);
        var read = _commands.GetValues(batch, sheet, "A1:A2");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Equal([value, value], read.Values.Select(row => Assert.Single(row)));
    }
}
