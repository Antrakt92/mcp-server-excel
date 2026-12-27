using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

/// <summary>
/// Tests for range search operations
/// </summary>
public sealed partial class PersistentServiceRangeSearchTests
{
    [Fact]
    public void Find_DistinguishesExcelErrorsFromNumbersAndLiteralLabels()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetFormulas(batch, sheet, "C8:E8", [["=1/0", "=-2146826281", "=\"#DIV/0!\""]]));
        var matches = RequireSuccess(_commands.Find(batch, sheet, "C8:E8", "=",
            new FindOptions { SearchFormulas = true, SearchValues = false })).MatchingCells.ToDictionary(x => x.Address);
        Assert.Equal(3, matches.Count);
        Assert.Equal("#DIV/0!", matches["$C$8"].Value);
        Assert.Equal(-2146826281, matches["$C$8"].ExcelErrorCode);
        RangeReadAssertions.Number(-2146826281, matches["$D$8"].Value);
        Assert.Null(matches["$D$8"].ExcelErrorCode);
        Assert.Equal("#DIV/0!", matches["$E$8"].Value);
        Assert.Null(matches["$E$8"].ExcelErrorCode);
    }

    [Fact]
    public async Task Replace_ExplicitEmptyAndWhitespaceAreDifferentFromMissingArguments()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        const string rangeAddress = "A1:B1";
        RequireSuccess(_commands.SetValues(batch, sheetName, rangeAddress, [["A-B", "A B"]]));
        var missing = await _fixture.SendForFailureAsync("rangeedit.replace", new
        {
            sheetName,
            rangeAddress,
            findValue = "-",
            replaceOptions = new { replaceAll = true }
        });
        Assert.Equal("InvalidInput", missing.ErrorCategory);
        Assert.Equal<object?>(["A-B", "A B"], Assert.Single(RequireSuccess(_commands.GetValues(batch, sheetName, rangeAddress)).Values));

        Assert.Equal("$B$1", Assert.Single(RequireSuccess(_commands.Find(batch, sheetName, rangeAddress, " ")).MatchingCells).Address);
        RequireSuccess(_commands.Replace(batch, sheetName, rangeAddress, "-", "", new ReplaceOptions()));
        RequireSuccess(_commands.Replace(batch, sheetName, rangeAddress, " ", "-", new ReplaceOptions()));
        Assert.Equal<object?>(["AB", "A-B"], Assert.Single(RequireSuccess(_commands.GetValues(batch, sheetName, rangeAddress)).Values));
    }

    // === FIND/REPLACE OPERATIONS TESTS ===

    [Theory]
    [InlineData("x\0y", "other", false)]
    [InlineData("x", "other\0value", false)]
    [InlineData("x", "other\0value", true)]
    [InlineData("x", "long", true)]
    [InlineData("x", "long", false)]
    public async Task Replace_RejectsTruncationBeforeChangingAnyCell(string findValue, string replacement, bool entire)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheetName, "A1:B1", [["x", "x"]]).Success);
        var replaceValue = replacement == "long" ? new string('b', entire ? 32768 : 32767) : replacement;
        var response = await _fixture.SendForFailureAsync("rangeedit.replace", new
        {
            sheetName,
            rangeAddress = "A1",
            findValue,
            replaceValue,
            replaceOptions = new { replaceAll = true, matchEntireCell = entire }
        });
        Assert.Equal("InvalidInput", response.ErrorCategory);
        Assert.Equal<object?>(["x", "x"], Assert.Single(_commands.GetValues(batch, sheetName, "A1:B1").Values));
    }

    [Theory]
    [InlineData("a", "bc", 32767)]
    [InlineData("a", "bc", 16384)]
    [InlineData("a", "large", 5)]
    [InlineData("a", "wide", 129)]
    [InlineData("?", "bc", 32767)]
    public async Task ReplaceAll_RejectsOverflowBeforeChangingAnEarlierHit(string pattern, string mode, int length)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        string replacement = mode switch { "large" => new string('b', 256), "wide" => new string('b', 255), _ => mode };
        string original = length == 32767 ? "a" + new string('x', length - 1) : new string('a', length);
        Assert.True(_commands.SetValues(batch, sheet, "A1:C1", [["a", original, "a"]]).Success);

        var response = await _fixture.SendForFailureAsync("rangeedit.replace", new
        {
            sheetName = sheet,
            rangeAddress = "A1:C1",
            findValue = pattern,
            replaceValue = replacement,
            replaceOptions = new { replaceAll = true }
        });

        Assert.Equal("InvalidInput", response.ErrorCategory);
        Assert.Equal<object?>(["a", original, "a"], Assert.Single(_commands.GetValues(batch, sheet, "A1:C1").Values));
    }

    [Fact]
    public void ReplaceAll_ExactLimitAndUnrelatedLongCell_AreAccepted()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        var other = new string('x', 32767);
        var suffix = new string('z', 32765);
        Assert.True(_commands.SetValues(batch, sheet, "A1:C1", [["a", "a" + suffix, other]]).Success);
        var result = _commands.Replace(batch, sheet, "A1:C1", "a", "bc", new ReplaceOptions { ReplaceAll = true });
        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal<object?>(["bc", "bc" + suffix, other], Assert.Single(_commands.GetValues(batch, sheet, "A1:C1").Values));
    }

    [Theory]
    [InlineData("a?", "ab", "bc")]
    [InlineData("a?", "ab", "bird")]
    [InlineData("a~??", "a?b", "cat")]
    [InlineData("a*", "ab", "bird")]
    [InlineData("a~?", "a?", "bird")]
    public void ReplaceAll_LongUnrelatedCell_DoesNotBlockWildcardOrEscapedMatches(string pattern, string source, string replacement)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        var other = new string('z', 32767);
        Assert.True(_commands.SetValues(batch, sheet, "A1:C1", [[source, other, source]]).Success);
        var result = _commands.Replace(batch, sheet, "A1:C1", pattern, replacement, new ReplaceOptions { ReplaceAll = true });
        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal<object?>([replacement, other, replacement], Assert.Single(_commands.GetValues(batch, sheet, "A1:C1").Values));
    }

    [Fact]
    public async Task ReplaceAll_WildcardAfterAnUnrelatedLongCell_StillDetectsOverflow()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        var unrelated = new string('z', 32767);
        var hit = "ab" + new string('x', 32765);
        Assert.True(_commands.SetValues(batch, sheet, "A1:C1", [["ab", unrelated, hit]]).Success);
        var result = await _fixture.SendForFailureAsync("rangeedit.replace", new
        {
            sheetName = sheet,
            rangeAddress = "A1:C1",
            findValue = "a?",
            replaceValue = "bird",
            replaceOptions = new { replaceAll = true }
        });
        Assert.Equal("InvalidInput", result.ErrorCategory);
        Assert.Equal<object?>(["ab", unrelated, hit], Assert.Single(_commands.GetValues(batch, sheet, "A1:C1").Values));
    }

    [Fact]
    public void Replace_ReachesLiteralLimitWithoutDroppingLastCharacter()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:B1", [["x!", "x"]]).Success);
        string replacement = new('y', 32765);
        var result = _commands.Replace(batch, sheet, "A1", "x", replacement, new ReplaceOptions { ReplaceAll = true });
        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal<object?>([replacement + "!", "x"], Assert.Single(_commands.GetValues(batch, sheet, "A1:B1").Values));
    }

    [Fact]
    public void Find_DefaultLimit_ReturnsOnlyTenOfTwentyFiveMatches()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        List<List<object?>> values = Enumerable.Range(0, 26)
            .Select(index => new List<object?> { index < 25 ? "Apple" : "Banana" })
            .ToList();
        var setResult = _commands.SetValues(batch, sheetName, "A1:A26", values);
        Assert.True(setResult.Success, setResult.ErrorMessage);

        var result = _commands.Find(batch, sheetName, "A1:A26", "Apple", new FindOptions
        {
            MatchEntireCell = true
        });

        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal(10, result.MatchingCells.Count);
        AssertFindCoverage(result, 25, 10);
        AssertReturnedAppleCells(result, 25);
    }

    [Fact]
    public void Find_OmittedOptionsUsesDefaultSearchSettings()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetFormulas(batch, sheetName, "A1:A2",
            [["=1+1"], ["=3"]]).Success);

        var result = _commands.Find(batch, sheetName, "A1:A2", "2");

        AssertFindCoverage(result, totalCount: 1, returnedCount: 1);
        var match = Assert.Single(result.MatchingCells);
        Assert.Equal("$A$1", match.Address);
        Assert.Equal(1, match.Row);
        Assert.Equal(1, match.Column);
        Assert.Equal(2, match.Value);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(10)]
    [InlineData(11)]
    [InlineData(25)]
    public void Find_OmittedLimit_ReturnsExactCoverage(int matchCount)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        var rangeAddress = $"A1:A{matchCount + 1}";
        List<List<object?>> values = Enumerable.Range(0, matchCount + 1)
            .Select(index => new List<object?> { index < matchCount ? "Apple" : "Banana" })
            .ToList();
        Assert.True(_commands.SetValues(batch, sheetName, rangeAddress, values).Success);

        var response = _fixture.Send("rangeedit.find", new
        {
            sheetName,
            rangeAddress,
            searchValue = "Apple",
            findOptions = new FindOptions { MatchEntireCell = true }
        });

        using var document = JsonDocument.Parse(response.Result!);
        var root = document.RootElement;
        var returnedCount = Math.Min(matchCount, 10);
        Assert.True(root.GetProperty("success").GetBoolean());
        Assert.Equal(matchCount, root.GetProperty("totalCount").GetInt64());
        Assert.Equal(returnedCount, root.GetProperty("returnedCount").GetInt32());
        Assert.Equal(matchCount > returnedCount, root.GetProperty("truncated").GetBoolean());
        Assert.Equal(returnedCount, root.GetProperty("matchingCells").GetArrayLength());
        var result = ServiceCommandProxy.DeserializeResult<RangeFindResult>(response.Result!);
        AssertFindCoverage(result, matchCount, returnedCount);
        AssertReturnedAppleCells(result, matchCount);
    }

    [Theory]
    [InlineData(1, 1)]
    [InlineData(5, 5)]
    [InlineData(25, 25)]
    [InlineData(26, 25)]
    [InlineData(1001, 25)]
    [InlineData(int.MaxValue, 25)]
    public void Find_ExplicitLimit_ReturnsRequestedCoverage(int maxMatches, int returnedCount)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        List<List<object?>> values = Enumerable.Range(0, 26)
            .Select(index => new List<object?> { index < 25 ? "Apple" : "Banana" })
            .ToList();
        Assert.True(_commands.SetValues(batch, sheetName, "A1:A26", values).Success);

        var result = _commands.Find(
            batch, sheetName, "A1:A26", "Apple",
            new FindOptions { MatchEntireCell = true }, maxMatches);

        AssertFindCoverage(result, 25, returnedCount);
        AssertReturnedAppleCells(result, 25);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(int.MinValue)]
    public void Find_NonpositiveLimit_ReportsInvalidInput(int maxMatches)
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        var exception = Assert.Throws<ArgumentOutOfRangeException>(() =>
            _commands.Find(_fixture.BatchToken, sheetName, "A1", "Apple", new FindOptions(), maxMatches));

        Assert.Contains("maxMatches", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("1.5")]
    [InlineData("2147483648")]
    public async Task Find_NonIntegerOrOverflowLimit_ReportsInvalidInput(string maxMatchesJson)
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        var response = await _fixture.SendForFailureAsync("rangeedit.find", new
        {
            sheetName,
            rangeAddress = "A1",
            searchValue = "Apple",
            findOptions = new FindOptions(),
            maxMatches = JsonSerializer.Deserialize<JsonElement>(maxMatchesJson)
        });

        Assert.False(response.Success);
        Assert.Contains("maxMatches", response.ErrorMessage, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(false, false, 3)]
    [InlineData(true, false, 2)]
    [InlineData(false, true, 2)]
    [InlineData(true, true, 1)]
    public void Find_LimitedSearch_PreservesCaseAndWholeCellMatching(
        bool matchCase, bool matchEntireCell, int totalCount)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheetName, "A1:A4",
            [["Apple"], ["apple"], ["Apple pie"], ["Banana"]]).Success);

        var result = _commands.Find(batch, sheetName, "A1:A4", "Apple", new FindOptions
        {
            MatchCase = matchCase,
            MatchEntireCell = matchEntireCell
        }, maxMatches: 1);

        AssertFindCoverage(result, totalCount, 1);
        var cell = Assert.Single(result.MatchingCells);
        Assert.InRange(cell.Row, 1, 3);
        Assert.Equal(1, cell.Column);
        Assert.Equal($"$A${cell.Row}", cell.Address);
        var sourceValues = new[] { "Apple", "apple", "Apple pie" };
        var actual = Assert.IsType<string>(cell.Value);
        Assert.Equal(sourceValues[cell.Row - 1], actual);
        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        Assert.True(matchEntireCell
            ? actual.Equals("Apple", comparison)
            : actual.Contains("Apple", comparison));
    }

    [Theory]
    [InlineData(true, false, "=1+1", 1)]
    [InlineData(true, true, "=1+1", 1)]
    [InlineData(false, true, "2", 2)]
    [InlineData(true, true, "2", 2)]
    public void Find_LimitedSearch_PreservesFormulaAndValueSelection(
        bool searchFormulas, bool searchValues, string searchValue, int totalCount)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetFormulas(batch, sheetName, "A1:A2",
            [["=1+1"], ["=2"]]).Success);

        var result = _commands.Find(batch, sheetName, "A1:A2", searchValue, new FindOptions
        {
            SearchFormulas = searchFormulas,
            SearchValues = searchValues,
            MatchEntireCell = true
        }, maxMatches: 1);

        AssertFindCoverage(result, totalCount, 1);
        var cell = Assert.Single(result.MatchingCells);
        Assert.InRange(cell.Row, 1, 2);
        Assert.Equal(1, cell.Column);
        Assert.Equal($"$A${cell.Row}", cell.Address);
        Assert.Equal(2, cell.Value);
        if (searchValue == "=1+1")
        {
            Assert.Equal(1, cell.Row);
        }
    }

    [Fact]
    public void Find_DefaultSources_DeduplicatesFormulaAndValueMatchesBeforeApplyingPreviewLimit()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        var setup = _commands.SetFormulas(batch, sheetName, "A1:A3", [["=1+1"], ["=2"], ["=2*2"]]);
        Assert.True(setup.Success, setup.ErrorMessage);

        var preview = _commands.Find(batch, sheetName, "A1:A3", "2", maxMatches: 2);
        AssertFindCoverage(preview, 3, 2);
        Assert.Equal(["$A$1", "$A$2"], preview.MatchingCells.Select(cell => cell.Address).Order());

        var complete = _commands.Find(batch, sheetName, "A1:A3", "2");
        AssertFindCoverage(complete, 3, 3);
        Assert.Equal("$A$3", complete.MatchingCells[2].Address);
        Assert.Equal(4, complete.MatchingCells[2].Value);
    }

    private static void AssertFindCoverage(RangeFindResult result, long totalCount, int returnedCount)
    {
        Assert.True(result.Success, result.ErrorMessage);
        Assert.True(string.IsNullOrEmpty(result.ErrorMessage));
        Assert.Equal(totalCount, result.TotalCount);
        Assert.Equal(returnedCount, result.ReturnedCount);
        Assert.Equal(returnedCount, result.MatchingCells.Count);
        Assert.Equal(totalCount > returnedCount, result.Truncated);
        Assert.Equal(returnedCount, result.MatchingCells.Select(cell => cell.Address).Distinct().Count());
    }

    private static void AssertReturnedAppleCells(RangeFindResult result, int matchCount)
    {
        Assert.All(result.MatchingCells, cell =>
        {
            Assert.InRange(cell.Row, 1, matchCount);
            Assert.Equal(1, cell.Column);
            Assert.Equal($"$A${cell.Row}", cell.Address);
            Assert.Equal("Apple", cell.Value);
        });
    }

    [Fact]
    public void Find_FindsMatchingCells()
    {
        // Arrange
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);

        Assert.True(_commands.SetValues(batch, sheetName, "A1:C2",
        [
            ["Apple", "Banana", "Apple"],
            ["Cherry", "Apple", "Banana"]
        ]).Success);

        // Act
        var result = _commands.Find(batch, sheetName, "A1:C2", "Apple", new FindOptions
        {
            MatchCase = false,
            MatchEntireCell = true
        });

        // Assert
        Assert.True(result.Success);
        Assert.Equal(3, result.MatchingCells.Count); // Should find 3 "Apple" cells
        AssertFindCoverage(result, 3, 3);
        var matches = result.MatchingCells.OrderBy(cell => cell.Row).ThenBy(cell => cell.Column).ToArray();
        Assert.Equal(["$A$1", "$C$1", "$B$2"], matches.Select(cell => cell.Address));
        Assert.Equal([1, 1, 2], matches.Select(cell => cell.Row));
        Assert.Equal([1, 3, 2], matches.Select(cell => cell.Column));
        Assert.All(matches, cell => Assert.Equal("Apple", cell.Value));
    }

    [Theory]
    [InlineData("A1", true, "bird bird")]
    [InlineData("A1", false, "bird cat")]
    [InlineData("C1", true, "CAT cat")]
    [InlineData("C1", false, "CAT cat")]
    public void Replace_SingleCellNeverTouchesNeighbors(string address, bool replaceAll, string expected)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:C1", [["CAT cat", "cat", "dog"]]).Success);
        Assert.True(_commands.SetFormulas(batch, sheet, "D1", [["=\"cat\""]]).Success);

        var replaced = _commands.Replace(batch, sheet, address, "cat", "bird", new ReplaceOptions
        {
            ReplaceAll = replaceAll
        });

        Assert.True(replaced.Success, replaced.ErrorMessage);
        var read = _commands.GetFormulas(batch, sheet, "A1:D1");
        Assert.True(read.Success, read.ErrorMessage);
        Assert.Equal([expected, "cat", "dog", "cat"], Assert.Single(read.Values));
        Assert.Equal("=\"cat\"", Assert.Single(read.Formulas)[3]);
    }

    [Theory]
    [InlineData("A1", 1)]
    [InlineData("B1", 0)]
    [InlineData("C2", 1)]
    [InlineData("C1", 0)]
    public void Find_SingleCellExcludesNeighboringMatches(string address, int expected)
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheet, "A1:C2",
            [["cat", "other", "other"], ["cat", "cat", "cat"]]).Success);
        var result = _commands.Find(batch, sheet, address, "cat", new FindOptions { MatchEntireCell = true });

        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal(expected, result.TotalCount);
        if (expected == 0)
            Assert.Empty(result.MatchingCells);
        else
            Assert.Equal(address, Assert.Single(result.MatchingCells).Address.Replace("$", "", StringComparison.Ordinal));
    }

    [Fact]
    public void Replace_ReplacesAllOccurrences()
    {
        // Arrange
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);

        Assert.True(_commands.SetValues(batch, sheetName, "A1:A3",
        [
            ["cat"],
            ["dog"],
            ["cat"]
        ]).Success);
        Assert.True(_commands.SetValues(batch, sheetName, "B1", [["cat"]]).Success);

        // Act
        var replaced = _commands.Replace(batch, sheetName, "A1:A3", "cat", "bird", new ReplaceOptions
        {
            ReplaceAll = true
        });
        Assert.True(replaced.Success, replaced.ErrorMessage);

        // Assert - void method throws on failure, succeeds silently
        var readResult = _commands.GetValues(batch, sheetName, "A1:B3");
        Assert.True(readResult.Success, readResult.ErrorMessage);
        Assert.Equal(3, readResult.RowCount);
        Assert.Equal(2, readResult.ColumnCount);
        Assert.Collection(readResult.Values,
            row => Assert.Equal(["bird", "cat"], row),
            row => Assert.Equal(["dog", null], row),
            row => Assert.Equal(["bird", null], row));
    }

    // === SORT OPERATIONS TESTS ===

    [Fact]
    public void Sort_SortsRangeByColumn()
    {
        // Arrange
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);

        Assert.True(_commands.SetValues(batch, sheetName, "A1:B4",
        [
            ["Name", "Age"],
            ["Charlie", 30],
            ["Alice", 25],
            ["Bob", 35]
        ]).Success);
        Assert.True(_commands.SetValues(batch, sheetName, "C1", [["Untouched"]]).Success);

        // Act - Sort by first column (Name) ascending
        var sorted = _commands.Sort(batch, sheetName, "A1:B4",
        [
            new() { ColumnIndex = 1, Ascending = true }
        ], hasHeaders: true);
        Assert.True(sorted.Success, sorted.ErrorMessage);

        // Assert - void method throws on failure, succeeds silently
        var readResult = _commands.GetValues(batch, sheetName, "A1:C4");
        Assert.True(readResult.Success, readResult.ErrorMessage);
        Assert.Collection(readResult.Values,
            row => Assert.Equal(["Name", "Age", "Untouched"], row),
            row => AssertPersonRow(row, "Alice", 25),
            row => AssertPersonRow(row, "Bob", 35),
            row => AssertPersonRow(row, "Charlie", 30));
    }

    [Theory]
    [InlineData("A1:B3", 0, "between 1 and 2")]
    [InlineData("A1:B3", 3, "between 1 and 2")]
    [InlineData("A1:B3,D1:E3", 1, "one rectangular range")]
    public async Task Sort_RejectsKeysAndScopesOutsideTheRectangle(string rangeAddress, int columnIndex, string message)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        Assert.True(_commands.SetValues(batch, sheetName, "A1:E3",
            [["name", "rank", "outside", "other", "score"], ["Z", 2, 9, "B", 8], ["A", 1, 7, "C", 6]]).Success);
        var read = new { sheetName, rangeAddress = "A1:E3" };
        var before = _fixture.Send("range.get-values", read);
        Assert.True(before.Success, before.ErrorMessage);
        var failure = await _fixture.SendForFailureAsync("rangeedit.sort", new
        {
            sheetName,
            rangeAddress,
            sortColumns = new[] { new { columnIndex, ascending = true } }
        });
        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains(message, failure.ErrorMessage, StringComparison.Ordinal);
        var after = _fixture.Send("range.get-values", read);
        Assert.True(after.Success, after.ErrorMessage);
        Assert.Equal(before.Result, after.Result);
    }

    private static void AssertPersonRow(List<object?> row, string name, double age)
    {
        Assert.Equal(3, row.Count);
        Assert.Equal(name, row[0]);
        Assert.Equal(age, Convert.ToDouble(row[1], System.Globalization.CultureInfo.InvariantCulture));
        Assert.Null(row[2]);
    }
}
