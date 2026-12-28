using System.Text.Json;
using Sbroenne.ExcelMcp.Core.Commands.Range;
using Xunit;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("Feature", "Range")]
[Trait("RequiresExcel", "true")]
public sealed class PersistentServiceRangePatchTests(PersistentServiceWorkbookFixture fixture)
    : PersistentServiceWorkbookTestBase(fixture), IClassFixture<PersistentServiceWorkbookFixture>
{
    [Fact]
    public void ConflictPreventsEarlierWriteAndSuccessfulPatchPreservesManualException()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        RequireSuccess(_commands.SetFormulas(_fixture.BatchToken, sheetName, "A1:A3", [["=1"], [42], ["=3"]]));

        var conflict = SendPatch(sheetName, "=99");
        Assert.False(conflict.GetProperty("success").GetBoolean());
        Assert.Equal("A3", conflict.GetProperty("conflictAddresses")[0].GetString());
        Assert.Empty(conflict.GetProperty("confirmedAddresses").EnumerateArray());
        Assert.Equal("=1", RequireSuccess(_commands.GetFormulas(_fixture.BatchToken, sheetName, "A1")).Formulas[0][0]);

        var applied = SendPatch(sheetName, "=3");
        Assert.True(applied.GetProperty("success").GetBoolean(), applied.ToString());
        Assert.Equal(["A1", "A3"], applied.GetProperty("confirmedAddresses").EnumerateArray().Select(cell => cell.GetString()));
        var result = RequireSuccess(_commands.GetFormulas(_fixture.BatchToken, sheetName, "A1:A3"));
        Assert.Equal("=2", result.Formulas[0][0]);
        RangeReadAssertions.Number(42, result.Values[1][0]);
        Assert.Equal("00123", result.Values[2][0]);
        Assert.True(string.IsNullOrEmpty(result.Formulas[2][0]));
    }

    [Fact]
    public void Patch_ExistingFormulaInTextFormatCanGuardANeighbourWithoutRewritingIt()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetFormulas(batch, sheetName, "A1", [["=1"]]));
        RequireSuccess(_commands.SetNumberFormat(batch, sheetName, "A1", "@"));
        Assert.Equal("=1", RequireSuccess(_commands.GetFormulas(batch, sheetName, "A1")).Formulas[0][0]);
        using var options = JsonDocument.Parse("""
            {"edits":[
              {"address":"A1","expected":{"formula":"=1"},"replacement":{"formula":"=1"}},
              {"address":"B1","expected":{"value":null},"replacement":{"value":7}}
            ]}
            """);
        var response = _fixture.Send("range.patch-cells", new { sheetName, patchOptions = options.RootElement });
        using var result = JsonDocument.Parse(response.Result!);
        Assert.True(result.RootElement.GetProperty("success").GetBoolean(), response.Result);
        Assert.Equal(["A1", "B1"], result.RootElement.GetProperty("confirmedAddresses").EnumerateArray().Select(c => c.GetString()));
        Assert.Equal("B1", Assert.Single(result.RootElement.GetProperty("writeReturnedAddresses").EnumerateArray()).GetString());
        var read = RequireSuccess(_commands.GetFormulas(batch, sheetName, "A1:B1"));
        Assert.Equal("=1", read.Formulas[0][0]);
        RangeReadAssertions.Number(7, read.Values[0][1]);
    }

    [Fact]
    public async Task Patch_TextFormattedFormulaDestinationStopsBeforeEarlierEdits()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetNumberFormat(batch, sheetName, "B2", "@"));
        using var options = JsonDocument.Parse("""
            {"edits":[
              {"address":"A2","expected":{"value":null},"replacement":{"value":7}},
              {"address":"B2","expected":{"value":null},"replacement":{"formula":"=1+1"}}
            ]}
            """);
        var failure = await _fixture.SendForFailureAsync("range.patch-cells", new { sheetName, patchOptions = options.RootElement });
        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains("B2", failure.ErrorMessage, StringComparison.Ordinal);
        Assert.All(Assert.Single(RequireSuccess(_commands.GetValues(batch, sheetName, "A2:B2")).Values), Assert.Null);
    }

    [Fact]
    public void Patch_AcceptsExcelRecasingOnlyForReplacementAndKeepsLiterals()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetValues(batch, sheetName, "A1:A2", [[2], [3]]));
        using var options = JsonDocument.Parse("""
            {"edits":[
              {"address":"B1","expected":{"value":null},"replacement":{"formula":"=sum(a1:a2)"}},
              {"address":"C1","expected":{"value":null},"replacement":{"formula":"=if(b1=5,\"aB\",\"AB\")"}}
            ]}
            """);
        var response = _fixture.Send("range.patch-cells", new { sheetName, patchOptions = options.RootElement });
        using var result = JsonDocument.Parse(response.Result!);
        Assert.True(result.RootElement.GetProperty("success").GetBoolean(), response.Result);
        Assert.Equal(["B1", "C1"], result.RootElement.GetProperty("confirmedAddresses").EnumerateArray().Select(c => c.GetString()));
        var read = RequireSuccess(_commands.GetFormulas(batch, sheetName, "B1:C1"));
        Assert.Equal("=SUM(A1:A2)", read.Formulas[0][0]);
        RangeReadAssertions.Number(5, read.Values[0][0]);
        Assert.Equal("aB", read.Values[0][1]);

        using var stale = JsonDocument.Parse("""
            {"edits":[{"address":"B1","expected":{"formula":"=sum(a1:a2)"},"replacement":{"value":0}}]}
            """);
        var conflict = _fixture.Send("range.patch-cells", new { sheetName, patchOptions = stale.RootElement });
        using var conflictResult = JsonDocument.Parse(conflict.Result!);
        Assert.Equal("B1", Assert.Single(conflictResult.RootElement.GetProperty("conflictAddresses").EnumerateArray()).GetString());
        Assert.Equal("=SUM(A1:A2)", RequireSuccess(_commands.GetFormulas(batch, sheetName, "B1")).Formulas[0][0]);
    }

    [Fact]
    public void LiteralFormulaTextAndBlankAreDistinctFromFormulaAndZero()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        RequireSuccess(_commands.SetValues(_fixture.BatchToken, sheetName, "B2:B4", [[false], [0], ["'=1"]]));

        using var options = JsonDocument.Parse("""
            {"edits":[
              {"address":"B2","expected":{"value":false},"replacement":{"value":true}},
              {"address":"B3","expected":{"value":0},"replacement":{"value":null}},
              {"address":"B4","expected":{"value":"=1"},"replacement":{"value":"=2"}}
            ]}
            """);
        var result = _fixture.Send("range.patch-cells", new
        {
            sheetName,
            patchOptions = options.RootElement
        });

        using var json = JsonDocument.Parse(result.Result!);
        Assert.True(json.RootElement.GetProperty("success").GetBoolean(), result.Result);
        var readback = RequireSuccess(_commands.GetFormulas(_fixture.BatchToken, sheetName, "B2:B4"));
        Assert.Equal(true, readback.Values[0][0]);
        Assert.Null(readback.Values[1][0]);
        Assert.Equal("=2", readback.Values[2][0]);
        Assert.True(string.IsNullOrEmpty(readback.Formulas[2][0]));
    }

    [Theory]
    [InlineData("1e-400", "7", 0d)]
    [InlineData("0", "-1e-400", 0d)]
    [InlineData("0", "1e-308", 0d)]
    [InlineData("9007199254740993", "7", 9007199254740992d)]
    public async Task UnrepresentablePatchNumberRejectsWholeRequestBeforeWrite(
        string expected, string replacement, double original)
    {
        var batch = _fixture.BatchToken;
        string sheetName = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetValues(batch, sheetName, "A1:B1", [[42, original]]));
        using var options = JsonDocument.Parse($$$"""
            {"edits":[
              {"address":"A1","expected":{"value":42},"replacement":{"value":43}},
              {"address":"B1","expected":{"value":{{{expected}}}},"replacement":{"value":{{{replacement}}}}}
            ]}
            """);
        var response = await _fixture.SendForFailureAsync("range.patch-cells", new { sheetName, patchOptions = options.RootElement });
        Assert.Equal("InvalidInput", response.ErrorCategory);
        var row = Assert.Single(RequireSuccess(_commands.GetValues(batch, sheetName, "A1:B1")).Values);
        RangeReadAssertions.Number(42, row[0]);
        RangeReadAssertions.Number(original, row[1]);
    }

    [Fact]
    public void ScalarReplacementConfirmsExcelImplicitIntersectionWithoutChangingAdjacentCells()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        bool supportsFormula2 = _fixture.ExecuteRawVerification((context, _) => context.Capabilities.SupportsFormula2);
        RequireSuccess(_commands.SetValues(batch, sheetName, "A1:A4", [[1], [4], [9], [16]]));
        RequireSuccess(_commands.SetValues(batch, sheetName, "B3", [[91]]));

        using var options = JsonDocument.Parse("""
            {"edits":[
              {"address":"B2","expected":{"value":null},"replacement":{"formula":"=SQRT(A1:A4)"}},
              {"address":"C2","expected":{"value":null},"replacement":{"value":17}}
            ]}
            """);
        var response = _fixture.Send("range.patch-cells", new { sheetName, patchOptions = options.RootElement });
        Assert.NotNull(response.Result);
        using var result = JsonDocument.Parse(response.Result);
        Assert.True(result.RootElement.GetProperty("success").GetBoolean(), response.Result);
        Assert.Equal(["B2", "C2"], result.RootElement.GetProperty("confirmedAddresses").EnumerateArray().Select(cell => cell.GetString()));

        var readback = RequireSuccess(_commands.GetFormulas(batch, sheetName, "B2:C3"));
        Assert.Equal(supportsFormula2 ? "=SQRT(@A1:A4)" : "=SQRT(A1:A4)", readback.Formulas[0][0]);
        RangeReadAssertions.Number(2, readback.Values[0][0]);
        RangeReadAssertions.Number(17, readback.Values[0][1]);
        RangeReadAssertions.Number(91, readback.Values[1][0]);
        Assert.Null(readback.Values[1][1]);
    }

    [Fact]
    public async Task OversizedLiteralIsRejectedBeforeAnyPatchWrite()
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        var edits = new[]
        {
            new { address = "A1", expected = new { value = (string?)null }, replacement = new { value = "First" } },
            new { address = "B1", expected = new { value = (string?)null }, replacement = new { value = new string('x', 32767) } }
        };
        var result = await _fixture.SendForFailureAsync("range.patch-cells", new { sheetName, patchOptions = new { edits } });
        Assert.Equal("InvalidInput", result.ErrorCategory);
        Assert.All(RequireSuccess(_commands.GetValues(batch, sheetName, "A1:B1")).Values[0], value => Assert.Null(value));
    }

    [Fact]
    public async Task LaterInvalidFormulaReportsEarlierNativeWriteAndLeavesNextCellUnchanged()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        RequireSuccess(_commands.SetValues(_fixture.BatchToken, sheetName, "C1:C3", [[1], [2], [3]]));
        using var options = JsonDocument.Parse("""
            {"edits":[
              {"address":"C1","expected":{"value":1},"replacement":{"value":11}},
              {"address":"C2","expected":{"value":2},"replacement":{"formula":"=SUM("}},
              {"address":"C3","expected":{"value":3},"replacement":{"value":33}}
            ]}
            """);
        var response = await _fixture.SendForFailureAsync("range.patch-cells", new { sheetName, patchOptions = options.RootElement });
        using var state = JsonDocument.Parse(response.PartialState!);
        Assert.Equal("unknown", state.RootElement.GetProperty("outcome").GetString());
        Assert.Equal("C2", state.RootElement.GetProperty("unconfirmedAddress").GetString());
        Assert.Equal("C1", state.RootElement.GetProperty("confirmedAddresses")[0].GetString());
        var values = RequireSuccess(_commands.GetValues(_fixture.BatchToken, sheetName, "C1:C3"));
        RangeReadAssertions.Number(11, values.Values[0][0]);
        RangeReadAssertions.Number(3, values.Values[2][0]);
    }

    [Fact]
    public async Task TableTargetStopsPatchBeforeTouchingOrdinaryCell()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        RequireSuccess(_commands.SetValues(_fixture.BatchToken, sheetName, "A1:A3", [["Qty"], [2], [3]]));
        RequireSuccess(_commands.SetValues(_fixture.BatchToken, sheetName, "C1", [[1]]));
        _fixture.Send("table.create", new { sheetName, tableName = "PatchGuardTable", rangeAddress = "A1:A3" });
        using var options = JsonDocument.Parse("""
            {"edits":[
              {"address":"C1","expected":{"value":1},"replacement":{"value":11}},
              {"address":"A2","expected":{"value":2},"replacement":{"formula":"=20"}}
            ]}
            """);
        var response = await _fixture.SendForFailureAsync("range.patch-cells", new { sheetName, patchOptions = options.RootElement });
        Assert.Contains("A2", response.ErrorMessage, StringComparison.Ordinal);
        RangeReadAssertions.Number(1, RequireSuccess(_commands.GetValues(_fixture.BatchToken, sheetName, "C1")).Values[0][0]);
        RangeReadAssertions.Number(3, RequireSuccess(_commands.GetValues(_fixture.BatchToken, sheetName, "A3")).Values[0][0]);
    }

    [Theory]
    [InlineData("range.preview-patch")]
    [InlineData("range.patch-cells")]
    public async Task Patch_RejectsAddressWithTrailingLineFeedBeforeAnyWrite(string command)
    {
        var batch = _fixture.BatchToken;
        var sheetName = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetValues(batch, sheetName, "A1:B1", [[1, 2]]));
        var failure = await _fixture.SendForFailureAsync(command, new
        {
            sheetName,
            patchOptions = new
            {
                edits = new[]
                {
                    new { address = "A1", expected = new { value = 1 }, replacement = new { value = 8 } },
                    new { address = "B1\n", expected = new { value = 2 }, replacement = new { value = 9 } }
                }
            }
        });
        Assert.Equal("InvalidInput", failure.ErrorCategory);
        Assert.Contains("A1 cell address", failure.ErrorMessage, StringComparison.Ordinal);
        var row = Assert.Single(RequireSuccess(_commands.GetValues(batch, sheetName, "A1:B1")).Values);
        RangeReadAssertions.Number(1, row[0]);
        RangeReadAssertions.Number(2, row[1]);
    }

    [Fact]
    public void PreviewChecksEveryExpectationWithoutWritingAndApplyRechecksAfterAnotherEdit()
    {
        var batch = _fixture.BatchToken;
        var sheet = _fixture.CreateTestSheet(batch);
        RequireSuccess(_commands.SetValues(batch, sheet, "A1:A2", [[1], [2]]));
        var args = new
        {
            sheetName = sheet,
            patchOptions = new
            {
                edits = new[]
                {
                    new { address = "$A$1", expected = new { value = 1 }, replacement = new { value = 8 } },
                    new { address = "A2", expected = new { value = 2 }, replacement = new { value = 2 } }
                }
            }
        };
        using var valid = JsonDocument.Parse(_fixture.Send("range.preview-patch", args).Result!);
        Assert.True(valid.RootElement.GetProperty("success").GetBoolean());
        Assert.True(valid.RootElement.GetProperty("canApply").GetBoolean());
        Assert.Equal(2, valid.RootElement.GetProperty("checkedCount").GetInt32());
        Assert.Equal("A1", Assert.Single(valid.RootElement.GetProperty("wouldWriteAddresses").EnumerateArray()).GetString());
        Assert.Empty(valid.RootElement.GetProperty("conflictAddresses").EnumerateArray());
        RangeReadAssertions.Number(1, RequireSuccess(_commands.GetValues(batch, sheet, "A1")).Values[0][0]);
        RequireSuccess(_commands.SetValues(batch, sheet, "A2", [[7]], overwritePolicy: OverwritePolicy.Allow));
        using var stale = JsonDocument.Parse(_fixture.Send("range.preview-patch", args).Result!);
        Assert.False(stale.RootElement.GetProperty("canApply").GetBoolean());
        Assert.Empty(stale.RootElement.GetProperty("wouldWriteAddresses").EnumerateArray());
        Assert.Equal("A2", Assert.Single(stale.RootElement.GetProperty("conflictAddresses").EnumerateArray()).GetString());
        using var attempt = JsonDocument.Parse(_fixture.Send("range.patch-cells", args).Result!);
        Assert.False(attempt.RootElement.GetProperty("success").GetBoolean());
        Assert.Equal("A2", attempt.RootElement.GetProperty("conflictAddresses")[0].GetString());
        var values = RequireSuccess(_commands.GetValues(batch, sheet, "A1:A2"));
        RangeReadAssertions.Number(1, values.Values[0][0]);
        RangeReadAssertions.Number(7, values.Values[1][0]);
    }

    private JsonElement SendPatch(string sheetName, string expected)
    {
        var response = _fixture.Send("range.patch-cells", new
        {
            sheetName,
            patchOptions = new
            {
                edits = new object[]
                {
                    new { address = "A1", expected = new { formula = "=1" }, replacement = new { formula = "=2" } },
                    new { address = "$A$3", expected = new { formula = expected }, replacement = new { value = "00123" } }
                }
            }
        });
        Assert.NotNull(response.Result);
        using var json = JsonDocument.Parse(response.Result);
        return json.RootElement.Clone();
    }
}
