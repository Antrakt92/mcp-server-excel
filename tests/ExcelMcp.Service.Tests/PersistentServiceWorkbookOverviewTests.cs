using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("Feature", "Workbook")]
[Trait("RequiresExcel", "true")]
public sealed class PersistentServiceWorkbookOverviewTests(
    PersistentServiceWorkbookFixture fixture) :
    PersistentServiceWorkbookTestBase(fixture),
    IClassFixture<PersistentServiceWorkbookFixture>
{
    [Fact]
    public void Inspect_ReturnsBoundedMetadataAndPreview()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        var tableName = $"OverviewTable_{Guid.NewGuid():N}";
        var definedName = $"OverviewName_{Guid.NewGuid():N}";
        var secondDefinedName = $"OverviewName_{Guid.NewGuid():N}";
        Assert.True(_commands.SetValues(_fixture.BatchToken, sheetName, "A1:C3",
        [
            [1, "a preview value longer than the limit", "ignored"],
            ["second row", "value", "ignored"],
            ["third row", "value", "ignored"]
        ]).Success);
        Assert.True(_commands.SetFormulas(_fixture.BatchToken, sheetName, "A1", [["=40+2"]],
            overwritePolicy: Sbroenne.ExcelMcp.Core.Commands.Range.OverwritePolicy.Allow).Success);
        Assert.True(_commands.SetValues(_fixture.BatchToken, sheetName, "D1:E2",
        [
            ["Header A", "Header B"],
            [1, 2]
        ]).Success);
        Assert.True(_commands.SetValues(_fixture.BatchToken, sheetName, "XFD1048576", [["far edge"]]).Success);
        _fixture.Send("table.create", new
        {
            sheetName,
            tableName,
            rangeAddress = "D1:E2",
            hasHeaders = true
        });
        _fixture.Send("namedrange.create", new
        {
            name = definedName,
            reference = $"'{sheetName}'!$A$1"
        });
        _fixture.Send("namedrange.create", new
        {
            name = secondDefinedName,
            reference = $"'{sheetName}'!$B$1"
        });
        _fixture.RegisterNamedRangeForCleanup(definedName);
        _fixture.RegisterNamedRangeForCleanup(secondDefinedName);
        _fixture.ExecuteRawVerification((context, _) =>
        {
            Excel.Worksheet? sheet = null;
            try
            {
                sheet = ComUtilities.FindSheet(context.Book, sheetName);
                Assert.NotNull(sheet);
                sheet.Visible = Excel.XlSheetVisibility.xlSheetHidden;
            }
            finally
            {
                ComUtilities.Release(ref sheet);
            }
        });
        var beforeView = ReadViewState();

        var response = _fixture.Send("workbook.inspect", new
        {
            sheetName,
            includePreview = true,
            maxItems = 1,
            maxPreviewRows = 1,
            maxPreviewColumns = 2,
            maxCellCharacters = 8,
            maxPreviewCharacters = 20
        });

        using var result = JsonDocument.Parse(response.Result!);
        var root = result.RootElement;
        Assert.True(root.GetProperty("success").GetBoolean());
        Assert.False(root.TryGetProperty("inventory", out _));

        var sheets = root.GetProperty("sheets");
        Assert.Equal(1, sheets.GetProperty("count").GetInt32());
        Assert.Single(sheets.GetProperty("items").EnumerateArray());
        Assert.Equal(sheetName, sheets.GetProperty("items")[0].GetProperty("name").GetString());
        Assert.Equal("Hidden", sheets.GetProperty("items")[0].GetProperty("visibility").GetString());
        Assert.Equal(0, sheets.GetProperty("omittedCount").GetInt32());
        Assert.Equal(1_048_576, sheets.GetProperty("items")[0].GetProperty("usedRowCount").GetInt32());
        Assert.Equal(16_384, sheets.GetProperty("items")[0].GetProperty("usedColumnCount").GetInt32());

        var tables = root.GetProperty("tables");
        Assert.Equal(1, tables.GetProperty("count").GetInt32());
        Assert.Equal(tableName, tables.GetProperty("items")[0].GetProperty("name").GetString());
        Assert.Equal("$D$1:$E$2", tables.GetProperty("items")[0].GetProperty("rangeAddress").GetString());
        var returnedNames = root.GetProperty("definedNames").GetProperty("items")
            .EnumerateArray().Select(name => name.GetProperty("name").GetString()).ToArray();
        Assert.Contains(returnedNames, name => name == definedName || name == secondDefinedName);
        Assert.Equal(2, root.GetProperty("definedNames").GetProperty("count").GetInt32());
        Assert.Equal(1, root.GetProperty("definedNames").GetProperty("omittedCount").GetInt32());

        var preview = root.GetProperty("preview");
        Assert.Equal("$A$1:$B$1", preview.GetProperty("rangeAddress").GetString());
        Assert.Equal(1, preview.GetProperty("rowCount").GetInt32());
        Assert.Equal(2, preview.GetProperty("columnCount").GetInt32());
        Assert.Equal(1_048_575, preview.GetProperty("omittedRowCount").GetInt32());
        Assert.Equal(16_382, preview.GetProperty("omittedColumnCount").GetInt32());
        Assert.Equal(1, preview.GetProperty("values").GetArrayLength());
        Assert.Equal(2, preview.GetProperty("values")[0].GetArrayLength());
        Assert.Equal(1, preview.GetProperty("formulas").GetArrayLength());
        Assert.Equal(2, preview.GetProperty("formulas")[0].GetArrayLength());
        Assert.Equal(42d, preview.GetProperty("values")[0][0].GetDouble());
        Assert.Equal("=40+2", preview.GetProperty("formulas")[0][0].GetString());
        Assert.True(preview.GetProperty("textCharactersReturned").GetInt32() <= 20);
        Assert.True(preview.GetProperty("truncatedTextCellCount").GetInt32() > 0);
        Assert.Equal(beforeView, ReadViewState());
    }

    [Fact]
    public void Inspect_InventorySeparatesWorkbookCountsFromBoundedWorksheetTotals()
    {
        JsonElement Inventory(string? sheetName = null, int maxItems = 100)
        {
            var response = _fixture.Send("workbook.inspect", new
            {
                sheetName,
                maxItems,
                includeInventory = true,
                includeSheets = false,
                includeTables = false,
                includeDefinedNames = false,
                includePreview = false
            });
            using var document = JsonDocument.Parse(response.Result!);
            var root = document.RootElement;
            Assert.True(root.GetProperty("success").GetBoolean());
            foreach (var section in new[] { "sheets", "tables", "definedNames", "preview" })
                Assert.False(root.TryGetProperty(section, out _));
            Assert.DoesNotContain("PrivateInventoryText", response.Result, StringComparison.Ordinal);
            return root.GetProperty("inventory").Clone();
        }

        var baseline = Inventory();
        int initialSheets = baseline.GetProperty("workbookWorksheetCount").GetInt32();
        Assert.True(initialSheets > 0);
        Assert.Equal(0, baseline.GetProperty("workbookQueryCount").GetInt32());
        Assert.Equal(0, baseline.GetProperty("workbookConnectionCount").GetInt32());
        const string queryName = "InventoryLoad";
        _fixture.Send("powerquery.create", new
        {
            queryName,
            mCode = "#table(type table [PrivateInventoryText = text, Units = Int64.Type], {{\"A\", 1}, {\"B\", 2}})",
            loadDestination = "worksheet"
        });
        _fixture.RegisterPowerQueryForCleanup(queryName);
        _fixture.RegisterSheetForCleanup(queryName);
        _fixture.Send("chart.create-from-range", new
        {
            sheetName = queryName,
            sourceRangeAddress = "A1:B3",
            chartType = "ColumnClustered",
            chartName = "InventoryChart"
        });
        var other = _fixture.CreateTestSheet(_fixture.BatchToken);
        _fixture.Send("drawing.add-shape", new
        {
            sheetName = other,
            name = "InventoryShape",
            left = 20d,
            top = 40d,
            width = 60d,
            height = 30d
        });

        var all = Inventory();
        Assert.False(all.TryGetProperty("sheetName", out _));
        Assert.Equal(initialSheets + 2, all.GetProperty("worksheetCount").GetInt32());
        Assert.Equal(initialSheets + 2, all.GetProperty("inspectedWorksheetCount").GetInt32());
        Assert.False(all.GetProperty("truncated").GetBoolean());
        Assert.Equal(1, all.GetProperty("tableCount").GetInt32());
        Assert.Equal(1, all.GetProperty("embeddedChartCount").GetInt32());
        Assert.Equal(2, all.GetProperty("shapeCount").GetInt32());

        var filtered = Inventory(queryName, 1);
        Assert.Equal(queryName, filtered.GetProperty("sheetName").GetString());
        Assert.Equal(1, filtered.GetProperty("worksheetCount").GetInt32());
        Assert.Equal(1, filtered.GetProperty("inspectedWorksheetCount").GetInt32());
        Assert.False(filtered.GetProperty("truncated").GetBoolean());
        Assert.Equal(1, filtered.GetProperty("tableCount").GetInt32());
        Assert.Equal(1, filtered.GetProperty("embeddedChartCount").GetInt32());
        Assert.Equal(1, filtered.GetProperty("shapeCount").GetInt32());

        var limited = Inventory(maxItems: 1);
        Assert.Equal(initialSheets + 2, limited.GetProperty("worksheetCount").GetInt32());
        Assert.Equal(1, limited.GetProperty("inspectedWorksheetCount").GetInt32());
        Assert.True(limited.GetProperty("truncated").GetBoolean());
        using var first = JsonDocument.Parse(_fixture.Send("workbook.inspect", new
        {
            maxItems = 1,
            includeInventory = true,
            includeDefinedNames = false
        }).Result!);
        var firstSheet = first.RootElement.GetProperty("sheets").GetProperty("items")[0].GetProperty("name").GetString();
        Assert.Equal(1, first.RootElement.GetProperty("tables").GetProperty("count").GetInt32());
        foreach (var sample in new[] { limited, first.RootElement.GetProperty("inventory") })
        {
            Assert.Equal(firstSheet == queryName ? 1 : 0, sample.GetProperty("tableCount").GetInt32());
            Assert.Equal(firstSheet == queryName ? 1 : 0, sample.GetProperty("embeddedChartCount").GetInt32());
            Assert.Equal(firstSheet == queryName || firstSheet == other ? 1 : 0, sample.GetProperty("shapeCount").GetInt32());
        }
        foreach (var sample in new[] { all, limited, filtered, Inventory(other) })
        {
            Assert.Equal(initialSheets + 2, sample.GetProperty("workbookWorksheetCount").GetInt32());
            Assert.Equal(1, sample.GetProperty("workbookConnectionCount").GetInt32());
            Assert.Equal(1, sample.GetProperty("workbookQueryCount").GetInt32());
        }
    }

    [Fact]
    public async Task Inspect_RequiresAWorksheetForPreviewAndRejectsUnboundedLimits()
    {
        var missingSheet = await _fixture.SendForFailureAsync("workbook.inspect", new
        {
            includePreview = true
        });
        Assert.Contains("sheetName is required", missingSheet.ErrorMessage, StringComparison.Ordinal);

        var excessiveRows = await _fixture.SendForFailureAsync("workbook.inspect", new
        {
            maxPreviewRows = 11
        });
        Assert.Contains("maxPreviewRows must be between 1 and 10", excessiveRows.ErrorMessage, StringComparison.Ordinal);

        var empty = await _fixture.SendForFailureAsync("workbook.inspect", new
        {
            includeSheets = false,
            includeTables = false,
            includeDefinedNames = false,
            includePreview = false
        });
        Assert.Contains("At least one overview section", empty.ErrorMessage, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(10, 0)]
    [InlineData(11, 1)]
    public void Inspect_ReportsExactPreviewRowLimit(int scopeRows, int expectedOmittedRows)
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        var values = Enumerable.Range(1, scopeRows)
            .Select(value => new List<object?> { value }).ToList();
        Assert.True(_commands.SetValues(_fixture.BatchToken, sheetName,
            $"A1:A{scopeRows}", values).Success);

        var response = _fixture.Send("workbook.inspect", new
        {
            sheetName,
            includeSheets = false,
            includeTables = false,
            includeDefinedNames = false,
            includePreview = true,
            rangeAddress = $"A1:A{scopeRows}",
            maxPreviewRows = 10
        });

        using var result = JsonDocument.Parse(response.Result!);
        Assert.True(result.RootElement.GetProperty("success").GetBoolean());
        var preview = result.RootElement.GetProperty("preview");
        Assert.Equal(10, preview.GetProperty("rowCount").GetInt32());
        Assert.Equal(expectedOmittedRows, preview.GetProperty("omittedRowCount").GetInt32());
        Assert.Equal("$A$1:$A$10", preview.GetProperty("rangeAddress").GetString());
        Assert.Equal(10, preview.GetProperty("values").GetArrayLength());
        for (int row = 0; row < 10; row++)
            Assert.Equal(row + 1, preview.GetProperty("values")[row][0].GetDouble());
    }

    [Fact]
    public void Inspect_HandlesAnEmptySheetAndOnlyReturnsSelectedSections()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        var response = _fixture.Send("workbook.inspect", new
        {
            sheetName,
            includeSheets = true,
            includeTables = false,
            includeDefinedNames = false,
            includePreview = true
        });

        using var result = JsonDocument.Parse(response.Result!);
        var root = result.RootElement;
        Assert.True(root.GetProperty("success").GetBoolean());
        Assert.True(root.TryGetProperty("sheets", out _));
        Assert.False(root.TryGetProperty("tables", out _));
        Assert.False(root.TryGetProperty("definedNames", out _));
        var sheet = Assert.Single(root.GetProperty("sheets").GetProperty("items").EnumerateArray());
        Assert.Equal("$A$1", sheet.GetProperty("usedRangeAddress").GetString());
        var preview = root.GetProperty("preview");
        Assert.Equal("$A$1", preview.GetProperty("rangeAddress").GetString());
        Assert.Equal(1, preview.GetProperty("rowCount").GetInt32());
        Assert.Equal(1, preview.GetProperty("columnCount").GetInt32());
        Assert.Equal(JsonValueKind.Null, preview.GetProperty("values")[0][0].ValueKind);
        Assert.Equal(string.Empty, preview.GetProperty("formulas")[0][0].GetString());
    }

    [Fact]
    public void Inspect_DistinguishesErrorResultsFromMatchingNumericValues()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        Assert.True(_commands.SetValues(_fixture.BatchToken, sheetName, "A2",
            [[-2146826281d]]).Success);
        Assert.True(_commands.SetFormulas(_fixture.BatchToken, sheetName, "A1",
            [["=1/0"]], overwritePolicy: Sbroenne.ExcelMcp.Core.Commands.Range.OverwritePolicy.Allow).Success);

        RequireSuccess(_commands.SetFormulas(_fixture.BatchToken, sheetName, "A3", [["=-2146826281"]]));
        _fixture.ExecuteRawVerification((context, _) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? number = null;
            try
            {
                sheet = ComUtilities.FindSheet(context.Book, sheetName);
                Assert.NotNull(sheet);
                number = sheet.Range["A3"];
                number.NumberFormat = "0;\"#DIV/0!\";0";
                Assert.Equal("#DIV/0!", (string)number.Text);
                Assert.Equal(-2146826281d, Convert.ToDouble((object)number.Value2, System.Globalization.CultureInfo.InvariantCulture));
            }
            finally
            {
                ComUtilities.Release(ref number);
                ComUtilities.Release(ref sheet);
            }
        });

        var response = _fixture.Send("workbook.inspect", new
        {
            sheetName,
            includeSheets = false,
            includeTables = false,
            includeDefinedNames = false,
            includePreview = true,
            rangeAddress = "A1:A3"
        });

        using var result = JsonDocument.Parse(response.Result!);
        var preview = result.RootElement.GetProperty("preview");
        Assert.Equal("#DIV/0!", preview.GetProperty("values")[0][0].GetString());
        Assert.Equal(-2146826281d, preview.GetProperty("values")[1][0].GetDouble());
        Assert.Equal(-2146826281d, preview.GetProperty("values")[2][0].GetDouble());
        Assert.Equal("=1/0", preview.GetProperty("formulas")[0][0].GetString());
        Assert.Equal("-2146826281", preview.GetProperty("formulas")[1][0].GetString());
    }

    [Fact]
    public void Inspect_TruncatesTextWithoutSplittingSurrogatePairs()
    {
        var sheetName = _fixture.CreateTestSheet(_fixture.BatchToken);
        Assert.True(_commands.SetValues(_fixture.BatchToken, sheetName, "A1:A2",
            [["a😀b"], ["Z"]]).Success);

        var response = _fixture.Send("workbook.inspect", new
        {
            sheetName,
            includeSheets = false,
            includeTables = false,
            includeDefinedNames = false,
            includePreview = true,
            rangeAddress = "A1:A2",
            maxCellCharacters = 2,
            maxPreviewCharacters = 2
        });

        using var result = JsonDocument.Parse(response.Result!);
        var preview = result.RootElement.GetProperty("preview");
        Assert.Equal("a", preview.GetProperty("values")[0][0].GetString());
        Assert.Equal("Z", preview.GetProperty("values")[1][0].GetString());
        Assert.Equal(2, preview.GetProperty("textCharactersReturned").GetInt32());
        Assert.True(preview.GetProperty("truncatedTextCellCount").GetInt32() > 0);
    }

    private (string Sheet, string Address, bool Saved) ReadViewState()
    {
        return _fixture.ExecuteRawVerification((context, _) =>
        {
            Excel.Worksheet? activeSheet = null;
            Excel.Range? selection = null;
            try
            {
                activeSheet = (Excel.Worksheet)context.App.ActiveSheet;
                selection = (Excel.Range)context.App.Selection;
                return (activeSheet.Name, selection.Address, context.Book.Saved);
            }
            finally
            {
                ComUtilities.Release(ref selection);
                ComUtilities.Release(ref activeSheet);
            }
        });
    }
}
