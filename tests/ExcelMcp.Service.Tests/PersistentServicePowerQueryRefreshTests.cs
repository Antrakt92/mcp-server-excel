using System.Text.Json;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Commands.PivotTable;
using Sbroenne.ExcelMcp.Core.Commands.Workbook;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.PowerQuery;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Category", "Integration")]
[Trait("Layer", "Service")]
[Trait("Feature", "PowerQuery")]
[Trait("RequiresExcel", "true")]
public sealed partial class PersistentServicePowerQueryRefreshTests(
    PersistentServiceWorkbookFixture fixture) :
    PersistentServiceWorkbookTestBase(fixture),
    IClassFixture<PersistentServiceWorkbookFixture>
{
    private const string ValidMCode =
        "let Source = #table({\"X\"}, {{1}}) in Source";

    private readonly IPowerQueryCommands _queries =
        ServiceCommandProxy.Create<IPowerQueryCommands>(fixture);
    private readonly IPivotTableCommands _pivotTables =
        ServiceCommandProxy.Create<IPivotTableCommands>(fixture);
    private readonly IPivotTableFieldCommands _pivotFields =
        ServiceCommandProxy.Create<IPivotTableFieldCommands>(fixture);
    private readonly ISheetCommands _sheets =
        ServiceCommandProxy.Create<ISheetCommands>(fixture);
    private readonly IWorkbookCommands _workbooks =
        ServiceCommandProxy.Create<IWorkbookCommands>(fixture);
    private readonly Dictionary<string, string> _storedSources = new(StringComparer.Ordinal);

    [Fact]
    public void Refresh_WorksheetQueryWithInvalidMCode_ThrowsError()
    {
        var queryName = CreateWorksheetQuery("BrokenWorksheet");
        var guard = CreateRefreshGuard();
        StageSource(queryName, "let Source = NonExistentFunction() in Source");
        AssertWorksheetValue(queryName, 1);
        var before = SnapshotQueries();

        var exception = Assert.Throws<InvalidOperationException>(() =>
            _queries.Refresh(
                _fixture.BatchToken,
                queryName,
                TimeSpan.FromMinutes(1)));

        Assert.Contains(
            "Expression.Error",
            exception.Message,
            StringComparison.OrdinalIgnoreCase);
        AssertWorksheetValue(queryName, 1);
        Assert.Equal(before, SnapshotQueries());
        AssertRefreshGuard(guard);
    }

    [Fact]
    public void Refresh_QueryReferencingNonExistentTable_ThrowsError()
    {
        var queryName = CreateWorksheetQuery("TableRef");
        var guard = CreateRefreshGuard();
        const string invalidMCode = """
            let
                Source = Excel.CurrentWorkbook(){[Name="NonExistentTable"]}[Content]
            in
                Source
            """;
        StageSource(queryName, invalidMCode);
        AssertWorksheetValue(queryName, 1);
        var before = SnapshotQueries();

        var exception = Assert.Throws<InvalidOperationException>(() =>
            _queries.Refresh(
                _fixture.BatchToken,
                queryName,
                TimeSpan.FromMinutes(1)));

        Assert.True(
            exception.Message.Contains(
                "Expression.Error",
                StringComparison.OrdinalIgnoreCase)
            || exception.Message.Contains(
                "DataSource.Error",
                StringComparison.OrdinalIgnoreCase)
            || exception.Message.Contains(
                "didn't find",
                StringComparison.OrdinalIgnoreCase),
            $"Expected Power Query error but got: {exception.Message}");
        AssertWorksheetValue(queryName, 1);
        Assert.Contains("NonExistentTable", exception.Message);
        Assert.Equal(before, SnapshotQueries());
        AssertRefreshGuard(guard);
    }

    [Fact]
    public void Refresh_QueryWithSyntheticFirewallError_ReturnsUsefulPublicError()
    {
        var queryName = CreateWorksheetQuery("SyntheticFirewall");
        var guard = CreateRefreshGuard();
        const string firewallMCode = """
            let
                Root = error Error.Record(
                    "Formula.Firewall",
                    "Query 'ConfigData' (step 'Root') references other queries or steps, so it may not directly access a data source.",
                    null)
            in
                Root
            """;
        StageSource(queryName, firewallMCode);
        AssertWorksheetValue(queryName, 1);
        var before = SnapshotQueries();

        var exception = Assert.Throws<InvalidOperationException>(() =>
            _queries.Refresh(
                _fixture.BatchToken,
                queryName,
                TimeSpan.FromMinutes(1)));

        Assert.Contains(
            "PowerQueryCommandException",
            exception.Message,
            StringComparison.Ordinal);
        Assert.Contains(
            "Formula.Firewall",
            exception.Message,
            StringComparison.OrdinalIgnoreCase);
        Assert.Contains(
            "may not directly access a data source",
            exception.Message,
            StringComparison.OrdinalIgnoreCase);
        AssertWorksheetValue(queryName, 1);
        Assert.Equal(before, SnapshotQueries());
        AssertRefreshGuard(guard);
    }

    [Fact]
    public void Refresh_ValidWorksheetQuery_Succeeds()
    {
        var queryName = CreateWorksheetQuery("ValidWorksheet");
        StageWorksheetUpdate(queryName, 42);

        var result = RequireSuccess(_queries.Refresh(
            _fixture.BatchToken,
            queryName,
            TimeSpan.FromMinutes(1)));

        Assert.True(result.Success, $"Refresh failed: {result.ErrorMessage}");
        Assert.False(result.HasErrors);
        AssertRefreshMetadata(result, queryName, queryName);
        AssertWorksheetValue(queryName, 42);
    }

    [Fact]
    public void Refresh_TwoWorksheetLoadsOfOneQuery_UpdatesBothAndLeavesOtherQueryStale()
    {
        var batch = _fixture.BatchToken;
        var guard = CreateWorksheetQuery("Unrelated");
        StageWorksheetUpdate(guard, 99);
        var queryName = CreateWorksheetQuery("TwoLoads");
        var mirror = _fixture.CreateTestSheet(batch);
        AddSecondWorksheetLoad(queryName, mirror);

        StageSource(queryName, "#table({\"X\"}, {{42}, {84}})");
        foreach (var sheet in new[] { queryName, mirror })
            PowerQueryStateAssertions.AssertRows([["X"], [1]],
                RequireSuccess(_commands.GetValues(batch, sheet, "A1:A2")).Values);

        var result = RequireSuccess(_queries.Refresh(batch, queryName, TimeSpan.FromMinutes(1)));

        Assert.False(result.HasErrors);
        Assert.Equal(queryName, result.QueryName);
        foreach (var sheet in new[] { queryName, mirror })
            PowerQueryStateAssertions.AssertRows([["X"], [42], [84]],
                RequireSuccess(_commands.GetValues(batch, sheet, "A1:A3")).Values);
        Assert.Equal(4, result.WorksheetRowsLoaded);
        Assert.Null(result.ModelRowsLoaded);
        AssertWorksheetValue(guard, 1);
    }

    [Fact]
    public async Task Update_SecondWorksheetLoadCancelled_ReportsChangedCodeAndKeepsFirstRefresh()
    {
        var batch = _fixture.BatchToken;
        var queryName = CreateWorksheetQuery("CancelSecond");
        var mirror = _fixture.CreateTestSheet(batch);
        AddSecondWorksheetLoad(queryName, mirror);

        // Excel can insert a new sheet before the old one. Veto the second load in workbook order.
        var loads = LoadOrder(queryName, mirror);
        Assert.Equal(2, loads.Length);
        int vetoCount = 0;
        Excel.RefreshEvents_BeforeRefreshEventHandler veto = (ref bool cancel) =>
        {
            vetoCount++;
            cancel = true;
        };
        await WithLoadEventAsync(queryName, loads[1], _ => veto, async () =>
        {
            foreach (var sheet in loads)
                PowerQueryStateAssertions.AssertRows([["X"], [1]],
                    RequireSuccess(_commands.GetValues(batch, sheet, "A1:A2")).Values);

            const string mCode = "#table({\"X\"}, {{42}, {84}})";
            var response = await _fixture.SendForFailureAsync("powerquery.update", new { queryName, mCode, refresh = true });

            Assert.Equal(1, vetoCount);
            Assert.Equal(mCode, RequireSuccess(_queries.View(batch, queryName)).MCode);
            PowerQueryStateAssertions.AssertRows([["X"], [42], [84]],
                RequireSuccess(_commands.GetValues(batch, loads[0], "A1:A3")).Values);
            PowerQueryStateAssertions.AssertRows([["X"], [1]],
                RequireSuccess(_commands.GetValues(batch, loads[1], "A1:A2")).Values);
            Assert.Null(Assert.Single(Assert.Single(RequireSuccess(_commands.GetValues(batch, loads[1], "A3")).Values)));
            Assert.Equal("Cancelled", response.ErrorCategory);
            var state = JsonSerializer.Deserialize<JsonElement>(Assert.IsType<string>(response.PartialState));
            Assert.Equal(queryName, state.GetProperty("queryName").GetString());
            Assert.True(state.GetProperty("mCodeUpdated").GetBoolean());
        }, watched =>
        {
            // Confirm this Mashup table honors a native veto before testing the Service response.
            Assert.False(watched.Refresh(false));
            Assert.Equal(1, vetoCount);
            vetoCount = 0;
        });
    }

    [Fact]
    public async Task Refresh_FirstLoadMovesBehindSecond_LoadsBothExactlyOnce()
    {
        var batch = _fixture.BatchToken;
        var queryName = CreateWorksheetQuery("ReorderLoads");
        var mirror = _fixture.CreateTestSheet(batch);
        AddSecondWorksheetLoad(queryName, mirror);
        var loads = LoadOrder(queryName, mirror);
        Assert.Equal(2, loads.Length);
        StageSource(queryName, "#table({\"X\"}, {{42}})");
        foreach (var sheet in loads)
            PowerQueryStateAssertions.AssertRows([["X"], [1]],
                RequireSuccess(_commands.GetValues(batch, sheet, "A1:A2")).Values);

        int callbacks = 0;
        Exception? moveFailure = null;
        await WithLoadEventAsync(queryName, loads[0], book => (ref bool cancel) =>
        {
            if (++callbacks != 1)
                return;
            moveFailure = Record.Exception(() =>
            {
                Excel.Worksheet? first = null;
                Excel.Worksheet? second = null;
                try
                {
                    first = ComUtilities.FindSheet(book, loads[0]);
                    second = ComUtilities.FindSheet(book, loads[1]);
                    Assert.NotNull(first);
                    Assert.NotNull(second);
                    first.Move(After: second);
                }
                finally
                {
                    ComUtilities.Release(ref second);
                    ComUtilities.Release(ref first);
                }
            });
        }, () =>
        {
            var result = RequireSuccess(_queries.Refresh(batch, queryName, TimeSpan.FromMinutes(1)));
            Assert.Null(moveFailure);
            Assert.Equal([loads[1], loads[0]], LoadOrder(queryName, mirror));
            Assert.False(result.HasErrors);
            foreach (var sheet in loads)
                PowerQueryStateAssertions.AssertRows([["X"], [42]],
                    RequireSuccess(_commands.GetValues(batch, sheet, "A1:A2")).Values);
            Assert.Equal(1, callbacks);
            return Task.CompletedTask;
        });
    }

    private string[] LoadOrder(string queryName, string mirror) =>
        RequireSuccess(_sheets.List(_fixture.BatchToken)).Worksheets
            .Select(sheet => sheet.Name).Where(name => name == queryName || name == mirror).ToArray();

    private async Task WithLoadEventAsync(string queryName, string sheetName,
        Func<Excel.Workbook, Excel.RefreshEvents_BeforeRefreshEventHandler> subscribe,
        Func<Task> exercise, Action<Excel.QueryTable>? verifySubscription = null)
    {
        Excel.QueryTable? watched = null;
        Excel.RefreshEvents_BeforeRefreshEventHandler? handler = null;
        var failure = await Record.ExceptionAsync(async () =>
        {
            _fixture.ExecuteRawVerification((context, _) =>
            {
                Excel.Worksheet? sheet = null;
                Excel.ListObjects? tables = null;
                Excel.ListObject? table = null;
                Excel.WorkbookConnection? connection = null;
                try
                {
                    Assert.True(context.App.EnableEvents);
                    sheet = ComUtilities.FindSheet(context.Book, sheetName);
                    Assert.NotNull(sheet);
                    tables = sheet.ListObjects;
                    Assert.Equal(1, tables.Count);
                    table = tables.Item[1];
                    watched = table.QueryTable;
                    connection = watched.WorkbookConnection;
                    Assert.True(PowerQueryHelpers.TryGetMashupLocation(connection, out var location));
                    Assert.Equal(queryName, location);
                    handler = subscribe(context.Book);
                    watched.BeforeRefresh += handler;
                    verifySubscription?.Invoke(watched);
                }
                finally
                {
                    ComUtilities.Release(ref connection);
                    ComUtilities.Release(ref table);
                    ComUtilities.Release(ref tables);
                    ComUtilities.Release(ref sheet);
                }
            });
            await exercise();
        });
        var cleanup = Record.Exception(() => _fixture.ExecuteRawVerification((_, _) =>
        {
            try
            {
                if (watched is not null && handler is not null)
                    watched.BeforeRefresh -= handler;
            }
            finally
            {
                ComUtilities.Release(ref watched);
            }
        }));
        PersistentServiceCleanupFailures.ThrowIfFailed(cleanup is null
            ? failure
            : PersistentServiceCleanupFailures.Combine(failure, cleanup));
    }

    [Fact]
    public void Refresh_ZeroTimeout_UsesDefaultAndSucceeds()
    {
        var queryName = CreateWorksheetQuery("ZeroTimeout");
        StageWorksheetUpdate(queryName, 73);

        var result = RequireSuccess(_queries.Refresh(
            _fixture.BatchToken,
            queryName,
            TimeSpan.Zero));

        Assert.True(result.Success, $"Refresh failed: {result.ErrorMessage}");
        Assert.False(result.HasErrors);
        AssertRefreshMetadata(result, queryName, queryName);
        AssertWorksheetValue(queryName, 73);
    }

    [Fact]
    public async Task Refresh_ConnectionOnlyQuery_ReturnsCategorizedPrerequisite()
    {
        var queryName = UniqueName("ConnectionOnly");
        var guard = CreateRefreshGuard();
        RequireSuccess(_queries.Create(
            _fixture.BatchToken,
            queryName,
            ValidMCode,
            PowerQueryLoadMode.ConnectionOnly));
        _fixture.RegisterPowerQueryForCleanup(queryName);
        PowerQueryStateAssertions.AssertStored(_fixture, queryName, ValidMCode,
            PowerQueryLoadMode.ConnectionOnly, null, ["X"], [[1]]);
        var before = SnapshotQueries();

        var response = await _fixture.SendForFailureAsync(
            "powerquery.refresh",
            new { queryName, timeoutSeconds = 60 });

        Assert.Equal("OperationFailureException", response.ExceptionType);
        Assert.Equal("Prerequisite", response.ErrorCategory);
        Assert.Contains(
            "Could not find connection or table",
            response.ErrorMessage,
            StringComparison.OrdinalIgnoreCase);
        Assert.Equal(before, SnapshotQueries());
        PowerQueryStateAssertions.AssertStored(_fixture, queryName, ValidMCode,
            PowerQueryLoadMode.ConnectionOnly, null, ["X"], [[1]]);
        AssertRefreshGuard(guard);
    }

    [Fact]
    public void RefreshAll_ZeroTimeout_UsesDefaultAndSucceeds()
    {
        var first = CreateWorksheetQuery("RefreshAllZero");
        var second = CreateWorksheetQuery("RefreshAllOther");
        StageWorksheetUpdate(first, 41);
        StageWorksheetUpdate(second, 82);

        var result = RequireSuccess(_queries.RefreshAll(
            _fixture.BatchToken,
            TimeSpan.Zero));

        Assert.True(result.Success, $"RefreshAll failed: {result.ErrorMessage}");
        Assert.Equal([first, second], result.RefreshedQueries);
        Assert.Empty(result.SkippedQueries);
        Assert.Empty(result.FailedQueries);
        AssertWorksheetValue(first, 41);
        AssertWorksheetValue(second, 82);
    }

    [Fact]
    public void RefreshAll_DefinitionOnlyStage_SkipsStageAndRefreshesLoadedDependent()
    {
        var stageName = UniqueName("Stage");
        RequireSuccess(_queries.Create(
            _fixture.BatchToken, stageName, ValidMCode,
            PowerQueryLoadMode.ConnectionOnly));
        _fixture.RegisterPowerQueryForCleanup(stageName);
        var loadedName = UniqueName("Loaded");
        RequireSuccess(_queries.Create(
            _fixture.BatchToken, loadedName, stageName,
            PowerQueryLoadMode.LoadToTable, loadedName));
        _fixture.RegisterPowerQueryForCleanup(loadedName);
        _fixture.RegisterSheetForCleanup(loadedName);
        PowerQueryStateAssertions.AssertStored(_fixture, loadedName, stageName,
            PowerQueryLoadMode.LoadToTable, loadedName, ["X"], [[1]]);
        const string changedCode = "let Source = #table({\"X\"}, {{42}}) in Source";
        RequireSuccess(_queries.Update(
            _fixture.BatchToken, stageName,
            changedCode, refresh: false));
        var pending = RequireSuccess(_commands.GetValues(_fixture.BatchToken, loadedName, "A1:A2"));
        Assert.Equal("X", pending.Values[0][0]);
        Assert.Equal(1d, Convert.ToDouble(pending.Values[1][0], System.Globalization.CultureInfo.InvariantCulture));

        var result = RequireSuccess(_queries.RefreshAll(_fixture.BatchToken, TimeSpan.FromMinutes(1)));

        Assert.Equal([loadedName], result.RefreshedQueries);
        var skipped = Assert.Single(result.SkippedQueries);
        Assert.Equal(stageName, skipped.QueryName);
        Assert.Contains("connection-only", skipped.Reason, StringComparison.OrdinalIgnoreCase);
        Assert.Empty(result.FailedQueries);
        Assert.Contains(stageName, result.Message, StringComparison.Ordinal);
        PowerQueryStateAssertions.AssertStored(_fixture, loadedName, stageName,
            PowerQueryLoadMode.LoadToTable, loadedName, ["X"], [[42]]);
        PowerQueryStateAssertions.AssertStored(_fixture, stageName, changedCode,
            PowerQueryLoadMode.ConnectionOnly, null, ["X"], [[42]]);
    }

    [Fact]
    public void RefreshAll_ParameterQuery_SkipsParameterAndRefreshesQueryThatUsesIt()
    {
        var parameterName = UniqueName("pCountry");
        const string usaParameter =
            "\"USA\" meta [IsParameterQuery=true, Type=\"Text\", IsParameterQueryRequired=true]";
        const string deuParameter =
            "\"DEU\" meta [IsParameterQuery=true, Type=\"Text\", IsParameterQueryRequired=true]";
        RequireSuccess(_queries.Create(
            _fixture.BatchToken, parameterName, usaParameter,
            PowerQueryLoadMode.ConnectionOnly));
        _fixture.RegisterPowerQueryForCleanup(parameterName);
        var loadedName = UniqueName("Countries");
        var loadedCode = $"let Source = #table({{\"Country\"}}, {{{{{parameterName}}}}}) in Source";
        RequireSuccess(_queries.Create(
            _fixture.BatchToken, loadedName, loadedCode,
            PowerQueryLoadMode.LoadToTable, loadedName));
        _fixture.RegisterPowerQueryForCleanup(loadedName);
        _fixture.RegisterSheetForCleanup(loadedName);
        PowerQueryStateAssertions.AssertStored(_fixture, loadedName, loadedCode,
            PowerQueryLoadMode.LoadToTable, loadedName, ["Country"], [["USA"]]);
        RequireSuccess(_queries.Update(
            _fixture.BatchToken, parameterName, deuParameter, refresh: false));
        PowerQueryStateAssertions.AssertStored(_fixture, loadedName, loadedCode,
            PowerQueryLoadMode.LoadToTable, loadedName, ["Country"], [["USA"]]);

        var result = RequireSuccess(_queries.RefreshAll(_fixture.BatchToken, TimeSpan.FromMinutes(1)));

        Assert.Equal([loadedName], result.RefreshedQueries);
        Assert.Equal([parameterName], result.SkippedQueries.Select(s => s.QueryName));
        Assert.Empty(result.FailedQueries);
        PowerQueryStateAssertions.AssertStored(_fixture, loadedName, loadedCode,
            PowerQueryLoadMode.LoadToTable, loadedName, ["Country"], [["DEU"]]);
        PowerQueryStateAssertions.AssertStored(_fixture, parameterName, deuParameter,
            PowerQueryLoadMode.ConnectionOnly, null, ["Country"], [["DEU"]]);
    }

    [Fact]
    public void RefreshAll_OneQueryFails_RefreshesRemainingQueriesAndReportsFailure()
    {
        var broken = CreateWorksheetQuery("RefreshAllBroken");
        var good = CreateWorksheetQuery("RefreshAllGood");
        StageSource(broken, "let Source = NonExistentFunction() in Source");
        StageWorksheetUpdate(good, 64);

        var result = _queries.RefreshAll(_fixture.BatchToken, TimeSpan.FromMinutes(1));

        Assert.False(result.Success);
        Assert.False(string.IsNullOrWhiteSpace(result.ErrorMessage));
        Assert.Contains(broken, result.ErrorMessage, StringComparison.Ordinal);
        Assert.Contains(good, result.ErrorMessage, StringComparison.Ordinal);
        Assert.Contains("rolled back", result.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.Equal([good], result.RefreshedQueries);
        Assert.Empty(result.SkippedQueries);
        var failure = Assert.Single(result.FailedQueries);
        Assert.Equal(broken, failure.QueryName);
        Assert.Equal("Expression", failure.ErrorCategory);
        Assert.Contains("NonExistentFunction", failure.ErrorMessage, StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(failure.ExceptionType));
        AssertWorksheetValue(good, 64);
        AssertWorksheetValue(broken, 1);
    }

    // LoadTo replaces prior destinations. A second native connection lets the same
    // local query feed another table. The registered query owns both at cleanup.
    private void AddSecondWorksheetLoad(string queryName, string sheetName) =>
        _fixture.ExecuteRawVerification((context, _) =>
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? anchor = null;
            Excel.Connections? connections = null;
            Excel.WorkbookConnection? connection = null;
            Excel.ListObjects? tables = null;
            Excel.ListObject? table = null;
            Excel.QueryTable? query = null;
            Excel.WorkbookConnection? bound = null;
            try
            {
                sheet = ComUtilities.FindSheet(context.Book, sheetName);
                Assert.NotNull(sheet);
                anchor = sheet.Range["A1"];
                connections = context.Book.Connections;
                string sql = $"SELECT * FROM [{queryName}]";
                string name = UniqueName("SecondConnection");
                connection = connections.Add2(name, "Second worksheet load",
                    $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={queryName}",
                    sql, (int)Excel.XlCmdType.xlCmdSql, false, false);
                tables = sheet.ListObjects;
                table = tables.Add(Excel.XlListObjectSourceType.xlSrcExternal, connection,
                    Type.Missing, Excel.XlYesNoGuess.xlYes, anchor);
                query = table.QueryTable;
                query.CommandType = Excel.XlCmdType.xlCmdSql;
                query.CommandText = sql;
                query.BackgroundQuery = false;
                Assert.True(query.Refresh(false));
                bound = query.WorkbookConnection;
                Assert.Equal(name, bound.Name);
                Assert.True(PowerQueryHelpers.TryGetMashupLocation(bound, out var location));
                Assert.Equal(queryName, location);
            }
            finally
            {
                ComUtilities.Release(ref bound);
                ComUtilities.Release(ref query);
                ComUtilities.Release(ref table);
                ComUtilities.Release(ref tables);
                ComUtilities.Release(ref connection);
                ComUtilities.Release(ref connections);
                ComUtilities.Release(ref anchor);
                ComUtilities.Release(ref sheet);
            }
        });

    private string CreateWorksheetQuery(string prefix)
    {
        var queryName = UniqueName(prefix);
        RequireSuccess(_queries.Create(
            _fixture.BatchToken,
            queryName,
            ValidMCode,
            PowerQueryLoadMode.LoadToTable,
            queryName));
        _fixture.RegisterPowerQueryForCleanup(queryName);
        _fixture.RegisterSheetForCleanup(queryName);
        _storedSources.Add(queryName, ValidMCode);
        AssertWorksheetValue(queryName, 1);
        return queryName;
    }

    private static string UniqueName(string prefix) =>
        $"{prefix}_{Guid.NewGuid():N}"[..Math.Min(prefix.Length + 9, 31)];

    private void StageWorksheetUpdate(string queryName, int newValue)
    {
        AssertWorksheetValue(queryName, 1);
        StageSource(queryName,
            $"let Source = #table({{\"X\"}}, {{{{{newValue}}}}}) in Source");
        AssertWorksheetValue(queryName, 1);
    }

    private void AssertWorksheetValue(string queryName, int expected)
    {
        PowerQueryStateAssertions.AssertStored(_fixture, queryName, _storedSources[queryName],
            PowerQueryLoadMode.LoadToTable, queryName, ["X"], [[expected]]);
    }

    private void StageSource(string name, string code)
    {
        RequireSuccess(_queries.Update(_fixture.BatchToken, name, code, refresh: false));
        _storedSources[name] = code;
    }

    private string SnapshotQueries() =>
        JsonSerializer.Serialize(RequireSuccess(_queries.List(_fixture.BatchToken)).Queries);

    private const string RefreshGuardCode =
        "let Source = #table(type table [Guard = Int64.Type], {{47}, {83}}) in Source";

    private string CreateRefreshGuard()
    {
        var name = UniqueName("RefreshGuard");
        RequireSuccess(_queries.Create(_fixture.BatchToken, name, RefreshGuardCode,
            PowerQueryLoadMode.LoadToBoth, name));
        _fixture.RegisterPowerQueryForCleanup(name);
        _fixture.RegisterSheetForCleanup(name);
        AssertRefreshGuard(name);
        return name;
    }

    private void AssertRefreshGuard(string name) =>
        PowerQueryStateAssertions.AssertStored(_fixture, name, RefreshGuardCode,
            PowerQueryLoadMode.LoadToBoth, name, ["Guard"], [[47], [83]]);

    private static void AssertRefreshMetadata(PowerQueryRefreshResult result, string name, string? sheet)
    {
        Assert.Equal(name, result.QueryName);
        Assert.Equal(sheet, result.LoadedToSheet);
        Assert.False(result.IsConnectionOnly);
        Assert.False(result.HasErrors);
        Assert.Empty(result.ErrorMessages);
        Assert.NotEqual(default, result.RefreshTime);
    }
}
