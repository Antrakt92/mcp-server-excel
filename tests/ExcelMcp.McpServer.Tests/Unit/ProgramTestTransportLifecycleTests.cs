using System.IO.Compression;
using System.IO.Pipelines;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using Sbroenne.ExcelMcp.McpServer.ServiceBridge;
using Sbroenne.ExcelMcp.McpServer.Tests.Integration.Tools;
using Sbroenne.ExcelMcp.Service;
using Xunit;
using Xunit.Abstractions;

namespace Sbroenne.ExcelMcp.McpServer.Tests.Unit;

[Collection("ProgramTransport")]
[Trait("Layer", "McpServer")]
[Trait("Category", "Unit")]
[Trait("Feature", "ProgramTransport")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class ProgramTestTransportLifecycleTests(ITestOutputHelper output)
{
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ProcessDiagnostics_UnknownSessionRemainsUnknownThroughToolAndBatch(bool includeWindows)
    {
        using var cancellation = new CancellationTokenSource();
        var input = new Pipe();
        var outputPipe = new Pipe();
        var host = await ProgramTransportTestHost.StartAsync(input, outputPipe, cancellation.Token, "ProcessDiagnosticsClient");
        try
        {
            var session = Guid.NewGuid().ToString("N");
            var response = await host.Client.CallToolAsync("file_read", new Dictionary<string, object?>
            {
                ["action"] = "process-diagnostics",
                ["workbook_session_id"] = session,
                ["include_crash_event"] = true,
                ["include_windows"] = includeWindows
            }, cancellationToken: cancellation.Token);
            Assert.False(response.IsError, response.StructuredContent?.GetRawText());
            AssertUnknownProcess(response.StructuredContent!.Value, session, includeWindows);

            var batch = await host.Client.CallToolAsync("batch", new Dictionary<string, object?>
            {
                ["action"] = "run",
                ["workbook_session_id"] = session,
                ["commands"] = new[] { new { command = "session.process-diagnostics", args = new { includeCrashEvent = true, includeWindows } } }
            }, cancellationToken: cancellation.Token);
            Assert.False(batch.IsError, batch.StructuredContent?.GetRawText());
            AssertUnknownProcess(Assert.Single(batch.StructuredContent!.Value.GetProperty("results").EnumerateArray()), session, includeWindows);
        }
        finally
        {
            await ProgramTransportTestHost.StopAsync(host.Client, input, outputPipe, host.ServerTask, output, cancellation);
        }
    }

    private static void AssertUnknownProcess(JsonElement payload, string sessionId, bool includeWindows)
    {
        Assert.Equal(sessionId, payload.GetProperty("sessionId").GetString());
        Assert.False(payload.TryGetProperty("workbook_session_id", out _));
        Assert.Equal("unknown", payload.GetProperty("status").GetString());
        var process = payload.GetProperty("excelProcess");
        Assert.Equal("unknown", process.GetProperty("status").GetString());
        Assert.False(process.TryGetProperty("processId", out _));
        Assert.False(payload.TryGetProperty("crashEvent", out _));
        Assert.Equal(includeWindows, payload.TryGetProperty("windowSnapshot", out var snapshot));
        if (includeWindows)
        {
            Assert.Equal("unavailable", snapshot.GetProperty("status").GetString());
            Assert.Empty(snapshot.GetProperty("windows").EnumerateArray());
        }
    }

    [Fact]
    public async Task OperationResult_InvalidAndMissingReceiptsStayDistinct()
    {
        using var cancellation = new CancellationTokenSource();
        var input = new Pipe();
        var outputPipe = new Pipe();
        var host = await ProgramTransportTestHost.StartAsync(input, outputPipe, cancellation.Token, "OperationResultClient");
        try
        {
            var operationId = Guid.NewGuid();
            var args = new Dictionary<string, object?>
            {
                ["action"] = "operation-result",
                ["workbook_session_id"] = "unseen-session",
                ["operation_id"] = operationId.ToString()
            };
            var knownFormat = await host.Client.CallToolAsync("file_read", args);
            Assert.False(knownFormat.IsError is true);
            using var unknown = JsonDocument.Parse(Assert.Single(knownFormat.Content.OfType<TextContentBlock>()).Text);
            Assert.Equal(operationId, unknown.RootElement.GetProperty("operationId").GetGuid());
            Assert.Equal("unknown", unknown.RootElement.GetProperty("state").GetString());

            args["operation_id"] = "not-a-uuid";
            var malformedId = await host.Client.CallToolAsync("file_read", args);
            Assert.True(malformedId.IsError);
            using var malformed = JsonDocument.Parse(Assert.Single(malformedId.Content.OfType<TextContentBlock>()).Text);
            Assert.Equal("InvalidInput", malformed.RootElement.GetProperty("errorCategory").GetString());
        }
        finally
        {
            await ProgramTransportTestHost.StopAsync(host.Client, input, outputPipe, host.ServerTask, output, cancellation);
        }
    }

    [Fact]
    public async Task ComparePackages_ReturnsExactMismatchWithoutOpeningWorkbookSession()
    {
        using var cancellation = new CancellationTokenSource();
        var input = new Pipe();
        var outputPipe = new Pipe();
        var host = await ProgramTransportTestHost.StartAsync(input, outputPipe, cancellation.Token, "PackageComparisonClient");
        var directory = Directory.CreateTempSubdirectory("ExcelMcpPackageComparison-");
        try
        {
            var before = Path.Join(directory.FullName, "before.xlsx");
            var after = Path.Join(directory.FullName, "after.xlsx");
            CreateComparisonPackage(before, "<workbook/>");
            CreateComparisonPackage(after, "<workbook><sheets/></workbook>");

            string[] allowedParts = ["xl/vbaProject.bin"];
            var response = await host.Client.CallToolAsync("file_read", new Dictionary<string, object?>
            {
                ["action"] = "compare-packages",
                ["before_path"] = before,
                ["after_path"] = after,
                ["allowed_parts"] = allowedParts
            }, cancellationToken: cancellation.Token);

            Assert.False(response.IsError, response.StructuredContent?.GetRawText() ??
                string.Join(" ", response.Content.OfType<TextContentBlock>().Select(block => block.Text)));
            var payload = response.StructuredContent!.Value;
            Assert.True(payload.GetProperty("success").GetBoolean());
            Assert.False(payload.GetProperty("matchesAllowlist").GetBoolean());
            var change = Assert.Single(payload.GetProperty("changes").EnumerateArray());
            Assert.Equal("xl/workbook.xml", change.GetProperty("partName").GetString());
            Assert.Equal("changed", change.GetProperty("changeKind").GetString());
            Assert.NotEqual(change.GetProperty("beforeSha256").GetString(), change.GetProperty("afterSha256").GetString());
            Assert.False(change.GetProperty("allowed").GetBoolean());
            Assert.False(payload.TryGetProperty("structure", out _));
            Assert.False(payload.TryGetProperty("vbaProject", out _));
            Assert.False(payload.TryGetProperty("cellChanges", out _));

            var structural = Path.Join(directory.FullName, "structural.xlsx");
            CreateComparisonPackage(structural,
                """<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>""");
            var structuralResponse = await host.Client.CallToolAsync("file_read", new Dictionary<string, object?>
            {
                ["action"] = "compare-packages",
                ["before_path"] = structural,
                ["after_path"] = structural,
                ["include_structure"] = true,
                ["include_vba_project"] = true
            }, cancellationToken: cancellation.Token);
            Assert.False(structuralResponse.IsError, structuralResponse.StructuredContent?.GetRawText());
            var structure = structuralResponse.StructuredContent!.Value.GetProperty("structure");
            Assert.Equal("xl/workbook.xml", structure.GetProperty("before").GetProperty("workbookPart").GetString());
            Assert.Empty(structure.GetProperty("after").GetProperty("sheets").EnumerateArray());
            Assert.Single(structure.GetProperty("after").GetProperty("relationships").EnumerateArray());
            Assert.Empty(structure.GetProperty("parentStyleMappings").EnumerateArray());
            var vba = structuralResponse.StructuredContent!.Value.GetProperty("vbaProject");
            Assert.Equal("absent", vba.GetProperty("status").GetString());

            const string sheetPart = "xl/worksheets/report.xml";
            const string cellBook = """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Demo" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """;
            static string Sheet(int hiddenFlag, string extraCells = "") => $"""
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData><row r="2" hidden="{hiddenFlag}"><c r="A2"><v>123456789</v></c>{extraCells}</row></sheetData>
                </worksheet>
                """;

            var cells = Path.Join(directory.FullName, "cells.xlsx");
            var hidden = Path.Join(directory.FullName, "hidden.xlsx");
            var shared = Path.Join(directory.FullName, "shared.xlsx");
            CreateComparisonPackage(cells, cellBook, Sheet(0));
            CreateComparisonPackage(hidden, cellBook, Sheet(1));
            var validShared = Path.Join(directory.FullName, "valid-shared.xlsx");
            CreateComparisonPackage(shared, cellBook, Sheet(1, """<c r="C2"><f t="shared" si="1"/></c>"""));
            CreateComparisonPackage(validShared, cellBook, Sheet(1, """
                <c r="B2"><f t="shared" si="1" ref="B2:C2">PrivateFormula(A2)</f><v>987654321</v></c>
                <c r="C2"><f t="shared" si="1"/></c>
                """));

            static JsonElement ReadComparison(CallToolResult result)
            {
                string json = McpResponseAssertions.ReadText(result, expectedError: false);
                Assert.DoesNotContain("123456789", json, StringComparison.Ordinal);
                Assert.DoesNotContain("987654321", json, StringComparison.Ordinal);
                Assert.DoesNotContain("PrivateFormula", json, StringComparison.Ordinal);
                return result.StructuredContent!.Value;
            }

            static void AssertSharedFormula(JsonElement report, string side, bool allowed)
            {
                Assert.True(report.GetProperty("success").GetBoolean());
                Assert.Equal(allowed, report.GetProperty("matchesAllowlist").GetBoolean());
                var entry = Assert.Single(report.GetProperty("changes").EnumerateArray());
                Assert.Equal(sheetPart, entry.GetProperty("partName").GetString());
                Assert.Equal(allowed, entry.GetProperty("allowed").GetBoolean());
                var summary = report.GetProperty("cellChanges");
                Assert.False(summary.GetProperty("complete").GetBoolean());
                Assert.True(summary.GetProperty("unsupported").GetBoolean());
                Assert.Equal(1, summary.GetProperty("matchedSheets").GetInt32());
                Assert.Equal(0, summary.GetProperty("comparedSheets").GetInt32());
                Assert.Equal("sharedFormula", summary.GetProperty("reasonCode").GetString());
                Assert.Equal(side, summary.GetProperty("side").GetString());
                Assert.Equal(sheetPart, summary.GetProperty("part").GetString());
            }

            var cellArguments = new Dictionary<string, object?>
            {
                ["action"] = "compare-packages",
                ["before_path"] = cells,
                ["after_path"] = hidden,
                ["include_cell_changes"] = true
            };
            var cellPayload = ReadComparison(await host.Client.CallToolAsync("file_read", cellArguments,
                cancellationToken: cancellation.Token));
            Assert.False(cellPayload.GetProperty("matchesAllowlist").GetBoolean());
            Assert.False(cellPayload.TryGetProperty("structure", out _));
            var cellChanges = cellPayload.GetProperty("cellChanges");
            Assert.True(cellChanges.GetProperty("complete").GetBoolean());
            Assert.Equal(1, cellChanges.GetProperty("matchedSheets").GetInt32());
            Assert.Equal(1, cellChanges.GetProperty("comparedSheets").GetInt32());
            Assert.Equal(1, cellChanges.GetProperty("rowVisibilityChanges").GetInt32());
            Assert.Equal(0, cellChanges.GetProperty("constants").GetInt32());

            cellArguments["change_offset"] = 1;
            cellArguments["change_limit"] = 1;
            var tail = ReadComparison(await host.Client.CallToolAsync("file_read", cellArguments,
                cancellationToken: cancellation.Token));
            Assert.Empty(tail.GetProperty("changes").EnumerateArray());
            Assert.Equal(1, tail.GetProperty("totalChanges").GetInt32());
            Assert.False(tail.GetProperty("matchesAllowlist").GetBoolean());
            Assert.Equal(1, tail.GetProperty("cellChanges").GetProperty("rowVisibilityChanges").GetInt32());
            cellArguments.Remove("change_offset");
            cellArguments.Remove("change_limit");

            cellArguments["after_path"] = validShared;
            var resolved = ReadComparison(await host.Client.CallToolAsync("file_read", cellArguments,
                cancellationToken: cancellation.Token)).GetProperty("cellChanges");
            Assert.True(resolved.GetProperty("complete").GetBoolean());
            Assert.Equal(2, resolved.GetProperty("formulas").GetInt32());

            cellArguments["after_path"] = shared;
            cellArguments["allowed_parts"] = new[] { sheetPart };
            var unsupported = ReadComparison(await host.Client.CallToolAsync("file_read", cellArguments,
                cancellationToken: cancellation.Token));
            AssertSharedFormula(unsupported, "after", allowed: true);

            var malformedMetadata = Path.Join(directory.FullName, "malformed-metadata.xlsx");
            CreateComparisonPackage(malformedMetadata,
                """<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets></workbook>""");
            var malformedResponse = await host.Client.CallToolAsync("file_read", new Dictionary<string, object?>
            {
                ["action"] = "compare-packages",
                ["before_path"] = structural,
                ["after_path"] = malformedMetadata,
                ["include_structure"] = true
            }, cancellationToken: cancellation.Token);
            Assert.True(malformedResponse.IsError);
            Assert.Equal("InvalidInput", malformedResponse.StructuredContent!.Value.GetProperty("errorCategory").GetString());

            var list = await host.Client.CallToolAsync("file_read", new Dictionary<string, object?> { ["action"] = "list" },
                cancellationToken: cancellation.Token);
            Assert.False(list.IsError);
            Assert.Empty(list.StructuredContent!.Value.GetProperty("sessions").EnumerateArray());

            var batch = await host.Client.CallToolAsync("batch", new Dictionary<string, object?>
            {
                ["action"] = "run",
                ["workbook_session_id"] = "unused",
                ["commands"] = new object[]
                {
                    new { command = "session.compare-packages", args = new { beforePath = before, afterPath = after, includeVbaProject = true } },
                    new { command = "session.compare-packages", args = new { beforePath = cells, afterPath = hidden, includeCellChanges = true } },
                    new { command = "session.compare-packages", args = new { beforePath = shared, afterPath = cells, includeCellChanges = true } }
                }
            }, cancellationToken: cancellation.Token);
            var results = ReadComparison(batch).GetProperty("results");
            Assert.Equal(3, results.GetArrayLength());
            Assert.True(JsonElement.DeepEquals(cellChanges, results[1].GetProperty("cellChanges")));
            AssertSharedFormula(results[2], "before", allowed: false);
            var item = results[0];
            Assert.Equal("session.compare-packages", item.GetProperty("command").GetString());
            Assert.Equal("absent", item.GetProperty("vbaProject").GetProperty("status").GetString());

            var invalid = Path.Join(directory.FullName, "invalid.xlsx");
            await File.WriteAllTextAsync(invalid, "not an Excel package", cancellation.Token);
            var failure = await host.Client.CallToolAsync("file_read", new Dictionary<string, object?>
            {
                ["action"] = "compare-packages",
                ["before_path"] = before,
                ["after_path"] = invalid
            }, cancellationToken: cancellation.Token);
            Assert.True(failure.IsError);
            Assert.Equal("InvalidInput", failure.StructuredContent!.Value.GetProperty("errorCategory").GetString());
        }
        finally
        {
            try
            {
                await ProgramTransportTestHost.StopAsync(host.Client, input, outputPipe, host.ServerTask, output, cancellation);
            }
            finally
            {
                directory.Delete(recursive: true);
            }
        }
    }

    [Fact]
    public async Task AuditPrint_ReportsSavedRangeThroughToolAndBatchWithoutSession()
    {
        using var cancellation = new CancellationTokenSource();
        var input = new Pipe();
        var outputPipe = new Pipe();
        var host = await ProgramTransportTestHost.StartAsync(input, outputPipe, cancellation.Token, "PrintAuditClient");
        var directory = Directory.CreateTempSubdirectory("ExcelMcpPrintAudit-");
        try
        {
            var path = Path.Join(directory.FullName, "print.xlsx");
            CreateComparisonPackage(path, """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sales West" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """, """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData><row r="2"><c r="A2"><f>12345+1</f><v>12346</v></c><c r="C2"><f t="shared" si="9"/></c></row></sheetData>
                </worksheet>
                """);
            var arguments = new Dictionary<string, object?>
            {
                ["action"] = "audit-print",
                ["file_path"] = path,
                ["sheet_name"] = "Sales West",
                ["range_address"] = "A1:B4"
            };
            var response = await host.Client.CallToolAsync("file_read", arguments, cancellationToken: cancellation.Token);
            Assert.False(response.IsError, response.StructuredContent?.GetRawText());
            var report = response.StructuredContent!.Value;
            Assert.True(report.GetProperty("complete").GetBoolean());
            var sheet = Assert.Single(report.GetProperty("sheets").EnumerateArray());
            Assert.Equal("Sales West", sheet.GetProperty("sheetName").GetString());
            Assert.Equal("range", sheet.GetProperty("scope").GetString());
            var cell = Assert.Single(sheet.GetProperty("cells").EnumerateArray());
            Assert.Equal("A2", cell.GetProperty("address").GetString());
            Assert.Equal("present", cell.GetProperty("cacheState").GetString());
            Assert.DoesNotContain("12345", report.GetRawText());
            Assert.DoesNotContain("12346", report.GetRawText());

            arguments["summary_only"] = true;
            var summary = await host.Client.CallToolAsync("file_read", arguments, cancellationToken: cancellation.Token);
            Assert.False(summary.IsError, summary.StructuredContent?.GetRawText());
            var summaryReport = summary.StructuredContent!.Value;
            Assert.True(summaryReport.GetProperty("summaryOnly").GetBoolean());
            Assert.True(summaryReport.GetProperty("scanComplete").GetBoolean());
            Assert.Equal("noVisibleErrors", summaryReport.GetProperty("printAreaStatus").GetString());
            Assert.Empty(summaryReport.GetProperty("reasonCodes").EnumerateArray());
            var summarySheets = summaryReport.GetProperty("sheets");
            var summarySheet = Assert.Single(summarySheets.EnumerateArray());
            Assert.Equal(1, summarySheet.GetProperty("formulaCount").GetInt32());
            Assert.True(summarySheet.GetProperty("complete").GetBoolean());
            Assert.False(summarySheet.GetProperty("truncated").GetBoolean());
            Assert.Empty(summarySheet.GetProperty("cells").EnumerateArray());
            arguments.Remove("summary_only");

            var invalidScope = await host.Client.CallToolAsync("file_read", new Dictionary<string, object?>
            {
                ["action"] = "list",
                ["summary_only"] = true
            }, cancellationToken: cancellation.Token);
            Assert.True(invalidScope.IsError);

            var batch = await host.Client.CallToolAsync("batch", new Dictionary<string, object?>
            {
                ["action"] = "run",
                ["workbook_session_id"] = "unused",
                ["commands"] = new object[]
                {
                    new { command = "session.audit-print", args = new { filePath = path, sheetName = "Sales West", rangeAddress = "A1:B4" } },
                    new { command = "session.audit-print", args = new { filePath = path, sheetName = "Sales West", rangeAddress = "A1:B4", summaryOnly = true } },
                    new { command = "session.list" }
                }
            }, cancellationToken: cancellation.Token);
            Assert.False(batch.IsError, batch.StructuredContent?.GetRawText());
            var results = batch.StructuredContent!.Value.GetProperty("results");
            Assert.Equal("session.audit-print", results[0].GetProperty("command").GetString());
            Assert.True(JsonElement.DeepEquals(report.GetProperty("sheets"), results[0].GetProperty("sheets")));
            Assert.True(results[1].GetProperty("summaryOnly").GetBoolean());
            Assert.True(JsonElement.DeepEquals(summarySheets, results[1].GetProperty("sheets")));
            Assert.Empty(results[2].GetProperty("sessions").EnumerateArray());

            arguments["range_address"] = "C2";
            var unknown = await host.Client.CallToolAsync("file_read", arguments, cancellationToken: cancellation.Token);
            Assert.False(unknown.IsError);
            var partial = unknown.StructuredContent!.Value;
            Assert.False(partial.GetProperty("complete").GetBoolean());
            Assert.Equal(JsonValueKind.Null, partial.GetProperty("sheets")[0].GetProperty("cells")[0]
                .GetProperty("directSheetReference").ValueKind);
            arguments.Remove("sheet_name");
            var invalid = await host.Client.CallToolAsync("file_read", arguments, cancellationToken: cancellation.Token);
            Assert.True(invalid.IsError);
            Assert.Equal("InvalidInput", invalid.StructuredContent!.Value.GetProperty("errorCategory").GetString());
        }
        finally
        {
            try
            {
                await ProgramTransportTestHost.StopAsync(host.Client, input, outputPipe, host.ServerTask, output, cancellation);
            }
            finally
            {
                directory.Delete(recursive: true);
            }
        }
    }

    private static void CreateComparisonPackage(string path, string workbook, string? worksheet = null)
    {
        using var package = ZipFile.Open(path, ZipArchiveMode.Create);
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """,
            ["xl/workbook.xml"] = workbook
        };
        if (worksheet is not null)
        {
            parts["[Content_Types].xml"] = parts["[Content_Types].xml"].Replace("</Types>",
                """<Override PartName="/xl/worksheets/report.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>""",
                StringComparison.Ordinal);
            parts["xl/_rels/workbook.xml.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/report.xml"/>
                </Relationships>
                """;
            parts["xl/worksheets/report.xml"] = worksheet;
        }
        foreach (var part in parts)
        {
            using var writer = new StreamWriter(package.CreateEntry(part.Key).Open());
            writer.Write(part.Value);
        }
    }

    [Theory]
    [InlineData("exception", "list")]
    [InlineData("invalid-json", "list")]
    [InlineData("missing-result", "list")]
    [InlineData("missing-result", "operation-result")]
    public async Task BackendFailure_UsesToolErrorWithoutPrivateDetails(string failureMode, string action)
    {
        using var cancellation = new CancellationTokenSource();
        var input = new Pipe();
        var outputPipe = new Pipe();
        var backend = new ListBackend { FailureMode = failureMode };
        var host = await ProgramTransportTestHost.StartAsync(
            input, outputPipe, cancellation.Token, "ErrorPrivacyClient", () => backend);
        try
        {
            var args = new Dictionary<string, object?>
            {
                ["action"] = action
            };
            if (action == "operation-result")
            {
                args["workbook_session_id"] = "owned-session";
                args["operation_id"] = Guid.NewGuid().ToString();
            }
            var result = await host.Client.CallToolAsync("file_read", args);
            Assert.True(result.IsError);
            var text = Assert.Single(result.Content.OfType<TextContentBlock>()).Text;
            Assert.DoesNotContain("synthetic-private-detail", text, StringComparison.Ordinal);
            if (failureMode is "missing-result" or "invalid-json")
            {
                var payload = Assert.IsType<JsonElement>(result.StructuredContent);
                using var parsedText = JsonDocument.Parse(text);
                Assert.True(JsonElement.DeepEquals(parsedText.RootElement, payload));

                var message = action == "list"
                    ? "Service returned an invalid session list. Check the original controller before continuing."
                    : $"Read operation 'session.{action}' returned no result.";
                using var expected = JsonDocument.Parse($$"""
                    {
                        "success": false,
                        "errorMessage": "{{message}}",
                        "errorCategory": "InvalidResponse",
                        "command": "session.{{action}}"
                    }
                    """);
                Assert.True(JsonElement.DeepEquals(expected.RootElement, payload), payload.GetRawText());
            }
            else
            {
                Assert.Equal("An error occurred invoking 'file_read'.", text);
                Assert.Null(result.StructuredContent);
            }
        }
        finally
        {
            await ProgramTransportTestHost.StopAsync(host.Client, input, outputPipe, host.ServerTask, output, cancellation);
        }
    }

    [Fact]
    public async Task IndependentHosts_ShutdownDoesNotResetAnotherHost()
    {
        using var firstCancellation = new CancellationTokenSource();
        using var secondCancellation = new CancellationTokenSource();
        var firstInput = new Pipe();
        var firstOutput = new Pipe();
        var secondInput = new Pipe();
        var secondOutput = new Pipe();
        var firstBackend = new ListBackend();
        var secondBackend = new ListBackend();
        var first = await ProgramTransportTestHost.StartAsync(
            firstInput, firstOutput, firstCancellation.Token, "FirstHost", () => firstBackend);
        var second = await ProgramTransportTestHost.StartAsync(
            secondInput, secondOutput, secondCancellation.Token, "SecondHost", () => secondBackend);
        var firstStopped = false;
        try
        {
            var args = new Dictionary<string, object?> { ["action"] = "list" };
            Assert.False((await first.Client.CallToolAsync("file_read", args)).IsError is true);
            Assert.False((await second.Client.CallToolAsync("file_read", args)).IsError is true);
            await ProgramTransportTestHost.StopAsync(first.Client, firstInput, firstOutput, first.ServerTask, output, firstCancellation);
            firstStopped = true;
            Assert.True(firstBackend.Disposed);
            Assert.False(secondBackend.Disposed);
            Assert.False((await second.Client.CallToolAsync("file_read", args)).IsError is true);
        }
        finally
        {
            if (!firstStopped)
                await ProgramTransportTestHost.StopAsync(first.Client, firstInput, firstOutput, first.ServerTask, output, firstCancellation);
            await ProgramTransportTestHost.StopAsync(second.Client, secondInput, secondOutput, second.ServerTask, output, secondCancellation);
        }
        Assert.True(secondBackend.Disposed);
    }

    private sealed class ListBackend : IServiceBridgeBackend
    {
        internal bool Disposed { get; private set; }
        internal string? FailureMode { get; init; }
        public Task<ServiceResponse> ProcessAsync(ServiceRequest request)
        {
            ObjectDisposedException.ThrowIf(Disposed, this);
            if (FailureMode == "exception")
                throw new InvalidOperationException("synthetic-private-detail");
            if (FailureMode is "invalid-json" or "missing-result")
                return Task.FromResult(new ServiceResponse { Success = true, Result = FailureMode == "invalid-json" ? "synthetic-private-detail" : null });
            return Task.FromResult(new ServiceResponse { Success = true, Result = """{"success":true,"sessions":[],"count":0}""" });
        }
        public void RevealSession(string sessionId) => throw new InvalidOperationException("Unexpected reveal.");
        public void Dispose() => Disposed = true;
    }
}
