using System.Text.Json;
using ModelContextProtocol.Protocol;
using Sbroenne.ExcelMcp.Service;
using Xunit;

namespace Sbroenne.ExcelMcp.McpServer.Tests.Integration.Tools;

[Collection("RecordingProgramTransport")]
[Trait("Category", "Integration")]
[Trait("Speed", "Fast")]
[Trait("Layer", "McpServer")]
[Trait("Feature", "McpProtocol")]
[Trait("RequiresExcel", "false")]
public sealed class BatchToolProtocolTests(RecordingProgramTransportFixture fixture)
{
    [Theory]
    [InlineData("""[{"command":"session.list","command":"session.close","args":{"save":true}}]""")]
    [InlineData("""[{"command":"session.save"},{"command":"session.close","args":{"save":false,"save":true}}]""")]
    public async Task DuplicateCommandProperty_IsRejectedBeforeBinding(string commands)
    {
        var arguments = Arguments(commands);
        var call = await fixture.CallSequenceAsync("batch", arguments,
            RecordingToolTest.Success("""{"success":true}"""));

        Assert.Empty(call.Requests);
        Assert.True(call.Result.IsError);
        using var output = Parse(call.Result);
        Assert.Equal("InvalidInput", output.RootElement.GetProperty("errorCategory").GetString());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RelativeInputFile_IsRejectedWithoutDispatch(bool batch)
    {
        Dictionary<string, object?> arguments = batch
            ? Arguments("""[{"command":"powerquery.evaluate","args":{"mCodeFile":"relative.m"}}]""")
            : new() { ["action"] = "evaluate", ["workbook_session_id"] = "recording-session", ["m_code_file"] = "relative.m" };
        var call = await fixture.CallSequenceAsync(batch ? "batch" : "powerquery", arguments,
            RecordingToolTest.Success("""{"success":true}"""));

        Assert.Empty(call.Requests);
        Assert.True(call.Result.IsError);
        using var output = Parse(call.Result);
        var failure = batch ? output.RootElement.GetProperty("results")[0] : output.RootElement;
        Assert.Equal("InvalidInput", failure.GetProperty("errorCategory").GetString());
        Assert.Contains("absolute", failure.GetProperty("errorMessage").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData("drawing", "drawing.add-image", """{"sheet_name":"Data","image_path":"relative.png"}""",
        """{"sheetName":"Data","imagePath":"relative.png"}""")]
    [InlineData("worksheet_style", "worksheetstyle.add-image", """{"sheet_name":"Data","cell_address":"A1","image_path":"relative.png"}""",
        """{"sheetName":"Data","cellAddress":"A1","imagePath":"relative.png"}""")]
    [InlineData("querytable", "querytable.create-text",
        """{"query_table_name":"Example","sheet_name":"Data","destination_address":"A1","source_path":"relative.csv"}""",
        """{"queryTableName":"Example","sheetName":"Data","destinationAddress":"A1","sourcePath":"relative.csv"}""")]
    [InlineData("workbook", "workbook.apply-theme", """{"theme_path":"relative.thmx"}""", """{"themePath":"relative.thmx"}""")]
    public async Task LocalFileActions_RejectRelativePathsBeforeDispatch(
        string tool, string command, string directArgs, string batchArgs)
    {
        var direct = JsonSerializer.Deserialize<Dictionary<string, object?>>(directArgs)!;
        direct["action"] = command[(command.IndexOf('.') + 1)..];
        direct["workbook_session_id"] = "recording-session";
        var directCall = await fixture.CallSequenceAsync(tool, direct, RecordingToolTest.Success("""{"success":true}"""));
        Assert.Empty(directCall.Requests);
        Assert.True(directCall.Result.IsError);
        using var directOutput = Parse(directCall.Result);
        Assert.Equal("InvalidInput", directOutput.RootElement.GetProperty("errorCategory").GetString());
        Assert.Contains("absolute", directOutput.RootElement.GetProperty("errorMessage").GetString(), StringComparison.OrdinalIgnoreCase);

        var batch = Arguments($$"""[{"command":"{{command}}","args":{{batchArgs}}}]""");
        var batchCall = await fixture.CallSequenceAsync("batch", batch, RecordingToolTest.Success("""{"success":true}"""));
        Assert.Empty(batchCall.Requests);
        Assert.True(batchCall.Result.IsError);
        using var batchOutput = Parse(batchCall.Result);
        var failure = batchOutput.RootElement.GetProperty("results")[0];
        Assert.Equal("InvalidInput", failure.GetProperty("errorCategory").GetString());
        Assert.Contains("absolute", failure.GetProperty("errorMessage").GetString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Discovery_AdvertisesDefaultsAndNestedEntryNames()
    {
        var tool = Assert.Single(await fixture.ListToolsAsync(), tool => tool.Name == "batch");
        Assert.True(tool.ProtocolTool.Annotations!.DestructiveHint);
        Assert.False(tool.ProtocolTool.Annotations.ReadOnlyHint == true);
        Assert.False(tool.ProtocolTool.Annotations.IdempotentHint == true);
        var properties = tool.JsonSchema.GetProperty("properties");
        Assert.False(properties.GetProperty("stop_on_error").GetProperty("default").GetBoolean());
        Assert.Equal("array", properties.GetProperty("commands").GetProperty("type").GetString());
        var entry = properties.GetProperty("commands").GetProperty("items").GetProperty("properties");
        Assert.True(entry.TryGetProperty("command", out _));
        Assert.True(entry.TryGetProperty("sessionId", out _));
        Assert.True(entry.TryGetProperty("args", out _));
        Assert.Contains("stop_on_error:true", tool.Description);
    }

    [Theory]
    [InlineData("worksheet_style", "worksheetstyle", "sheet_name", "sheetName")]
    [InlineData("range_format", "rangeformat", "range_address", "rangeAddress")]
    [InlineData("powerquery", "powerquery", "m_code_file", "mCodeFile")]
    [InlineData("file", "session", "open_workbook_id", "workbookId")]
    [InlineData("file", "session", "allow_remembered_trust", "allowRememberedTrust")]
    [InlineData("file_read", "session", "file_path", "filePath")]
    [InlineData("powerquery_trace_read", "powerquerytrace", "workbook_session_id", "workbookSessionId")]
    public async Task Discovery_ExposesExactBatchCommandAndArgumentNames(
        string toolName, string category, string parameter, string batchKey)
    {
        var tool = Assert.Single(await fixture.ListToolsAsync(), tool => tool.Name == toolName);
        var properties = tool.JsonSchema.GetProperty("properties");
        Assert.Contains($"Batch command: {category}.{{action}}.",
            properties.GetProperty("action").GetProperty("description").GetString(), StringComparison.Ordinal);
        Assert.Contains($"Batch args key: {batchKey}.",
            properties.GetProperty(parameter).GetProperty("description").GetString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("sheet.list", "worksheet_read", "list", true)]
    [InlineData("sheet.copy-to-file", "worksheet", "copy-to-file", false)]
    [InlineData("session.open", "file", "open", false)]
    [InlineData("session.save", "file", "save", true)]
    [InlineData("session.list", "file_read", "list", false)]
    [InlineData("session.notices", "file_read", "notices", true)]
    public void CommandIdentity_UsesTheAdvertisedToolAndActionSessionRequirement(
        string command, string tool, string action, bool requiresSession)
    {
        Assert.Equal((tool, action, requiresSession), McpActionContract.GetOperation(command));
    }

    [Fact]
    public async Task Run_ForwardsCommandAndReturnsIndexedResult()
    {
        var call = await fixture.CallToolAsync("batch", new()
        {
            ["action"] = "run",
            ["workbook_session_id"] = "recording-session",
            ["commands"] = new[]
            {
                new { command = "range.get-values", args = new { sheetName = "Data", rangeAddress = "A1" } }
            }
        }, RecordingToolTest.Success("""{"success":true,"values":[[42]]}"""),
            "range.get-values", """{"sheetName":"Data","rangeAddress":"A1"}""");

        using var output = JsonDocument.Parse(call.JsonResult);
        var root = output.RootElement;
        Assert.False(call.Result.IsError == true);
        Assert.True(JsonElement.DeepEquals(root, call.Result.StructuredContent!.Value));
        Assert.True(root.GetProperty("success").GetBoolean());
        Assert.Equal(1, root.GetProperty("totalCount").GetInt32());
        Assert.Equal(1, root.GetProperty("executedCount").GetInt32());
        Assert.False(root.GetProperty("stoppedEarly").GetBoolean());
        var item = Assert.Single(root.GetProperty("results").EnumerateArray());
        Assert.Equal(0, item.GetProperty("index").GetInt32());
        Assert.Equal("range.get-values", item.GetProperty("command").GetString());
        Assert.True(item.GetProperty("success").GetBoolean());
        Assert.Equal("[[42]]", item.GetProperty("values").GetRawText());
    }

    [Theory]
    [InlineData("SHEET.list", "sheet.list", "recording-session")]
    [InlineData("sheet.LIST", "sheet.list", "recording-session")]
    [InlineData("ShEeT.LiSt", "sheet.list", "recording-session")]
    [InlineData("SESSION.LIST", "session.list", null)]
    public async Task MixedCase_UsesCanonicalDispatchAndRetainsOriginalCommand(
        string command, string canonicalCommand, string? sessionId)
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            JsonSerializer.Serialize(new[] { new { command } })),
            RecordingToolTest.Success("""{"success":true,"sheets":[],"sessions":[]}"""));
        Assert.False(call.Result.IsError == true);
        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), canonicalCommand, sessionId, null);
        using var output = Parse(call.Result);
        Assert.Equal(command, output.RootElement.GetProperty("results")[0].GetProperty("command").GetString());
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("""{"success":true}""", false)]
    [InlineData("""{"saved":false}""", false)]
    [InlineData("""{"saved":"true"}""", false)]
    [InlineData("""{"saved":true,"sessionId":"other"}""", false)]
    [InlineData("""{"saved":true,"workbook_session_id":"other"}""", false)]
    [InlineData("""{"success":false,"sessionId":"other","errorCategory":"Busy"}""", false)]
    [InlineData("""{"saved":false,"saved":true}""", false)]
    [InlineData("""{"saved":true}""", true)]
    public async Task SaveReceipt_RequiresConfirmationBeforeDiscardingTheWorkbook(string? payload, bool confirmed)
    {
        var arguments = Arguments("""[{"command":"session.save"},{"command":"session.close","args":{"save":false}}]""");
        arguments.Remove("stop_on_error");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            new ServiceResponse { Success = true, SessionId = "recording-session", Result = payload },
            RecordingToolTest.Success("""{"success":true}"""));

        Assert.Equal(!confirmed, call.Result.IsError == true);
        Assert.Equal(confirmed ? 2 : 1, call.Requests.Length);
        RecordingToolTest.AssertRequest(call.Requests[0], "session.save", "recording-session", null);
        using var output = Parse(call.Result);
        var root = output.RootElement;
        Assert.Equal(confirmed, root.GetProperty("success").GetBoolean());
        Assert.Equal(2, root.GetProperty("totalCount").GetInt32());
        Assert.Equal(call.Requests.Length, root.GetProperty("executedCount").GetInt32());
        Assert.Equal(!confirmed, root.GetProperty("stoppedEarly").GetBoolean());
        var results = root.GetProperty("results");
        Assert.Equal(call.Requests.Length, results.GetArrayLength());
        var item = results[0];
        Assert.Equal(0, item.GetProperty("index").GetInt32());
        Assert.Equal("session.save", item.GetProperty("command").GetString());
        Assert.Equal(confirmed, item.GetProperty("success").GetBoolean());
        if (!confirmed)
        {
            Assert.Equal("InvalidResponse", item.GetProperty("errorCategory").GetString());
            Assert.Equal("unknown", item.GetProperty("partialState").GetProperty("outcome").GetString());
            return;
        }

        Assert.True(item.GetProperty("saved").GetBoolean());
        RecordingToolTest.AssertRequest(call.Requests[1], "session.close", "recording-session", """{"save":false}""");
        Assert.Equal("session.close", results[1].GetProperty("command").GetString());
        Assert.True(results[1].GetProperty("success").GetBoolean());
    }

    [Theory]
    [InlineData(true, "InvalidResponse")]
    [InlineData(false, "Busy")]
    public async Task SaveReceipt_RejectsRepliesForAnUnrelatedSession(bool delivered, string category)
    {
        var call = await fixture.CallSequenceAsync("file", new()
        {
            ["action"] = "save",
            ["workbook_session_id"] = "recording-session"
        }, new ServiceResponse
        {
            Success = delivered,
            SessionId = "other",
            ErrorCategory = delivered ? null : "Busy",
            Result = delivered ? """{"saved":true}""" : null
        });

        Assert.True(call.Result.IsError);
        using var output = Parse(call.Result);
        var item = output.RootElement;
        Assert.False(item.GetProperty("success").GetBoolean());
        Assert.Equal("recording-session", item.GetProperty("workbook_session_id").GetString());
        Assert.Equal(category, item.GetProperty("errorCategory").GetString());
        Assert.Equal("unknown", item.GetProperty("partialState").GetProperty("outcome").GetString());
    }

    [Theory]
    [InlineData("session.save", "{}", true)]
    [InlineData("session.close", """{"save":true}""", true)]
    [InlineData("Workbook.SAVE-AS", """{"targetPath":"existing.xlsx"}""", true)]
    [InlineData("workbook.save-copy-as", """{"targetPath":"existing.xlsx"}""", true)]
    [InlineData("workbook.save-as", """{"targetPath":"existing.xlsx","unknown":true}""", false)]
    public async Task Batch_RejectedSave_DoesNotDispatchDiscard(string command, string args, bool dispatched)
    {
        var arguments = Arguments($$$"""
            [{"command":"{{{command}}}","args":{{{args}}}},{"command":"session.close","args":{"save":false}}]
            """);
        arguments.Remove("stop_on_error");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            new ServiceResponse { ErrorCategory = "Busy", ErrorMessage = "Save refused." },
            RecordingToolTest.Success("""{"success":true}"""));

        Assert.True(call.Result.IsError);
        if (dispatched)
            Assert.Equal(command.ToLowerInvariant(), Assert.Single(call.Requests).Command);
        else
            Assert.Empty(call.Requests);
        using var output = Parse(call.Result);
        var root = output.RootElement;
        Assert.True(root.GetProperty("stoppedEarly").GetBoolean());
        var row = Assert.Single(root.GetProperty("results").EnumerateArray());
        Assert.Equal(command, row.GetProperty("command").GetString());
        Assert.Equal(dispatched ? "Busy" : "InvalidInput", row.GetProperty("errorCategory").GetString());
    }

    [Theory]
    [InlineData("""{"outcome":"unknown","save":{"hasUnsavedChanges":null}}""")]
    [InlineData("""{"save":{"hasUnsavedChanges":true,"excelReportedSaveSucceeded":null}}""")]
    [InlineData("""{"save":{"hasUnsavedChanges":true,"excelReportedSaveSucceeded":true}}""")]
    public async Task UnverifiedSave_StopsBeforeDiscardingTheWorkbook(string partialState)
    {
        var arguments = Arguments("""[{"command":"session.save"},{"command":"session.close","args":{"save":false}}]""");
        arguments.Remove("stop_on_error");
        var call = await fixture.CallSequenceAsync("batch", arguments, new ServiceResponse
        {
            ErrorCategory = "Busy",
            PartialState = partialState
        });

        Assert.True(call.Result.IsError);
        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "session.save", "recording-session", null);
        using var output = Parse(call.Result);
        Assert.Equal(1, output.RootElement.GetProperty("executedCount").GetInt32());
    }

    [Fact]
    public async Task UnconfirmedPatchStopsBeforeSaveByDefault()
    {
        var arguments = Arguments("""[{"command":"range.patch-cells","args":{"sheetName":"Sheet1","patchOptions":{"edits":[{"address":"C2","expected":{"value":2},"replacement":{"formula":"=SUM("}}]}}},{"command":"session.save"}]""");
        arguments.Remove("stop_on_error");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            new ServiceResponse
            {
                Success = false,
                ErrorCategory = "ComInterop",
                ErrorMessage = "Formula assignment failed.",
                PartialState = """{"outcome":"unknown","unconfirmedAddress":"C2"}"""
            },
            RecordingToolTest.Success("""{"saved":true}"""));

        Assert.Equal("range.patch-cells", Assert.Single(call.Requests).Command);
        using var output = Parse(call.Result);
        Assert.True(call.Result.IsError);
        Assert.True(output.RootElement.GetProperty("stoppedEarly").GetBoolean());
    }

    [Theory]
    [InlineData("Timeout", null)]
    [InlineData("Cancelled", null)]
    [InlineData("ExcelProcessDied", null)]
    [InlineData("ComInterop", """{"diagnostics":{"execution":{"complete":true,"callbackReturned":true}}}""")]
    [InlineData("ExcelDisconnected", null)]
    [InlineData("ExcelDisconnected", """{"outcome":"completed"}""")]
    [InlineData("ServiceUnavailable", """{"outcome":"unknown","message":"Work may still be running."}""")]
    [InlineData("ComInterop", """{"outcome":"unknown","retained":true}""")]
    public async Task UnconfirmedCompletion_StopsBeforeAnotherWorkbookEvenWhenContinueIsDefault(
        string category, string? partialState)
    {
        var arguments = Arguments(
            """[{"command":"sheet.list"},{"command":"sheet.list","sessionId":"another-workbook"}]""");
        arguments.Remove("stop_on_error");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            new ServiceResponse
            {
                Success = false,
                ErrorCategory = category,
                ErrorMessage = "Original operation did not confirm completion.",
                PartialState = partialState
            },
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));
        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "sheet.list", "recording-session", null);
        using var output = Parse(call.Result);
        Assert.True(call.Result.IsError);
        Assert.Equal(2, output.RootElement.GetProperty("totalCount").GetInt32());
        Assert.Equal(1, output.RootElement.GetProperty("executedCount").GetInt32());
        Assert.True(output.RootElement.GetProperty("stoppedEarly").GetBoolean());
        var failure = Assert.Single(output.RootElement.GetProperty("results").EnumerateArray());
        Assert.Equal(category, failure.GetProperty("errorCategory").GetString());
        Assert.Equal("Original operation did not confirm completion.", failure.GetProperty("errorMessage").GetString());
        if (partialState is not null)
        {
            using var expected = JsonDocument.Parse(partialState);
            Assert.True(JsonElement.DeepEquals(expected.RootElement, failure.GetProperty("partialState")));
        }
    }

    [Theory]
    [InlineData(false, 3)]
    [InlineData(true, 2)]
    public async Task Failure_PreservesEarlierResultsAndOptionalStop(bool stopOnError, int expectedCount)
    {
        var arguments = Arguments(
            """
               [{"command":"range.get-values","args":{"sheetName":"Data","rangeAddress":"A1"}},
                {"command":"range.get-values","args":{"sheetName":"Data","rangeAddress":"B1"}},
                {"command":"range.get-values","args":{"sheetName":"Data","rangeAddress":"C1"}}]
            """,
            stopOnError);
        if (!stopOnError)
            arguments.Remove("stop_on_error");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            RecordingToolTest.Success("""{"success":true,"values":[[17]]}"""),
            new ServiceResponse
            {
                Success = false,
                ErrorMessage = "Original COM failure",
                ErrorCategory = "ComInterop",
                ExceptionType = "COMException",
                HResult = "0x800A03EC",
                InnerError = "Original cause",
                PartialState = """{"retained":true}"""
            },
            RecordingToolTest.Success("""{"success":true,"values":[[false,0,null]]}"""));

        using var output = Parse(call.Result);
        var root = output.RootElement;
        Assert.True(call.Result.IsError);
        Assert.False(root.GetProperty("success").GetBoolean());
        Assert.Equal(3, root.GetProperty("totalCount").GetInt32());
        Assert.Equal(expectedCount, root.GetProperty("executedCount").GetInt32());
        Assert.Equal(stopOnError, root.GetProperty("stoppedEarly").GetBoolean());
        Assert.Equal(expectedCount, call.Requests.Length);
        for (var index = 0; index < expectedCount; index++)
            RecordingToolTest.AssertRequest(call.Requests[index], "range.get-values", "recording-session",
                JsonSerializer.Serialize(new { sheetName = "Data", rangeAddress = $"{(char)('A' + index)}1" }));
        var results = root.GetProperty("results");
        Assert.Equal("[[17]]", results[0].GetProperty("values").GetRawText());
        var failure = results[1];
        Assert.False(failure.GetProperty("success").GetBoolean());
        Assert.Equal(1, failure.GetProperty("index").GetInt32());
        Assert.Equal("Original COM failure", failure.GetProperty("errorMessage").GetString());
        Assert.Equal("ComInterop", failure.GetProperty("errorCategory").GetString());
        Assert.Equal("0x800A03EC", failure.GetProperty("hresult").GetString());
        Assert.Equal("Original cause", failure.GetProperty("innerError").GetString());
        Assert.True(failure.GetProperty("partialState").GetProperty("retained").GetBoolean());
        if (!stopOnError)
        {
            Assert.True(results[2].GetProperty("success").GetBoolean());
            Assert.Equal(2, results[2].GetProperty("index").GetInt32());
            Assert.Equal("[[false,0,null]]", results[2].GetProperty("values").GetRawText());
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DeliveredNegativeResult_FailsBatch(bool stopOnError)
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            """[{"command":"sheet.list"},{"command":"sheet.list"}]""", stopOnError),
            RecordingToolTest.Success("""{"success":false,"errorMessage":"Operation failed","errorCategory":"Conflict"}"""),
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));
        using var output = Parse(call.Result);
        Assert.True(call.Result.IsError);
        Assert.Equal(stopOnError ? 1 : 2, call.Requests.Length);
        Assert.All(call.Requests, request =>
            RecordingToolTest.AssertRequest(request, "sheet.list", "recording-session", null));
        Assert.Equal("Conflict", output.RootElement.GetProperty("results")[0].GetProperty("errorCategory").GetString());
    }

    [Theory]
    [InlineData("session.open")]
    [InlineData("session.create")]
    [InlineData("session.attach")]
    public async Task SessionStartup_CapturesDefaultAndHonorsEntryOverride(string command)
    {
        var arguments = Arguments(JsonSerializer.Serialize(new object[]
        {
            new
            {
                command,
                args = command == "session.attach"
                    ? JsonSerializer.SerializeToElement(new { workbookId = "discovered-workbook" })
                    : JsonSerializer.SerializeToElement(new { filePath = @"C:\fixture.xlsx" })
            },
            new { command = "sheet.list", sessionId = "override-session" },
            new { command = "sheet.list" }
        }));
        arguments.Remove("workbook_session_id");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            RecordingToolTest.Success("""{"success":true,"sessionId":"new-session"}"""),
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""),
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));
        using var output = Parse(call.Result);
        Assert.False(call.Result.IsError == true);
        Assert.Equal(3, call.Requests.Length);
        var commands = Assert.IsType<JsonElement>(arguments["commands"]);
        RecordingToolTest.AssertRequest(call.Requests[0], command, null, commands[0].GetProperty("args").GetRawText());
        RecordingToolTest.AssertRequest(call.Requests[1], "sheet.list", "override-session", null);
        RecordingToolTest.AssertRequest(call.Requests[2], "sheet.list", "new-session", null);
        var startup = output.RootElement.GetProperty("results")[0];
        Assert.Equal("new-session", startup.GetProperty("workbook_session_id").GetString());
        Assert.False(startup.TryGetProperty("sessionId", out _));
    }

    [Theory]
    [InlineData("session.open", """{"success":true}""", false, null)]
    [InlineData("session.create", """{"success":true,"sessionId":42}""", false, null)]
    [InlineData("session.attach", """{"success":true,"sessionId":" "}""", true, null)]
    [InlineData("session.open", """{"success":true,"sessionId":"already-open"}""", false, "new-session")]
    [InlineData("session.create", """{"sessionId":"opened","workbook_session_id":"other"}""", false, null)]
    [InlineData("session.open", """{"sessionId":"opened","partialState":{"outcome":"unknown"}}""", false, null)]
    public async Task MalformedStartupReply_PreservesEarlierResultsAndStopsBatch(
        string command, string reply, bool explicitDefault, string? conflictingEnvelopeSessionId)
    {
        var arguments = Arguments(JsonSerializer.Serialize(new object[]
        {
            new { command = "sheet.list", sessionId = "already-open" },
            new
            {
                command,
                args = command == "session.attach"
                    ? JsonSerializer.SerializeToElement(new { workbookId = "fixture-workbook" })
                    : JsonSerializer.SerializeToElement(new { filePath = @"C:\fixture.xlsx" })
            },
            conflictingEnvelopeSessionId is null
                ? new { command = "sheet.list", sessionId = "already-open" }
                : new { command = "sheet.list" }
        }));
        if (!explicitDefault)
            arguments.Remove("workbook_session_id");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""),
            new ServiceResponse { Success = true, SessionId = conflictingEnvelopeSessionId, Result = reply },
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));

        Assert.True(call.Result.IsError);
        Assert.Equal(new[] { "sheet.list", command }, call.Requests.Select(request => request.Command));
        using var output = Parse(call.Result);
        var root = output.RootElement;
        var results = root.GetProperty("results");
        Assert.True(root.GetProperty("stoppedEarly").GetBoolean());
        Assert.Equal(2, root.GetProperty("executedCount").GetInt32());
        Assert.Equal(2, results.GetArrayLength());
        Assert.True(results[0].GetProperty("success").GetBoolean());
        Assert.Equal(0, results[0].GetProperty("index").GetInt32());
        Assert.False(results[1].GetProperty("success").GetBoolean());
        Assert.Equal(1, results[1].GetProperty("index").GetInt32());
        Assert.Equal("InvalidResponse", results[1].GetProperty("errorCategory").GetString());
        Assert.Equal("unknown", results[1].GetProperty("partialState").GetProperty("outcome").GetString());
    }

    [Theory]
    [InlineData("open", "file")]
    [InlineData("create", "file")]
    [InlineData("test", "file_read")]
    public async Task FileFailure_RetainsTheSameSuppliedPathAsTheIndividualTool(string action, string tool)
    {
        const string path = @"C:\fixture\requested.invalid";
        var response = new ServiceResponse
        {
            Success = false,
            ErrorCategory = "InvalidInput",
            ErrorMessage = "Requested file operation failed.",
            ExceptionType = nameof(ArgumentException),
            InnerError = "Original file error"
        };
        var single = await fixture.CallSequenceAsync(tool, new()
        {
            ["action"] = action,
            ["file_path"] = path
        }, response);
        var batch = await fixture.CallSequenceAsync("batch", Arguments(JsonSerializer.Serialize(new[]
        {
            new { command = $"session.{action}", args = new { filePath = path } }
        })), response);
        using var normal = Parse(single.Result);
        using var output = Parse(batch.Result);
        var item = output.RootElement.GetProperty("results")[0];
        Assert.Equal(path, item.GetProperty("filePath").GetString());
        var expected = System.Text.Json.Nodes.JsonNode.Parse(normal.RootElement.GetRawText())!.AsObject();
        expected["index"] = 0;
        expected["command"] = $"session.{action}";
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(expected), item));
        Assert.True(batch.Result.IsError);
        Assert.Single(batch.Requests);
    }

    [Theory]
    [InlineData("list")]
    [InlineData("summarize")]
    public async Task TraceFilter_RemainsAnArgumentRatherThanASessionBinding(string action)
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(JsonSerializer.Serialize(new[]
        {
            new { command = $"powerquerytrace.{action}", sessionId = "ignored-entry-binding",
                args = new { workbookSessionId = "selected-trace-session" } }
        })), RecordingToolTest.Success("""{"success":true,"traces":[]}"""));
        Assert.False(call.Result.IsError == true);
        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), $"powerquerytrace.{action}",
            null, """{"workbookSessionId":"selected-trace-session"}""");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task SessionSave_UsesTheSameSessionFieldAsTheFileTool(bool success)
    {
        var response = new ServiceResponse
        {
            Success = success,
            SessionId = "recording-session",
            Result = JsonSerializer.Serialize(new { success, sessionId = "recording-session", saved = success }),
            ErrorCategory = success ? null : "ComInterop",
            ErrorMessage = success ? null : "Save failed; workbook retained."
        };
        var single = await fixture.CallSequenceAsync("file", new()
        {
            ["action"] = "save",
            ["workbook_session_id"] = "recording-session"
        }, response);
        var batch = await fixture.CallSequenceAsync("batch", Arguments("""[{"command":"session.save"}]"""), response);
        using var normal = Parse(single.Result);
        using var output = Parse(batch.Result);
        var item = output.RootElement.GetProperty("results")[0];
        Assert.Equal("recording-session", item.GetProperty("workbook_session_id").GetString());
        Assert.False(item.TryGetProperty("sessionId", out _));
        var expected = System.Text.Json.Nodes.JsonNode.Parse(normal.RootElement.GetRawText())!.AsObject();
        expected["index"] = 0;
        expected["command"] = "session.save";
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(expected), item));
        Assert.Equal(!success, batch.Result.IsError == true);
    }

    [Fact]
    public async Task OperationResult_ForwardsOriginalControllerAndPreservesUnknown()
    {
        var id = Guid.NewGuid();
        var prior = Guid.NewGuid();
        var call = await fixture.CallSequenceAsync("file_read", new()
        {
            ["action"] = "operation-result",
            ["workbook_session_id"] = "recording-session",
            ["operation_id"] = id.ToString(),
            ["original_controller_id"] = prior.ToString()
        }, RecordingToolTest.Success("""{"state":"unknown","historicalEvidence":{"status":"disabled"}}"""));
        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "session.operation-result", "recording-session",
            JsonSerializer.Serialize(new { operationId = id, originalControllerId = prior }));
        using var result = Parse(call.Result);
        Assert.Equal("unknown", result.RootElement.GetProperty("state").GetString());
        Assert.Equal("disabled", result.RootElement.GetProperty("historicalEvidence").GetProperty("status").GetString());
    }

    [Theory]
    [InlineData("session.save", "completed")]
    [InlineData("table.append", "pending")]
    [InlineData(null, "unknown")]
    public async Task OperationResult_PreservesTrackedCommandAndLookupEnvelope(string? trackedCommand, string state)
    {
        const string session = "recording-session";
        const string lookup = "Session.Operation-Result";
        var id = Guid.NewGuid();
        var receipts = new OperationReceipts();
        if (trackedCommand is not null)
        {
            Assert.Equal(OperationReceipts.Admission.Accepted, receipts.TryBegin(id, trackedCommand, session, out var operation));
            if (trackedCommand == "session.save")
                receipts.Complete(operation, RecordingToolTest.Success(
                    JsonSerializer.Serialize(new { success = true, sessionId = session, saved = true })));
        }
        var args = new { operationId = id };
        var response = receipts.Lookup(JsonSerializer.Serialize(args), session);
        var single = await fixture.CallSequenceAsync("file_read", new()
        {
            ["action"] = "operation-result",
            ["workbook_session_id"] = session,
            ["operation_id"] = id.ToString()
        }, response);
        var batch = await fixture.CallSequenceAsync("batch", Arguments(
            JsonSerializer.Serialize(new[] { new { command = lookup, args } })), response);

        RecordingToolTest.AssertRequest(Assert.Single(batch.Requests), "session.operation-result", session, JsonSerializer.Serialize(args));
        Assert.False(single.Result.IsError == true);
        Assert.False(batch.Result.IsError == true);
        using var normal = Parse(single.Result);
        using var output = Parse(batch.Result);
        var item = Assert.Single(output.RootElement.GetProperty("results").EnumerateArray());
        Assert.Equal(lookup, item.GetProperty("command").GetString());
        Assert.Equal(id, item.GetProperty("operationId").GetGuid());
        Assert.Equal(state, item.GetProperty("state").GetString());
        var expected = System.Text.Json.Nodes.JsonNode.Parse(normal.RootElement.GetRawText())!.AsObject();
        if (trackedCommand is not null)
        {
            Assert.Equal(trackedCommand, expected["command"]!.GetValue<string>());
            Assert.Equal(trackedCommand, item.GetProperty("trackedCommand").GetString());
            expected["trackedCommand"] = trackedCommand;
        }
        expected["command"] = lookup;
        expected["index"] = 0;
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(expected), item));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("""{"saved":false}""")]
    [InlineData("""{"saved":"true"}""")]
    [InlineData("""{"saved":false,"saved":true}""")]
    [InlineData("""{"saved":true,"workbook_session_id":"other"}""")]
    [InlineData("""{"saved":true,"partialState":{"outcome":"unknown"}}""")]
    public async Task CloseWithSave_StopsBeforeNextEntryWithoutValidConfirmation(string? payload)
    {
        var arguments = Arguments("""[{"command":"session.close","args":{"save":true}},{"command":"sheet.list"}]""");
        arguments.Remove("stop_on_error");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            new ServiceResponse { Success = true, SessionId = "recording-session", Result = payload },
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));

        Assert.True(call.Result.IsError);
        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "session.close", "recording-session", """{"save":true}""");
        using var output = Parse(call.Result);
        Assert.True(output.RootElement.GetProperty("stoppedEarly").GetBoolean());
        var item = Assert.Single(output.RootElement.GetProperty("results").EnumerateArray());
        Assert.Equal("InvalidResponse", item.GetProperty("errorCategory").GetString());
        Assert.Equal("unknown", item.GetProperty("partialState").GetProperty("outcome").GetString());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Close_ClearsOnlySuccessfullyClosedDefaultSession(bool success)
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            """[{"command":"session.close"},{"command":"sheet.list"}]"""),
            new ServiceResponse { Success = success, Result = JsonSerializer.Serialize(new { success }) },
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));
        using var output = Parse(call.Result);
        Assert.Equal(2, call.Requests.Length);
        RecordingToolTest.AssertRequest(call.Requests[0], "session.close", "recording-session", null);
        RecordingToolTest.AssertRequest(call.Requests[1], "sheet.list", success ? null : "recording-session", null);
        Assert.Equal(!success, call.Result.IsError == true);
    }

    [Fact]
    public async Task MixedCaseBatch_ClosingAnotherSessionPreservesDefaultUntilMatchingClose()
    {
        var arguments = Arguments("""
            [{"command":"SeSsIoN.AtTaCh","args":{"workbookId":"fixture"}},
             {"command":"SESSION.CREATE","args":{"filePath":"C:\\fixture.xlsx"}},
             {"command":"SeSsIoN.ClOsE","sessionId":"beta"},
             {"command":"sheet.list"},
             {"command":"SESSION.CLOSE","sessionId":"alpha"},
             {"command":"sheet.list"}]
            """);
        arguments.Remove("workbook_session_id");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            RecordingToolTest.Success("""{"sessionId":"alpha"}"""),
            RecordingToolTest.Success("""{"sessionId":"beta"}"""),
            RecordingToolTest.Success("""{"success":true}"""),
            RecordingToolTest.Success("""{"sheets":[]}"""),
            RecordingToolTest.Success("""{"success":true}"""),
            RecordingToolTest.Success("""{"sheets":[]}"""));

        Assert.False(call.Result.IsError == true);
        Assert.Equal(["session.attach", "session.create", "session.close", "sheet.list", "session.close", "sheet.list"],
            call.Requests.Select(request => request.Command));
        Assert.Equal([null, null, "beta", "alpha", "alpha", null], call.Requests.Select(request => request.SessionId));
        using var output = Parse(call.Result);
        var results = output.RootElement.GetProperty("results").EnumerateArray();
        Assert.Equal(["SeSsIoN.AtTaCh", "SESSION.CREATE", "SeSsIoN.ClOsE", "sheet.list", "SESSION.CLOSE", "sheet.list"],
            results.Select(item => item.GetProperty("command").GetString()));
    }

    [Fact]
    public async Task ExplicitDefault_IsNotChangedByOpeningOrClosingAnotherSession()
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            """
            [{"command":"session.create","args":{"filePath":"C:\\fixture.xlsx"}},
             {"command":"session.close","sessionId":"another-session"},
             {"command":"sheet.list"}]
            """),
            RecordingToolTest.Success("""{"success":true,"sessionId":"another-session"}"""),
            RecordingToolTest.Success("""{"success":true}"""),
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));
        using var output = Parse(call.Result);
        Assert.False(call.Result.IsError == true);
        Assert.Equal(3, call.Requests.Length);
        RecordingToolTest.AssertRequest(call.Requests[0], "session.create", null,
            """{"filePath":"C:\\fixture.xlsx"}""");
        RecordingToolTest.AssertRequest(call.Requests[1], "session.close", "another-session", null);
        RecordingToolTest.AssertRequest(call.Requests[2], "sheet.list", "recording-session", null);
    }

    [Theory]
    [InlineData("""[{"command":"sheet.list","args":"wrong"}]""", "args")]
    [InlineData("""[{"command":"sheet.list","sessionId":" "}]""", "sessionId")]
    [InlineData("""[{"command":"batch.run"}]""", "batch")]
    [InlineData("""[{"command":"service.shutdown"}]""", "service.shutdown")]
    [InlineData("""[{"command":"service.status"}]""", "service.status")]
    [InlineData("""[{"command":"service.ping"}]""", "service.ping")]
    [InlineData("""[{"command":"diag.echo","args":{"message":"hello"}}]""", "diag.echo")]
    public async Task InvalidEntry_ReportsInputErrorWithoutDispatch(string commands, string expectedMessage)
    {
        var result = await fixture.CallResultWithoutDispatchAsync("batch", Arguments(commands));
        using var output = Parse(result);
        Assert.True(result.IsError);
        var item = Assert.Single(output.RootElement.GetProperty("results").EnumerateArray());
        Assert.Equal("InvalidInput", item.GetProperty("errorCategory").GetString());
        Assert.Contains(expectedMessage, item.GetProperty("errorMessage").GetString());
    }

    [Fact]
    public async Task Failure_ExplainsNoRollbackWithoutPromisingRetainedEdits()
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            """[{"command":"session.close"},{"command":"sheet.list"}]"""),
            RecordingToolTest.Success("""{"success":true}"""),
            new ServiceResponse { Success = false, ErrorCategory = "SessionNotFound", ErrorMessage = "No active session" });
        using var output = Parse(call.Result);
        var message = output.RootElement.GetProperty("errorMessage").GetString();
        Assert.Contains("does not roll back", message, StringComparison.Ordinal);
        Assert.DoesNotContain("earlier changes remain", message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ValidationFailure_IsIndexedAndDoesNotDispatchInvalidEntry(bool stopOnError)
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            """
               [{"command":"range.get-values","args":{"sheet":"Wrong","rangeAddress":"A1"}},
                {"command":"sheet.list"}]
            """, stopOnError),
            RecordingToolTest.Success("""{"success":true,"sheets":[]}"""));
        using var output = Parse(call.Result);
        Assert.True(call.Result.IsError);
        Assert.Equal(stopOnError ? 0 : 1, call.Requests.Length);
        if (!stopOnError)
            RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "sheet.list", "recording-session", null);
        var rejected = output.RootElement.GetProperty("results")[0];
        Assert.Equal(0, rejected.GetProperty("index").GetInt32());
        Assert.Equal("InvalidInput", rejected.GetProperty("errorCategory").GetString());
        Assert.Contains("sheet", rejected.GetProperty("errorMessage").GetString());
    }

    [Theory]
    [InlineData("[]")]
    [InlineData("[null]")]
    [InlineData("[{}]")]
    [InlineData("""[{"command":"sheet.list"},{}]""")]
    public async Task MalformedList_IsRejectedBeforeAnyDispatch(string commands)
    {
        var result = await fixture.CallResultWithoutDispatchAsync("batch", Arguments(commands));
        using var output = Parse(result);
        Assert.True(result.IsError);
        Assert.Equal("InvalidInput", output.RootElement.GetProperty("errorCategory").GetString());
    }

    [Fact]
    public async Task CancelledResponse_StopsEvenWithoutStopOnError()
    {
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            """[{"command":"sheet.list"},{"command":"sheet.list"}]"""),
            new ServiceResponse { Success = false, ErrorCategory = "Cancelled", ErrorMessage = "Cancelled by owner" });
        using var output = Parse(call.Result);
        Assert.True(call.Result.IsError);
        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "sheet.list", "recording-session", null);
        Assert.True(output.RootElement.GetProperty("stoppedEarly").GetBoolean());
    }

    [Fact]
    public async Task BoundedPage_ForwardsOffsetsAndPreservesValuesAndContinuation()
    {
        const string args = """{"sheetName":"Data","rangeAddress":"A1:E10","rowOffset":3,"columnOffset":1,"pageRows":2,"pageColumns":2}""";
        const string response = """{"success":true,"sheetName":"Data","scopeAddress":"$A$1:$E$10","rangeAddress":"$B$4:$C$5","rowCount":2,"columnCount":2,"totalRowCount":10,"totalColumnCount":5,"rowOffset":3,"columnOffset":1,"hasMore":true,"nextRowOffset":3,"nextColumnOffset":3,"values":[[0,false],[null,"page"]]}""";
        var call = await fixture.CallSequenceAsync("batch", Arguments(
            "[{\"command\":\"range.get-values-page\",\"args\":" + args + "}]"),
            RecordingToolTest.Success(response));

        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "range.get-values-page", "recording-session", args);
        Assert.False(call.Result.IsError == true);
        using var output = Parse(call.Result);
        var item = Assert.Single(output.RootElement.GetProperty("results").EnumerateArray());
        using var expected = JsonDocument.Parse(response);
        foreach (var property in expected.RootElement.EnumerateObject())
            Assert.True(JsonElement.DeepEquals(property.Value, item.GetProperty(property.Name)), property.Name);
        Assert.Equal(0, item.GetProperty("index").GetInt32());
        Assert.Equal("range.get-values-page", item.GetProperty("command").GetString());
    }

    [Fact]
    public async Task AuditOpen_ForwardsReadOnlyAndBindsTheFollowingReadToItsSession()
    {
        var arguments = Arguments("""
            [{"command":"session.open","args":{"filePath":"C:/audit-fixture.xlsx","readOnly":true}},
             {"command":"range.get-values-page","args":{"sheetName":"Data","rangeAddress":"A1","pageRows":1,"pageColumns":1}}]
            """);
        arguments.Remove("workbook_session_id");
        var call = await fixture.CallSequenceAsync("batch", arguments,
            RecordingToolTest.Success("""{"success":true,"sessionId":"audit-session","auditOnly":true}"""),
            RecordingToolTest.Success("""{"success":true,"values":[[17]],"hasMore":false}"""));

        Assert.Equal(2, call.Requests.Length);
        RecordingToolTest.AssertRequest(call.Requests[0], "session.open", null,
            """{"filePath":"C:/audit-fixture.xlsx","readOnly":true}""");
        RecordingToolTest.AssertRequest(call.Requests[1], "range.get-values-page", "audit-session",
            """{"sheetName":"Data","rangeAddress":"A1","pageRows":1,"pageColumns":1}""");
        Assert.False(call.Result.IsError == true);
        using var output = Parse(call.Result);
        var results = output.RootElement.GetProperty("results");
        Assert.Equal(2, output.RootElement.GetProperty("executedCount").GetInt32());
        Assert.True(results[0].GetProperty("auditOnly").GetBoolean());
        Assert.Equal("audit-session", results[0].GetProperty("workbook_session_id").GetString());
        Assert.False(results[0].TryGetProperty("sessionId", out _));
        Assert.Equal("[[17]]", results[1].GetProperty("values").GetRawText());
        Assert.False(results[1].GetProperty("hasMore").GetBoolean());
    }

    [Theory]
    [InlineData(false, """{"success":true,"sessions":[],"count":1}""")]
    [InlineData(true, """{"success":true,"sessions":[],"count":1}""")]
    [InlineData(false, """{"sessions":[{"sessionId":"first","workbook_session_id":"second"}]}""")]
    [InlineData(true, """{"sessions":[{"sessionId":"first","workbook_session_id":"second"}]}""")]
    public async Task SessionList_DeliveredInvalidInventoryIsNotAnEmptySuccess(bool batch, string body)
    {
        var arguments = batch ? Arguments("""[{"command":"session.list"}]""") : new() { ["action"] = "list" };
        var call = await fixture.CallSequenceAsync(batch ? "batch" : "file_read", arguments,
            RecordingToolTest.Success(body));

        Assert.True(call.Result.IsError);
        using var output = Parse(call.Result);
        var item = batch ? Assert.Single(output.RootElement.GetProperty("results").EnumerateArray()) : output.RootElement;
        Assert.Equal("InvalidResponse", item.GetProperty("errorCategory").GetString());
        Assert.False(item.TryGetProperty("sessions", out _));
    }

    [Fact]
    public async Task SessionList_UsesTheSameNestedSessionAliasesAsTheIndividualTool()
    {
        var response = RecordingToolTest.Success("""
            {"success":true,"isError":false,"sessions":[{"sessionId":"first","workbook_session_id":"first","auditOnly":true,"operationPending":false},
            {"sessionId":"second","auditOnly":false,"operationPending":true}]}
            """);
        var single = await fixture.CallSequenceAsync("file_read", new() { ["action"] = "list" }, response);
        var batch = await fixture.CallSequenceAsync("batch", Arguments("""[{"command":"session.list"}]"""), response);

        RecordingToolTest.AssertRequest(Assert.Single(single.Requests), "session.list", null, null);
        RecordingToolTest.AssertRequest(Assert.Single(batch.Requests), "session.list", null, null);
        Assert.False(single.Result.IsError == true);
        Assert.False(batch.Result.IsError == true);
        using var normal = Parse(single.Result);
        using var output = Parse(batch.Result);
        var item = Assert.Single(output.RootElement.GetProperty("results").EnumerateArray());
        var sessions = item.GetProperty("sessions");
        Assert.Equal(2, sessions.GetArrayLength());
        Assert.Equal("first", sessions[0].GetProperty("workbook_session_id").GetString());
        Assert.Equal("second", sessions[1].GetProperty("workbook_session_id").GetString());
        Assert.All(sessions.EnumerateArray(), session => Assert.False(session.TryGetProperty("sessionId", out _)));
        var expected = System.Text.Json.Nodes.JsonNode.Parse(normal.RootElement.GetRawText())!.AsObject();
        expected["index"] = 0;
        expected["command"] = "session.list";
        Assert.True(JsonElement.DeepEquals(JsonSerializer.SerializeToElement(expected), item));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PartialSessionList_UsesMcpSessionIdsAndPreservesFailureState(bool batch)
    {
        var response = new ServiceResponse
        {
            Success = false,
            ErrorCategory = "ServiceUnavailable",
            ErrorMessage = "One worker is unavailable.",
            PartialState = """
                {"complete":false,"sessions":[{"sessionId":"healthy","auditOnly":true,"operationPending":false}],
                "count":1,"recentExcelExits":[{"processId":1234,"exitCode":7}]}
                """
        };
        var arguments = batch ? Arguments("""[{"command":"session.list"}]""") : new() { ["action"] = "list" };
        var call = await fixture.CallSequenceAsync(batch ? "batch" : "file_read", arguments, response);

        RecordingToolTest.AssertRequest(Assert.Single(call.Requests), "session.list", null, null);
        Assert.True(call.Result.IsError);
        using var output = Parse(call.Result);
        var item = batch ? Assert.Single(output.RootElement.GetProperty("results").EnumerateArray()) : output.RootElement;
        Assert.Equal("ServiceUnavailable", item.GetProperty("errorCategory").GetString());
        Assert.Equal("One worker is unavailable.", item.GetProperty("errorMessage").GetString());
        var state = item.GetProperty("partialState");
        Assert.False(state.GetProperty("complete").GetBoolean());
        Assert.Equal(1, state.GetProperty("count").GetInt32());
        var session = Assert.Single(state.GetProperty("sessions").EnumerateArray());
        Assert.Equal("healthy", session.GetProperty("workbook_session_id").GetString());
        Assert.False(session.TryGetProperty("sessionId", out _));
        Assert.True(session.GetProperty("auditOnly").GetBoolean());
        Assert.False(session.GetProperty("operationPending").GetBoolean());
        Assert.Equal(7, Assert.Single(state.GetProperty("recentExcelExits").EnumerateArray()).GetProperty("exitCode").GetInt32());
    }

    private static Dictionary<string, object?> Arguments(string commands, bool stopOnError = false) => new()
    {
        ["action"] = "run",
        ["workbook_session_id"] = "recording-session",
        ["stop_on_error"] = stopOnError,
        ["commands"] = JsonSerializer.Deserialize<JsonElement>(commands)
    };

    private static JsonDocument Parse(CallToolResult result)
    {
        var output = JsonDocument.Parse(Assert.Single(result.Content.OfType<TextContentBlock>()).Text);
        Assert.True(JsonElement.DeepEquals(output.RootElement, result.StructuredContent!.Value));
        return output;
    }
}
