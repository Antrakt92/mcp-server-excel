using Sbroenne.ExcelMcp.ComInterop;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;
using Vbe = Microsoft.Vbe.Interop;

namespace Sbroenne.ExcelMcp.Service.Tests;

[Collection("ServiceWorkflow")]
[Trait("Layer", "Service")]
[Trait("Category", "Integration")]
[Trait("RequiresExcel", "true")]
[Trait("Feature", "VBA")]
public sealed class PersistentServiceVbaComponentRenameTests(PersistentServiceVbaFixture fixture)
    : PersistentServiceWorkbookTestBase(fixture), IClassFixture<PersistentServiceVbaFixture>
{
    private readonly IPersistentVbaCommands _vba = fixture.CreateCommands<IPersistentVbaCommands>();

    [Fact]
    public async Task RenameComponent_StandardModuleRetainsSourceAndMacroOptionsAfterReopen()
    {
        const string previousName = "RenameShortcutBefore";
        const string newName = "RenameShortcutAfter";
        const string procedure = "RenameShortcutTarget";
        const string description = "Synthetic rename shortcut";
        var fixturePath = Path.Join(Path.GetDirectoryName(_fixture.WorkbookPath), "rename-source.bas");
        File.WriteAllText(fixturePath, $$"""
            Attribute VB_Name = "{{previousName}}"
            Public Sub {{procedure}}()
            Attribute {{procedure}}.VB_Description = "{{description}}"
            Attribute {{procedure}}.VB_ProcData.VB_Invoke_Func = "D\n14"
                Debug.Print 4
            End Sub
            """ + Environment.NewLine);
        _fixture.ExecuteRawVerification((ctx, _) =>
        {
            Vbe.VBProject? project = null;
            Vbe.VBComponents? components = null;
            Vbe.VBComponent? component = null;
            try
            {
                project = ctx.Book.VBProject;
                components = project.VBComponents;
                component = components.Import(fixturePath);
                Assert.Equal(previousName, component.Name);
            }
            finally
            {
                ComUtilities.Release(ref component);
                ComUtilities.Release(ref components);
                ComUtilities.Release(ref project);
            }
        });
        _fixture.RegisterVbaModuleForCleanup(previousName);
        await _fixture.SaveAndReopenAsync();

        var source = RequireSuccess(_vba.View(_fixture.BatchToken, previousName));
        var originalOptions = ReadProcedureAttributes(previousName, procedure);
        Assert.Contains(originalOptions, line => line.Contains("VB_ProcData.VB_Invoke_Func", StringComparison.Ordinal));
        Assert.Contains(originalOptions, line => line.Contains(description, StringComparison.Ordinal));

        var rename = RequireSuccess(_vba.RenameComponent(_fixture.BatchToken, previousName, newName));
        _fixture.ForgetVbaModule(previousName);
        _fixture.RegisterVbaModuleForCleanup(newName);
        Assert.True(rename.Changed);
        Assert.Equal(previousName, rename.PreviousName);
        Assert.Equal(newName, rename.ComponentName);
        Assert.Equal("Module", rename.ComponentType);
        Assert.Null(rename.WorksheetName);
        Assert.Null(rename.WorksheetCodeName);

        await _fixture.SaveAndReopenAsync();
        var modules = RequireSuccess(_vba.List(_fixture.BatchToken));
        Assert.DoesNotContain(modules.Scripts, script => script.Name == previousName);
        Assert.Single(modules.Scripts, script => script.Name == newName);
        var reopened = RequireSuccess(_vba.View(_fixture.BatchToken, newName));
        Assert.Equal(source.SourceHash, reopened.SourceHash);
        Assert.Equal(originalOptions, ReadProcedureAttributes(newName, procedure));

        var unchanged = RequireSuccess(_vba.RenameComponent(_fixture.BatchToken, newName, newName));
        Assert.False(unchanged.Changed);
        Assert.Equal(newName, unchanged.ComponentName);
    }

    [Fact]
    public async Task RenameComponent_WorksheetCodeNameChangesAndTabNameRemainsAfterReopen()
    {
        ImportModule("RenameWorksheetBootstrap", "Public Sub InitialiseRenameFixture()\nEnd Sub");
        var tabName = _fixture.CreateTestSheet(_fixture.BatchToken);
        var previousName = ReadWorksheetIdentity(tabName).CodeName;
        Assert.False(string.IsNullOrWhiteSpace(previousName));
        const string newName = "RenamedFixtureSheetCode";
        RequireSuccess(_vba.Update(_fixture.BatchToken, previousName, "Private Sub RetainedSheetProcedure()\nEnd Sub"));
        var before = RequireSuccess(_vba.View(_fixture.BatchToken, previousName));

        var rename = RequireSuccess(_vba.RenameComponent(_fixture.BatchToken, previousName, newName));
        Assert.True(rename.Changed);
        Assert.Equal(previousName, rename.PreviousName);
        Assert.Equal(newName, rename.ComponentName);
        Assert.Equal("Document", rename.ComponentType);
        Assert.Equal(tabName, rename.WorksheetName);
        Assert.Equal(newName, rename.WorksheetCodeName);

        await _fixture.SaveAndReopenAsync();
        Assert.Equal((tabName, newName), ReadWorksheetIdentity(tabName));
        Assert.Equal(before.SourceHash, RequireSuccess(_vba.View(_fixture.BatchToken, newName)).SourceHash);
    }

    [Fact]
    public async Task RenameComponent_RejectsCaseInsensitiveConflictAndWorkbookDocumentWithoutChanges()
    {
        const string original = "RenameCollisionSource";
        const string conflict = "RenameCollisionTarget";
        ImportModule(original, "Public Sub SourceFixtureProcedure()\nEnd Sub");
        ImportModule(conflict, "Public Sub TargetFixtureProcedure()\nEnd Sub");
        var before = RequireSuccess(_vba.View(_fixture.BatchToken, original));

        var duplicate = await _fixture.SendForFailureAsync("vba.rename-component", new
        {
            moduleName = original,
            newName = conflict.ToLowerInvariant()
        });
        Assert.Equal("Conflict", duplicate.ErrorCategory);

        var workbookCodeName = _fixture.ExecuteRawVerification((ctx, _) => ctx.Book.CodeName);
        var wrongType = await _fixture.SendForFailureAsync("vba.rename-component", new
        {
            moduleName = workbookCodeName,
            newName = "RejectedWorkbookCode"
        });
        Assert.Equal("InvalidInput", wrongType.ErrorCategory);
        Assert.Equal(workbookCodeName, _fixture.ExecuteRawVerification((ctx, _) => ctx.Book.CodeName));
        var list = RequireSuccess(_vba.List(_fixture.BatchToken));
        Assert.Single(list.Scripts, script => script.Name == conflict);
        Assert.Single(list.Scripts, script => script.Name == original);
        Assert.Equal(before.SourceHash, RequireSuccess(_vba.View(_fixture.BatchToken, original)).SourceHash);
    }

    private void ImportModule(string name, string source)
    {
        RequireSuccess(_vba.Import(_fixture.BatchToken, name, source));
        _fixture.RegisterVbaModuleForCleanup(name);
    }

    private string[] ReadProcedureAttributes(string moduleName, string procedureName)
    {
        var path = Path.Join(Path.GetDirectoryName(_fixture.WorkbookPath), moduleName + ".bas");
        _fixture.ExecuteRawVerification((ctx, _) =>
        {
            Vbe.VBProject? project = null;
            Vbe.VBComponents? components = null;
            Vbe.VBComponent? component = null;
            try
            {
                project = ctx.Book.VBProject;
                components = project.VBComponents;
                component = components.Item(moduleName);
                component.Export(path);
            }
            finally
            {
                ComUtilities.Release(ref component);
                ComUtilities.Release(ref components);
                ComUtilities.Release(ref project);
            }
        });
        return File.ReadLines(path)
            .Where(line => line.StartsWith($"Attribute {procedureName}.", StringComparison.OrdinalIgnoreCase))
            .ToArray();
    }

    private (string TabName, string CodeName) ReadWorksheetIdentity(string name) =>
        _fixture.ExecuteRawVerification((ctx, _) =>
        {
            Vbe.VBProject? project = null;
            Vbe.VBComponents? components = null;
            Excel.Sheets? worksheets = null;
            Excel.Worksheet? worksheet = null;
            try
            {
                project = ctx.Book.VBProject;
                components = project.VBComponents;
                worksheets = ctx.Book.Worksheets;
                worksheet = (Excel.Worksheet)worksheets[name];
                return (worksheet.Name, worksheet.CodeName);
            }
            finally
            {
                ComUtilities.Release(ref worksheet);
                ComUtilities.Release(ref worksheets);
                ComUtilities.Release(ref components);
                ComUtilities.Release(ref project);
            }
        });
}
