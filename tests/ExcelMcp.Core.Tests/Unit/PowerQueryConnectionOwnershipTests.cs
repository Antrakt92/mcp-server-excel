using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.PowerQuery;
using Sbroenne.ExcelMcp.Core.Tests.Helpers;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "PowerQuery")]
[Trait("RequiresExcel", "false")]
public sealed class PowerQueryConnectionOwnershipTests
{
    [Theory]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location=AA")]
    [InlineData("Provider=Other.Provider;Location=A")]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1")]
    public void Cleanup_ReboundConnectionName_DoesNotDeleteReplacement(string replacement)
    {
        bool deleted = false;
        var first = Connection(() => "Provider=Microsoft.Mashup.OleDb.1;Location=A");
        var other = Connection(() => replacement, () => deleted = true);
        var book = Workbook(Rebind(first, other));

        var conflict = Assert.Throws<OperationFailureException>(() =>
            PowerQueryHelpers.RemoveConnectionsByMashupLocation(book, "A"));

        Assert.False(deleted);
        Assert.Equal(OperationFailureCategory.Conflict, conflict.ErrorCategory);
        Assert.DoesNotContain("Provider=", conflict.Message);
    }

    [Theory]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location='A;Old'", "a;old", 1)]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location=AA", "A", 0)]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1", "", 0)]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1;Location=' '", " ", 0)]
    public void Cleanup_DeletesOnlyAnExactNonblankLocation(string source, string query, int expected)
    {
        int deleted = 0;
        var connection = Connection(() => source, () => deleted++);
        PowerQueryHelpers.RemoveConnectionsByMashupLocation(Workbook(() => connection), query);
        Assert.Equal(expected, deleted);
    }

    [Theory]
    [InlineData(ComErrors.MemberNotFound, true)]
    [InlineData(unchecked((int)0x800AC472), false)]
    public void OnlyOptionalReadsMayIgnoreMissingMembers(int hresult, bool optional)
    {
#pragma warning disable CA2201 // Simulate an Excel property getter with its original HRESULT.
        var fault = new COMException("Connection unavailable", hresult);
#pragma warning restore CA2201
        bool deleted = false;
        var connection = Connection(() => throw fault, () => deleted = true);
        Assert.Same(fault, Assert.Throws<COMException>(() =>
            PowerQueryHelpers.TryGetMashupLocationForInspection(connection, out _)));
        if (optional)
            Assert.False(PowerQueryHelpers.TryGetMashupLocation(connection, out _));
        else
            Assert.Same(fault, Assert.Throws<COMException>(() =>
                PowerQueryHelpers.TryGetMashupLocation(connection, out _)));

        var first = Connection(() => "Provider=Microsoft.Mashup.OleDb.1;Location=A");
        var book = Workbook(Rebind(first, connection));
        Assert.Same(fault, Assert.Throws<COMException>(() =>
            PowerQueryHelpers.RemoveConnectionsByMashupLocation(book, "A")));
        Assert.Same(fault, Assert.Throws<COMException>(() => Delete(() => connection)));
        Assert.False(deleted);

        using var batch = Batch(Workbook(() => connection));
        Assert.Same(fault, Assert.Throws<COMException>(() =>
            new ConnectionCommands().LoadTo(batch, "Shared name", "Result")));
    }

    [Fact]
    public void Delete_ReusedConnectionName_DoesNotRemoveReplacement()
    {
        bool deleted = false;
        var first = Connection(() => "Provider=Other.Provider;Location=A");
        var replacement = Connection(() => "Provider=Other.Provider;Location=B", () => deleted = true);

        var fault = Assert.Throws<OperationFailureException>(() => Delete(Rebind(first, replacement)));

        Assert.False(deleted);
        Assert.Equal(OperationFailureCategory.Conflict, fault.ErrorCategory);
    }

    [Fact]
    public void Delete_UnreadableOleDbObject_DoesNotAuthorizeRemoval()
    {
        bool deleted = false;
        var connection = Connection(null, () => deleted = true);
        Assert.Throws<InvalidOperationException>(() => Delete(() => connection));
        Assert.False(deleted);
    }

    [Theory]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("Provider=Microsoft.Mashup.OleDb.1")]
    public void LoadTo_RefusesMissingSourcesOrMashupsBeforeCreatingASheet(string source)
    {
        bool added = false;
        using var batch = Batch(Workbook(() => Connection(() => source), () => added = true));
        var rejected = Assert.Throws<InvalidOperationException>(() =>
            new ConnectionCommands().LoadTo(batch, "Shared name", "Result"));
        Assert.False(added);
        if (!string.IsNullOrWhiteSpace(source))
            Assert.Contains("powerquery load-to", rejected.Message);
    }

    private static Func<Excel.WorkbookConnection> Rebind(
        Excel.WorkbookConnection first, Excel.WorkbookConnection replacement)
    {
        int reads = 0;
        return () => ++reads == 1 ? first : replacement;
    }

    private static void Delete(Func<Excel.WorkbookConnection> read)
    {
        using var batch = Batch(Workbook(read));
        new ConnectionCommands().Delete(batch, "Shared name");
    }

    private static IExcelBatch Batch(Excel.Workbook workbook)
    {
        var app = ExcelInterfaceProxy.Create<Excel.Application>((member, _) =>
            throw new NotSupportedException(member.Name));
        return ExcelInterfaceProxy.CreateOperationBatch(
            ExcelInterfaceProxy.CreateContext(app, workbook, "synthetic.xlsx"));
    }

    private static Excel.WorkbookConnection Connection(Func<string>? source, Action? delete = null)
    {
        var oledb = source is null ? null : ExcelInterfaceProxy.Create<Excel.OLEDBConnection>((member, _) =>
            member.Name switch
            {
                "get_Connection" => source(),
                "get_CommandText" => "SELECT Value FROM Sample",
                "get_CommandType" => Enum.ToObject(member.ReturnType, 2),
                "get_OLAP" or "get_BackgroundQuery" or "get_RefreshOnFileOpen" or "get_SavePassword" => false,
                "get_RefreshPeriod" => 0,
                _ => throw new NotSupportedException(member.Name)
            });
        return ExcelInterfaceProxy.Create<Excel.WorkbookConnection>((member, _) =>
        {
            if (member.Name == "Delete" && delete is not null)
            {
                delete();
                return null;
            }

            return member.Name switch
            {
                "get_Name" => "Shared name",
                "get_Description" => "",
                "get_Type" => Enum.ToObject(member.ReturnType, (int)Excel.XlConnectionType.xlConnectionTypeOLEDB),
                "get_OLEDBConnection" => oledb,
                _ => throw new NotSupportedException(member.Name)
            };
        });
    }

    private static Excel.Workbook Workbook(Func<Excel.WorkbookConnection> read, Action? add = null)
    {
        var connections = ExcelInterfaceProxy.Create<Excel.Connections>((member, _) => member.Name switch
        {
            "get_Count" => 1,
            "Item" => read(),
            _ => throw new NotSupportedException(member.Name)
        });
        var sheets = ExcelInterfaceProxy.Create<Excel.Sheets>((member, _) =>
        {
            if (member.Name == "get_Count")
                return 0;
            if (member.Name == "Add")
                add?.Invoke();
            throw new NotSupportedException(member.Name);
        });
        return ExcelInterfaceProxy.Create<Excel.Workbook>((member, _) => member.Name switch
        {
            "get_Connections" => connections,
            "get_Worksheets" => sheets,
            _ => throw new NotSupportedException(member.Name)
        });
    }
}
