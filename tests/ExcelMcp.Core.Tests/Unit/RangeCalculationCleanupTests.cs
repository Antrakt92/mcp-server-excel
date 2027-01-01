using System.Globalization;
using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Tests.Helpers;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Layer", "Core")]
[Trait("Feature", "NamedRanges")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class RangeCalculationCleanupTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Write_WhenCalculationRestoreFails_DistinguishesReturnedAndFailedWrites(bool failWrite)
    {
        var writeFailure = new InvalidOperationException("Value assignment failed.");
        var restoreFailure = new InvalidOperationException("Automatic calculation could not be restored.");
        var phases = new List<string>();
        var app = ExcelInterfaceProxy.Create<Excel.Application>((method, args) =>
        {
            if (method.Name == "get_Calculation")
                return Enum.ToObject(method.ReturnType, (int)Excel.XlCalculation.xlCalculationAutomatic);
            Assert.Equal("set_Calculation", method.Name);
            var mode = (Excel.XlCalculation)Convert.ToInt32(args![0], CultureInfo.InvariantCulture);
            if (mode == Excel.XlCalculation.xlCalculationManual)
            {
                phases.Add("manual");
                return null;
            }
            Assert.Equal(Excel.XlCalculation.xlCalculationAutomatic, mode);
            phases.Add("restore");
            throw restoreFailure;
        });

        Excel.Workbook? workbook = null;
        var sheet = ExcelInterfaceProxy.Create<Excel.Worksheet>((method, _) =>
            method.Name == "get_Parent" ? workbook : throw new NotSupportedException(method.Name));
        var cell = ExcelInterfaceProxy.Create<Excel.Range>((method, args) =>
        {
            if (method.Name == "get_Worksheet") return sheet;
            Assert.Equal("set_Value2", method.Name);
            Assert.Equal(4.25, Assert.IsType<double>(args![0]));
            phases.Add("write");
            if (failWrite) throw writeFailure;
            return null;
        });
        var name = ExcelInterfaceProxy.Create<Excel.Name>((method, _) => method.Name switch
        {
            "get_Name" => "Rate",
            "get_RefersToRange" => cell,
            _ => throw new NotSupportedException(method.Name)
        });
        var names = ExcelInterfaceProxy.Create<Excel.Names>((method, _) => method.Name switch
        {
            "get_Count" => 1,
            "Item" => name,
            _ => throw new NotSupportedException(method.Name)
        });
        workbook = ExcelInterfaceProxy.Create<Excel.Workbook>((method, _) =>
            method.Name == "get_Names" ? names : throw new NotSupportedException(method.Name));

        var context = ExcelInterfaceProxy.CreateContext(app, workbook);
        using var batch = ExcelInterfaceProxy.CreateOperationBatch(context, "fixture.xlsx");

        var error = Record.Exception(() => new NamedRangeCommands().Write(batch, "Rate", "4.25"));

        Assert.Equal(["manual", "write", "restore"], phases);
        if (failWrite)
            Assert.Equal([writeFailure, restoreFailure], Assert.IsType<AggregateException>(error).InnerExceptions);
        else
            Assert.Same(restoreFailure, Assert.IsType<OperationCompletionUnconfirmedException>(error).InnerException);
    }
}
