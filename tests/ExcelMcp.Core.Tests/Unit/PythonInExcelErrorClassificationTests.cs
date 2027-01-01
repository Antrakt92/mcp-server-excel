using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands.PythonInExcel;
using Sbroenne.ExcelMcp.Core.Tests.Helpers;
using Excel = Microsoft.Office.Interop.Excel;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "PythonInExcel")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class PythonInExcelErrorClassificationTests
{
    [Theory]
    [InlineData(-1)]
    [InlineData(2)]
    public void SetFormula_InvalidReturnType_IsRejectedBeforeWriting(int returnType)
    {
        var batch = ExcelInterfaceProxy.Create<IExcelBatch>((method, _) =>
            throw new InvalidOperationException($"Unexpected Excel access through {method.Name}."));
        var error = Assert.Throws<ArgumentOutOfRangeException>(() =>
            new PythonInExcelCommands().SetFormula(batch, "Data", "A1", "42", returnType));
        Assert.Equal("returnType", error.ParamName);
    }

    [Theory]
    [InlineData(-1d, "-1")]
    [InlineData(-2146826259d, "#NAME?")]
    [InlineData(-2146826237d, "#BUSY!")]
    [InlineData(-2146826281d, "#DIV/0!")]
    [InlineData("#NAME?", "#NAME?")]
    [InlineData("#BUSY!", "#BUSY!")]
    [InlineData("#CONNECT!", "#CONNECT!")]
    [InlineData("#BLOCKED!", "#BLOCKED!")]
    public void GetResult_PlainNumberOrText_IsNotAnErrorOrACloudStatus(object value, string display)
    {
        var result = ReadPythonResult(value, display, isError: false);

        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal(value, result.Value);
        Assert.False(result.IsPythonError);
        Assert.False(result.IsPythonObject);
    }

    [Theory]
    [InlineData(-2146826259, "", "Python in Excel is not available")]
    [InlineData(-2146826281, "#####", "#DIV/0!")]
    [InlineData(-2146826281, "#NAME?", "#DIV/0!")]
    [InlineData(-2146826245, "#####", "#GETTING_DATA")]
    [InlineData(-2146826233, "#PYTHON!", "#PYTHON!")]
    public void GetResult_ActualError_IsNotAReturnedValue(int value, string display, string expected)
    {
        var result = ReadPythonResult(value, display, isError: true);

        Assert.False(result.Success);
        Assert.Contains(expected, result.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        Assert.Null(result.Value);
    }

    [Theory]
    [InlineData(-2146826241, "#BLOCKED!", 0)]
    [InlineData(-2146826242, "#CONNECT!", 1)]
    [InlineData(-2146826237, "#BUSY!", 1)]
    public void GetResult_MaskedCloudStatus_CannotBeReturnedAsAnObjectOrFinalError(int code, string marker, int returnType)
    {
        var result = ReadPythonResult(code, "#####", isError: true, returnType: returnType);
        Assert.False(result.Success);
        Assert.False(result.IsPythonObject);
        Assert.False(result.IsPythonError);
        Assert.Contains(marker, result.ErrorMessage, StringComparison.Ordinal);
    }

    [Fact]
    public void GetResult_PythonErrorInObjectMode_IsNotAnObject()
    {
        var result = ReadPythonResult(-2146826233, "#PYTHON!", isError: true, returnType: 1);
        Assert.False(result.Success);
        Assert.False(result.IsPythonObject);
        Assert.True(result.IsPythonError);
        Assert.Contains("#PYTHON!", result.ErrorMessage, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(-2146826237, 42d)]
    [InlineData(-2146826259, -2146826259d)]
    public void GetResult_PythonSettlesDuringTypeCheck_DiscardsTheOldSample(int initial, double settled)
    {
        var result = ReadPythonResult(settled, "42", isError: false, initial: initial);

        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal(settled, Assert.IsType<double>(result.Value));
    }

    [Fact]
    public void GetResult_FormulaLikeText_DoesNotStartCalculation()
    {
        var result = ReadPythonResult("=PY(\"x\",0)", "formula text", isError: false, hasFormula: false);
        Assert.False(result.Success);
        Assert.Contains("does not contain a Python", result.ErrorMessage, StringComparison.Ordinal);
    }

    [Fact]
    public void GetResult_RichObject_IsPreservedWithoutAWorksheetError()
    {
        var result = ReadPythonResult(-2146826273, "DataFrame", isError: false, returnType: 1);
        Assert.True(result.Success, result.ErrorMessage);
        Assert.True(result.IsPythonObject);
        Assert.Equal("DataFrame", result.TypeName);
        Assert.False(result.IsPythonError);
        Assert.True(string.IsNullOrEmpty(result.ErrorMessage));
    }

    [Theory]
    [InlineData(true, "#####")]
    [InlineData(false, "#REF!")]
    public void GetResult_PythonObjectModeWithFormulaError_ReturnsFailure(bool isError, string display)
    {
        var result = ReadPythonResult(-2146826265, display, isError, returnType: 1);

        Assert.False(result.Success);
        Assert.False(result.IsPythonObject);
        Assert.False(result.IsPythonError);
        Assert.StartsWith("#REF!", result.ErrorMessage, StringComparison.Ordinal);
    }

    // Exercise the real polling and classification path without dispatching a cloud formula.
    private static PythonInExcelResult ReadPythonResult(object value, string display, bool isError,
        int? initial = null, int returnType = 0, bool hasFormula = true)
    {
        int reads = 0;
        Excel.Range? cell = null;
        cell = ExcelInterfaceProxy.Create<Excel.Range>((method, _) => method.Name switch
        {
            "get_Address" => "$A$1",
            "get_CountLarge" => 1d,
            "get_HasFormula" => hasFormula,
            "get_Formula2" => $"=PY(\"x\",{returnType})",
            "get_Value2" => reads++ == 0 && initial.HasValue ? initial.Value : value,
            "get_Text" => display,
            "get_Cells" or "get__Default" or "get_Item" => cell,
            _ => throw new NotSupportedException(method.Name)
        });
        var sheet = ExcelInterfaceProxy.Create<Excel.Worksheet>((method, _) => method.Name switch
        {
            "get_Name" => "Data",
            "get_Range" => cell,
            _ => throw new NotSupportedException(method.Name)
        });
        var sheets = ExcelInterfaceProxy.Create<Excel.Sheets>((method, _) => method.Name switch
        {
            "get_Count" => 1,
            "get__Default" or "get_Item" => sheet,
            _ => throw new NotSupportedException(method.Name)
        });
        var workbook = ExcelInterfaceProxy.Create<Excel.Workbook>((method, _) =>
            method.Name == "get_Worksheets" ? sheets : throw new NotSupportedException(method.Name));
        var functions = ExcelInterfaceProxy.Create<Excel.WorksheetFunction>((method, args) =>
        {
            Assert.Equal("IsError", method.Name);
            Assert.Same(cell, args![0]);
            return isError;
        });
        var app = ExcelInterfaceProxy.Create<Excel.Application>((method, _) => method.Name switch
        {
            "Calculate" when hasFormula => null,
            "get_CalculationState" => Enum.ToObject(method.ReturnType, 0),
            "get_WorksheetFunction" => functions,
            _ => throw new NotSupportedException(method.Name)
        });
        var context = ExcelInterfaceProxy.CreateContext(app, workbook);
        using var batch = ExcelInterfaceProxy.Create<IExcelBatch>((method, args) => method.Name switch
        {
            nameof(IDisposable.Dispose) => null,
            "get_OperationTimeout" => TimeSpan.FromSeconds(30),
            "get_WorkbookPath" => "fixture.xlsx",
            nameof(IExcelBatch.Execute) => Assert.IsType<Func<ExcelContext, CancellationToken, PythonInExcelResult>>(args![0])(
                context, Assert.IsType<CancellationToken>(args[1])),
            _ => throw new NotSupportedException(method.Name)
        });
        return new PythonInExcelCommands().GetResult(batch, "Data", "A1", maxWaitSeconds: 1);
    }
}
