using Sbroenne.ExcelMcp.Core.Commands;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("RequiresExcel", "false")]
[Trait("Feature", "Sheet")]
public sealed class WorksheetTransferFormatTests
{
    [Theory]
    [InlineData(".xlt", ".xlsm")]
    [InlineData(".xltm", ".xlsx")]
    [InlineData(".xlsx", ".XLTX")]
    [InlineData(".xlsm", ".xLtM")]
    public void TransferWithTemplate_RequiresASavedWorkbookBeforeOpeningFiles(string sourceExt, string targetExt)
    {
        var source = Path.Join(Path.GetTempPath(), Guid.NewGuid().ToString("N") + sourceExt);
        var target = Path.Join(Path.GetTempPath(), Guid.NewGuid().ToString("N") + targetExt);
        var commands = new SheetCommands();
        var copy = Assert.Throws<ArgumentException>(() => commands.CopyToFile(source, "Sheet1", target));
        var move = Assert.Throws<ArgumentException>(() => commands.MoveToFile(source, "Sheet1", target));
        Assert.Contains("template", copy.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("template", move.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(Excel.XlFileFormat.xlOpenXMLWorkbook, false)]
    [InlineData(Excel.XlFileFormat.xlOpenXMLStrictWorkbook, false)]
    [InlineData(Excel.XlFileFormat.xlOpenXMLTemplate, false)]
    [InlineData(Excel.XlFileFormat.xlOpenDocumentSpreadsheet, false)]
    [InlineData(Excel.XlFileFormat.xlXMLSpreadsheet, false)]
    [InlineData(Excel.XlFileFormat.xlHtml, false)]
    [InlineData((Excel.XlFileFormat)int.MaxValue, false)]
    [InlineData(Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled, true)]
    [InlineData(Excel.XlFileFormat.xlOpenXMLTemplateMacroEnabled, false)]
    [InlineData(Excel.XlFileFormat.xlWorkbookNormal, true)]
    [InlineData(Excel.XlFileFormat.xlExcel12, true)]
    [InlineData(Excel.XlFileFormat.xlExcel8, true)]
    public void TransferFromVbaProject_RequiresAKnownMacroFormat(Excel.XlFileFormat format, bool supported)
    {
        Assert.Equal(supported, SheetCommands.CanTransferVbaTo(format));
    }
}
