using Sbroenne.ExcelMcp.ComInterop;
using Excel = Microsoft.Office.Interop.Excel;
using Vbe = Microsoft.Vbe.Interop;

namespace Sbroenne.ExcelMcp.Service.Tests;

public sealed class PersistentServiceVbaFixture :
    PersistentServiceWorkbookFixture
{
    public PersistentServiceVbaFixture() :
        base("PersistentServiceVba.xlsm")
    {
    }

    internal static void AddEventCode(Excel.Workbook workbook, string source, Excel.Worksheet? sheet = null)
    {
        Vbe.VBProject? project = null;
        Vbe.VBComponents? components = null;
        Vbe.VBComponent? component = null;
        Vbe.CodeModule? code = null;
        try
        {
            project = workbook.VBProject;
            components = project.VBComponents;
            // Excel can leave CodeName empty until the VBA project has been materialized.
            var codeName = sheet is null ? workbook.CodeName : sheet.CodeName;
            ArgumentException.ThrowIfNullOrWhiteSpace(codeName);
            component = components.Item(codeName);
            code = component.CodeModule;
            code.AddFromString(source.ReplaceLineEndings("\r\n"));
        }
        finally
        {
            ComUtilities.Release(ref code);
            ComUtilities.Release(ref component);
            ComUtilities.Release(ref components);
            ComUtilities.Release(ref project);
        }
    }
}
