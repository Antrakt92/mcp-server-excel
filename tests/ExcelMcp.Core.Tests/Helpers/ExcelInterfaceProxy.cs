using System.Reflection;
using System.Runtime.CompilerServices;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Commands;
using Sbroenne.ExcelMcp.Core.Models;
using Xunit;
using Excel = Microsoft.Office.Interop.Excel;

namespace Sbroenne.ExcelMcp.Core.Tests.Helpers;

public class ExcelInterfaceProxy : DispatchProxy
{
    public Func<MethodInfo, object?[]?, object?> Read { get; set; } = null!;

    public static T Create<T>(Func<MethodInfo, object?[]?, object?> read, Assembly? owner = null) where T : class
    {
        var interfaceType = (owner ?? typeof(ConnectionCommands).Assembly).GetType(typeof(T).FullName!) ?? typeof(T);
        var value = (T)Create(interfaceType, typeof(ExcelInterfaceProxy));
        ((ExcelInterfaceProxy)(object)value).Read = read;
        return value;
    }

    // The real constructor probes locale through ComInterop's embedded PIA. Core's
    // proxies can only stand in for callbacks that need neither locale nor Formula2.
    internal static ExcelContext CreateContext(Excel.Application app, Excel.Workbook? workbook = null,
        string? workbookPath = null)
    {
        var context = (ExcelContext)RuntimeHelpers.GetUninitializedObject(typeof(ExcelContext));
        const BindingFlags fields = BindingFlags.Instance | BindingFlags.NonPublic;
        typeof(ExcelContext).GetField("<App>k__BackingField", fields)!.SetValue(context, app);
        if (workbook is not null)
            typeof(ExcelContext).GetField("<Book>k__BackingField", fields)!.SetValue(context, workbook);
        if (workbookPath is not null)
            typeof(ExcelContext).GetField("<WorkbookPath>k__BackingField", fields)!.SetValue(context, workbookPath);
        return context;
    }

    internal static IExcelBatch CreateOperationBatch(ExcelContext context, string? workbookPath = null) =>
        Create<IExcelBatch>((method, args) => method.Name switch
        {
            nameof(IDisposable.Dispose) => null,
            "get_WorkbookPath" => workbookPath ?? context.WorkbookPath,
            nameof(IExcelBatch.Execute) => Assert.IsType<Func<ExcelContext, CancellationToken, OperationResult>>(args![0])(
                context, Assert.IsType<CancellationToken>(args[1])),
            _ => throw new NotSupportedException(method.Name)
        });

    protected override object? Invoke(MethodInfo? targetMethod, object?[]? args) =>
        Read(targetMethod ?? throw new InvalidOperationException("No intercepted interface member."), args);
}
