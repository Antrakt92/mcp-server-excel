using System.Globalization;
using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Excel = Microsoft.Office.Interop.Excel;
using Vbe = Microsoft.Vbe.Interop;

namespace Sbroenne.ExcelMcp.Core.Commands;

public partial class VbaCommands
{
    /// <inheritdoc />
    public VbaComponentRenameResult RenameComponent(IExcelBatch batch, string moduleName, string newName)
    {
        ValidateModuleName(moduleName);
        ValidateModuleName(newName, nameof(newName));
        if (batch is AttachedWorkbookBatch)
            throw new OperationFailureException(OperationFailureCategory.Permissions,
                "VBA component renames require an owned workbook session.");
        EnsureVbaFile(batch.WorkbookPath);
        if (!IsVbaTrustEnabled())
            throw new OperationFailureException(OperationFailureCategory.Permissions, VbaTrustErrorMessage);

        return batch.Execute((ctx, ct) =>
        {
            if (ctx.Book.ReadOnly)
                throw new OperationFailureException(OperationFailureCategory.Permissions,
                    "VBA component renames require a writable workbook.");
            if (!ctx.Book.HasVBProject)
                throw new OperationFailureException(OperationFailureCategory.NotFound,
                    $"Module '{moduleName}' not found. The workbook has no VBA project.");

            Vbe.VBProject? project = null;
            Vbe.VBComponents? components = null;
            Vbe.VBComponent? component = null;
            Excel.Worksheet? worksheet = null;
            bool renameAttempted = false;
            try
            {
                project = ctx.Book.VBProject;
                EnsureProjectUnlocked(project);
                if (GetProjectMode(Convert.ToInt32(project.Mode, CultureInfo.InvariantCulture)) != "Design")
                    throw new OperationFailureException(OperationFailureCategory.Conflict,
                        "The VBA project must be in Design mode before renaming a component.");

                components = project.VBComponents;
                component = FindComponent(components, moduleName);
                string previousName = component.Name;
                var componentType = component.Type;
                if (componentType == Vbe.vbext_ComponentType.vbext_ct_Document)
                    worksheet = FindComponentWorksheet(ctx.Book, previousName, ct);
                if (componentType != Vbe.vbext_ComponentType.vbext_ct_StdModule && worksheet is null)
                    throw new OperationFailureException(OperationFailureCategory.InvalidInput,
                        "Only standard modules and worksheet VBA components can be renamed.");
                string? worksheetName = worksheet?.Name;

                if (!string.Equals(previousName, newName, StringComparison.Ordinal))
                {
                    if (!string.Equals(previousName, newName, StringComparison.OrdinalIgnoreCase))
                        EnsureComponentNameAvailable(components, newName, ct);
                    ct.ThrowIfCancellationRequested();
                    renameAttempted = true;
                    component.Name = newName;
                }

                string observedName = component.Name;
                string? observedCodeName = worksheet?.CodeName;
                if (!string.Equals(observedName, newName, StringComparison.OrdinalIgnoreCase) ||
                    (worksheet is not null &&
                        (!string.Equals(worksheet.Name, worksheetName, StringComparison.Ordinal) ||
                         !string.Equals(observedCodeName, observedName, StringComparison.Ordinal))))
                {
                    throw new OperationFailureException(OperationFailureCategory.Conflict,
                        $"Excel did not confirm the requested rename of '{previousName}' to '{newName}'. " +
                        $"The component was read back as '{observedName}'. Check the project before retrying.");
                }

                return new VbaComponentRenameResult
                {
                    Success = true,
                    FilePath = batch.WorkbookPath,
                    Action = "rename-component",
                    PreviousName = previousName,
                    ComponentName = observedName,
                    ComponentType = GetVbaModuleTypeName((int)componentType),
                    Changed = !string.Equals(previousName, observedName, StringComparison.Ordinal),
                    WorksheetName = worksheetName,
                    WorksheetCodeName = observedCodeName
                };
            }
            catch (COMException ex) when (renameAttempted && CreatedObjectFailure.CanReport(ex))
            {
                throw new InvalidOperationException(
                    $"Excel did not confirm the requested rename of '{moduleName}' to '{newName}'. Check the project before retrying.", ex);
            }
            finally
            {
                ComUtilities.Release(ref worksheet);
                ComUtilities.Release(ref component);
                ComUtilities.Release(ref components);
                ComUtilities.Release(ref project);
            }
        });
    }

    private static void EnsureComponentNameAvailable(Vbe.VBComponents components, string name, CancellationToken ct)
    {
        int count = components.Count;
        for (int index = 1; index <= count; index++)
        {
            ct.ThrowIfCancellationRequested();
            Vbe.VBComponent? candidate = null;
            try
            {
                candidate = components.Item(index);
                if (string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase))
                    throw new OperationFailureException(OperationFailureCategory.Conflict,
                        $"A VBA component named '{name}' already exists.");
            }
            finally
            {
                ComUtilities.Release(ref candidate);
            }
        }
    }

    private static Excel.Worksheet? FindComponentWorksheet(Excel.Workbook workbook, string name, CancellationToken ct)
    {
        Excel.Sheets? worksheets = null;
        try
        {
            worksheets = workbook.Worksheets;
            int count = worksheets.Count;
            for (int index = 1; index <= count; index++)
            {
                ct.ThrowIfCancellationRequested();
                Excel.Worksheet? candidate = null;
                try
                {
                    candidate = (Excel.Worksheet)worksheets[index];
                    if (string.Equals(candidate.CodeName, name, StringComparison.OrdinalIgnoreCase))
                    {
                        var worksheet = candidate;
                        candidate = null;
                        return worksheet;
                    }
                }
                finally
                {
                    ComUtilities.Release(ref candidate);
                }
            }

            return null;
        }
        finally
        {
            ComUtilities.Release(ref worksheets);
        }
    }
}
