using System.Runtime.InteropServices;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.Core.Models;
using Sbroenne.ExcelMcp.Core.Utilities;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using Vbe = Microsoft.Vbe.Interop;

namespace Sbroenne.ExcelMcp.Core.Commands.Workbook;

public partial class WorkbookCommands
{
    [System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
        Justification = "A verified Trust Center denial is returned as vbaStatus=accessDenied and vbaAccessDenied. Other failures propagate.")]
    private static WorkbookApplicationMap ReadApplication(Excel.Workbook book, int limit, CancellationToken token)
    {
        var map = new WorkbookApplicationMap { StructureProtected = book.ProtectStructure };
        // Querying VBProject can create an empty project on otherwise macro-free files.
        if (!book.HasVBProject)
            return map;

        Vbe.VBProject? project = null;
        Vbe.VBComponents? components = null;
        try
        {
            try
            {
                project = book.VBProject;
            }
            catch (COMException ex) when (VbaCommands.IsVbaTrustError(ex))
            {
                map.VbaStatus = "accessDenied";
                map.Limitations.Add("vbaAccessDenied");
                return map;
            }
            if (VbaCommands.GetProjectProtection((int)project.Protection) == "Locked")
            {
                map.VbaStatus = "locked";
                map.Limitations.Add("vbaLocked");
                return map;
            }
            map.VbaStatus = "accessible";
            components = project.VBComponents;
            int total = components.Count;
            if (total > limit)
                map.Limitations.Add("componentLimit");
            int remaining = 20000;
            for (int i = 1; i <= Math.Min(total, limit); i++)
            {
                token.ThrowIfCancellationRequested();
                Vbe.VBComponent? component = null;
                Vbe.CodeModule? module = null;
                try
                {
                    component = components.Item(i);
                    string name = component.Name;
                    module = component.CodeModule;
                    int lines = module.CountOfLines;
                    map.Components.Add(new(name, VbaCommands.GetVbaModuleTypeName((int)component.Type), lines));
                    if (lines == 0)
                        continue;
                    if (remaining == 0)
                    {
                        AddLimit(map, "procedureLimit");
                        continue;
                    }
                    int count = Math.Min(remaining, lines);
                    remaining -= count;
                    if (count < lines)
                        AddLimit(map, "procedureLimit");
                    if (!AddHeaders(map, name, module.Lines[1, count], limit, token))
                        remaining = 0;
                }
                finally
                {
                    ComUtilities.Release(ref module);
                    ComUtilities.Release(ref component);
                }
            }
            return map;
        }
        finally
        {
            ComUtilities.Release(ref components);
            ComUtilities.Release(ref project);
        }
    }

    private static void AddLimit(WorkbookApplicationMap map, string reason)
    {
        if (!map.Limitations.Contains(reason))
            map.Limitations.Add(reason);
    }

    internal static bool AddHeaders(WorkbookApplicationMap map, string name, string source, int limit, CancellationToken token)
    {
        var scanner = new VbaModuleSource.CommentScanner();
        using var reader = new StringReader(source);
        int line = 0;
        while (reader.ReadLine() is string text)
        {
            token.ThrowIfCancellationRequested();
            line++;
            var header = VbaProcedureSource.TryParseProcedureHeader(scanner.Code(text));
            if (header is null)
                continue;
            if (map.Procedures.Count == limit)
            {
                AddLimit(map, "procedureLimit");
                return false;
            }
            map.Procedures.Add(new(name, header.Name, header.Kind, line));
        }
        return true;
    }

    private static void ReadApplicationSheet(Excel.Worksheet sheet, Excel.Shapes shapes, int count,
        WorkbookApplicationMap map, int limit, CancellationToken token)
    {
        string name = sheet.Name;
        map.Worksheets.Add(new(name, sheet.CodeName, sheet.ProtectContents, sheet.ProtectDrawingObjects, count));
        int take = Math.Min(limit - map.Shapes.Count, count);
        if (take < count)
            AddLimit(map, "shapeLimit");
        for (int i = 1; i <= take; i++)
        {
            token.ThrowIfCancellationRequested();
            Excel.Shape? shape = null;
            try
            {
                shape = shapes.Item(i);
                string shapeName = shape.Name;
                var type = shape.Type;
                string? limitation = ReadShapeAction(type,
                    type == Office.MsoShapeType.msoFormControl ? shape.FormControlType : default,
                    () => shape.OnAction, out string? action);
                if (limitation is not null)
                {
                    AddLimit(map, limitation);
                    map.Shapes.Add(new(name, shapeName, (int)type, null, null));
                    continue;
                }
                bool assigned = !string.IsNullOrEmpty(action);
                string? target = assigned ? MacroTarget(action!) : null;
                if (assigned && target is null)
                    AddLimit(map, "opaqueAction");
                map.Shapes.Add(new(name, shapeName, (int)type, assigned, target));
            }
            finally
            {
                ComUtilities.Release(ref shape);
            }
        }
    }

    private static void ReadPreviewReferences(WorkbookApplicationMap map, string sheet, Excel.Range preview,
        ExcelValueGrid formulas, int limit, CancellationToken token)
    {
        map.PreviewReferences = [];
        Excel.Range? cells = null;
        try
        {
            cells = preview.Cells;
            for (int row = 0; row < formulas.RowCount; row++)
            {
                for (int column = 0; column < formulas.ColumnCount; column++)
                {
                    token.ThrowIfCancellationRequested();
                    if (formulas.Values[row][column] is not string formula || !formula.StartsWith('='))
                        continue;
                    Excel.Range? cell = null;
                    try
                    {
                        cell = (Excel.Range)cells[row + 1, column + 1];
                        if (cell.HasFormula is not true)
                            continue;
                        string address = cell.Address;
                        bool? resolved = WorkbookPackageComparison.DirectReference(formula, sheet, (target, anchor) =>
                        {
                            if (map.PreviewReferences.Count < limit)
                                map.PreviewReferences.Add(new(address, target, anchor));
                            else
                                AddLimit(map, "referenceLimit");
                        });
                        if (resolved is null)
                            AddLimit(map, "unresolvedPreviewReference");
                    }
                    finally
                    {
                        ComUtilities.Release(ref cell);
                    }
                }
            }
        }
        finally
        {
            ComUtilities.Release(ref cells);
        }
    }

    // Strip any workbook path. Never expose a command containing arguments.
    internal static string? ReadShapeAction(Office.MsoShapeType type, Excel.XlFormControl formType,
        Func<string?> read, out string? action)
    {
        action = null;
        // ActiveX events use sheet code. Excel also exposes internal drop-downs
        // through Shapes where requesting OnAction can raise a generic COM error.
        if (type == Office.MsoShapeType.msoOLEControlObject)
            return "activeXEventsNotInspected";
        if (type == Office.MsoShapeType.msoFormControl && formType == Excel.XlFormControl.xlDropDown)
            return "dropDownActionsNotInspected";
        try
        {
            action = read();
            return null;
        }
        catch (COMException ex) when (ComErrors.IsMemberUnavailable(ex))
        {
            return "actionUnavailable";
        }
    }

    internal static string? MacroTarget(string action)
    {
        int separator = action.LastIndexOf('!');
        if (separator >= 0)
        {
            string book = action[..separator];
            if (book.Length == 0 || (book.Any(char.IsWhiteSpace) && !(book.StartsWith('\'') && book.EndsWith('\''))))
                return null;
        }
        string target = action[(separator + 1)..];
        if (target.Length is 0 or > 255 || action.Contains('"'))
            return null;
        foreach (string part in target.Split('.'))
            if (part.Length == 0 || !char.IsLetter(part[0]) || part.Any(c => !char.IsLetterOrDigit(c) && c != '_'))
                return null;
        return target;
    }
}
