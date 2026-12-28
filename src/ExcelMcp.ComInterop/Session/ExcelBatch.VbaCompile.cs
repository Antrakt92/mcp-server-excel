using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using Vbe = Microsoft.Vbe.Interop;

namespace Sbroenne.ExcelMcp.ComInterop.Session;

internal sealed partial class ExcelBatch
{
    internal enum CompileObservation { Disabled, CommandReturned, Unconfirmed }

    internal bool IsWritableCompileOwner =>
        !_openReadOnly && _openingLocations.Length == 1 && ObserveOwnedWorkbookProcess() is not null;

    // Run on the owning STA. No editor activation, project selection, macro enablement or dialog input.
    internal CompileObservation CompileVba(ExcelContext context, out bool attempted)
    {
        attempted = false;
        if (!ReferenceEquals(context, _context) || !IsWritableCompileOwner ||
            context.ProcessIdentity is not { } identity || ObserveOwnedWorkbookProcess() != identity)
            throw new InvalidOperationException("VBA compilation requires the original owned Excel process.");

        Vbe.VBProject? project = null;
        Vbe.VBE? editor = null;
        Vbe.Window? window = null;
        Vbe.CodePane? pane = null;
        Office.CommandBars? bars = null;
        Office.CommandBarControl? command = null;
        try
        {
            VerifyCompileWorkbook(context);
            project = context.Book.VBProject;
            VerifyCompileProject(project, context.WorkbookPath);
            editor = project.VBE;
            window = editor.MainWindow;
            var excelWindow = (nint)context.App.Hwnd;
            var editorWindow = (nint)window.HWnd;
            pane = editor.ActiveCodePane ?? throw new InvalidOperationException(
                "Compilation requires an existing active code pane in the selected workbook's project.");
            bars = editor.CommandBars;
            command = bars.FindControl(Type: Office.MsoControlType.msoControlButton, Id: 578);
            if (command is null)
                throw new InvalidOperationException("The built-in VBA Compile command is unavailable.");

            VerifyTarget();
            if (!command.Enabled)
                return CompileObservation.Disabled;

            // Execute exactly once. A failed COM response or a changed target cannot prove compilation.
            attempted = true;
            command.Execute();
            VerifyTarget();
            if (command.Enabled)
                return CompileObservation.Unconfirmed;
            VerifyTarget();
            return command.Enabled ? CompileObservation.Unconfirmed : CompileObservation.CommandReturned;

            void VerifyTarget()
            {
                VerifyCompileWorkbook(context);
                VerifyCompileProject(project, context.WorkbookPath);
                VerifyCompileSelection(editor, project, pane);
                if (!command.BuiltIn || command.Id != 578 || command.Type != Office.MsoControlType.msoControlButton ||
                    !string.IsNullOrEmpty(command.OnAction))
                    throw new InvalidOperationException("Cannot verify the built-in VBA Compile command.");

                var inspection = ExcelDialogProbe.Inspect(identity, _logger, includeEnabledOwnerOfficeDialog: true);
                if (inspection.State != WorkbookRefreshState.Ready ||
                    !inspection.Windows.Any(w => w.ProcessId == identity.ProcessId && w.Handle == excelWindow && w.Enabled) ||
                    !inspection.Windows.Any(w => w.ProcessId == identity.ProcessId && w.Handle == editorWindow && w.Enabled) ||
                    excelWindow == editorWindow || (nint)context.App.Hwnd != excelWindow || (nint)window.HWnd != editorWindow ||
                    ObserveOwnedWorkbookProcess() != identity)
                    throw new InvalidOperationException("The owned Excel and VBA windows are not confirmed ready. Compile status is unknown.");
            }
        }
        finally
        {
            ComUtilities.Release(ref command);
            ComUtilities.Release(ref bars);
            ComUtilities.Release(ref pane);
            ComUtilities.Release(ref window);
            ComUtilities.Release(ref editor);
            ComUtilities.Release(ref project);
        }
    }

    private static void VerifyCompileWorkbook(ExcelContext context)
    {
        Excel.Workbooks? books = null;
        Excel.ProtectedViewWindows? protectedViews = null;
        Excel.Workbook? active = null;
        try
        {
            books = context.App.Workbooks;
            protectedViews = context.App.ProtectedViewWindows;
            active = context.App.ActiveWorkbook;
            if (books.Count != 1 || protectedViews.Count != 0 || !ReferenceEquals(active, context.Book) ||
                context.Book.ReadOnly || !context.Book.HasVBProject ||
                !string.Equals(context.Book.FullName, context.WorkbookPath, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Compilation requires one active, writable workbook with the original identity and a VBA project.");
        }
        finally
        {
            ComUtilities.Release(ref active);
            ComUtilities.Release(ref protectedViews);
            ComUtilities.Release(ref books);
        }
    }

    private static void VerifyCompileProject(Vbe.VBProject project, string path)
    {
        if (project.Protection != Vbe.vbext_ProjectProtection.vbext_pp_none)
            throw new UnauthorizedAccessException("VBA compilation requires an unlocked project.");
        if (project.Mode != Vbe.vbext_VBAMode.vbext_vm_Design ||
            !string.Equals(project.FileName, path, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("Compilation requires the selected workbook's VBA project in design mode.");
    }

    private static void VerifyCompileSelection(Vbe.VBE editor, Vbe.VBProject project, Vbe.CodePane pane)
    {
        Vbe.VBProject? active = null;
        Vbe.CodePane? current = null;
        Vbe.CodeModule? module = null;
        Vbe.VBComponent? component = null;
        Vbe.VBComponents? components = null;
        Vbe.VBProject? paneProject = null;
        try
        {
            active = editor.ActiveVBProject;
            current = editor.ActiveCodePane;
            if (current is null || !ReferenceEquals(current, pane) || !ReferenceEquals(active, project))
                throw new InvalidOperationException("The active VBA project or code pane differs from the selected target.");
            module = current.CodeModule;
            component = module.Parent;
            components = component.Collection;
            paneProject = components.Parent;
            if (!ReferenceEquals(paneProject, project))
                throw new InvalidOperationException("The active code pane does not belong to the selected workbook.");
        }
        finally
        {
            ComUtilities.Release(ref paneProject);
            ComUtilities.Release(ref components);
            ComUtilities.Release(ref component);
            ComUtilities.Release(ref module);
            ComUtilities.Release(ref current);
            ComUtilities.Release(ref active);
        }
    }
}
