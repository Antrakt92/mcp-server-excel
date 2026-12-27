using System.Globalization;
using System.Text.RegularExpressions;
using Sbroenne.ExcelMcp.ComInterop;
using Sbroenne.ExcelMcp.ComInterop.Session;
using Sbroenne.ExcelMcp.Core.Models;
using Vbe = Microsoft.Vbe.Interop;

namespace Sbroenne.ExcelMcp.Core.Commands;

public partial class VbaCommands
{
    private const string ModuleRewriteMacroOptions = "Check any assigned shortcuts and other macro options after saving.";

    /// <inheritdoc />
    public VbaModuleEditResult ReplaceModule(IExcelBatch batch, string moduleName, string expectedSourceHash, string vbaCode)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(expectedSourceHash);
        return ReplaceModuleCore(batch, moduleName, expectedSourceHash, vbaCode);
    }

    private static VbaModuleEditResult ReplaceModuleCore(IExcelBatch batch, string moduleName, string? expectedSourceHash, string vbaCode)
    {
        ValidateModuleName(moduleName);
        VbaModuleSource.ValidateExpectedHash(expectedSourceHash);
        string normalized = VbaModuleSource.Normalize(vbaCode);
        EnsureVbaFile(batch.WorkbookPath);
        if (!IsVbaTrustEnabled())
            throw new OperationFailureException(OperationFailureCategory.Permissions, VbaTrustErrorMessage);
        return batch.Execute((ctx, ct) =>
        {
            Vbe.VBProject? project = null;
            Vbe.VBComponents? components = null;
            Vbe.VBComponent? component = null;
            Vbe.CodeModule? module = null;
            bool rewriteExistingSource = false;
            try
            {
                project = ctx.Book.VBProject;
                EnsureProjectUnlocked(project);
                if (GetProjectMode(Convert.ToInt32(project.Mode, CultureInfo.InvariantCulture)) != "Design")
                    throw new OperationFailureException(OperationFailureCategory.Conflict, "The VBA project must be in Design mode before replacing source.");
                components = project.VBComponents;
                component = FindComponent(components, moduleName);
                module = component.CodeModule;
                ct.ThrowIfCancellationRequested();
                int startLine = 1;
                int deleteCount = 0;
                string? bodyText = null;
                bool replaceBody = false;
                string message = "Module source already matches. No lines were rewritten.";
                string stored = VbaModuleSource.Replace(moduleName, expectedSourceHash, normalized,
                    () => ReadLines(module, 1, module.CountOfLines),
                    () =>
                    {
                        if (deleteCount != 0) module.DeleteLines(startLine, deleteCount);
                    },
                    source =>
                    {
                        if (replaceBody)
                        {
                            if (bodyText is not null) module.InsertLines(startLine, bodyText);
                        }
                        else
                        {
                            module.InsertLines(1, source);
                        }
                    },
                    (current, replacement) =>
                    {
                        if (TryPlanModuleBodyEdit(current, replacement, ct) is { } edit)
                        {
                            (startLine, deleteCount, bodyText) = edit;
                            replaceBody = true;
                            if (deleteCount != 0 || bodyText is not null)
                                message = "Only the existing procedure body was edited. Module source was read back without compiling or running it.";
                        }
                        else
                        {
                            deleteCount = module.CountOfLines;
                            rewriteExistingSource = deleteCount != 0;
                            message = deleteCount == 0
                                ? "Module source was inserted and read back without compiling or running it."
                                : $"Module source was rewritten and read back. {ModuleRewriteMacroOptions} Compilation and runtime behavior were not verified.";
                        }
                    }, ct);
                return new VbaModuleEditResult
                {
                    Success = true,
                    FilePath = batch.WorkbookPath,
                    ModuleName = moduleName,
                    Action = expectedSourceHash is null ? "update" : "replace-module",
                    SourceHash = VbaModuleSource.ComputeHash(stored),
                    LineCount = module.CountOfLines,
                    Message = message
                };
            }
            catch (VbaSourceEditException ex) when (rewriteExistingSource)
            {
                throw new VbaSourceEditException($"{ex.Message} A full module rewrite can discard assigned shortcuts and other macro options.",
                    ex.InnerException!, ex.State);
            }
            finally
            {
                ComUtilities.Release(ref module);
                ComUtilities.Release(ref component);
                ComUtilities.Release(ref components);
                ComUtilities.Release(ref project);
            }
        });
    }

    internal static (int StartLine, int DeleteCount, string? InsertText)? TryPlanModuleBodyEdit(
        string current, string replacement, CancellationToken cancellationToken = default)
    {
        string[] oldLines = VbaModuleSource.NormalizeLines(current).TrimEnd('\n').Split('\n');
        string[] newLines = VbaModuleSource.NormalizeLines(replacement).TrimEnd('\n').Split('\n');
        // A conditional declaration can have more than one physical definition.
        if (oldLines.Any(IsDirective) || newLines.Any(IsDirective))
            return null;

        int firstDifference = 0;
        int sharedLength = Math.Min(oldLines.Length, newLines.Length);
        while (firstDifference < sharedLength && oldLines[firstDifference] == newLines[firstDifference])
            firstDifference++;
        if (firstDifference == sharedLength)
            return null;

        for (int header = firstDifference; header >= 0; header--)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // A continued line can look like a procedure header inside a comment.
            if (header > 0 && VbaModuleSource.HasContinuationMarker(oldLines[header - 1]))
                continue;
            if (VbaProcedureSource.TryParseProcedureHeader(oldLines[header]) is not { } declaration)
                continue;

            try
            {
                string existingTail = string.Join("\r\n", oldLines, header, oldLines.Length - header);
                // The module planner verifies both the End line and everything after it.
                // A continued comment is safe only when that entire boundary stays intact.
                int oldCount = VbaProcedureSource.GetBodyLineCount(existingTail, declaration.Kind, retainEndLine: true);
                int oldEnd = header + oldCount;
                int newCount = newLines.Length - (oldLines.Length - oldCount);
                if (firstDifference >= oldEnd || newCount < 2 ||
                    !oldLines.AsSpan(oldEnd).SequenceEqual(newLines.AsSpan(header + newCount)))
                    return null;

                VbaProcedureSource.ParseSingleProcedure(string.Join("\r\n", oldLines, header, oldCount), retainEndLine: true);
                string proposedProcedure = string.Join("\r\n", newLines, header, newCount);
                var proposed = VbaProcedureSource.ParseSingleProcedure(proposedProcedure, retainEndLine: true);
                if (!string.Equals(proposed.Name, declaration.Name, StringComparison.OrdinalIgnoreCase) || proposed.Kind != declaration.Kind)
                    return null;
                if (VbaProcedureSource.PlanBodyEdit(existingTail, oldCount, proposedProcedure) is { } body)
                    return (header + body.DeclarationLines + 1, body.DeleteCount, body.InsertText);
            }
            catch (ArgumentException)
            {
                // Unsupported procedure source keeps the full-module path.
                return null;
            }
            return null;
        }
        return null;

        static bool IsDirective(string line) => line.AsSpan().TrimStart().StartsWith("#", StringComparison.Ordinal);
    }

    private static void ValidateModuleName(string moduleName, string parameterName = "moduleName")
    {
        if (string.IsNullOrWhiteSpace(moduleName) || moduleName.Length > 31 ||
            !Regex.IsMatch(moduleName, @"^[\p{L}][\p{L}\p{Nd}_]*$", RegexOptions.CultureInvariant))
            throw new ArgumentException($"{parameterName} must be a VBA component identifier of at most 31 characters.", parameterName);
    }
}
