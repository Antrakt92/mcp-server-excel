using Sbroenne.ExcelMcp.Core.Commands;
using Xunit;

namespace Sbroenne.ExcelMcp.Core.Tests.Unit;

[Trait("Layer", "Core")]
[Trait("Category", "Unit")]
[Trait("Feature", "VBA")]
[Trait("Speed", "Fast")]
[Trait("RequiresExcel", "false")]
public sealed class VbaModuleBodyEditTests
{
    private const string Module = "Option Explicit\n\nPublic Sub First()\n    Debug.Print 1\nEnd Sub\n\nPublic Sub Second()\n    Debug.Print 2\nEnd Sub";

    [Theory]
    [InlineData("Public Sub First()", 4)]
    [InlineData("public sub first()", 4)]
    [InlineData("Public Sub First() ", 4)]
    public void OneBodyChangeRetainsTheDeclarationAndAdjacentProcedure(string header, int bodyLine)
    {
        string replacement = Module.Replace("Public Sub First()", header, StringComparison.Ordinal)
            .Replace("    Debug.Print 1", "    Debug.Print 3\n    Debug.Print 4", StringComparison.Ordinal);

        var edit = VbaCommands.TryPlanModuleBodyEdit(Module, replacement);

        Assert.Equal((bodyLine, 1, "    Debug.Print 3\r\n    Debug.Print 4"), edit);
    }

    [Theory]
    [InlineData("Public Sub First()", "Public Sub First(ByVal value As Long)")]
    [InlineData("Option Explicit", "Option Base 1")]
    [InlineData("End Sub\n\nPublic Sub Second()", "End Sub\n'Changed separator\nPublic Sub Second()")]
    [InlineData("    Debug.Print 1", "    Debug.Print 1\nEnd Sub\nPublic Sub Added()")]
    public void ChangesOutsideOneProcedureBodyUseTheWholeModulePath(string oldText, string newText)
    {
        Assert.Null(VbaCommands.TryPlanModuleBodyEdit(Module, Module.Replace(oldText, newText, StringComparison.Ordinal)));
    }

    [Fact]
    public void UnchangedContinuedEndCommentKeepsTheModuleBodyEdit()
    {
        const string source = "Public Sub First()\n    Debug.Print 1\nEnd Sub ' note _\n' tail\n\nPublic Sub Second()\nEnd Sub";
        var edit = VbaCommands.TryPlanModuleBodyEdit(source, source.Replace('1', '2'));

        Assert.Equal((2, 1, "    Debug.Print 2"), edit);
        Assert.Null(VbaCommands.TryPlanModuleBodyEdit(source, source.Replace(" _", "", StringComparison.Ordinal)));
        Assert.Null(VbaCommands.TryPlanModuleBodyEdit(source, source.Replace("tail", "other", StringComparison.Ordinal)));
    }

    [Fact]
    public void ContinuedCommentCannotSupplyTheHeaderForABodyEdit()
    {
        const string source = "Sub Real()\n' not code _\nSub Fake()\n    Debug.Print 1\nEnd Sub";
        var edit = VbaCommands.TryPlanModuleBodyEdit(source, source.Replace('1', '2'));

        Assert.Equal((2, 3, "' not code _\r\nSub Fake()\r\n    Debug.Print 2"), edit);
    }

    [Fact]
    public void ConditionalDefinitionsAndChangesAcrossProceduresUseTheWholeModulePath()
    {
        string multiple = Module.Replace("Debug.Print 1", "Debug.Print 3", StringComparison.Ordinal)
            .Replace("Debug.Print 2", "Debug.Print 4", StringComparison.Ordinal);
        Assert.Null(VbaCommands.TryPlanModuleBodyEdit(Module, multiple));
        string conditional = "#If VBA7 Then\n" + Module + "\n#End If";
        Assert.Null(VbaCommands.TryPlanModuleBodyEdit(conditional,
            conditional.Replace("Debug.Print 1", "Debug.Print 3", StringComparison.Ordinal)));
    }
}
